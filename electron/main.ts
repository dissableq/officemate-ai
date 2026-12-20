import { app, BrowserWindow, clipboard, globalShortcut, ipcMain, Menu, nativeImage, nativeTheme, screen, session, shell, Tray } from 'electron';
import fs from 'node:fs';
import path from 'node:path';
import type {
  ActionExecuteResponse,
  ActionPreviewItem,
  DockSide,
  ModelProfile,
  OfficeAction,
  OfficeContext,
  OfficeWindowInfo,
  ThemeMode,
  UndoResponse,
  UpdateCheckResult,
  WindowUiState,
  WorkbenchConfig,
} from '../src/types';
import { fetchModels, streamChatCompletion, testModelConnection } from './llmClient';
import { OfficeBridgeClient } from './officeBridgeClient';
import { loadConfig, MODEL_PRESET_TEMPLATES, saveConfig, WEB_AI_PRESET_TEMPLATES } from './store';

const NARROW_WIDTH = 470;
const WIDE_WIDTH = 900;
const DEFAULT_HEIGHT = 820;
const COLLAPSED_WIDTH = 44;
const MIN_WIDTH = 400;
const MIN_HEIGHT = 580;

let mainWindow: BrowserWindow | null = null;
let tray: Tray | null = null;
let isQuitting = false;
let hasShownTrayHint = false;
let bridge = new OfficeBridgeClient();
let currentConfig: WorkbenchConfig | null = null;
let pollTimer: NodeJS.Timeout | null = null;
let snapTimer: NodeJS.Timeout | null = null;
let pollingInFlight = false;
let activeTargetApp = 'auto';
let activeTargetHwnd: number | null = null;
let lastContextSig = '';
let lastDockedTargetKey = '';
let lastDockActionAt = 0;
let userMovedManually = false;
let isCollapsed = false;
let widthBeforeCollapse = NARROW_WIDTH;
let customNarrowWidth = NARROW_WIDTH;
let lastAppliedShortcut = '';
let lastAppliedPollMs = 0;
const activeStreams = new Map<string, AbortController>();

function getConfigSafe(): WorkbenchConfig {
  if (!currentConfig) {
    currentConfig = loadConfig();
  }
  return currentConfig;
}

function getDockSide(): DockSide {
  return getConfigSafe().preferences.dockSide === 'left' ? 'left' : 'right';
}

function getWindowUiState(): WindowUiState {
  const cfg = getConfigSafe();
  return {
    dockSide: getDockSide(),
    collapsed: isCollapsed,
    dockPaused: userMovedManually,
    wideMode: Boolean(cfg.preferences.wideMode),
    alwaysOnTop: Boolean(cfg.preferences.alwaysOnTop),
  };
}

function emitWindowUiState(): void {
  if (mainWindow && !mainWindow.isDestroyed()) {
    mainWindow.webContents.send('window:stateChanged', getWindowUiState());
  }
}

function getTargetWidth(wideMode: boolean): number {
  return wideMode ? WIDE_WIDTH : customNarrowWidth;
}

function toDipRect(winInfo: OfficeWindowInfo): Electron.Rectangle {
  const raw: Electron.Rectangle = {
    x: winInfo.rect.left,
    y: winInfo.rect.top,
    width: Math.max(100, winInfo.rect.width),
    height: Math.max(100, winInfo.rect.height),
  };
  if (winInfo.dpiAware && mainWindow && !mainWindow.isDestroyed() && typeof screen.screenToDipRect === 'function') {
    try {
      return screen.screenToDipRect(mainWindow, raw);
    } catch {
      return raw;
    }
  }
  return raw;
}

function toScreenRect(dipRect: Electron.Rectangle, dpiAware?: boolean): Electron.Rectangle {
  if (dpiAware && mainWindow && !mainWindow.isDestroyed() && typeof screen.dipToScreenRect === 'function') {
    try {
      return screen.dipToScreenRect(mainWindow, dipRect);
    } catch {
      return dipRect;
    }
  }
  return dipRect;
}

async function resolveTargetOfficeWindow(): Promise<OfficeWindowInfo | null> {
  const route = activeTargetHwnd ? `/api/window?hwnd=${activeTargetHwnd}` : '/api/window';
  try {
    const state = await bridge.request<{ activeWindow: OfficeWindowInfo | null }>('GET', route);
    return state.activeWindow || null;
  } catch {
    return null;
  }
}

function setCollapsedState(nextCollapsed: boolean): boolean {
  if (!mainWindow || mainWindow.isDestroyed()) return isCollapsed;
  if (isCollapsed === nextCollapsed) return isCollapsed;

  const curBounds = mainWindow.getBounds();
  const display = screen.getDisplayMatching(curBounds);
  const work = display.workArea;
  const side = getDockSide();
  lastDockActionAt = Date.now();

  if (nextCollapsed) {
    widthBeforeCollapse = Math.max(MIN_WIDTH, curBounds.width);
    mainWindow.setMinimumSize(COLLAPSED_WIDTH, 320);
    const targetX = side === 'left' ? work.x : work.x + work.width - COLLAPSED_WIDTH;
    mainWindow.setBounds({
      x: Math.round(targetX),
      y: curBounds.y,
      width: COLLAPSED_WIDTH,
      height: Math.min(work.height, Math.max(420, curBounds.height)),
    });
    isCollapsed = true;
  } else {
    mainWindow.setMinimumSize(MIN_WIDTH, MIN_HEIGHT);
    const targetW = Math.min(work.width, Math.max(MIN_WIDTH, widthBeforeCollapse));
    const targetH = Math.min(work.height, Math.max(MIN_HEIGHT, curBounds.height));
    let targetX = side === 'left' ? work.x : work.x + work.width - targetW;
    targetX = Math.max(work.x, Math.min(targetX, work.x + work.width - targetW));
    const targetY = Math.max(work.y, Math.min(curBounds.y, work.y + work.height - targetH));
    mainWindow.setBounds({
      x: Math.round(targetX),
      y: Math.round(targetY),
      width: Math.round(targetW),
      height: Math.round(targetH),
    });
    isCollapsed = false;
  }

  emitWindowUiState();
  refreshTrayMenu();
  return isCollapsed;
}

function dockToOfficeWindow(winInfo: OfficeWindowInfo | null, force = false): boolean {
  if (!mainWindow || mainWindow.isDestroyed()) return false;
  if (!winInfo || winInfo.minimized) return false;

  const side = getDockSide();
  const targetKey = `${side}:${winInfo.hwnd}:${winInfo.rect.left}:${winInfo.rect.top}:${winInfo.rect.right}:${winInfo.rect.bottom}:${winInfo.maximized}:${isCollapsed}`;
  if (!force && userMovedManually && targetKey === lastDockedTargetKey) {
    return false;
  }
  if (!force && targetKey === lastDockedTargetKey) {
    return true;
  }

  const dipRect = toDipRect(winInfo);
  const display = screen.getDisplayMatching(dipRect);
  const work = display.workArea;
  const curBounds = mainWindow.getBounds();
  const width = isCollapsed ? COLLAPSED_WIDTH : curBounds.width;
  const minH = isCollapsed ? 420 : MIN_HEIGHT;
  const height = Math.min(work.height, Math.max(minH, winInfo.maximized ? work.height : dipRect.height));

  let targetX: number;
  if (side === 'left') {
    targetX = dipRect.x - width;
    if (winInfo.maximized || targetX < work.x) {
      targetX = work.x;
    }
  } else {
    targetX = dipRect.x + dipRect.width;
    if (winInfo.maximized || targetX + width > work.x + work.width) {
      targetX = work.x + work.width - width;
    }
  }
  targetX = Math.max(work.x, Math.min(targetX, work.x + work.width - width));
  const targetY = Math.max(work.y, Math.min(dipRect.y, work.y + work.height - height));

  const movedEnough =
    Math.abs(curBounds.x - targetX) > 6 ||
    Math.abs(curBounds.y - targetY) > 6 ||
    Math.abs(curBounds.height - height) > 12;

  if (movedEnough || force) {
    lastDockActionAt = Date.now();
    userMovedManually = false;
    lastDockedTargetKey = targetKey;
    mainWindow.setBounds({
      x: Math.round(targetX),
      y: Math.round(targetY),
      width: Math.round(width),
      height: Math.round(height),
    });
    emitWindowUiState();
  } else {
    lastDockedTargetKey = targetKey;
  }
  return true;
}

async function arrangeSplitView(): Promise<{ ok: boolean; message?: string }> {
  if (!mainWindow || mainWindow.isDestroyed()) {
    return { ok: false, message: '工作台窗口未就绪。' };
  }
  if (isCollapsed) {
    setCollapsedState(false);
  }
  const winInfo = await resolveTargetOfficeWindow();
  if (!winInfo) {
    return { ok: false, message: '暂未检测到可分屏的 Office 窗口，请先打开 Excel / Word / PPT。' };
  }

  const side = getDockSide();
  const dipRect = toDipRect(winInfo);
  const display = screen.getDisplayMatching(dipRect);
  const work = display.workArea;
  const curBounds = mainWindow.getBounds();

  const maxWbWidth = Math.max(MIN_WIDTH, Math.floor(work.width * 0.48));
  const wbWidth = Math.min(Math.max(MIN_WIDTH, curBounds.width), maxWbWidth);
  const officeWidth = Math.max(320, work.width - wbWidth);

  const officeDip: Electron.Rectangle = {
    x: Math.round(side === 'left' ? work.x + wbWidth : work.x),
    y: Math.round(work.y),
    width: Math.round(officeWidth),
    height: Math.round(work.height),
  };
  const wbDip: Electron.Rectangle = {
    x: Math.round(side === 'left' ? work.x : work.x + officeWidth),
    y: Math.round(work.y),
    width: Math.round(wbWidth),
    height: Math.round(work.height),
  };

  const officePhys = toScreenRect(officeDip, winInfo.dpiAware);
  try {
    const res = await bridge.request<{ ok: boolean; error?: string }>('POST', '/api/window/arrange', {
      hwnd: winInfo.hwnd,
      left: Math.round(officePhys.x),
      top: Math.round(officePhys.y),
      width: Math.round(officePhys.width),
      height: Math.round(officePhys.height),
    });
    if (!res.ok) {
      return { ok: false, message: res.error || '调整 Office 窗口位置失败。' };
    }
  } catch (err) {
    return { ok: false, message: err instanceof Error ? err.message : String(err) };
  }

  lastDockActionAt = Date.now();
  userMovedManually = false;
  lastDockedTargetKey = '';
  mainWindow.setBounds(wbDip);
  emitWindowUiState();
  return { ok: true, message: `已与 ${winInfo.app.toUpperCase()} 并排分屏对齐` };
}

function resolveAppIconPath(): string | undefined {
  const candidates = [
    path.join(process.resourcesPath || '', 'icon.png'),
    path.join(__dirname, '..', 'build', 'icon.png'),
    path.join(process.cwd(), 'build', 'icon.png'),
  ];
  return candidates.find((p) => p && fs.existsSync(p));
}

function applyThemeSource(mode?: ThemeMode): void {
  const normalized: ThemeMode = mode === 'dark' || mode === 'light' ? mode : 'system';
  nativeTheme.themeSource = normalized;
}

function isNewerVersion(latest: string, current: string): boolean {
  const parse = (v: string): [number, number, number] => {
    const parts = v.replace(/^v/i, '').trim().split('.').map((n) => Number.parseInt(n, 10) || 0);
    return [parts[0] || 0, parts[1] || 0, parts[2] || 0];
  };
  const a = parse(latest);
  const b = parse(current);
  for (let i = 0; i < 3; i++) {
    if (a[i] !== b[i]) return a[i] > b[i];
  }
  return false;
}

function createMainWindow(): void {
  const cfg = getConfigSafe();
  applyThemeSource(cfg.preferences.themeMode);
  const primaryWork = screen.getPrimaryDisplay().workArea;
  const initWidth = getTargetWidth(cfg.preferences.wideMode);
  const initHeight = Math.min(DEFAULT_HEIGHT, primaryWork.height - 24);
  const initX = primaryWork.x + primaryWork.width - initWidth - 12;
  const initY = primaryWork.y + Math.max(12, Math.floor((primaryWork.height - initHeight) / 2));

  mainWindow = new BrowserWindow({
    width: initWidth,
    height: initHeight,
    minWidth: 400,
    minHeight: 580,
    x: initX,
    y: initY,
    frame: false,
    icon: resolveAppIconPath(),
    alwaysOnTop: cfg.preferences.alwaysOnTop,
    backgroundColor: nativeTheme.shouldUseDarkColors ? '#0F172A' : '#F7F8FA',
    title: '智伴办公 · OfficeMate AI',
    webPreferences: {
      preload: path.join(__dirname, 'preload.cjs'),
      contextIsolation: true,
      nodeIntegration: false,
      webviewTag: true,
      sandbox: false,
    },
  });

  mainWindow.on('moved', () => {
    if (!mainWindow || mainWindow.isDestroyed()) return;
    if (Date.now() - lastDockActionAt > 800) {
      userMovedManually = true;
      emitWindowUiState();

      if (snapTimer) clearTimeout(snapTimer);
      snapTimer = setTimeout(() => {
        if (!mainWindow || mainWindow.isDestroyed() || isCollapsed) return;
        const b = mainWindow.getBounds();
        const work = screen.getDisplayMatching(b).workArea;
        let nextX = b.x;
        if (Math.abs(b.x - work.x) <= 18) {
          nextX = work.x;
        } else if (Math.abs(b.x + b.width - (work.x + work.width)) <= 18) {
          nextX = work.x + work.width - b.width;
        }
        if (nextX !== b.x) {
          lastDockActionAt = Date.now();
          mainWindow.setBounds({ x: Math.round(nextX), y: b.y, width: b.width, height: b.height });
        }
      }, 160);
    }
  });

  mainWindow.on('resized', () => {
    if (!mainWindow || mainWindow.isDestroyed()) return;
    if (!isCollapsed && !getConfigSafe().preferences.wideMode && Date.now() - lastDockActionAt > 600) {
      const w = mainWindow.getBounds().width;
      customNarrowWidth = Math.max(MIN_WIDTH, Math.min(720, w));
    }
  });

  mainWindow.on('show', () => {
    void pollOnceNow();
    refreshTrayMenu();
  });

  mainWindow.on('restore', () => {
    void pollOnceNow();
    refreshTrayMenu();
  });

  mainWindow.on('close', (event) => {
    if (
      !isQuitting &&
      process.env.WORKBENCH_SMOKE_TEST !== '1' &&
      getConfigSafe().preferences.minimizeToTray
    ) {
      event.preventDefault();
      mainWindow?.hide();
      if (tray && !hasShownTrayHint && process.platform === 'win32') {
        hasShownTrayHint = true;
        try {
          tray.displayBalloon({
            title: '智伴办公已最小化至托盘',
            content: `按 ${getConfigSafe().preferences.globalShortcut || 'Alt+Shift+O'} 或点击托盘图标可随时唤起`,
          });
        } catch {
          // ignore if OS balloon notifications are disabled
        }
      }
    }
  });

  const devUrl = process.env.VITE_DEV_SERVER_URL;
  if (devUrl) {
    void mainWindow.loadURL(devUrl);
  } else {
    const indexPath = path.join(__dirname, '..', 'dist', 'index.html');
    void mainWindow.loadFile(indexPath);
  }
}

function showAndFocusWindow(): void {
  if (!mainWindow || mainWindow.isDestroyed()) return;
  if (!mainWindow.isVisible()) mainWindow.show();
  if (mainWindow.isMinimized()) mainWindow.restore();
  mainWindow.focus();
}

function toggleWindowVisibility(): void {
  if (!mainWindow || mainWindow.isDestroyed()) return;
  if (mainWindow.isVisible() && mainWindow.isFocused()) {
    mainWindow.hide();
  } else {
    showAndFocusWindow();
  }
}

function refreshTrayMenu(): void {
  if (!tray) return;
  const cfg = getConfigSafe();
  const menu = Menu.buildFromTemplate([
    {
      label: mainWindow?.isVisible() ? '隐藏工作台' : '显示工作台',
      click: () => toggleWindowVisibility(),
    },
    {
      label: '立即贴边吸附到 Office',
      click: async () => {
        showAndFocusWindow();
        const winInfo = await resolveTargetOfficeWindow();
        userMovedManually = false;
        dockToOfficeWindow(winInfo, true);
      },
    },
    {
      label: '与 Office 并排分屏',
      click: async () => {
        showAndFocusWindow();
        await arrangeSplitView();
      },
    },
    {
      label: isCollapsed ? '展开工作台' : '收起到屏幕边缘',
      click: () => {
        showAndFocusWindow();
        setCollapsedState(!isCollapsed);
      },
    },
    {
      label: '始终置顶',
      type: 'checkbox',
      checked: cfg.preferences.alwaysOnTop,
      click: (item) => {
        const nextTop = Boolean(item.checked);
        mainWindow?.setAlwaysOnTop(nextTop);
        const updated = saveConfig({
          ...getConfigSafe(),
          preferences: { ...getConfigSafe().preferences, alwaysOnTop: nextTop },
        });
        currentConfig = updated;
        if (mainWindow && !mainWindow.isDestroyed()) {
          mainWindow.webContents.send('config:updated', updated);
        }
        emitWindowUiState();
        refreshTrayMenu();
      },
    },
    { type: 'separator' },
    {
      label: '彻底退出智伴办公',
      click: () => {
        isQuitting = true;
        app.quit();
      },
    },
  ]);
  tray.setContextMenu(menu);
}

function setupTray(): void {
  if (tray || process.env.WORKBENCH_SMOKE_TEST === '1') return;
  const iconPath = resolveAppIconPath();
  if (!iconPath) return;
  const img = nativeImage.createFromPath(iconPath).resize({ width: 16, height: 16 });
  tray = new Tray(img);
  tray.setToolTip(`智伴办公 · OfficeMate AI (${getConfigSafe().preferences.globalShortcut || 'Alt+Shift+O'})`);
  tray.on('click', () => {
    toggleWindowVisibility();
    refreshTrayMenu();
  });
  tray.on('double-click', () => {
    showAndFocusWindow();
    refreshTrayMenu();
  });
  refreshTrayMenu();
}

function registerGlobalHotkey(): void {
  if (process.env.WORKBENCH_SMOKE_TEST === '1') return;
  const shortcut = (getConfigSafe().preferences.globalShortcut || 'Alt+Shift+O').trim();
  if (shortcut === lastAppliedShortcut) return;
  globalShortcut.unregisterAll();
  lastAppliedShortcut = shortcut;
  if (!shortcut) return;
  try {
    globalShortcut.register(shortcut, () => {
      toggleWindowVisibility();
      refreshTrayMenu();
    });
  } catch {
    // ignore invalid or conflicting global shortcut
  }
  if (tray) {
    tray.setToolTip(`智伴办公 · OfficeMate AI (${shortcut})`);
  }
}

function computeContextSignature(ctx: OfficeContext): string {
  return JSON.stringify({
    app: ctx.app,
    connected: ctx.connected,
    reason: ctx.reason,
    openApps: ctx.openApps,
    lockedHwnd: ctx.lockedHwnd,
    windows: ctx.windows?.map((w) => `${w.hwnd}:${w.title}`),
    undoAvailable: ctx.undoAvailable,
    wb: ctx.workbookName,
    sh: ctx.sheetName,
    shs: ctx.sheetNames,
    addr: ctx.selectionAddress,
    eff: ctx.effectiveAddress,
    used: ctx.usedRangeAddress,
    ur: ctx.usedRowCount,
    uc: ctx.usedColCount,
    cc: ctx.chartCount,
    fp: ctx.freezePanes,
    vals: ctx.values?.slice(0, 8),
    fmls: ctx.formulas?.slice(0, 8),
    doc: ctx.documentName,
    pc: ctx.paragraphCount,
    tc: ctx.tableCount,
    wc: ctx.wordCount,
    ws: ctx.selectionStart,
    we: ctx.selectionEnd,
    wt: ctx.selectionText?.slice(0, 200),
    wp: ctx.currentParagraphText?.slice(0, 200),
    ppt: ctx.presentationName,
    slide: ctx.currentSlideIndex,
    sc: ctx.slideCount,
    shIdx: ctx.selectedShapeIndex,
    pt: ctx.selectedText?.slice(0, 200),
    shapes: ctx.shapes?.map((s) => `${s.index}:${s.text.slice(0, 40)}`),
  });
}

function buildContextRoute(targetApp: string, targetHwnd: number | null): string {
  const base = `/api/context?app=${encodeURIComponent(targetApp || 'auto')}`;
  return targetHwnd ? `${base}&hwnd=${targetHwnd}` : base;
}

async function pollOnceNow(): Promise<void> {
  if (!mainWindow || mainWindow.isDestroyed() || pollingInFlight) return;
  if (!mainWindow.isVisible() || mainWindow.isMinimized()) return;
  pollingInFlight = true;
  try {
    const ctx = await bridge.request<OfficeContext>(
      'GET',
      buildContextRoute(activeTargetApp, activeTargetHwnd)
    );
    if (activeTargetHwnd !== null && ctx.lockedHwnd === null) {
      activeTargetHwnd = null;
      activeTargetApp = 'auto';
    }
    const sig = computeContextSignature(ctx);
    if (sig !== lastContextSig && mainWindow && !mainWindow.isDestroyed()) {
      lastContextSig = sig;
      mainWindow.webContents.send('office:contextUpdate', ctx);
    }
    if (getConfigSafe().preferences.autoDock && ctx.activeWindow) {
      dockToOfficeWindow(ctx.activeWindow, false);
    }
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    const errCtx: OfficeContext = {
      app: 'none',
      connected: false,
      openApps: [],
      windows: [],
      lockedHwnd: null,
      activeWindow: null,
      undoAvailable: 0,
      reason: `Office 桥接连接异常：${msg}`,
    };
    const sig = computeContextSignature(errCtx);
    if (sig !== lastContextSig && mainWindow && !mainWindow.isDestroyed()) {
      lastContextSig = sig;
      mainWindow.webContents.send('office:contextUpdate', errCtx);
    }
  } finally {
    pollingInFlight = false;
  }
}

function startContextPolling(): void {
  const cfg = getConfigSafe();
  const interval = Math.max(300, Math.min(3000, cfg.preferences.pollIntervalMs || 450));
  if (pollTimer && interval === lastAppliedPollMs) return;
  if (pollTimer) clearInterval(pollTimer);
  lastAppliedPollMs = interval;
  pollTimer = setInterval(() => {
    void pollOnceNow();
  }, interval);
}

function registerIpcHandlers(): void {
  ipcMain.handle('window:minimize', () => {
    mainWindow?.minimize();
  });

  ipcMain.handle('window:close', () => {
    mainWindow?.close();
  });

  ipcMain.handle('window:setAlwaysOnTop', (_evt, flag: boolean) => {
    if (mainWindow && !mainWindow.isDestroyed()) {
      mainWindow.setAlwaysOnTop(Boolean(flag));
      emitWindowUiState();
    }
  });

  ipcMain.handle('window:setWideMode', (_evt, wide: boolean) => {
    if (!mainWindow || mainWindow.isDestroyed()) return;
    if (isCollapsed) {
      setCollapsedState(false);
    }
    const bounds = mainWindow.getBounds();
    const targetWidth = getTargetWidth(Boolean(wide));
    if (bounds.width === targetWidth) return;
    const display = screen.getDisplayMatching(bounds);
    const work = display.workArea;
    const side = getDockSide();
    // Anchor the outer edge beside Office/screen steady while expanding or collapsing
    let nextX = side === 'left' ? bounds.x : bounds.x - (targetWidth - bounds.width);
    nextX = Math.max(work.x, Math.min(nextX, work.x + work.width - targetWidth));
    lastDockActionAt = Date.now();
    mainWindow.setBounds({
      x: Math.round(nextX),
      y: bounds.y,
      width: Math.round(targetWidth),
      height: bounds.height,
    });
    emitWindowUiState();
  });

  ipcMain.handle('window:dockNow', async () => {
    const winInfo = await resolveTargetOfficeWindow();
    userMovedManually = false;
    const ok = dockToOfficeWindow(winInfo, true);
    emitWindowUiState();
    return ok;
  });

  ipcMain.handle('window:setDockSide', async (_evt, side: DockSide) => {
    const normalized: DockSide = side === 'left' ? 'left' : 'right';
    const updated = saveConfig({
      ...getConfigSafe(),
      preferences: { ...getConfigSafe().preferences, dockSide: normalized },
    });
    currentConfig = updated;
    lastDockedTargetKey = '';
    userMovedManually = false;
    const winInfo = await resolveTargetOfficeWindow();
    if (winInfo && !winInfo.minimized) {
      dockToOfficeWindow(winInfo, true);
    } else if (mainWindow && !mainWindow.isDestroyed()) {
      const b = mainWindow.getBounds();
      const work = screen.getDisplayMatching(b).workArea;
      const targetX = normalized === 'left' ? work.x : work.x + work.width - b.width;
      lastDockActionAt = Date.now();
      mainWindow.setBounds({ x: Math.round(targetX), y: b.y, width: b.width, height: b.height });
    }
    emitWindowUiState();
    refreshTrayMenu();
  });

  ipcMain.handle('window:arrangeSplit', () => arrangeSplitView());

  ipcMain.handle('window:setCollapsed', (_evt, collapsed: boolean) => setCollapsedState(Boolean(collapsed)));

  ipcMain.handle('window:getUiState', () => getWindowUiState());

  ipcMain.handle('office:setTargetApp', (_evt, targetApp = 'auto') => {
    activeTargetApp = targetApp || 'auto';
    activeTargetHwnd = null;
    lastContextSig = '';
  });

  ipcMain.handle('office:setTargetWindow', (_evt, args: { app?: string; hwnd?: number | null }) => {
    activeTargetApp = args?.app || 'auto';
    activeTargetHwnd = typeof args?.hwnd === 'number' ? args.hwnd : null;
    lastContextSig = '';
  });

  ipcMain.handle('office:getContext', async (_evt, targetApp = 'auto', targetHwnd?: number | null) => {
    try {
      const hwndArg = targetHwnd === undefined ? activeTargetHwnd : targetHwnd;
      const ctx = await bridge.request<OfficeContext>('GET', buildContextRoute(targetApp, hwndArg));
      lastContextSig = computeContextSignature(ctx);
      return ctx;
    } catch (err) {
      return {
        app: 'none',
        connected: false,
        openApps: [],
        activeWindow: null,
        undoAvailable: 0,
        reason: err instanceof Error ? err.message : String(err),
      } satisfies OfficeContext;
    }
  });

  ipcMain.handle('office:previewActions', async (_evt, actions: OfficeAction[]) => {
    return bridge.request<{ ok: boolean; count: number; items: ActionPreviewItem[]; undoAvailable: number }>(
      'POST',
      '/api/actions/preview',
      { actions }
    );
  });

  ipcMain.handle('office:executeActions', async (_evt, actions: OfficeAction[]) => {
    return bridge.request<ActionExecuteResponse>('POST', '/api/actions/execute', { actions });
  });

  ipcMain.handle('office:undoLast', async () => {
    return bridge.request<UndoResponse>('POST', '/api/actions/undo', {});
  });

  ipcMain.handle('office:openDemoExcel', async () => {
    return bridge.request<{ ok: boolean; workbookName?: string; error?: string }>(
      'POST',
      '/api/demo/open-excel',
      {}
    );
  });

  ipcMain.handle('config:get', () => getConfigSafe());

  ipcMain.handle('config:save', (_evt, nextConfig: WorkbenchConfig) => {
    const saved = saveConfig(nextConfig);
    currentConfig = saved;
    applyThemeSource(saved.preferences.themeMode);
    if (mainWindow && !mainWindow.isDestroyed()) {
      mainWindow.setAlwaysOnTop(saved.preferences.alwaysOnTop);
    }
    registerGlobalHotkey();
    refreshTrayMenu();
    startContextPolling();
    emitWindowUiState();
    return saved;
  });

  ipcMain.handle('config:getModelPresets', () => MODEL_PRESET_TEMPLATES);

  ipcMain.handle('config:getWebAiPresets', () => WEB_AI_PRESET_TEMPLATES);

  ipcMain.handle(
    'webai:openLoginWindow',
    async (_evt, args: { name: string; url: string; partition: string }) => {
      const targetUrl = (args?.url || '').trim();
      const partition = (args?.partition || 'persist:webai-default').trim();
      if (!/^https?:\/\//i.test(targetUrl)) {
        return { ok: false, loggedIn: false, cookieCount: 0 };
      }

      return new Promise<{ ok: boolean; loggedIn: boolean; cookieCount: number }>((resolve) => {
        const loginWin = new BrowserWindow({
          width: 1020,
          height: 740,
          parent: mainWindow && !mainWindow.isDestroyed() ? mainWindow : undefined,
          autoHideMenuBar: true,
          icon: resolveAppIconPath(),
          title: `登录 ${args?.name || '网页 AI'}（完成登录后关闭此窗口即可生效）`,
          webPreferences: {
            partition,
            contextIsolation: true,
            nodeIntegration: false,
          },
        });

        const cleanUa = loginWin.webContents.getUserAgent().replace(/Electron\/[^\s]+\s?/g, '');
        loginWin.webContents.setUserAgent(cleanUa);
        loginWin.webContents.setWindowOpenHandler(({ url }) => {
          if (/^https?:\/\//i.test(url)) {
            if (url.includes('oauth') || url.includes('login') || url.includes('auth') || url.includes('qr')) {
              return { action: 'allow' };
            }
            void loginWin.loadURL(url);
          }
          return { action: 'deny' };
        });

        void loginWin.loadURL(targetUrl);

        loginWin.on('closed', async () => {
          try {
            const ses = session.fromPartition(partition);
            const cookies = await ses.cookies.get({});
            resolve({ ok: true, loggedIn: true, cookieCount: cookies.length });
          } catch {
            resolve({ ok: true, loggedIn: true, cookieCount: 0 });
          }
        });
      });
    }
  );

  ipcMain.handle('webai:clearSession', async (_evt, partition: string) => {
    try {
      if (partition && partition.trim()) {
        const ses = session.fromPartition(partition.trim());
        await ses.clearStorageData();
      }
      return { ok: true };
    } catch {
      return { ok: false };
    }
  });

  ipcMain.handle('llm:fetchModels', (_evt, profile: ModelProfile) => fetchModels(profile));

  ipcMain.handle('llm:testConnection', (_evt, profile: ModelProfile) => testModelConnection(profile));

  ipcMain.handle(
    'llm:startChatStream',
    async (
      _evt,
      args: {
        requestId: string;
        profileId: string;
        messages: Array<{ role: 'system' | 'user' | 'assistant'; content: string }>;
      }
    ) => {
      const cfg = getConfigSafe();
      const profile =
        cfg.modelProfiles.find((p) => p.id === args.profileId) || cfg.modelProfiles[0];
      if (!profile) {
        return { ok: false, error: '未找到可用的模型配置，请先在设置页添加模型。' };
      }

      const controller = new AbortController();
      activeStreams.set(args.requestId, controller);

      void (async () => {
        try {
          await streamChatCompletion(
            profile,
            args.messages,
            (delta, reasoningDelta) => {
              if (mainWindow && !mainWindow.isDestroyed()) {
                mainWindow.webContents.send('llm:chatChunk', {
                  requestId: args.requestId,
                  delta,
                  reasoningDelta,
                });
              }
            },
            controller.signal
          );
          if (mainWindow && !mainWindow.isDestroyed()) {
            mainWindow.webContents.send('llm:chatChunk', {
              requestId: args.requestId,
              done: true,
            });
          }
        } catch (err) {
          const isAbort = controller.signal.aborted;
          if (mainWindow && !mainWindow.isDestroyed()) {
            mainWindow.webContents.send('llm:chatChunk', {
              requestId: args.requestId,
              done: true,
              error: isAbort ? undefined : err instanceof Error ? err.message : String(err),
            });
          }
        } finally {
          activeStreams.delete(args.requestId);
        }
      })();

      return { ok: true };
    }
  );

  ipcMain.handle('llm:abortChatStream', (_evt, requestId: string) => {
    const ctrl = activeStreams.get(requestId);
    if (ctrl) {
      ctrl.abort();
      activeStreams.delete(requestId);
    }
  });

  ipcMain.handle('util:readClipboard', () => clipboard.readText());

  ipcMain.handle('util:writeClipboard', (_evt, text: string) => {
    clipboard.writeText(text || '');
  });

  ipcMain.handle('util:openExternal', (_evt, url: string) => {
    if (/^https?:\/\//i.test(url)) {
      void shell.openExternal(url);
    }
  });

  ipcMain.handle('app:getVersion', () => app.getVersion());

  ipcMain.handle('app:checkUpdate', async (): Promise<UpdateCheckResult> => {
    const currentVersion = app.getVersion();
    try {
      const resp = await fetch('https://api.github.com/repos/dissableq/officemate-ai/releases/latest', {
        headers: {
          Accept: 'application/vnd.github+json',
          'User-Agent': `OfficeMate-AI/${currentVersion}`,
        },
        signal: AbortSignal.timeout(10000),
      });
      if (!resp.ok) {
        return {
          ok: false,
          currentVersion,
          error: `检查更新失败 (HTTP ${resp.status})`,
        };
      }
      const data = (await resp.json()) as {
        tag_name?: string;
        html_url?: string;
        body?: string;
        assets?: Array<{ name?: string; browser_download_url?: string }>;
      };
      const tag = (data.tag_name || '').trim();
      const latestVersion = tag.replace(/^v/i, '');
      const exeAsset = (data.assets || []).find(
        (a) => typeof a.name === 'string' && a.name.toLowerCase().endsWith('.exe')
      );
      return {
        ok: true,
        currentVersion,
        latestVersion,
        hasUpdate: Boolean(latestVersion && isNewerVersion(latestVersion, currentVersion)),
        releaseUrl: data.html_url || 'https://github.com/dissableq/officemate-ai/releases/latest',
        downloadUrl: exeAsset?.browser_download_url || data.html_url,
        releaseNotes: typeof data.body === 'string' ? data.body.slice(0, 600) : undefined,
      };
    } catch (err) {
      return {
        ok: false,
        currentVersion,
        error: err instanceof Error ? err.message : String(err),
      };
    }
  });
}

const gotLock = app.requestSingleInstanceLock();
if (!gotLock) {
  app.quit();
} else {
  app.on('second-instance', () => {
    showAndFocusWindow();
  });

  app.on('web-contents-created', (_event, contents) => {
    if (contents.getType() === 'webview') {
      // Strip Electron marker from UA so domestic web AI pages work like standard Chrome
      const ua = contents.getUserAgent().replace(/Electron\/[^\s]+\s?/g, '');
      contents.setUserAgent(ua);
      contents.setWindowOpenHandler(({ url }) => {
        if (/^https?:\/\//i.test(url)) {
          // Load OAuth/redirect flows inside the same webview unless clearly external help links
          if (url.includes('oauth') || url.includes('login') || url.includes('auth')) {
            return { action: 'allow' };
          }
          void contents.loadURL(url);
        }
        return { action: 'deny' };
      });
    }
  });

  if (process.platform === 'win32') {
    app.setAppUserModelId('com.dissableq.officemate.ai');
  }

  app.whenReady().then(async () => {
    registerIpcHandlers();
    createMainWindow();
    setupTray();
    registerGlobalHotkey();
    let pageLoaded = false;
    const onLoadPromise = new Promise<void>((resolve) => {
      if (!mainWindow) {
        resolve();
        return;
      }
      if (!mainWindow.webContents.isLoading()) {
        pageLoaded = true;
        resolve();
        return;
      }
      mainWindow.webContents.once('did-finish-load', () => {
        pageLoaded = true;
        resolve();
      });
    });

    let bridgeReady = false;
    try {
      await bridge.ensureStarted();
      bridgeReady = true;
    } catch (err) {
      console.error('Failed to start python bridge:', err);
    }
    startContextPolling();

    if (process.env.WORKBENCH_SMOKE_TEST === '1' && mainWindow) {
      if (!pageLoaded) {
        await onLoadPromise;
      }
      const rootLen = await mainWindow.webContents.executeJavaScript('document.getElementById("root")?.innerText?.length || 0');
      console.log(JSON.stringify({ smoke: 'OK', bridgeReady, rootTextLength: rootLen, title: mainWindow.getTitle() }));
      setTimeout(() => app.quit(), 300);
    }
  });

  app.on('before-quit', () => {
    isQuitting = true;
    globalShortcut.unregisterAll();
    if (pollTimer) clearInterval(pollTimer);
    if (snapTimer) clearTimeout(snapTimer);
    for (const ctrl of activeStreams.values()) {
      ctrl.abort();
    }
    activeStreams.clear();
    if (tray) {
      tray.destroy();
      tray = null;
    }
    bridge.stop();
  });

  app.on('window-all-closed', () => {
    if (process.platform !== 'darwin') {
      app.quit();
    }
  });
}
