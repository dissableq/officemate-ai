import { app, BrowserWindow, clipboard, globalShortcut, ipcMain, Menu, nativeImage, screen, session, shell, Tray } from 'electron';
import fs from 'node:fs';
import path from 'node:path';
import type {
  ActionExecuteResponse,
  ActionPreviewItem,
  ModelProfile,
  OfficeAction,
  OfficeContext,
  OfficeWindowInfo,
  UndoResponse,
  WorkbenchConfig,
} from '../src/types';
import { fetchModels, streamChatCompletion, testModelConnection } from './llmClient';
import { OfficeBridgeClient } from './officeBridgeClient';
import { loadConfig, MODEL_PRESET_TEMPLATES, saveConfig, WEB_AI_PRESET_TEMPLATES } from './store';

const NARROW_WIDTH = 470;
const WIDE_WIDTH = 900;
const DEFAULT_HEIGHT = 820;

let mainWindow: BrowserWindow | null = null;
let tray: Tray | null = null;
let isQuitting = false;
let hasShownTrayHint = false;
let bridge = new OfficeBridgeClient();
let currentConfig: WorkbenchConfig | null = null;
let pollTimer: NodeJS.Timeout | null = null;
let pollingInFlight = false;
let activeTargetApp = 'auto';
let activeTargetHwnd: number | null = null;
let lastContextSig = '';
let lastDockedTargetKey = '';
let lastDockActionAt = 0;
let userMovedManually = false;
const activeStreams = new Map<string, AbortController>();

function getConfigSafe(): WorkbenchConfig {
  if (!currentConfig) {
    currentConfig = loadConfig();
  }
  return currentConfig;
}

function getTargetWidth(wideMode: boolean): number {
  return wideMode ? WIDE_WIDTH : NARROW_WIDTH;
}

function dockToOfficeWindow(winInfo: OfficeWindowInfo | null, force = false): boolean {
  if (!mainWindow || mainWindow.isDestroyed()) return false;
  if (!winInfo || winInfo.minimized) return false;

  const targetKey = `${winInfo.hwnd}:${winInfo.rect.left}:${winInfo.rect.top}:${winInfo.rect.right}:${winInfo.rect.bottom}:${winInfo.maximized}`;
  if (!force && userMovedManually && targetKey === lastDockedTargetKey) {
    return false;
  }
  if (!force && targetKey === lastDockedTargetKey) {
    return true;
  }

  const display = screen.getDisplayMatching({
    x: winInfo.rect.left,
    y: winInfo.rect.top,
    width: Math.max(100, winInfo.rect.width),
    height: Math.max(100, winInfo.rect.height),
  });
  const work = display.workArea;
  const curBounds = mainWindow.getBounds();
  const width = curBounds.width;
  const height = Math.min(work.height, Math.max(640, winInfo.maximized ? work.height : winInfo.rect.height));

  // Prefer docking flush to the right edge of the Office window; clamp inside workArea
  let targetX = winInfo.rect.right - 4;
  if (winInfo.maximized || targetX + width > work.x + work.width) {
    targetX = work.x + work.width - width;
  }
  targetX = Math.max(work.x, targetX);
  const targetY = Math.max(work.y, Math.min(winInfo.rect.top, work.y + work.height - height));

  const movedEnough =
    Math.abs(curBounds.x - targetX) > 10 ||
    Math.abs(curBounds.y - targetY) > 10 ||
    Math.abs(curBounds.height - height) > 16;

  if (movedEnough || force) {
    lastDockActionAt = Date.now();
    userMovedManually = false;
    lastDockedTargetKey = targetKey;
    mainWindow.setBounds({
      x: Math.round(targetX),
      y: Math.round(targetY),
      width,
      height: Math.round(height),
    });
  } else {
    lastDockedTargetKey = targetKey;
  }
  return true;
}

function resolveAppIconPath(): string | undefined {
  const candidates = [
    path.join(process.resourcesPath || '', 'icon.png'),
    path.join(__dirname, '..', 'build', 'icon.png'),
    path.join(process.cwd(), 'build', 'icon.png'),
  ];
  return candidates.find((p) => p && fs.existsSync(p));
}

function createMainWindow(): void {
  const cfg = getConfigSafe();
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
    backgroundColor: '#F7F8FA',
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
    if (Date.now() - lastDockActionAt > 800) {
      userMovedManually = true;
    }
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
        try {
          const state = await bridge.request<{ activeWindow: OfficeWindowInfo | null }>('GET', '/api/window');
          userMovedManually = false;
          dockToOfficeWindow(state.activeWindow, true);
        } catch {
          // ignore
        }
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
  globalShortcut.unregisterAll();
  const shortcut = (getConfigSafe().preferences.globalShortcut || 'Alt+Shift+O').trim();
  if (!shortcut) return;
  try {
    globalShortcut.register(shortcut, () => {
      toggleWindowVisibility();
      refreshTrayMenu();
    });
  } catch {
    // ignore invalid or conflicting global shortcut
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

function startContextPolling(): void {
  if (pollTimer) clearInterval(pollTimer);
  const cfg = getConfigSafe();
  const interval = Math.max(300, Math.min(3000, cfg.preferences.pollIntervalMs || 450));

  pollTimer = setInterval(async () => {
    if (!mainWindow || mainWindow.isDestroyed() || pollingInFlight) return;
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
    }
  });

  ipcMain.handle('window:setWideMode', (_evt, wide: boolean) => {
    if (!mainWindow || mainWindow.isDestroyed()) return;
    const bounds = mainWindow.getBounds();
    const targetWidth = getTargetWidth(Boolean(wide));
    if (bounds.width === targetWidth) return;
    const display = screen.getDisplayMatching(bounds);
    const work = display.workArea;
    // Grow leftward so the right edge anchored beside Office/screen stays steady
    let nextX = bounds.x - (targetWidth - bounds.width);
    nextX = Math.max(work.x, Math.min(nextX, work.x + work.width - targetWidth));
    lastDockActionAt = Date.now();
    mainWindow.setBounds({
      x: Math.round(nextX),
      y: bounds.y,
      width: targetWidth,
      height: bounds.height,
    });
  });

  ipcMain.handle('window:dockNow', async () => {
    try {
      const state = await bridge.request<{ activeWindow: OfficeWindowInfo | null }>('GET', '/api/window');
      userMovedManually = false;
      return dockToOfficeWindow(state.activeWindow, true);
    } catch {
      return false;
    }
  });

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
    if (mainWindow && !mainWindow.isDestroyed()) {
      mainWindow.setAlwaysOnTop(saved.preferences.alwaysOnTop);
    }
    registerGlobalHotkey();
    refreshTrayMenu();
    startContextPolling();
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
