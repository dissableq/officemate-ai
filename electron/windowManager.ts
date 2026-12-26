import { BrowserWindow, nativeTheme, screen } from 'electron';
import fs from 'node:fs';
import path from 'node:path';
import type { DockSide, OfficeWindowInfo, ThemeMode, WindowUiState, WorkbenchConfig } from '../src/types';
import { IPC_CHANNELS } from '../src/shared/ipc';
import type { OfficeBridgeClient } from './officeBridgeClient';

const NARROW_WIDTH = 470;
const WIDE_WIDTH = 900;
const DEFAULT_HEIGHT = 820;
const COLLAPSED_WIDTH = 44;
const MIN_WIDTH = 400;
const MIN_HEIGHT = 580;

export interface WindowManagerDeps {
  getConfig: () => WorkbenchConfig;
  saveConfig: (cfg: WorkbenchConfig) => WorkbenchConfig;
  bridge: OfficeBridgeClient;
  getTargetHwnd: () => number | null;
  onVisibilityShow: () => void;
  onTraySync: () => void;
  isQuitting: () => boolean;
  onTrayBalloon: (title: string, content: string) => void;
}

export class WindowManager {
  public mainWindow: BrowserWindow | null = null;
  private snapTimer: NodeJS.Timeout | null = null;
  private lastDockedTargetKey = '';
  private lastDockActionAt = 0;
  private userMovedManually = false;
  private isCollapsed = false;
  private widthBeforeCollapse = NARROW_WIDTH;
  private customNarrowWidth = NARROW_WIDTH;
  private hasShownTrayHint = false;

  constructor(private deps: WindowManagerDeps) {}

  public resolveAppIconPath(): string | undefined {
    const candidates = [
      path.join(process.resourcesPath || '', 'icon.png'),
      path.join(__dirname, '..', 'build', 'icon.png'),
      path.join(process.cwd(), 'build', 'icon.png'),
    ];
    return candidates.find((p) => p && fs.existsSync(p));
  }

  public applyThemeSource(mode?: ThemeMode): void {
    nativeTheme.themeSource = mode === 'dark' || mode === 'light' ? mode : 'system';
  }

  public getDockSide(): DockSide {
    return this.deps.getConfig().preferences.dockSide === 'left' ? 'left' : 'right';
  }

  public getUiState(): WindowUiState {
    const cfg = this.deps.getConfig();
    return {
      dockSide: this.getDockSide(),
      collapsed: this.isCollapsed,
      dockPaused: this.userMovedManually,
      wideMode: Boolean(cfg.preferences.wideMode),
      alwaysOnTop: Boolean(cfg.preferences.alwaysOnTop),
    };
  }

  public emitUiState(): void {
    if (this.mainWindow && !this.mainWindow.isDestroyed()) {
      this.mainWindow.webContents.send(IPC_CHANNELS.windowStateChanged, this.getUiState());
    }
  }

  public isWindowCollapsed(): boolean {
    return this.isCollapsed;
  }

  private getTargetWidth(wideMode: boolean): number {
    return wideMode ? WIDE_WIDTH : this.customNarrowWidth;
  }

  private toDipRect(winInfo: OfficeWindowInfo): Electron.Rectangle {
    const raw: Electron.Rectangle = {
      x: winInfo.rect.left,
      y: winInfo.rect.top,
      width: Math.max(100, winInfo.rect.width),
      height: Math.max(100, winInfo.rect.height),
    };
    if (winInfo.dpiAware && this.mainWindow && !this.mainWindow.isDestroyed() && typeof screen.screenToDipRect === 'function') {
      try {
        return screen.screenToDipRect(this.mainWindow, raw);
      } catch {
        return raw;
      }
    }
    return raw;
  }

  private toScreenRect(dipRect: Electron.Rectangle, dpiAware?: boolean): Electron.Rectangle {
    if (dpiAware && this.mainWindow && !this.mainWindow.isDestroyed() && typeof screen.dipToScreenRect === 'function') {
      try {
        return screen.dipToScreenRect(this.mainWindow, dipRect);
      } catch {
        return dipRect;
      }
    }
    return dipRect;
  }

  public async resolveTargetOfficeWindow(): Promise<OfficeWindowInfo | null> {
    const hwnd = this.deps.getTargetHwnd();
    const route = hwnd ? `/api/window?hwnd=${hwnd}` : '/api/window';
    try {
      const state = await this.deps.bridge.request<{ activeWindow: OfficeWindowInfo | null }>('GET', route);
      return state.activeWindow || null;
    } catch {
      return null;
    }
  }

  public createMainWindow(): BrowserWindow {
    const cfg = this.deps.getConfig();
    this.applyThemeSource(cfg.preferences.themeMode);
    const primaryWork = screen.getPrimaryDisplay().workArea;
    const initWidth = Math.min(primaryWork.width - 20, this.getTargetWidth(cfg.preferences.wideMode));
    const initHeight = Math.min(DEFAULT_HEIGHT, primaryWork.height - 24);
    const initX = primaryWork.x + primaryWork.width - initWidth - 12;
    const initY = primaryWork.y + Math.max(12, Math.floor((primaryWork.height - initHeight) / 2));

    const win = new BrowserWindow({
      width: Math.max(MIN_WIDTH, initWidth),
      height: Math.max(MIN_HEIGHT, initHeight),
      minWidth: MIN_WIDTH,
      minHeight: MIN_HEIGHT,
      x: initX,
      y: initY,
      frame: false,
      icon: this.resolveAppIconPath(),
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
    this.mainWindow = win;

    win.on('moved', () => {
      if (win.isDestroyed()) return;
      if (Date.now() - this.lastDockActionAt > 800) {
        this.userMovedManually = true;
        this.emitUiState();
        if (this.snapTimer) clearTimeout(this.snapTimer);
        this.snapTimer = setTimeout(() => {
          if (win.isDestroyed() || this.isCollapsed) return;
          const b = win.getBounds();
          const work = screen.getDisplayMatching(b).workArea;
          let nextX = b.x;
          if (Math.abs(b.x - work.x) <= 18) nextX = work.x;
          else if (Math.abs(b.x + b.width - (work.x + work.width)) <= 18) nextX = work.x + work.width - b.width;
          if (nextX !== b.x) {
            this.lastDockActionAt = Date.now();
            win.setBounds({ x: Math.round(nextX), y: b.y, width: b.width, height: b.height });
          }
        }, 160);
      }
    });

    win.on('resized', () => {
      if (win.isDestroyed()) return;
      if (!this.isCollapsed && !this.deps.getConfig().preferences.wideMode && Date.now() - this.lastDockActionAt > 600) {
        this.customNarrowWidth = Math.max(MIN_WIDTH, Math.min(720, win.getBounds().width));
      }
    });

    win.on('show', () => {
      this.deps.onVisibilityShow();
      this.deps.onTraySync();
    });

    win.on('restore', () => {
      this.deps.onVisibilityShow();
      this.deps.onTraySync();
    });

    win.on('close', (event) => {
      if (
        !this.deps.isQuitting() &&
        process.env.WORKBENCH_SMOKE_TEST !== '1' &&
        this.deps.getConfig().preferences.minimizeToTray
      ) {
        event.preventDefault();
        win.hide();
        if (!this.hasShownTrayHint && process.platform === 'win32') {
          this.hasShownTrayHint = true;
          this.deps.onTrayBalloon(
            '智伴办公已最小化至托盘',
            `按 ${this.deps.getConfig().preferences.globalShortcut || 'Alt+Shift+O'} 或点击托盘图标可随时唤起`
          );
        }
      }
    });

    const devUrl = process.env.VITE_DEV_SERVER_URL;
    if (devUrl) {
      void win.loadURL(devUrl);
    } else {
      void win.loadFile(path.join(__dirname, '..', 'dist', 'index.html'));
    }

    return win;
  }

  public showAndFocus(): void {
    const win = this.mainWindow;
    if (!win || win.isDestroyed()) return;
    if (!win.isVisible()) win.show();
    if (win.isMinimized()) win.restore();
    win.focus();
  }

  public toggleVisibility(): void {
    const win = this.mainWindow;
    if (!win || win.isDestroyed()) return;
    if (win.isVisible() && win.isFocused()) {
      win.hide();
    } else {
      this.showAndFocus();
    }
  }

  public setCollapsedState(nextCollapsed: boolean): boolean {
    const win = this.mainWindow;
    if (!win || win.isDestroyed() || this.isCollapsed === nextCollapsed) return this.isCollapsed;
    const curBounds = win.getBounds();
    const work = screen.getDisplayMatching(curBounds).workArea;
    const side = this.getDockSide();
    this.lastDockActionAt = Date.now();

    if (nextCollapsed) {
      this.widthBeforeCollapse = Math.max(MIN_WIDTH, curBounds.width);
      win.setMinimumSize(COLLAPSED_WIDTH, 320);
      const targetX = side === 'left' ? work.x : work.x + work.width - COLLAPSED_WIDTH;
      win.setBounds({
        x: Math.round(targetX),
        y: curBounds.y,
        width: COLLAPSED_WIDTH,
        height: Math.min(work.height, Math.max(420, curBounds.height)),
      });
      this.isCollapsed = true;
    } else {
      win.setMinimumSize(MIN_WIDTH, MIN_HEIGHT);
      const targetW = Math.min(work.width, Math.max(MIN_WIDTH, this.widthBeforeCollapse));
      const targetH = Math.min(work.height, Math.max(MIN_HEIGHT, curBounds.height));
      let targetX = side === 'left' ? work.x : work.x + work.width - targetW;
      targetX = Math.max(work.x, Math.min(targetX, work.x + work.width - targetW));
      const targetY = Math.max(work.y, Math.min(curBounds.y, work.y + work.height - targetH));
      win.setBounds({ x: Math.round(targetX), y: Math.round(targetY), width: Math.round(targetW), height: Math.round(targetH) });
      this.isCollapsed = false;
    }

    this.emitUiState();
    this.deps.onTraySync();
    return this.isCollapsed;
  }

  public dockToOfficeWindow(winInfo: OfficeWindowInfo | null, force = false): boolean {
    const win = this.mainWindow;
    if (!win || win.isDestroyed() || !winInfo || winInfo.minimized) return false;

    const side = this.getDockSide();
    const targetKey = `${side}:${winInfo.hwnd}:${winInfo.rect.left}:${winInfo.rect.top}:${winInfo.rect.right}:${winInfo.rect.bottom}:${winInfo.maximized}:${this.isCollapsed}`;
    if (!force && targetKey === this.lastDockedTargetKey) {
      return !this.userMovedManually;
    }

    const dipRect = this.toDipRect(winInfo);
    const work = screen.getDisplayMatching(dipRect).workArea;
    const curBounds = win.getBounds();
    const width = this.isCollapsed ? COLLAPSED_WIDTH : Math.min(curBounds.width, work.width);
    const minH = this.isCollapsed ? 420 : MIN_HEIGHT;
    const height = Math.min(work.height, Math.max(minH, winInfo.maximized ? work.height : dipRect.height));

    let targetX = side === 'left' ? dipRect.x - width : dipRect.x + dipRect.width;
    if (side === 'left' && (winInfo.maximized || targetX < work.x)) targetX = work.x;
    if (side === 'right' && (winInfo.maximized || targetX + width > work.x + work.width)) targetX = work.x + work.width - width;
    targetX = Math.max(work.x, Math.min(targetX, work.x + work.width - width));
    const targetY = Math.max(work.y, Math.min(dipRect.y, work.y + work.height - height));

    const movedEnough =
      Math.abs(curBounds.x - targetX) > 6 ||
      Math.abs(curBounds.y - targetY) > 6 ||
      Math.abs(curBounds.height - height) > 12;

    if (movedEnough || force) {
      this.lastDockActionAt = Date.now();
      this.userMovedManually = false;
      this.lastDockedTargetKey = targetKey;
      win.setBounds({ x: Math.round(targetX), y: Math.round(targetY), width: Math.round(width), height: Math.round(height) });
      this.emitUiState();
    } else {
      this.lastDockedTargetKey = targetKey;
    }
    return true;
  }

  public setWideMode(wide: boolean): void {
    const win = this.mainWindow;
    if (!win || win.isDestroyed()) return;
    if (this.isCollapsed) this.setCollapsedState(false);
    const bounds = win.getBounds();
    const work = screen.getDisplayMatching(bounds).workArea;
    const targetWidth = Math.min(work.width, this.getTargetWidth(wide));
    if (bounds.width === targetWidth) return;
    const side = this.getDockSide();
    let nextX = side === 'left' ? bounds.x : bounds.x - (targetWidth - bounds.width);
    nextX = Math.max(work.x, Math.min(nextX, work.x + work.width - targetWidth));
    this.lastDockActionAt = Date.now();
    win.setBounds({ x: Math.round(nextX), y: bounds.y, width: Math.round(targetWidth), height: bounds.height });
    this.emitUiState();
  }

  public async setDockSide(side: DockSide): Promise<WorkbenchConfig> {
    const normalized: DockSide = side === 'left' ? 'left' : 'right';
    const updated = this.deps.saveConfig({
      ...this.deps.getConfig(),
      preferences: { ...this.deps.getConfig().preferences, dockSide: normalized },
    });
    this.lastDockedTargetKey = '';
    this.userMovedManually = false;
    const winInfo = await this.resolveTargetOfficeWindow();
    if (winInfo && !winInfo.minimized) {
      this.dockToOfficeWindow(winInfo, true);
    } else if (this.mainWindow && !this.mainWindow.isDestroyed()) {
      const b = this.mainWindow.getBounds();
      const work = screen.getDisplayMatching(b).workArea;
      const targetX = normalized === 'left' ? work.x : work.x + work.width - b.width;
      this.lastDockActionAt = Date.now();
      this.mainWindow.setBounds({ x: Math.round(targetX), y: b.y, width: b.width, height: b.height });
    }
    this.mainWindow?.webContents.send(IPC_CHANNELS.configUpdated, updated);
    this.emitUiState();
    this.deps.onTraySync();
    return updated;
  }

  public async dockNow(): Promise<boolean> {
    const winInfo = await this.resolveTargetOfficeWindow();
    this.userMovedManually = false;
    const ok = this.dockToOfficeWindow(winInfo, true);
    this.emitUiState();
    return ok;
  }

  public async arrangeSplitView(): Promise<{ ok: boolean; message?: string }> {
    const win = this.mainWindow;
    if (!win || win.isDestroyed()) return { ok: false, message: '工作台窗口未就绪。' };
    if (this.isCollapsed) this.setCollapsedState(false);

    const winInfo = await this.resolveTargetOfficeWindow();
    if (!winInfo) return { ok: false, message: '暂未检测到可分屏的 Office 窗口，请先打开 Excel / Word / PPT。' };

    const side = this.getDockSide();
    const dipRect = this.toDipRect(winInfo);
    const work = screen.getDisplayMatching(dipRect).workArea;
    const curBounds = win.getBounds();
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

    const officePhys = this.toScreenRect(officeDip, winInfo.dpiAware);
    try {
      const res = await this.deps.bridge.request<{ ok: boolean; error?: string }>('POST', '/api/window/arrange', {
        hwnd: winInfo.hwnd,
        left: Math.round(officePhys.x),
        top: Math.round(officePhys.y),
        width: Math.round(officePhys.width),
        height: Math.round(officePhys.height),
      });
      if (!res.ok) return { ok: false, message: res.error || '调整 Office 窗口位置失败。' };
    } catch (err) {
      return { ok: false, message: err instanceof Error ? err.message : String(err) };
    }

    this.lastDockActionAt = Date.now();
    this.userMovedManually = false;
    this.lastDockedTargetKey = '';
    win.setBounds(wbDip);
    this.emitUiState();
    return { ok: true, message: `已与 ${winInfo.app.toUpperCase()} 并排分屏对齐` };
  }

  public dispose(): void {
    if (this.snapTimer) {
      clearTimeout(this.snapTimer);
      this.snapTimer = null;
    }
  }
}
