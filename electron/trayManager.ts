import { globalShortcut, Menu, nativeImage, Tray } from 'electron';
import type { HotkeyStatus, WorkbenchConfig } from '../src/types';
import { IPC_CHANNELS } from '../src/shared/ipc';
import { logger } from './logger';
import type { WindowManager } from './windowManager';

export interface TrayManagerDeps {
  windowManager: WindowManager;
  getConfig: () => WorkbenchConfig;
  saveConfig: (cfg: WorkbenchConfig) => WorkbenchConfig;
  onQuit: () => void;
}

export class TrayManager {
  private tray: Tray | null = null;
  private lastAppliedShortcut = '';
  private hotkeyStatus: HotkeyStatus = { shortcut: 'Alt+Shift+O', registered: false };

  constructor(private deps: TrayManagerDeps) {}

  public getHotkeyStatus(): HotkeyStatus {
    return { ...this.hotkeyStatus };
  }

  public setup(): void {
    if (this.tray || process.env.WORKBENCH_SMOKE_TEST === '1') return;
    const iconPath = this.deps.windowManager.resolveAppIconPath();
    if (!iconPath) return;
    const img = nativeImage.createFromPath(iconPath).resize({ width: 16, height: 16 });
    this.tray = new Tray(img);
    this.tray.setToolTip(`智伴办公 · OfficeMate AI (${this.deps.getConfig().preferences.globalShortcut || 'Alt+Shift+O'})`);
    this.tray.on('click', () => {
      this.deps.windowManager.toggleVisibility();
      this.refreshMenu();
    });
    this.tray.on('double-click', () => {
      this.deps.windowManager.showAndFocus();
      this.refreshMenu();
    });
    this.refreshMenu();
  }

  public refreshMenu(): void {
    if (!this.tray) return;
    const cfg = this.deps.getConfig();
    const wm = this.deps.windowManager;
    const collapsed = wm.isWindowCollapsed();
    const menu = Menu.buildFromTemplate([
      {
        label: wm.mainWindow?.isVisible() ? '隐藏工作台' : '显示工作台',
        click: () => wm.toggleVisibility(),
      },
      {
        label: '立即贴边吸附到 Office',
        click: async () => {
          wm.showAndFocus();
          await wm.dockNow();
        },
      },
      {
        label: '与 Office 并排分屏',
        click: async () => {
          wm.showAndFocus();
          await wm.arrangeSplitView();
        },
      },
      {
        label: collapsed ? '展开工作台' : '收起到屏幕边缘',
        click: () => {
          wm.showAndFocus();
          wm.setCollapsedState(!collapsed);
        },
      },
      {
        label: '始终置顶',
        type: 'checkbox',
        checked: cfg.preferences.alwaysOnTop,
        click: (item) => {
          const nextTop = Boolean(item.checked);
          wm.mainWindow?.setAlwaysOnTop(nextTop);
          const updated = this.deps.saveConfig({
            ...this.deps.getConfig(),
            preferences: { ...this.deps.getConfig().preferences, alwaysOnTop: nextTop },
          });
          if (wm.mainWindow && !wm.mainWindow.isDestroyed()) {
            wm.mainWindow.webContents.send(IPC_CHANNELS.configUpdated, updated);
          }
          wm.emitUiState();
          this.refreshMenu();
        },
      },
      { type: 'separator' },
      {
        label: '彻底退出智伴办公',
        click: () => this.deps.onQuit(),
      },
    ]);
    this.tray.setContextMenu(menu);
  }

  public displayBalloon(title: string, content: string): void {
    if (!this.tray || process.platform !== 'win32') return;
    try {
      this.tray.displayBalloon({ title, content });
    } catch {
      // ignore if OS balloon notifications are disabled
    }
  }

  public registerGlobalHotkey(force = false): HotkeyStatus {
    if (process.env.WORKBENCH_SMOKE_TEST === '1') {
      return this.hotkeyStatus;
    }
    const shortcut = (this.deps.getConfig().preferences.globalShortcut || 'Alt+Shift+O').trim();
    if (!force && shortcut === this.lastAppliedShortcut) {
      return this.hotkeyStatus;
    }
    globalShortcut.unregisterAll();
    this.lastAppliedShortcut = shortcut;
    if (!shortcut) {
      this.hotkeyStatus = { shortcut: '', registered: false, error: '未设置快捷键' };
      return this.hotkeyStatus;
    }
    try {
      const ok = globalShortcut.register(shortcut, () => {
        this.deps.windowManager.toggleVisibility();
        this.refreshMenu();
      });
      if (ok) {
        this.hotkeyStatus = { shortcut, registered: true };
        logger.info('hotkey', `Registered global shortcut: ${shortcut}`);
      } else {
        this.hotkeyStatus = { shortcut, registered: false, error: `快捷键 ${shortcut} 可能已被其他程序占用` };
        logger.warn('hotkey', this.hotkeyStatus.error || 'Failed registering shortcut');
      }
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      this.hotkeyStatus = { shortcut, registered: false, error: `快捷键注册失败：${msg}` };
      logger.warn('hotkey', this.hotkeyStatus.error || '快捷键注册失败');
    }
    if (this.tray) {
      this.tray.setToolTip(`智伴办公 · OfficeMate AI (${shortcut})`);
    }
    return this.hotkeyStatus;
  }

  public dispose(): void {
    globalShortcut.unregisterAll();
    if (this.tray) {
      this.tray.destroy();
      this.tray = null;
    }
  }
}
