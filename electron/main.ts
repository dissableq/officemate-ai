import { app } from 'electron';
import type { WorkbenchConfig } from '../src/types';
import { ContextPoller } from './contextPoller';
import { registerIpcHandlers } from './ipcHandlers';
import { logger } from './logger';
import { OfficeBridgeClient } from './officeBridgeClient';
import { refreshRegistry } from './registryClient';
import { loadConfig, saveConfig } from './store';
import { TrayManager } from './trayManager';
import { WindowManager } from './windowManager';

let isQuitting = false;
let currentConfig: WorkbenchConfig | null = null;
const bridge = new OfficeBridgeClient();
const activeStreams = new Map<string, AbortController>();

function getConfigSafe(): WorkbenchConfig {
  if (!currentConfig) currentConfig = loadConfig();
  return currentConfig;
}

function persistConfig(next: WorkbenchConfig): WorkbenchConfig {
  const saved = saveConfig(next);
  currentConfig = saved;
  return saved;
}

let poller: ContextPoller;
let trayManager: TrayManager;

const windowManager = new WindowManager({
  getConfig: getConfigSafe,
  saveConfig: persistConfig,
  bridge,
  getTargetHwnd: () => poller?.activeTargetHwnd ?? null,
  onVisibilityShow: () => {
    void poller?.pollOnceNow();
  },
  onTraySync: () => trayManager?.refreshMenu(),
  isQuitting: () => isQuitting,
  onTrayBalloon: (title, content) => trayManager?.displayBalloon(title, content),
});

trayManager = new TrayManager({
  windowManager,
  getConfig: getConfigSafe,
  saveConfig: persistConfig,
  onQuit: () => {
    isQuitting = true;
    app.quit();
  },
});

poller = new ContextPoller(bridge, windowManager, getConfigSafe);

const gotLock = app.requestSingleInstanceLock();
if (!gotLock) {
  app.quit();
} else {
  app.on('second-instance', () => windowManager.showAndFocus());

  app.on('web-contents-created', (_event, contents) => {
    if (contents.getType() === 'webview') {
      const ua = contents.getUserAgent().replace(/Electron\/[^\s]+\s?/g, '');
      contents.setUserAgent(ua);
      contents.setWindowOpenHandler(({ url }) => {
        if (/^https?:\/\//i.test(url)) {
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
    logger.info('app', `Starting OfficeMate AI v${app.getVersion()}`);
    registerIpcHandlers({
      getConfig: getConfigSafe,
      saveConfig: persistConfig,
      bridge,
      windowManager,
      trayManager,
      poller,
      activeStreams,
      requestQuit: () => {
        isQuitting = true;
        app.quit();
      },
    });
    const win = windowManager.createMainWindow();
    trayManager.setup();
    trayManager.registerGlobalHotkey(true);

    const onLoadPromise = new Promise<void>((resolve) => {
      if (!win.webContents.isLoading()) {
        resolve();
        return;
      }
      win.webContents.once('did-finish-load', () => resolve());
    });

    let bridgeReady = false;
    try {
      await bridge.ensureStarted();
      bridgeReady = true;
    } catch (err) {
      logger.error('bridge', `Failed to start python bridge: ${err instanceof Error ? err.message : String(err)}`);
    }
    poller.start();

    if (process.env.WORKBENCH_SMOKE_TEST !== '1') {
      setTimeout(() => {
        const cfg = getConfigSafe();
        void refreshRegistry(cfg.preferences.updateNetworkMode || 'auto', cfg.preferences.customUpdateMirror || '');
      }, 3000);
    }

    if (process.env.WORKBENCH_SMOKE_TEST === '1') {
      await onLoadPromise;
      const rootLen = await win.webContents.executeJavaScript('document.getElementById("root")?.innerText?.length || 0');
      console.log(JSON.stringify({ smoke: 'OK', bridgeReady, rootTextLength: rootLen, title: win.getTitle() }));
      setTimeout(() => app.quit(), 300);
    }
  });

  app.on('before-quit', () => {
    isQuitting = true;
    poller.stop();
    windowManager.dispose();
    for (const ctrl of activeStreams.values()) ctrl.abort();
    activeStreams.clear();
    trayManager.dispose();
    bridge.stop();
  });

  app.on('window-all-closed', () => {
    if (process.platform !== 'darwin') {
      app.quit();
    }
  });
}
