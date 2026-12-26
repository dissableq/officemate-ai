import { app, BrowserWindow, clipboard, ipcMain, session, shell } from 'electron';
import type {
  ActionExecuteResponse,
  ActionPreviewItem,
  DiagnosticsInfo,
  DockSide,
  ModelProfile,
  OfficeAction,
  OfficeContext,
  UndoResponse,
  UpdateCheckResult,
  UpdateMirrorOption,
  UpdateNetworkMode,
  WorkbenchConfig,
} from '../src/types';
import { IPC_CHANNELS } from '../src/shared/ipc';
import { buildContextRoute, type ContextPoller } from './contextPoller';
import { fetchModels, streamChatCompletion, testModelConnection } from './llmClient';
import { getLogFilePath, logger } from './logger';
import type { OfficeBridgeClient } from './officeBridgeClient';
import { getActiveRegistry, getRegistrySnapshot, refreshRegistry } from './registryClient';
import { exportConfigJson, parseAndMergeImportedConfig } from './store';
import type { TrayManager } from './trayManager';
import { checkUpdatesSmart } from './updateClient';
import { cancelUpdateDownload, installDownloadedUpdate, startUpdateDownload } from './updateDownloader';
import type { WindowManager } from './windowManager';

export interface IpcHandlerDeps {
  getConfig: () => WorkbenchConfig;
  saveConfig: (cfg: WorkbenchConfig) => WorkbenchConfig;
  bridge: OfficeBridgeClient;
  windowManager: WindowManager;
  trayManager: TrayManager;
  poller: ContextPoller;
  activeStreams: Map<string, AbortController>;
  requestQuit: () => void;
}

export function registerIpcHandlers(deps: IpcHandlerDeps): void {
  const { windowManager, trayManager, poller, bridge, activeStreams } = deps;

  // Window controls
  ipcMain.handle(IPC_CHANNELS.windowMinimize, () => windowManager.mainWindow?.minimize());
  ipcMain.handle(IPC_CHANNELS.windowClose, () => windowManager.mainWindow?.close());
  ipcMain.handle(IPC_CHANNELS.windowSetAlwaysOnTop, (_evt, flag: boolean) => {
    if (windowManager.mainWindow && !windowManager.mainWindow.isDestroyed()) {
      windowManager.mainWindow.setAlwaysOnTop(Boolean(flag));
      windowManager.emitUiState();
    }
  });
  ipcMain.handle(IPC_CHANNELS.windowSetWideMode, (_evt, wide: boolean) => windowManager.setWideMode(Boolean(wide)));
  ipcMain.handle(IPC_CHANNELS.windowDockNow, () => windowManager.dockNow());
  ipcMain.handle(IPC_CHANNELS.windowSetDockSide, (_evt, side: DockSide) => windowManager.setDockSide(side));
  ipcMain.handle(IPC_CHANNELS.windowArrangeSplit, () => windowManager.arrangeSplitView());
  ipcMain.handle(IPC_CHANNELS.windowSetCollapsed, (_evt, collapsed: boolean) =>
    windowManager.setCollapsedState(Boolean(collapsed))
  );
  ipcMain.handle(IPC_CHANNELS.windowGetUiState, () => windowManager.getUiState());

  // Office bridge
  ipcMain.handle(IPC_CHANNELS.officeSetTargetApp, (_evt, targetApp = 'auto') => {
    poller.activeTargetApp = targetApp || 'auto';
    poller.activeTargetHwnd = null;
    poller.resetSignature();
  });
  ipcMain.handle(IPC_CHANNELS.officeSetTargetWindow, (_evt, args: { app?: string; hwnd?: number | null }) => {
    poller.activeTargetApp = args?.app || 'auto';
    poller.activeTargetHwnd = typeof args?.hwnd === 'number' ? args.hwnd : null;
    poller.resetSignature();
  });
  ipcMain.handle(
    IPC_CHANNELS.officeGetContext,
    async (_evt, targetApp = 'auto', targetHwnd?: number | null, forceFull?: boolean) => {
      try {
        const hwndArg = targetHwnd === undefined ? poller.activeTargetHwnd : targetHwnd;
        const ctx = await bridge.request<OfficeContext>(
          'GET',
          buildContextRoute(targetApp, hwndArg, Boolean(forceFull))
        );
        poller.setSignatureFromContext(ctx);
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
    }
  );
  ipcMain.handle(IPC_CHANNELS.officePreviewActions, async (_evt, actions: OfficeAction[]) => {
    return bridge.request<{ ok: boolean; count: number; items: ActionPreviewItem[]; undoAvailable: number }>(
      'POST',
      '/api/actions/preview',
      { actions }
    );
  });
  ipcMain.handle(IPC_CHANNELS.officeExecuteActions, async (_evt, actions: OfficeAction[]) => {
    const res = await bridge.request<ActionExecuteResponse>('POST', '/api/actions/execute', { actions });
    logger.info('office', `Executed ${actions.length} action(s), ok=${res.ok}`);
    return res;
  });
  ipcMain.handle(IPC_CHANNELS.officeUndoLast, async () => {
    return bridge.request<UndoResponse>('POST', '/api/actions/undo', {});
  });
  ipcMain.handle(IPC_CHANNELS.officeOpenDemoExcel, async () => {
    return bridge.request<{ ok: boolean; workbookName?: string; error?: string }>('POST', '/api/demo/open-excel', {});
  });

  // Config & Registry
  ipcMain.handle(IPC_CHANNELS.configGet, () => deps.getConfig());
  ipcMain.handle(IPC_CHANNELS.configSave, (_evt, nextConfig: WorkbenchConfig) => {
    const saved = deps.saveConfig(nextConfig);
    windowManager.applyThemeSource(saved.preferences.themeMode);
    if (windowManager.mainWindow && !windowManager.mainWindow.isDestroyed()) {
      windowManager.mainWindow.setAlwaysOnTop(saved.preferences.alwaysOnTop);
    }
    trayManager.registerGlobalHotkey();
    trayManager.refreshMenu();
    poller.start();
    windowManager.emitUiState();
    return saved;
  });
  ipcMain.handle(IPC_CHANNELS.configGetModelPresets, () => getActiveRegistry().modelPresets);
  ipcMain.handle(IPC_CHANNELS.configGetWebAiPresets, () => getActiveRegistry().webAiPresets);
  ipcMain.handle(IPC_CHANNELS.registryGet, () => getRegistrySnapshot());
  ipcMain.handle(
    IPC_CHANNELS.registryRefresh,
    (_evt, override?: { mode?: UpdateNetworkMode; customMirror?: string }) => {
      const cfg = deps.getConfig();
      const mode: UpdateNetworkMode = override?.mode || cfg.preferences.updateNetworkMode || 'auto';
      const mirror = override?.customMirror !== undefined ? override.customMirror : (cfg.preferences.customUpdateMirror || '');
      return refreshRegistry(mode, mirror);
    }
  );
  ipcMain.handle(IPC_CHANNELS.configExportJson, (_evt, includeSecrets = false) => {
    try {
      return { ok: true, json: exportConfigJson(deps.getConfig(), Boolean(includeSecrets)) };
    } catch (err) {
      return { ok: false, error: err instanceof Error ? err.message : String(err) };
    }
  });
  ipcMain.handle(IPC_CHANNELS.configImportJson, (_evt, rawJson: string) => {
    const res = parseAndMergeImportedConfig(rawJson, deps.getConfig());
    if (res.ok && res.config) {
      deps.saveConfig(res.config);
      windowManager.applyThemeSource(res.config.preferences.themeMode);
      trayManager.registerGlobalHotkey(true);
      trayManager.refreshMenu();
      poller.start();
      if (windowManager.mainWindow && !windowManager.mainWindow.isDestroyed()) {
        windowManager.mainWindow.webContents.send(IPC_CHANNELS.configUpdated, res.config);
      }
      windowManager.emitUiState();
    }
    return res;
  });

  // Web AI session helpers
  ipcMain.handle(
    IPC_CHANNELS.webAiOpenLoginWindow,
    async (_evt, args: { name: string; url: string; partition: string }) => {
      const targetUrl = (args?.url || '').trim();
      const partition = (args?.partition || 'persist:webai-default').trim();
      if (!/^https?:\/\//i.test(targetUrl)) {
        return { ok: false, loggedIn: false, cookieCount: 0, newCookiesCount: 0 };
      }

      const ses = session.fromPartition(partition);
      let beforeKeys = new Set<string>();
      try {
        const before = await ses.cookies.get({});
        beforeKeys = new Set(before.map((c) => `${c.domain}|${c.name}|${c.value}`));
      } catch {
        // ignore
      }

      return new Promise<{ ok: boolean; loggedIn: boolean; cookieCount: number; newCookiesCount: number }>((resolve) => {
        const loginWin = new BrowserWindow({
          width: 1020,
          height: 740,
          parent: windowManager.mainWindow && !windowManager.mainWindow.isDestroyed() ? windowManager.mainWindow : undefined,
          autoHideMenuBar: true,
          icon: windowManager.resolveAppIconPath(),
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
            const after = await ses.cookies.get({});
            const newCount = after.filter((c) => !beforeKeys.has(`${c.domain}|${c.name}|${c.value}`)).length;
            const likelyLoggedIn = newCount > 0 || after.length >= 2;
            resolve({ ok: true, loggedIn: likelyLoggedIn, cookieCount: after.length, newCookiesCount: newCount });
          } catch {
            resolve({ ok: true, loggedIn: false, cookieCount: 0, newCookiesCount: 0 });
          }
        });
      });
    }
  );
  ipcMain.handle(IPC_CHANNELS.webAiClearSession, async (_evt, partition: string) => {
    try {
      if (partition && partition.trim()) {
        await session.fromPartition(partition.trim()).clearStorageData();
      }
      return { ok: true };
    } catch {
      return { ok: false };
    }
  });
  ipcMain.handle(IPC_CHANNELS.webAiClearCache, async (_evt, partition: string) => {
    try {
      if (partition && partition.trim()) {
        await session.fromPartition(partition.trim()).clearCache();
      }
      return { ok: true };
    } catch {
      return { ok: false };
    }
  });

  // LLM operations
  ipcMain.handle(IPC_CHANNELS.llmFetchModels, (_evt, profile: ModelProfile) => fetchModels(profile));
  ipcMain.handle(IPC_CHANNELS.llmTestConnection, (_evt, profile: ModelProfile) => testModelConnection(profile));
  ipcMain.handle(
    IPC_CHANNELS.llmStartChatStream,
    async (
      _evt,
      args: {
        requestId: string;
        profileId: string;
        messages: Array<{ role: 'system' | 'user' | 'assistant'; content: string }>;
      }
    ) => {
      const cfg = deps.getConfig();
      const profile = cfg.modelProfiles.find((p) => p.id === args.profileId);
      if (!profile) {
        return { ok: false, error: '当前选中的模型配置已失效或被删除，请重新选择模型。' };
      }

      const controller = new AbortController();
      activeStreams.set(args.requestId, controller);

      void (async () => {
        try {
          await streamChatCompletion(
            profile,
            args.messages,
            (delta, reasoningDelta) => {
              if (windowManager.mainWindow && !windowManager.mainWindow.isDestroyed()) {
                windowManager.mainWindow.webContents.send(IPC_CHANNELS.llmChatChunk, {
                  requestId: args.requestId,
                  delta,
                  reasoningDelta,
                });
              }
            },
            controller.signal
          );
          if (windowManager.mainWindow && !windowManager.mainWindow.isDestroyed()) {
            windowManager.mainWindow.webContents.send(IPC_CHANNELS.llmChatChunk, {
              requestId: args.requestId,
              done: true,
            });
          }
        } catch (err) {
          const isAbort = controller.signal.aborted;
          if (!isAbort) {
            logger.warn('llm', `Stream failed (${profile.name}): ${err instanceof Error ? err.message : String(err)}`);
          }
          if (windowManager.mainWindow && !windowManager.mainWindow.isDestroyed()) {
            windowManager.mainWindow.webContents.send(IPC_CHANNELS.llmChatChunk, {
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
  ipcMain.handle(IPC_CHANNELS.llmAbortChatStream, (_evt, requestId: string) => {
    const ctrl = activeStreams.get(requestId);
    if (ctrl) {
      ctrl.abort();
      activeStreams.delete(requestId);
    }
  });

  // Utilities & Diagnostics
  ipcMain.handle(IPC_CHANNELS.utilReadClipboard, () => clipboard.readText());
  ipcMain.handle(IPC_CHANNELS.utilWriteClipboard, (_evt, text: string) => clipboard.writeText(text || ''));
  ipcMain.handle(IPC_CHANNELS.utilOpenExternal, (_evt, url: string) => {
    if (/^https?:\/\//i.test(url)) void shell.openExternal(url);
  });
  ipcMain.handle(IPC_CHANNELS.appGetVersion, () => app.getVersion());
  ipcMain.handle(IPC_CHANNELS.appGetDiagnostics, (): DiagnosticsInfo => {
    const regSnap = getRegistrySnapshot();
    return {
      appVersion: app.getVersion(),
      electronVersion: process.versions.electron || '',
      nodeVersion: process.versions.node || '',
      platform: process.platform,
      arch: process.arch,
      userDataPath: app.getPath('userData'),
      logFilePath: getLogFilePath(),
      bridge: bridge.getStatus(),
      hotkey: trayManager.getHotkeyStatus(),
      registry: {
        source: regSnap.source,
        updatedAt: regSnap.registry.updatedAt,
        lastRefreshedAt: regSnap.lastRefreshedAt,
        mirrorCount: regSnap.registry.releaseMirrors.length,
        webPresetCount: regSnap.registry.webAiPresets.length,
        modelPresetCount: regSnap.registry.modelPresets.length,
      },
      recentLogs: logger.getRecentLogs().slice(-50),
    };
  });
  ipcMain.handle(IPC_CHANNELS.appOpenDataDir, async (_evt, sub: 'logs' | 'root' = 'root') => {
    const target = sub === 'logs' ? getLogFilePath() : app.getPath('userData');
    try {
      if (sub === 'logs') {
        shell.showItemInFolder(target);
      } else {
        await shell.openPath(target);
      }
      return { ok: true };
    } catch {
      return { ok: false };
    }
  });

  // Updates
  ipcMain.handle(
    IPC_CHANNELS.appCheckUpdate,
    async (_evt, override?: { mode?: UpdateNetworkMode; customMirror?: string }): Promise<UpdateCheckResult> => {
      const cfg = deps.getConfig();
      const mode: UpdateNetworkMode =
        override?.mode === 'direct' || override?.mode === 'mirror' || override?.mode === 'auto'
          ? override.mode
          : cfg.preferences.updateNetworkMode || 'auto';
      const customMirror =
        override?.customMirror !== undefined ? override.customMirror : cfg.preferences.customUpdateMirror || '';
      return checkUpdatesSmart(app.getVersion(), mode, customMirror);
    }
  );
  ipcMain.handle(
    IPC_CHANNELS.appStartUpdateDownload,
    (
      _evt,
      args: {
        downloadId: string;
        candidates: UpdateMirrorOption[];
        fallbackUrl?: string;
        fileName?: string;
        expectedSha256?: string;
        expectedSize?: number;
      }
    ) =>
      startUpdateDownload(args, (progress) => {
        if (windowManager.mainWindow && !windowManager.mainWindow.isDestroyed()) {
          windowManager.mainWindow.webContents.send(IPC_CHANNELS.appUpdateDownloadProgress, progress);
        }
      })
  );
  ipcMain.handle(IPC_CHANNELS.appCancelUpdateDownload, (_evt, downloadId: string) => cancelUpdateDownload(downloadId));
  ipcMain.handle(IPC_CHANNELS.appInstallDownloadedUpdate, (_evt, filePath: string) =>
    installDownloadedUpdate(filePath, deps.requestQuit)
  );
}
