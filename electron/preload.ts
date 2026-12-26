import { contextBridge, ipcRenderer } from 'electron';
import type {
  ChatStreamPayload,
  DockSide,
  ModelProfile,
  OfficeAction,
  OfficeContext,
  UpdateDownloadProgress,
  WindowUiState,
  WorkbenchAPI,
  WorkbenchConfig,
} from '../src/types';
import { IPC_CHANNELS } from '../src/shared/ipc';

const api: WorkbenchAPI = {
  minimizeWindow: () => ipcRenderer.invoke(IPC_CHANNELS.windowMinimize),
  closeWindow: () => ipcRenderer.invoke(IPC_CHANNELS.windowClose),
  setAlwaysOnTop: (flag) => ipcRenderer.invoke(IPC_CHANNELS.windowSetAlwaysOnTop, flag),
  setWideMode: (wide) => ipcRenderer.invoke(IPC_CHANNELS.windowSetWideMode, wide),
  dockToOfficeNow: () => ipcRenderer.invoke(IPC_CHANNELS.windowDockNow),
  setDockSide: (side: DockSide) => ipcRenderer.invoke(IPC_CHANNELS.windowSetDockSide, side),
  arrangeSplitView: () => ipcRenderer.invoke(IPC_CHANNELS.windowArrangeSplit),
  setCollapsed: (collapsed: boolean) => ipcRenderer.invoke(IPC_CHANNELS.windowSetCollapsed, collapsed),
  getWindowUiState: () => ipcRenderer.invoke(IPC_CHANNELS.windowGetUiState),
  onWindowStateChange: (cb: (state: WindowUiState) => void) => {
    const handler = (_evt: Electron.IpcRendererEvent, state: WindowUiState) => cb(state);
    ipcRenderer.on(IPC_CHANNELS.windowStateChanged, handler);
    return () => ipcRenderer.removeListener(IPC_CHANNELS.windowStateChanged, handler);
  },
  onConfigUpdated: (cb: (cfg: WorkbenchConfig) => void) => {
    const handler = (_evt: Electron.IpcRendererEvent, cfg: WorkbenchConfig) => cb(cfg);
    ipcRenderer.on(IPC_CHANNELS.configUpdated, handler);
    return () => ipcRenderer.removeListener(IPC_CHANNELS.configUpdated, handler);
  },

  getOfficeContext: (app, hwnd, forceFull) => ipcRenderer.invoke(IPC_CHANNELS.officeGetContext, app, hwnd, forceFull),
  setTargetApp: (app) => ipcRenderer.invoke(IPC_CHANNELS.officeSetTargetApp, app),
  setTargetWindow: (app, hwnd) => ipcRenderer.invoke(IPC_CHANNELS.officeSetTargetWindow, { app, hwnd }),
  previewActions: (actions: OfficeAction[]) => ipcRenderer.invoke(IPC_CHANNELS.officePreviewActions, actions),
  executeActions: (actions: OfficeAction[]) => ipcRenderer.invoke(IPC_CHANNELS.officeExecuteActions, actions),
  undoLastAction: () => ipcRenderer.invoke(IPC_CHANNELS.officeUndoLast),
  openDemoExcel: () => ipcRenderer.invoke(IPC_CHANNELS.officeOpenDemoExcel),
  onContextUpdate: (cb: (ctx: OfficeContext) => void) => {
    const handler = (_evt: Electron.IpcRendererEvent, ctx: OfficeContext) => cb(ctx);
    ipcRenderer.on(IPC_CHANNELS.officeContextUpdate, handler);
    return () => ipcRenderer.removeListener(IPC_CHANNELS.officeContextUpdate, handler);
  },

  getConfig: () => ipcRenderer.invoke(IPC_CHANNELS.configGet),
  saveConfig: (config: WorkbenchConfig) => ipcRenderer.invoke(IPC_CHANNELS.configSave, config),
  getModelPresets: () => ipcRenderer.invoke(IPC_CHANNELS.configGetModelPresets),
  getWebAiPresets: () => ipcRenderer.invoke(IPC_CHANNELS.configGetWebAiPresets),
  getRegistry: () => ipcRenderer.invoke(IPC_CHANNELS.registryGet),
  refreshRegistry: (override) => ipcRenderer.invoke(IPC_CHANNELS.registryRefresh, override),
  exportConfigJson: (includeSecrets) => ipcRenderer.invoke(IPC_CHANNELS.configExportJson, includeSecrets),
  importConfigJson: (rawJson) => ipcRenderer.invoke(IPC_CHANNELS.configImportJson, rawJson),

  openWebAiLoginWindow: (args) => ipcRenderer.invoke(IPC_CHANNELS.webAiOpenLoginWindow, args),
  clearWebAiSession: (partition) => ipcRenderer.invoke(IPC_CHANNELS.webAiClearSession, partition),
  clearWebAiCache: (partition) => ipcRenderer.invoke(IPC_CHANNELS.webAiClearCache, partition),

  fetchModels: (profile: ModelProfile) => ipcRenderer.invoke(IPC_CHANNELS.llmFetchModels, profile),
  testModelConnection: (profile: ModelProfile) => ipcRenderer.invoke(IPC_CHANNELS.llmTestConnection, profile),
  startChatStream: (requestId, profileId, messages) =>
    ipcRenderer.invoke(IPC_CHANNELS.llmStartChatStream, { requestId, profileId, messages }),
  abortChatStream: (requestId) => ipcRenderer.invoke(IPC_CHANNELS.llmAbortChatStream, requestId),
  onChatStreamChunk: (cb: (payload: ChatStreamPayload) => void) => {
    const handler = (_evt: Electron.IpcRendererEvent, payload: ChatStreamPayload) => cb(payload);
    ipcRenderer.on(IPC_CHANNELS.llmChatChunk, handler);
    return () => ipcRenderer.removeListener(IPC_CHANNELS.llmChatChunk, handler);
  },

  readClipboardText: () => ipcRenderer.invoke(IPC_CHANNELS.utilReadClipboard),
  writeClipboardText: (text: string) => ipcRenderer.invoke(IPC_CHANNELS.utilWriteClipboard, text),
  openExternalUrl: (url: string) => ipcRenderer.invoke(IPC_CHANNELS.utilOpenExternal, url),
  getAppVersion: () => ipcRenderer.invoke(IPC_CHANNELS.appGetVersion),
  getDiagnostics: () => ipcRenderer.invoke(IPC_CHANNELS.appGetDiagnostics),
  openDataDir: (sub) => ipcRenderer.invoke(IPC_CHANNELS.appOpenDataDir, sub),

  checkForUpdates: (override) => ipcRenderer.invoke(IPC_CHANNELS.appCheckUpdate, override),
  startUpdateDownload: (args) => ipcRenderer.invoke(IPC_CHANNELS.appStartUpdateDownload, args),
  cancelUpdateDownload: (downloadId) => ipcRenderer.invoke(IPC_CHANNELS.appCancelUpdateDownload, downloadId),
  installDownloadedUpdate: (filePath) => ipcRenderer.invoke(IPC_CHANNELS.appInstallDownloadedUpdate, filePath),
  onUpdateDownloadProgress: (cb: (progress: UpdateDownloadProgress) => void) => {
    const handler = (_evt: Electron.IpcRendererEvent, progress: UpdateDownloadProgress) => cb(progress);
    ipcRenderer.on(IPC_CHANNELS.appUpdateDownloadProgress, handler);
    return () => ipcRenderer.removeListener(IPC_CHANNELS.appUpdateDownloadProgress, handler);
  },
};

contextBridge.exposeInMainWorld('workbenchAPI', api);
