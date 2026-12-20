import { contextBridge, ipcRenderer } from 'electron';
import type {
  ChatStreamPayload,
  DockSide,
  ModelProfile,
  OfficeAction,
  OfficeContext,
  WindowUiState,
  WorkbenchAPI,
  WorkbenchConfig,
} from '../src/types';

const api: WorkbenchAPI = {
  minimizeWindow: () => ipcRenderer.invoke('window:minimize'),
  closeWindow: () => ipcRenderer.invoke('window:close'),
  setAlwaysOnTop: (flag) => ipcRenderer.invoke('window:setAlwaysOnTop', flag),
  setWideMode: (wide) => ipcRenderer.invoke('window:setWideMode', wide),
  dockToOfficeNow: () => ipcRenderer.invoke('window:dockNow'),
  setDockSide: (side: DockSide) => ipcRenderer.invoke('window:setDockSide', side),
  arrangeSplitView: () => ipcRenderer.invoke('window:arrangeSplit'),
  setCollapsed: (collapsed: boolean) => ipcRenderer.invoke('window:setCollapsed', collapsed),
  getWindowUiState: () => ipcRenderer.invoke('window:getUiState'),
  onWindowStateChange: (cb: (state: WindowUiState) => void) => {
    const handler = (_evt: Electron.IpcRendererEvent, state: WindowUiState) => cb(state);
    ipcRenderer.on('window:stateChanged', handler);
    return () => ipcRenderer.removeListener('window:stateChanged', handler);
  },
  onConfigUpdated: (cb: (cfg: WorkbenchConfig) => void) => {
    const handler = (_evt: Electron.IpcRendererEvent, cfg: WorkbenchConfig) => cb(cfg);
    ipcRenderer.on('config:updated', handler);
    return () => ipcRenderer.removeListener('config:updated', handler);
  },

  getOfficeContext: (app, hwnd) => ipcRenderer.invoke('office:getContext', app, hwnd),
  setTargetApp: (app) => ipcRenderer.invoke('office:setTargetApp', app),
  setTargetWindow: (app, hwnd) => ipcRenderer.invoke('office:setTargetWindow', { app, hwnd }),
  previewActions: (actions: OfficeAction[]) => ipcRenderer.invoke('office:previewActions', actions),
  executeActions: (actions: OfficeAction[]) => ipcRenderer.invoke('office:executeActions', actions),
  undoLastAction: () => ipcRenderer.invoke('office:undoLast'),
  openDemoExcel: () => ipcRenderer.invoke('office:openDemoExcel'),
  onContextUpdate: (cb: (ctx: OfficeContext) => void) => {
    const handler = (_evt: Electron.IpcRendererEvent, ctx: OfficeContext) => cb(ctx);
    ipcRenderer.on('office:contextUpdate', handler);
    return () => ipcRenderer.removeListener('office:contextUpdate', handler);
  },

  getConfig: () => ipcRenderer.invoke('config:get'),
  saveConfig: (config: WorkbenchConfig) => ipcRenderer.invoke('config:save', config),
  getModelPresets: () => ipcRenderer.invoke('config:getModelPresets'),
  getWebAiPresets: () => ipcRenderer.invoke('config:getWebAiPresets'),

  openWebAiLoginWindow: (args) => ipcRenderer.invoke('webai:openLoginWindow', args),
  clearWebAiSession: (partition) => ipcRenderer.invoke('webai:clearSession', partition),

  fetchModels: (profile: ModelProfile) => ipcRenderer.invoke('llm:fetchModels', profile),
  testModelConnection: (profile: ModelProfile) => ipcRenderer.invoke('llm:testConnection', profile),
  startChatStream: (requestId, profileId, messages) =>
    ipcRenderer.invoke('llm:startChatStream', { requestId, profileId, messages }),
  abortChatStream: (requestId) => ipcRenderer.invoke('llm:abortChatStream', requestId),
  onChatStreamChunk: (cb: (payload: ChatStreamPayload) => void) => {
    const handler = (_evt: Electron.IpcRendererEvent, payload: ChatStreamPayload) => cb(payload);
    ipcRenderer.on('llm:chatChunk', handler);
    return () => ipcRenderer.removeListener('llm:chatChunk', handler);
  },

  readClipboardText: () => ipcRenderer.invoke('util:readClipboard'),
  writeClipboardText: (text: string) => ipcRenderer.invoke('util:writeClipboard', text),
  openExternalUrl: (url: string) => ipcRenderer.invoke('util:openExternal', url),
  getAppVersion: () => ipcRenderer.invoke('app:getVersion'),
  checkForUpdates: (override) => ipcRenderer.invoke('app:checkUpdate', override),
};

contextBridge.exposeInMainWorld('workbenchAPI', api);
