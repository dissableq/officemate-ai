import { contextBridge, ipcRenderer } from 'electron';
import type {
  ChatStreamPayload,
  ModelProfile,
  OfficeAction,
  OfficeContext,
  WorkbenchAPI,
  WorkbenchConfig,
} from '../src/types';

const api: WorkbenchAPI = {
  minimizeWindow: () => ipcRenderer.invoke('window:minimize'),
  closeWindow: () => ipcRenderer.invoke('window:close'),
  setAlwaysOnTop: (flag) => ipcRenderer.invoke('window:setAlwaysOnTop', flag),
  setWideMode: (wide) => ipcRenderer.invoke('window:setWideMode', wide),
  dockToOfficeNow: () => ipcRenderer.invoke('window:dockNow'),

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
};

contextBridge.exposeInMainWorld('workbenchAPI', api);
