/**
 * Shared IPC channel definitions used by both Electron main handlers and preload bridge.
 */
export const IPC_CHANNELS = {
  // Window
  windowMinimize: 'window:minimize',
  windowClose: 'window:close',
  windowSetAlwaysOnTop: 'window:setAlwaysOnTop',
  windowSetWideMode: 'window:setWideMode',
  windowDockNow: 'window:dockNow',
  windowSetDockSide: 'window:setDockSide',
  windowArrangeSplit: 'window:arrangeSplit',
  windowSetCollapsed: 'window:setCollapsed',
  windowGetUiState: 'window:getUiState',
  windowStateChanged: 'window:stateChanged',

  // Config & Registry
  configGet: 'config:get',
  configSave: 'config:save',
  configUpdated: 'config:updated',
  configGetModelPresets: 'config:getModelPresets',
  configGetWebAiPresets: 'config:getWebAiPresets',
  configExportJson: 'config:exportJson',
  configImportJson: 'config:importJson',
  registryGet: 'registry:get',
  registryRefresh: 'registry:refresh',

  // Office bridge
  officeGetContext: 'office:getContext',
  officeSetTargetApp: 'office:setTargetApp',
  officeSetTargetWindow: 'office:setTargetWindow',
  officePreviewActions: 'office:previewActions',
  officeExecuteActions: 'office:executeActions',
  officeUndoLast: 'office:undoLast',
  officeOpenDemoExcel: 'office:openDemoExcel',
  officeContextUpdate: 'office:contextUpdate',

  // Web AI
  webAiOpenLoginWindow: 'webai:openLoginWindow',
  webAiClearSession: 'webai:clearSession',
  webAiClearCache: 'webai:clearCache',

  // LLM
  llmFetchModels: 'llm:fetchModels',
  llmTestConnection: 'llm:testConnection',
  llmStartChatStream: 'llm:startChatStream',
  llmAbortChatStream: 'llm:abortChatStream',
  llmChatChunk: 'llm:chatChunk',

  // Utilities & Diagnostics
  utilReadClipboard: 'util:readClipboard',
  utilWriteClipboard: 'util:writeClipboard',
  utilOpenExternal: 'util:openExternal',
  appGetVersion: 'app:getVersion',
  appGetDiagnostics: 'app:getDiagnostics',
  appOpenDataDir: 'app:openDataDir',

  // Updates
  appCheckUpdate: 'app:checkUpdate',
  appStartUpdateDownload: 'app:startUpdateDownload',
  appCancelUpdateDownload: 'app:cancelUpdateDownload',
  appInstallDownloadedUpdate: 'app:installDownloadedUpdate',
  appUpdateDownloadProgress: 'app:updateDownloadProgress',
} as const;
