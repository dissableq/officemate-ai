export type OfficeAppType = 'excel' | 'word' | 'ppt' | 'none';
export type ContextScope = 'document' | 'selection';
export type DockSide = 'right' | 'left';
export type ThemeMode = 'system' | 'light' | 'dark';
export type UpdateNetworkMode = 'auto' | 'direct' | 'mirror';

export interface UpdateMirrorOption {
  label: string;
  url: string;
  latencyMs: number;
  isDirect: boolean;
}

export interface WindowRect {
  left: number;
  top: number;
  right: number;
  bottom: number;
  width: number;
  height: number;
}

export interface OfficeWindowInfo {
  app: Exclude<OfficeAppType, 'none'>;
  hwnd: number;
  title: string;
  rect: WindowRect;
  minimized: boolean;
  maximized: boolean;
  dpiAware?: boolean;
}

export interface PptShapeInfo {
  index: number;
  name: string;
  text: string;
  left?: number;
  top?: number;
  width?: number;
  height?: number;
  fontName?: string;
  fontSize?: number;
}

export interface PptSlideOutlineItem {
  index: number;
  title: string;
  summary: string;
  shapeCount: number;
}

export interface WordParagraphOutlineItem {
  index: number;
  style: string;
  isHeading: boolean;
  text: string;
}

export interface OfficeWindowSummary {
  hwnd: number;
  app: Exclude<OfficeAppType, 'none'>;
  title: string;
  minimized: boolean;
}

export interface OfficeContext {
  app: OfficeAppType;
  connected: boolean;
  reason?: string;
  openApps: Array<Exclude<OfficeAppType, 'none'>>;
  windows?: OfficeWindowSummary[];
  lockedHwnd?: number | null;
  activeWindow: OfficeWindowInfo | null;
  undoAvailable: number;

  // Excel fields
  workbookName?: string;
  sheetName?: string;
  sheetNames?: string[];
  selectionAddress?: string;
  effectiveAddress?: string;
  usedRangeAddress?: string;
  usedRowCount?: number;
  usedColCount?: number;
  sheetPreviewValues?: unknown[][] | null;
  freezePanes?: boolean;
  pageOrientation?: 'portrait' | 'landscape' | string;
  chartCount?: number;
  startRow?: number;
  startCol?: number;
  rowCount?: number;
  colCount?: number;
  originalRowCount?: number;
  originalColCount?: number;
  truncated?: boolean;
  values?: unknown[][];
  formulas?: unknown[][] | null;
  headerRow?: unknown[] | null;
  note?: string | null;

  // Word fields
  documentName?: string;
  selectionText?: string;
  hasSelection?: boolean;
  selectionStart?: number;
  selectionEnd?: number;
  paragraphCount?: number;
  tableCount?: number;
  sectionCount?: number;
  pageCount?: number;
  wordCount?: number;
  currentParagraphText?: string;
  cursorContext?: string;
  documentOutline?: WordParagraphOutlineItem[];
  documentPreview?: string;

  // PPT fields
  presentationName?: string;
  slideCount?: number;
  currentSlideIndex?: number;
  slideTitle?: string;
  slideWidth?: number;
  slideHeight?: number;
  shapes?: PptShapeInfo[];
  slidesOutline?: PptSlideOutlineItem[];
  selectedText?: string;
  selectedShapeIndex?: number | null;
  selectedShapeName?: string;
  notes?: string;
}

export interface OfficeAction {
  id?: string;
  type: string;
  title?: string;
  params: Record<string, unknown>;
}

export interface ActionPlan {
  summary: string;
  actions: OfficeAction[];
  sourceLabel?: string;
}

export interface ActionPreviewItem {
  id?: string;
  type: string;
  title: string;
  target: string;
  risk: 'low' | 'medium' | 'high';
  supported: boolean;
}

export interface ActionExecuteItemResult {
  id: string;
  type: string;
  ok: boolean;
  message?: string;
  error?: string;
}

export interface ActionExecuteResponse {
  ok: boolean;
  results: ActionExecuteItemResult[];
  undoAvailable: number;
  error?: string;
}

export interface UndoResponse {
  ok: boolean;
  messages?: string[];
  errors?: string[];
  error?: string;
  undoAvailable: number;
}

export type ModelProviderKind = 'openai' | 'anthropic';

export interface ModelProfile {
  id: string;
  name: string;
  provider: ModelProviderKind;
  baseUrl: string;
  apiKey: string;
  model: string;
  temperature?: number;
}

export interface ModelPresetTemplate {
  key: string;
  name: string;
  provider: ModelProviderKind;
  baseUrl: string;
  defaultModel: string;
  hint: string;
}

export interface WebAiSite {
  id: string;
  name: string;
  url: string;
  partition: string;
  enabled: boolean;
  builtin?: boolean;
  presetKey?: string;
  accountBound?: boolean;
}

export interface WebAiPresetTemplate {
  key: string;
  name: string;
  url: string;
  partition: string;
  hint: string;
  badge?: string;
}

export interface WorkbenchPreferences {
  confirmBeforeApply: boolean;
  autoDock: boolean;
  dockSide?: DockSide;
  alwaysOnTop: boolean;
  wideMode: boolean;
  pollIntervalMs: number;
  minimizeToTray: boolean;
  autoWideOnWebAi: boolean;
  globalShortcut: string;
  defaultScope?: ContextScope;
  redactBeforeSend?: boolean;
  themeMode?: ThemeMode;
  updateNetworkMode?: UpdateNetworkMode;
  customUpdateMirror?: string;
  autoCheckUpdate?: boolean;
}

export interface UpdateCheckResult {
  ok: boolean;
  currentVersion: string;
  latestVersion?: string;
  hasUpdate?: boolean;
  releaseUrl?: string;
  downloadUrl?: string;
  releaseNotes?: string;
  networkEnv?: 'direct' | 'system_proxy' | 'china_mirror';
  networkSummary?: string;
  usedMirror?: string;
  latencyMs?: number;
  downloadCandidates?: UpdateMirrorOption[];
  error?: string;
}

export interface WindowUiState {
  dockSide: DockSide;
  collapsed: boolean;
  dockPaused: boolean;
  wideMode: boolean;
  alwaysOnTop: boolean;
}

export interface WorkbenchConfig {
  modelProfiles: ModelProfile[];
  activeModelId: string;
  webAiSites: WebAiSite[];
  activeWebSiteId: string;
  preferences: WorkbenchPreferences;
}

export interface ChatMessage {
  id: string;
  role: 'user' | 'assistant';
  content: string;
  reasoning?: string;
  timestamp: number;
  actionPlan?: ActionPlan | null;
  actionStatus?: 'pending' | 'applied' | 'failed' | 'undone';
  actionResults?: ActionExecuteItemResult[];
  error?: string;
}

export interface ChatStreamPayload {
  requestId: string;
  delta?: string;
  reasoningDelta?: string;
  done?: boolean;
  error?: string;
}

export interface WorkbenchAPI {
  // Window controls
  minimizeWindow: () => Promise<void>;
  closeWindow: () => Promise<void>;
  setAlwaysOnTop: (flag: boolean) => Promise<void>;
  setWideMode: (wide: boolean) => Promise<void>;
  dockToOfficeNow: () => Promise<boolean>;
  setDockSide: (side: DockSide) => Promise<void>;
  arrangeSplitView: () => Promise<{ ok: boolean; message?: string }>;
  setCollapsed: (collapsed: boolean) => Promise<boolean>;
  getWindowUiState: () => Promise<WindowUiState>;
  onWindowStateChange: (cb: (state: WindowUiState) => void) => () => void;
  onConfigUpdated: (cb: (cfg: WorkbenchConfig) => void) => () => void;

  // Office bridge
  getOfficeContext: (app?: string, hwnd?: number | null) => Promise<OfficeContext>;
  setTargetApp: (app: string) => Promise<void>;
  setTargetWindow: (app: string, hwnd?: number | null) => Promise<void>;
  previewActions: (actions: OfficeAction[]) => Promise<{ ok: boolean; count: number; items: ActionPreviewItem[]; undoAvailable: number }>;
  executeActions: (actions: OfficeAction[]) => Promise<ActionExecuteResponse>;
  undoLastAction: () => Promise<UndoResponse>;
  openDemoExcel: () => Promise<{ ok: boolean; workbookName?: string; error?: string }>;
  onContextUpdate: (cb: (ctx: OfficeContext) => void) => () => void;

  // Config & presets
  getConfig: () => Promise<WorkbenchConfig>;
  saveConfig: (config: WorkbenchConfig) => Promise<WorkbenchConfig>;
  getModelPresets: () => Promise<ModelPresetTemplate[]>;
  getWebAiPresets: () => Promise<WebAiPresetTemplate[]>;

  // Web AI reverse-proxy session helpers
  openWebAiLoginWindow: (args: {
    name: string;
    url: string;
    partition: string;
  }) => Promise<{ ok: boolean; loggedIn: boolean; cookieCount: number }>;
  clearWebAiSession: (partition: string) => Promise<{ ok: boolean }>;

  // LLM operations
  fetchModels: (profile: ModelProfile) => Promise<{ ok: boolean; models: string[]; error?: string }>;
  testModelConnection: (profile: ModelProfile) => Promise<{ ok: boolean; latencyMs?: number; reply?: string; error?: string }>;
  startChatStream: (
    requestId: string,
    profileId: string,
    messages: Array<{ role: 'system' | 'user' | 'assistant'; content: string }>
  ) => Promise<{ ok: boolean; error?: string }>;
  abortChatStream: (requestId: string) => Promise<void>;
  onChatStreamChunk: (cb: (payload: ChatStreamPayload) => void) => () => void;

  // Utilities
  readClipboardText: () => Promise<string>;
  writeClipboardText: (text: string) => Promise<void>;
  openExternalUrl: (url: string) => Promise<void>;
  getAppVersion: () => Promise<string>;
  checkForUpdates: (override?: { mode?: UpdateNetworkMode; customMirror?: string }) => Promise<UpdateCheckResult>;
}

declare global {
  interface Window {
    workbenchAPI: WorkbenchAPI;
  }
}
