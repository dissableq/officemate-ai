import { useEffect, useMemo, useRef, useState } from 'react';
import { Globe, MessageSquareCode, SlidersHorizontal, Sparkles } from 'lucide-react';
import { INSTANT_ACTIONS } from './config/actionsCatalog';
import type {
  ActionExecuteResponse,
  ContextScope,
  DockSide,
  ModelPresetTemplate,
  OfficeAction,
  OfficeContext,
  RegistrySnapshot,
  RemoteRegistryConfig,
  ThemeMode,
  UpdateCheckResult,
  WebAiPresetTemplate,
  WindowUiState,
  WorkbenchConfig,
} from './types';
import { isModelProfileReady, isWebAiSiteReady } from './utils/providerReady';
import { ApiChatPanel } from './components/ApiChatPanel';
import { CommandPalette, type PaletteCommand } from './components/CommandPalette';
import { ContextBar } from './components/ContextBar';
import { EdgeRail } from './components/EdgeRail';
import { ResultModal } from './components/ResultModal';
import { SettingsPanel } from './components/SettingsPanel';
import { TitleBar } from './components/TitleBar';
import { ToastBanner } from './components/ToastBanner';
import { WebAiPanel } from './components/WebAiPanel';
import { WelcomeView } from './components/WelcomeView';

type ActiveTab = 'welcome' | 'api' | 'web' | 'settings';
type SettingsFocus = 'api' | 'web' | 'update' | null;
type ToastState = { text: string; tone: 'info' | 'success' | 'error'; detailTitle?: string } | null;

function parseTargetWindowValue(val: string): { app: string; hwnd: number | null } {
  if (!val || val === 'auto') return { app: 'auto', hwnd: null };
  const [app, hwndStr] = val.split(':');
  const hwnd = hwndStr ? Number(hwndStr) : NaN;
  return Number.isFinite(hwnd) && hwnd > 0 ? { app: app || 'auto', hwnd } : { app: app || 'auto', hwnd: null };
}

export function App() {
  const [config, setConfig] = useState<WorkbenchConfig | null>(null);
  const [registry, setRegistry] = useState<RemoteRegistryConfig | null>(null);
  const [modelPresets, setModelPresets] = useState<ModelPresetTemplate[]>([]);
  const [webPresets, setWebPresets] = useState<WebAiPresetTemplate[]>([]);
  const [context, setContext] = useState<OfficeContext | null>(null);
  const [targetWindowValue, setTargetWindowValue] = useState<string>('auto');
  const [activeTab, setActiveTab] = useState<ActiveTab>('welcome');
  const [settingsFocus, setSettingsFocus] = useState<SettingsFocus>(null);
  const [webVisited, setWebVisited] = useState(false);
  const [toast, setToast] = useState<ToastState>(null);
  const [resultModal, setResultModal] = useState<{ title: string; content: string } | null>(null);
  const [paletteOpen, setPaletteOpen] = useState(false);
  const [latestUpdate, setLatestUpdate] = useState<UpdateCheckResult | null>(null);
  const [windowState, setWindowState] = useState<WindowUiState>({
    dockSide: 'right',
    collapsed: false,
    dockPaused: false,
    wideMode: false,
    alwaysOnTop: true,
  });

  const toastTimerRef = useRef<number | null>(null);
  const autoExpandedForWebRef = useRef(false);
  const configRef = useRef<WorkbenchConfig | null>(null);
  configRef.current = config;

  const readyApiModels = useMemo(() => (config?.modelProfiles || []).filter(isModelProfileReady), [config]);
  const readyWebSites = useMemo(() => (config?.webAiSites || []).filter(isWebAiSiteReady), [config]);
  const hasApiModels = readyApiModels.length > 0;
  const hasWebSites = readyWebSites.length > 0;
  const hasAnyProvider = hasApiModels || hasWebSites;
  const contextScope: ContextScope = config?.preferences.defaultScope || 'document';
  const themeMode: ThemeMode =
    config?.preferences.themeMode === 'dark' || config?.preferences.themeMode === 'light'
      ? config.preferences.themeMode
      : 'system';

  useEffect(() => {
    const applyDomTheme = () => {
      const isDark =
        themeMode === 'dark' ||
        (themeMode === 'system' && window.matchMedia?.('(prefers-color-scheme: dark)').matches);
      document.documentElement.dataset.theme = isDark ? 'dark' : 'light';
    };
    applyDomTheme();
    if (themeMode !== 'system' || !window.matchMedia) return;
    const mq = window.matchMedia('(prefers-color-scheme: dark)');
    const handler = () => applyDomTheme();
    mq.addEventListener('change', handler);
    return () => mq.removeEventListener('change', handler);
  }, [themeMode]);

  const redactBeforeSend = Boolean(config?.preferences.redactBeforeSend);
  const webAutoSend = Boolean(config?.preferences.webAutoSend);
  const webZoomFactor = config?.preferences.webZoomFactor ?? 1;

  useEffect(() => {
    void (async () => {
      const [cfg, regSnap, initCtx, initWinState] = await Promise.all([
        window.workbenchAPI.getConfig(),
        window.workbenchAPI.getRegistry(),
        window.workbenchAPI.getOfficeContext('auto'),
        window.workbenchAPI.getWindowUiState(),
      ]);
      setConfig(cfg);
      setRegistry(regSnap.registry);
      setModelPresets(regSnap.registry.modelPresets);
      setWebPresets(regSnap.registry.webAiPresets);
      setContext(initCtx);
      setWindowState(initWinState);

      if (cfg.modelProfiles.some(isModelProfileReady)) {
        setActiveTab('api');
      } else if (cfg.webAiSites.some(isWebAiSiteReady)) {
        setWebVisited(true);
        setActiveTab('web');
      } else {
        setActiveTab('welcome');
      }
    })();

    const unsubCtx = window.workbenchAPI.onContextUpdate((ctx) => {
      setContext(ctx);
      if (ctx.lockedHwnd === null) setTargetWindowValue((prev) => (prev === 'auto' ? prev : 'auto'));
    });
    const unsubWin = window.workbenchAPI.onWindowStateChange(setWindowState);
    const unsubCfg = window.workbenchAPI.onConfigUpdated(setConfig);

    const silentUpdateTimer = window.setTimeout(() => {
      void window.workbenchAPI
        .getConfig()
        .then((cfg) => (cfg.preferences.autoCheckUpdate === false ? null : window.workbenchAPI.checkForUpdates()))
        .then((res) => {
          if (res?.ok && res.hasUpdate) setLatestUpdate(res);
        })
        .catch(() => {});
    }, 5000);

    return () => {
      unsubCtx();
      unsubWin();
      unsubCfg();
      window.clearTimeout(silentUpdateTimer);
      if (toastTimerRef.current !== null) window.clearTimeout(toastTimerRef.current);
    };
  }, []);

  useEffect(() => {
    if (!config) return;
    if (activeTab === 'api' && !hasApiModels) {
      setActiveTab(hasWebSites ? 'web' : 'welcome');
    } else if (activeTab === 'web' && !hasWebSites) {
      setActiveTab(hasApiModels ? 'api' : 'welcome');
    } else if (activeTab === 'welcome' && hasAnyProvider) {
      setActiveTab(hasApiModels ? 'api' : 'web');
      if (!hasApiModels && hasWebSites) setWebVisited(true);
    }
  }, [config, activeTab, hasApiModels, hasWebSites, hasAnyProvider]);

  const showToast = (msg: string, tone: 'info' | 'success' | 'error' = 'info', detailTitle?: string) => {
    if (toastTimerRef.current !== null) window.clearTimeout(toastTimerRef.current);
    setToast({ text: msg, tone, detailTitle });
    toastTimerRef.current = window.setTimeout(() => {
      setToast((prev) => (prev?.text === msg ? null : prev));
      toastTimerRef.current = null;
    }, msg.length > 36 ? 7000 : 3800);
  };

  const refreshContext = async (overrideTargetVal?: string) => {
    const { app, hwnd } = parseTargetWindowValue(overrideTargetVal ?? targetWindowValue);
    const ctx = await window.workbenchAPI.getOfficeContext(app, hwnd, true);
    setContext(ctx);
  };

  const updateConfig = async (next: WorkbenchConfig) => {
    const saved = await window.workbenchAPI.saveConfig(next);
    setConfig(saved);
  };

  const setWideModeSynced = async (wide: boolean) => {
    await window.workbenchAPI.setWideMode(wide);
    const cur = configRef.current;
    if (!cur) return;
    await updateConfig({ ...cur, preferences: { ...cur.preferences, wideMode: wide } });
  };

  const handleSwitchTab = async (nextTab: ActiveTab) => {
    if (nextTab === 'web') {
      setWebVisited(true);
      if (config?.preferences.autoWideOnWebAi && !config.preferences.wideMode) {
        autoExpandedForWebRef.current = true;
        await setWideModeSynced(true);
      }
    } else if (autoExpandedForWebRef.current) {
      autoExpandedForWebRef.current = false;
      if (config?.preferences.wideMode) {
        await setWideModeSynced(false);
      }
    }
    setActiveTab(nextTab);
  };

  const openSettingsWithFocus = (focus: SettingsFocus = null) => {
    setSettingsFocus(focus);
    void handleSwitchTab('settings');
  };

  const handleToggleDock = async () => {
    if (!config) return;
    if (config.preferences.autoDock && windowState.dockPaused) {
      const ok = await window.workbenchAPI.dockToOfficeNow();
      showToast(ok ? '已重新贴边吸附到 Office' : '暂未检测到活跃的 Office 窗口', ok ? 'success' : 'info');
      return;
    }
    const nextAuto = !config.preferences.autoDock;
    await updateConfig({ ...config, preferences: { ...config.preferences, autoDock: nextAuto } });
    if (nextAuto) {
      const ok = await window.workbenchAPI.dockToOfficeNow();
      showToast(ok ? '已开启自动贴边吸附' : '已开启自动吸附（打开 Office 后自动贴靠）', 'success');
    } else {
      showToast('已关闭自动贴边吸附', 'info');
    }
  };

  const handleArrangeSplit = async () => {
    const res = await window.workbenchAPI.arrangeSplitView();
    showToast(res.message || (res.ok ? '已并排分屏' : '分屏失败'), res.ok ? 'success' : 'error');
  };

  const handleToggleDockSide = async () => {
    const nextSide: DockSide = windowState.dockSide === 'right' ? 'left' : 'right';
    await window.workbenchAPI.setDockSide(nextSide);
    showToast(`已切换为${nextSide === 'left' ? '左侧' : '右侧'}停靠`, 'info');
  };

  const handleToggleTop = async () => {
    if (!config) return;
    const nextTop = !config.preferences.alwaysOnTop;
    await window.workbenchAPI.setAlwaysOnTop(nextTop);
    await updateConfig({ ...config, preferences: { ...config.preferences, alwaysOnTop: nextTop } });
  };

  const handleToggleWide = async () => {
    if (!config) return;
    autoExpandedForWebRef.current = false;
    await setWideModeSynced(!config.preferences.wideMode);
  };

  const handleExecuteActions = async (actions: OfficeAction[], label?: string): Promise<ActionExecuteResponse> => {
    const res = await window.workbenchAPI.executeActions(actions);
    await refreshContext();
    if (res.ok) {
      const msg = res.results.length === 1 && res.results[0]?.message ? res.results[0].message : `已成功执行 ${res.results.length} 项文档操作`;
      if (msg.includes('\n') || msg.length > 90) {
        setResultModal({ title: label || actions[0]?.title || '执行结果详情', content: msg });
      }
      showToast(msg, 'success', label || actions[0]?.title || '执行结果详情');
    } else {
      const firstErr = res.results.find((r) => !r.ok)?.error || res.error || '部分操作执行失败';
      showToast(firstErr, 'error', '错误详情');
    }
    return res;
  };

  const handleUndo = async () => {
    const res = await window.workbenchAPI.undoLastAction();
    await refreshContext();
    if (res.ok) showToast(res.messages?.join('；') || '已撤销上一批修改');
    else showToast(res.error || res.errors?.join('；') || '撤销失败', 'error');
  };

  const handleOpenDemoExcel = async () => {
    const res = await window.workbenchAPI.openDemoExcel();
    if (res.ok) {
      showToast(`已打开示例工作簿 ${res.workbookName || ''}`, 'success');
      setTimeout(() => void refreshContext('auto'), 600);
    } else {
      showToast(res.error || '未能启动 Excel，请确认本机已安装 Microsoft Excel。', 'error');
    }
  };

  const handleCycleTheme = async () => {
    if (!config) return;
    const order: ThemeMode[] = ['system', 'light', 'dark'];
    const nextTheme = order[(order.indexOf(themeMode) + 1) % order.length];
    await updateConfig({ ...config, preferences: { ...config.preferences, themeMode: nextTheme } });
    const labelMap: Record<ThemeMode, string> = { system: '跟随系统', light: '浅色模式', dark: '深色模式' };
    showToast(`界面主题已切换为：${labelMap[nextTheme]}`, 'info');
  };

  const handleCheckUpdateCommand = async () => {
    showToast('正在智能检测网络环境并检查更新...', 'info');
    const res = await window.workbenchAPI.checkForUpdates();
    setLatestUpdate(res);
    if (!res.ok) {
      showToast(res.error || '检查更新失败，请稍后重试', 'error');
    } else if (res.hasUpdate && res.latestVersion) {
      showToast(`发现新版本 v${res.latestVersion}，已打开「更新与诊断」供一键下载校验安装`, 'success');
      openSettingsWithFocus('update');
    } else {
      showToast(`当前已是最新版本 v${res.currentVersion}${res.networkSummary ? `（${res.networkSummary}）` : ''}`, 'success');
    }
  };

  const handleRegistryRefreshed = (snap: RegistrySnapshot) => {
    setRegistry(snap.registry);
    setModelPresets(snap.registry.modelPresets);
    setWebPresets(snap.registry.webAiPresets);
  };

  const officeApp = context?.connected ? context.app : 'none';

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'k') {
        e.preventDefault();
        setPaletteOpen((v) => !v);
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, []);

  const paletteCommands: PaletteCommand[] = useMemo(() => {
    const officeCmds: PaletteCommand[] = (['excel', 'word', 'ppt'] as const).flatMap((appKey) =>
      INSTANT_ACTIONS[appKey].map((item) => ({
        id: item.id,
        group: appKey === 'ppt' ? 'PPT' : appKey === 'word' ? 'Word' : 'Excel',
        app: appKey,
        title: item.label,
        keywords: item.keywords,
        run: () => void handleExecuteActions(item.actions, item.label),
      }))
    );
    return [
      ...officeCmds,
      { id: 'sys-undo', group: '操作', title: '撤销上一批 Office 修改', keywords: 'undo 撤销', run: () => void handleUndo() },
      { id: 'sys-refresh', group: '操作', title: '立即刷新当前文档上下文', keywords: 'refresh 刷新', run: () => void refreshContext() },
      { id: 'win-split', group: '窗口', title: '与 Office 并排分屏对齐', keywords: 'split 分屏 并排 对齐', run: () => void handleArrangeSplit() },
      { id: 'win-dock', group: '窗口', title: '立即贴边吸附到 Office', keywords: 'dock 吸附 贴边', run: () => void window.workbenchAPI.dockToOfficeNow().then((ok) => showToast(ok ? '已贴边吸附到 Office' : '暂未检测到 Office 窗口', ok ? 'success' : 'info')) },
      { id: 'win-side', group: '窗口', title: '切换左 / 右停靠方向', keywords: 'dock side left right 左侧 右侧', run: () => void handleToggleDockSide() },
      { id: 'win-collapse', group: '窗口', title: windowState.collapsed ? '展开工作台窗口' : '收起到屏幕边缘悬浮条', keywords: 'collapse rail 收起 折叠', run: () => void window.workbenchAPI.setCollapsed(!windowState.collapsed) },
      { id: 'win-wide', group: '窗口', title: '切换宽屏 / 窄栏视图', keywords: 'wide narrow width 宽屏 窄栏', run: () => void handleToggleWide() },
      { id: 'win-pin', group: '窗口', title: config?.preferences.alwaysOnTop ? '取消窗口始终置顶' : '开启窗口始终置顶', keywords: 'pin top 置顶', run: () => void handleToggleTop() },
      { id: 'sys-theme', group: '视图', title: '切换浅色 / 深色 / 跟随系统主题', keywords: 'theme dark light 主题 深色 浅色', run: () => void handleCycleTheme() },
      { id: 'sys-update', group: '系统', title: '检查 OfficeMate AI 版本更新', keywords: 'update version 更新 版本', run: () => void handleCheckUpdateCommand() },
      { id: 'sys-settings', group: '视图', title: '打开账号与设置', keywords: 'settings 设置 账号', run: () => openSettingsWithFocus(null) },
    ];
  }, [config, windowState.collapsed, targetWindowValue]);

  if (windowState.collapsed) {
    return (
      <EdgeRail
        officeApp={officeApp}
        context={context}
        windowState={windowState}
        alwaysOnTop={Boolean(config?.preferences.alwaysOnTop)}
        onExpand={() => void window.workbenchAPI.setCollapsed(false)}
        onArrangeSplit={() => void handleArrangeSplit()}
        onUndo={() => void handleUndo()}
        onToggleTop={() => void handleToggleTop()}
        onOpenPalette={() => void window.workbenchAPI.setCollapsed(false).then(() => setPaletteOpen(true))}
      />
    );
  }

  return (
    <div className="app-shell" data-office-app={officeApp}>
      <TitleBar
        activeApp={context?.app || 'none'}
        connected={Boolean(context?.connected)}
        autoDock={Boolean(config?.preferences.autoDock)}
        dockSide={windowState.dockSide}
        dockPaused={windowState.dockPaused}
        alwaysOnTop={Boolean(config?.preferences.alwaysOnTop)}
        wideMode={Boolean(config?.preferences.wideMode)}
        themeMode={themeMode}
        minimizeToTray={Boolean(config?.preferences.minimizeToTray)}
        onToggleDock={() => void handleToggleDock()}
        onArrangeSplit={() => void handleArrangeSplit()}
        onToggleDockSide={() => void handleToggleDockSide()}
        onCollapse={() => void window.workbenchAPI.setCollapsed(true)}
        onOpenPalette={() => setPaletteOpen(true)}
        onToggleTop={() => void handleToggleTop()}
        onToggleWide={() => void handleToggleWide()}
        onCycleTheme={() => void handleCycleTheme()}
        onMinimize={() => void window.workbenchAPI.minimizeWindow()}
        onClose={() => void window.workbenchAPI.closeWindow()}
      />

      <ContextBar
        context={context}
        targetWindowValue={targetWindowValue}
        undoAvailable={context?.undoAvailable || 0}
        compact={Boolean(config?.preferences.compactContextBar)}
        onToggleCompact={
          config
            ? () =>
                void updateConfig({
                  ...config,
                  preferences: { ...config.preferences, compactContextBar: !config.preferences.compactContextBar },
                })
            : undefined
        }
        onChangeTargetWindow={(val) => {
          setTargetWindowValue(val);
          const { app, hwnd } = parseTargetWindowValue(val);
          void window.workbenchAPI.setTargetWindow(app, hwnd).then(() => refreshContext(val));
        }}
        onRefresh={() => void refreshContext()}
        onOpenDemoExcel={() => void handleOpenDemoExcel()}
        onUndo={() => void handleUndo()}
        onQuickAction={async (actions, label) => {
          await handleExecuteActions(actions, label);
        }}
        onNotify={(msg) => showToast(msg)}
      />

      <div className="nav-bar-wrap">
        <nav className="nav-segmented">
          {!hasAnyProvider && (
            <button type="button" className={`nav-tab ${activeTab === 'welcome' ? 'active' : ''}`} onClick={() => void handleSwitchTab('welcome')}>
              <Sparkles size={14} />
              <span>开始使用</span>
            </button>
          )}
          {hasApiModels && (
            <button type="button" className={`nav-tab ${activeTab === 'api' ? 'active' : ''}`} onClick={() => void handleSwitchTab('api')}>
              <MessageSquareCode size={14} />
              <span>AI 操控</span>
              <span className="nav-badge">{readyApiModels.length}</span>
            </button>
          )}
          {hasWebSites && (
            <button type="button" className={`nav-tab ${activeTab === 'web' ? 'active' : ''}`} onClick={() => void handleSwitchTab('web')}>
              <Globe size={14} />
              <span>网页 AI</span>
              <span className="nav-badge">{readyWebSites.length}</span>
            </button>
          )}
          <button type="button" className={`nav-tab ${activeTab === 'settings' ? 'active' : ''}`} onClick={() => openSettingsWithFocus(latestUpdate?.hasUpdate ? 'update' : null)}>
            <SlidersHorizontal size={14} />
            <span>账号与设置</span>
            {latestUpdate?.hasUpdate && <span className="nav-badge">新</span>}
          </button>
        </nav>
      </div>

      <CommandPalette open={paletteOpen} commands={paletteCommands} activeApp={officeApp} onClose={() => setPaletteOpen(false)} />

      {resultModal && (
        <ResultModal title={resultModal.title} content={resultModal.content} onClose={() => setResultModal(null)} />
      )}

      {toast && (
        <ToastBanner
          text={toast.text}
          tone={toast.tone}
          onViewDetail={() => setResultModal({ title: toast.detailTitle || '详情内容', content: toast.text })}
          onClose={() => setToast(null)}
        />
      )}

      <main className="main-body">
        {config && !hasAnyProvider && activeTab === 'welcome' && (
          <WelcomeView
            onOpenWebSettings={() => openSettingsWithFocus('web')}
            onOpenApiSettings={() => openSettingsWithFocus('api')}
          />
        )}

        {config && hasApiModels && (
          <div style={{ display: activeTab === 'api' ? 'flex' : 'none', flexDirection: 'column', flex: 1, minHeight: 0 }}>
            <ApiChatPanel
              context={context}
              scope={contextScope}
              profiles={readyApiModels}
              activeModelId={readyApiModels.some((m) => m.id === config.activeModelId) ? config.activeModelId : readyApiModels[0].id}
              confirmBeforeApply={config.preferences.confirmBeforeApply}
              undoAvailable={context?.undoAvailable || 0}
              redactBeforeSend={redactBeforeSend}
              onToggleRedact={(next) => void updateConfig({ ...config, preferences: { ...config.preferences, redactBeforeSend: next } })}
              onChangeScope={(scope) => void updateConfig({ ...config, preferences: { ...config.preferences, defaultScope: scope } })}
              onSelectModel={(id) => void updateConfig({ ...config, activeModelId: id })}
              onToggleConfirmMode={(confirm) => void updateConfig({ ...config, preferences: { ...config.preferences, confirmBeforeApply: confirm } })}
              onExecuteActions={(acts) => handleExecuteActions(acts)}
              onUndo={handleUndo}
              onOpenSettings={() => openSettingsWithFocus('api')}
            />
          </div>
        )}

        {config && hasWebSites && webVisited && (
          <div style={{ display: activeTab === 'web' ? 'flex' : 'none', flexDirection: 'column', flex: 1, minHeight: 0 }}>
            <WebAiPanel
              context={context}
              scope={contextScope}
              sites={readyWebSites}
              activeSiteId={readyWebSites.some((s) => s.id === config.activeWebSiteId) ? config.activeWebSiteId : readyWebSites[0].id}
              wideMode={config.preferences.wideMode}
              undoAvailable={context?.undoAvailable || 0}
              redactBeforeSend={redactBeforeSend}
              webAutoSend={webAutoSend}
              webZoomFactor={webZoomFactor}
              registry={registry}
              onChangeAutoSend={(next) => void updateConfig({ ...config, preferences: { ...config.preferences, webAutoSend: next } })}
              onChangeZoomFactor={(next) => void updateConfig({ ...config, preferences: { ...config.preferences, webZoomFactor: next } })}
              onToggleRedact={(next) => void updateConfig({ ...config, preferences: { ...config.preferences, redactBeforeSend: next } })}
              onChangeScope={(scope) => void updateConfig({ ...config, preferences: { ...config.preferences, defaultScope: scope } })}
              onSelectSite={(id) => void updateConfig({ ...config, activeWebSiteId: id })}
              onToggleWide={() => void handleToggleWide()}
              onExecuteActions={(acts) => handleExecuteActions(acts)}
              onUndo={handleUndo}
              onOpenSettings={() => openSettingsWithFocus('web')}
              onNotify={showToast}
            />
          </div>
        )}

        {config && activeTab === 'settings' && (
          <SettingsPanel
            config={config}
            modelPresets={modelPresets}
            webPresets={webPresets}
            initialFocus={settingsFocus}
            initialUpdateResult={latestUpdate}
            onUpdateChecked={setLatestUpdate}
            onRegistryRefreshed={handleRegistryRefreshed}
            onConsumeFocus={() => setSettingsFocus(null)}
            onSaveConfig={updateConfig}
            onProviderAdded={(kind) => void handleSwitchTab(kind === 'api' ? 'api' : 'web')}
            onNotify={showToast}
          />
        )}
      </main>
    </div>
  );
}
export default App;
