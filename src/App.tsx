import { useEffect, useMemo, useRef, useState } from 'react';
import {
  Columns2,
  Command,
  Copy,
  FileText,
  Globe,
  KeyRound,
  Layers,
  MessageSquareCode,
  PanelLeftOpen,
  PanelRightOpen,
  Pin,
  PinOff,
  RotateCcw,
  SlidersHorizontal,
  Sparkles,
  X,
} from 'lucide-react';
import type {
  ActionExecuteResponse,
  ContextScope,
  DockSide,
  ModelPresetTemplate,
  OfficeAction,
  OfficeContext,
  ThemeMode,
  UpdateCheckResult,
  WebAiPresetTemplate,
  WindowUiState,
  WorkbenchConfig,
} from './types';
import { isModelProfileReady, isWebAiSiteReady } from './utils/providerReady';
import { TitleBar } from './components/TitleBar';
import { CommandPalette, type PaletteCommand } from './components/CommandPalette';
import { ContextBar } from './components/ContextBar';
import { ApiChatPanel } from './components/ApiChatPanel';
import { WebAiPanel } from './components/WebAiPanel';
import { SettingsPanel } from './components/SettingsPanel';
import logoImg from './assets/logo.png';

type ActiveTab = 'welcome' | 'api' | 'web' | 'settings';
type SettingsFocus = 'api' | 'web' | null;
type ToastState = { text: string; tone: 'info' | 'success' | 'error' } | null;

function parseTargetWindowValue(val: string): { app: string; hwnd: number | null } {
  if (!val || val === 'auto') return { app: 'auto', hwnd: null };
  const [app, hwndStr] = val.split(':');
  const hwnd = hwndStr ? Number(hwndStr) : NaN;
  if (Number.isFinite(hwnd) && hwnd > 0) {
    return { app: app || 'auto', hwnd };
  }
  return { app: app || 'auto', hwnd: null };
}

export function App() {
  const [config, setConfig] = useState<WorkbenchConfig | null>(null);
  const [modelPresets, setModelPresets] = useState<ModelPresetTemplate[]>([]);
  const [webPresets, setWebPresets] = useState<WebAiPresetTemplate[]>([]);
  const [context, setContext] = useState<OfficeContext | null>(null);
  const [targetWindowValue, setTargetWindowValue] = useState<string>('auto');
  const [activeTab, setActiveTab] = useState<ActiveTab>('welcome');
  const [settingsFocus, setSettingsFocus] = useState<SettingsFocus>(null);
  const [webVisited, setWebVisited] = useState(false);
  const [toast, setToast] = useState<ToastState>(null);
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

  // Strictly gate main workspace visibility:
  // - API models must have a non-empty API Key (or be a local endpoint like Ollama)
  // - Web AI proxy sites must be explicitly logged in / bound via Settings
  const readyApiModels = useMemo(
    () => (config?.modelProfiles || []).filter(isModelProfileReady),
    [config]
  );
  const readyWebSites = useMemo(
    () => (config?.webAiSites || []).filter(isWebAiSiteReady),
    [config]
  );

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
  const redactBeforeSend: boolean =
    config?.preferences.redactBeforeSend !== undefined
      ? Boolean(config.preferences.redactBeforeSend)
      : (() => {
          try {
            return localStorage.getItem('officemate_redact_enabled') === '1';
          } catch {
            return false;
          }
        })();

  useEffect(() => {
    void (async () => {
      const [cfg, mPresets, wPresets, initCtx, initWinState] = await Promise.all([
        window.workbenchAPI.getConfig(),
        window.workbenchAPI.getModelPresets(),
        window.workbenchAPI.getWebAiPresets(),
        window.workbenchAPI.getOfficeContext('auto'),
        window.workbenchAPI.getWindowUiState(),
      ]);
      setConfig(cfg);
      setModelPresets(mPresets);
      setWebPresets(wPresets);
      setContext(initCtx);
      setWindowState(initWinState);

      const initHasApi = cfg.modelProfiles.some(isModelProfileReady);
      const initHasWeb = cfg.webAiSites.some(isWebAiSiteReady);
      if (initHasApi) {
        setActiveTab('api');
      } else if (initHasWeb) {
        setWebVisited(true);
        setActiveTab('web');
      } else {
        setActiveTab('welcome');
      }
    })();

    const unsubCtx = window.workbenchAPI.onContextUpdate((ctx) => {
      setContext(ctx);
      if (ctx.lockedHwnd === null) {
        setTargetWindowValue((prev) => (prev === 'auto' ? prev : 'auto'));
      }
    });
    const unsubWin = window.workbenchAPI.onWindowStateChange((nextState) => {
      setWindowState(nextState);
    });
    const unsubCfg = window.workbenchAPI.onConfigUpdated((nextCfg) => {
      setConfig(nextCfg);
    });

    const silentUpdateTimer = window.setTimeout(() => {
      void window.workbenchAPI
        .getConfig()
        .then((cfg) => {
          if (cfg.preferences.autoCheckUpdate === false) return null;
          return window.workbenchAPI.checkForUpdates();
        })
        .then((res) => {
          if (res && res.ok && res.hasUpdate) {
            setLatestUpdate(res);
          }
        })
        .catch(() => {});
    }, 5000);

    return () => {
      unsubCtx();
      unsubWin();
      unsubCfg();
      window.clearTimeout(silentUpdateTimer);
      if (toastTimerRef.current !== null) {
        window.clearTimeout(toastTimerRef.current);
      }
    };
  }, []);

  // Keep activeTab valid when user adds or removes accounts / APIs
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

  const showToast = (msg: string, tone: 'info' | 'success' | 'error' = 'info') => {
    if (toastTimerRef.current !== null) {
      window.clearTimeout(toastTimerRef.current);
    }
    setToast({ text: msg, tone });
    toastTimerRef.current = window.setTimeout(() => {
      setToast((prev) => (prev?.text === msg ? null : prev));
      toastTimerRef.current = null;
    }, msg.length > 36 ? 6500 : 3600);
  };

  const refreshContext = async (overrideTargetVal?: string) => {
    const val = overrideTargetVal ?? targetWindowValue;
    const { app, hwnd } = parseTargetWindowValue(val);
    const ctx = await window.workbenchAPI.getOfficeContext(app, hwnd);
    setContext(ctx);
  };

  const updateConfig = async (next: WorkbenchConfig) => {
    const saved = await window.workbenchAPI.saveConfig(next);
    setConfig(saved);
  };

  const handleChangeScope = async (scope: ContextScope) => {
    if (!config) return;
    await updateConfig({
      ...config,
      preferences: { ...config.preferences, defaultScope: scope },
    });
  };

  const setWideModeSynced = async (wide: boolean) => {
    await window.workbenchAPI.setWideMode(wide);
    setConfig((prev) => {
      if (!prev) return prev;
      const next = { ...prev, preferences: { ...prev.preferences, wideMode: wide } };
      void window.workbenchAPI.saveConfig(next);
      return next;
    });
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

  const handleToggleRedact = (next: boolean) => {
    try {
      localStorage.setItem('officemate_redact_enabled', next ? '1' : '0');
    } catch {
      // ignore
    }
    if (!config) return;
    void updateConfig({
      ...config,
      preferences: { ...config.preferences, redactBeforeSend: next },
    });
  };

  const handleToggleDock = async () => {
    if (!config) return;
    // If auto-dock is enabled but temporarily paused by manual drag, one click snaps right back
    if (config.preferences.autoDock && windowState.dockPaused) {
      const ok = await window.workbenchAPI.dockToOfficeNow();
      showToast(ok ? '已重新贴边吸附到 Office' : '暂未检测到活跃的 Office 窗口', ok ? 'success' : 'info');
      return;
    }
    const nextAuto = !config.preferences.autoDock;
    await updateConfig({
      ...config,
      preferences: { ...config.preferences, autoDock: nextAuto },
    });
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

  const handleToggleCollapsed = async (next: boolean) => {
    await window.workbenchAPI.setCollapsed(next);
  };

  const handleToggleTop = async () => {
    if (!config) return;
    const nextTop = !config.preferences.alwaysOnTop;
    await window.workbenchAPI.setAlwaysOnTop(nextTop);
    await updateConfig({
      ...config,
      preferences: { ...config.preferences, alwaysOnTop: nextTop },
    });
  };

  const handleToggleWide = async () => {
    if (!config) return;
    autoExpandedForWebRef.current = false;
    const nextWide = !config.preferences.wideMode;
    await window.workbenchAPI.setWideMode(nextWide);
    await updateConfig({
      ...config,
      preferences: { ...config.preferences, wideMode: nextWide },
    });
  };

  const handleExecuteActions = async (actions: OfficeAction[]): Promise<ActionExecuteResponse> => {
    const res = await window.workbenchAPI.executeActions(actions);
    await refreshContext();
    if (res.ok) {
      if (res.results.length === 1 && res.results[0]?.message) {
        showToast(res.results[0].message, 'success');
      } else {
        showToast(`已成功执行 ${res.results.length} 项文档操作`, 'success');
      }
    } else {
      const firstErr = res.results.find((r) => !r.ok)?.error || res.error || '部分操作执行失败';
      showToast(firstErr, 'error');
    }
    return res;
  };

  const handleUndo = async () => {
    const res = await window.workbenchAPI.undoLastAction();
    await refreshContext();
    if (res.ok) {
      showToast(res.messages?.join('；') || '已撤销上一批修改');
    } else {
      showToast(res.error || res.errors?.join('；') || '撤销失败');
    }
  };

  const handleOpenDemoExcel = async () => {
    const res = await window.workbenchAPI.openDemoExcel();
    if (res.ok) {
      showToast(`已打开示例工作簿 ${res.workbookName || ''}`);
      setTimeout(() => {
        void refreshContext('auto');
      }, 600);
    } else {
      showToast(res.error || '未能启动 Excel，请确认本机已安装 Microsoft Excel。');
    }
  };

  const handleCycleTheme = async () => {
    if (!config) return;
    const order: ThemeMode[] = ['system', 'light', 'dark'];
    const curIdx = order.indexOf(themeMode);
    const nextTheme = order[(curIdx + 1) % order.length];
    await updateConfig({
      ...config,
      preferences: { ...config.preferences, themeMode: nextTheme },
    });
    const labelMap: Record<ThemeMode, string> = {
      system: '跟随系统',
      light: '浅色模式',
      dark: '深色模式',
    };
    showToast(`界面主题已切换为：${labelMap[nextTheme]}`, 'info');
  };

  const handleCheckUpdateCommand = async () => {
    showToast('正在智能检测网络环境并检查更新...', 'info');
    const res = await window.workbenchAPI.checkForUpdates();
    setLatestUpdate(res);
    if (!res.ok) {
      showToast(res.error || '检查更新失败，请稍后重试', 'error');
    } else if (res.hasUpdate && res.latestVersion) {
      showToast(
        `发现新版本 v${res.latestVersion}${res.networkSummary ? `（${res.networkSummary}）` : ''}，可前往「账号与设置」下载安装`,
        'success'
      );
      setActiveTab('settings');
    } else {
      showToast(
        `当前已是最新版本 v${res.currentVersion}${res.networkSummary ? `（${res.networkSummary}）` : ''}`,
        'success'
      );
    }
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

  const paletteCommands: PaletteCommand[] = [
    {
      id: 'excel-format',
      group: 'Excel',
      app: 'excel',
      title: '商务美化整张工作表',
      keywords: 'excel format sheet beautify 排版 美化',
      run: () => void handleExecuteActions([{ type: 'excel.format_sheet', title: '商务美化整表', params: { range: 'USED_RANGE', style: 'business', freezeHeader: true, autoFilter: true, autoFit: true } }]),
    },
    {
      id: 'excel-print',
      group: 'Excel',
      app: 'excel',
      title: '横向一页宽打印排版',
      keywords: 'excel print landscape page setup 打印 横向',
      run: () => void handleExecuteActions([{ type: 'excel.page_setup', title: '横向一页宽打印', params: { orientation: 'landscape', fitToPagesWide: 1, fitToPagesTall: 0, margins: 'narrow', centerHorizontally: true, printGridlines: true, printTitleRows: '$1:$1' } }]),
    },
    {
      id: 'excel-diag',
      group: 'Excel',
      app: 'excel',
      title: '公式报错诊断 (#REF/#DIV/0/#N/A)',
      keywords: 'excel diagnose formula error 诊断 报错',
      run: () => void handleExecuteActions([{ type: 'excel.diagnose_formulas', title: '公式报错诊断', params: {} }]),
    },
    {
      id: 'word-biz',
      group: 'Word',
      app: 'word',
      title: '商务一键智能排版',
      keywords: 'word typeset business 排版',
      run: () => void handleExecuteActions([{ type: 'word.auto_typeset', title: '商务一键排版', params: { preset: 'business', addPageNumbers: true, formatTables: true } }]),
    },
    {
      id: 'word-track',
      group: 'Word',
      app: 'word',
      title: '开启 Word 修订留痕模式',
      keywords: 'word track changes revisions 修订',
      run: () => void handleExecuteActions([{ type: 'word.set_track_changes', title: '开启修订模式', params: { enabled: true } }]),
    },
    {
      id: 'word-comments',
      group: 'Word',
      app: 'word',
      title: '提取并汇总全文批注',
      keywords: 'word export comments 批注 导出',
      run: () => void handleExecuteActions([{ type: 'word.export_comments', title: '提取全文批注', params: {} }]),
    },
    {
      id: 'ppt-typeset',
      group: 'PPT',
      app: 'ppt',
      title: '全套 PPT 商务蓝统一排版',
      keywords: 'ppt typeset theme 排版',
      run: () => void handleExecuteActions([{ type: 'ppt.auto_typeset', title: '全套商务蓝排版', params: { theme: 'corporate_blue' } }]),
    },
    {
      id: 'ppt-audit',
      group: 'PPT',
      app: 'ppt',
      title: 'PPT 字体与空白页一致性体检',
      keywords: 'ppt audit consistency 体检 检查',
      run: () => void handleExecuteActions([{ type: 'ppt.audit_consistency', title: 'PPT 一致性体检', params: {} }]),
    },
    {
      id: 'sys-undo',
      group: '操作',
      title: '撤销上一批 Office 修改',
      keywords: 'undo 撤销',
      run: () => void handleUndo(),
    },
    {
      id: 'sys-refresh',
      group: '操作',
      title: '立即刷新当前文档上下文',
      keywords: 'refresh 刷新',
      run: () => void refreshContext(),
    },
    {
      id: 'win-split',
      group: '窗口',
      title: '与 Office 并排分屏对齐',
      keywords: 'split side by side tile 分屏 并排 对齐',
      run: () => void handleArrangeSplit(),
    },
    {
      id: 'win-dock',
      group: '窗口',
      title: '立即贴边吸附到 Office',
      keywords: 'dock snap anchor 吸附 贴边',
      run: () => void window.workbenchAPI.dockToOfficeNow().then((ok) => showToast(ok ? '已贴边吸附到 Office' : '暂未检测到 Office 窗口', ok ? 'success' : 'info')),
    },
    {
      id: 'win-side',
      group: '窗口',
      title: '切换左 / 右停靠方向',
      keywords: 'dock side left right 左侧 右侧 停靠 方向',
      run: () => void handleToggleDockSide(),
    },
    {
      id: 'win-collapse',
      group: '窗口',
      title: windowState.collapsed ? '展开工作台窗口' : '收起到屏幕边缘悬浮条',
      keywords: 'collapse rail edge 收起 折叠 悬浮条',
      run: () => void handleToggleCollapsed(!windowState.collapsed),
    },
    {
      id: 'win-wide',
      group: '窗口',
      title: '切换宽屏 / 窄栏视图',
      keywords: 'wide narrow width 宽屏 窄栏 展开',
      run: () => void handleToggleWide(),
    },
    {
      id: 'win-pin',
      group: '窗口',
      title: config?.preferences.alwaysOnTop ? '取消窗口始终置顶' : '开启窗口始终置顶',
      keywords: 'pin top always 置顶',
      run: () => void handleToggleTop(),
    },
    {
      id: 'sys-theme',
      group: '视图',
      title: '切换浅色 / 深色 / 跟随系统主题',
      keywords: 'theme dark light system 主题 深色 浅色 夜间',
      run: () => void handleCycleTheme(),
    },
    {
      id: 'sys-update',
      group: '系统',
      title: '检查 OfficeMate AI 版本更新',
      keywords: 'update version release 更新 版本 检查',
      run: () => void handleCheckUpdateCommand(),
    },
    {
      id: 'sys-settings',
      group: '视图',
      title: '打开账号与设置',
      keywords: 'settings 设置 账号',
      run: () => setActiveTab('settings'),
    },
  ];

  if (windowState.collapsed) {
    return (
      <div className="edge-rail" data-office-app={officeApp}>
        <div className="edge-rail-drag" title="拖拽移动边缘悬浮条">
          <img src={logoImg} alt="智伴办公" className="brand-logo" />
        </div>

        <button
          type="button"
          className="edge-rail-btn primary"
          onClick={() => void handleToggleCollapsed(false)}
          title="展开智伴办公工作台"
        >
          {windowState.dockSide === 'right' ? <PanelLeftOpen size={15} /> : <PanelRightOpen size={15} />}
        </button>

        <div
          className="edge-rail-status"
          title={context?.connected ? `已连接 ${context.app.toUpperCase()}` : '未连接 Office'}
        >
          <span className={`status-dot ${context?.connected ? 'connected' : ''}`} />
        </div>

        <button
          type="button"
          className="edge-rail-btn"
          onClick={() => void handleArrangeSplit()}
          title="展开并与 Office 并排分屏"
        >
          <Columns2 size={14} />
        </button>

        {(context?.undoAvailable || 0) > 0 && (
          <button
            type="button"
            className="edge-rail-btn"
            onClick={() => void handleUndo()}
            title={`撤销上一批 Office 修改 (${context?.undoAvailable || 0})`}
          >
            <RotateCcw size={14} />
            <span className="edge-rail-badge">{context?.undoAvailable}</span>
          </button>
        )}

        <button
          type="button"
          className={`edge-rail-btn ${config?.preferences.alwaysOnTop ? 'active' : ''}`}
          onClick={() => void handleToggleTop()}
          title={config?.preferences.alwaysOnTop ? '取消置顶' : '置顶'}
        >
          {config?.preferences.alwaysOnTop ? <Pin size={14} /> : <PinOff size={14} />}
        </button>

        <button
          type="button"
          className="edge-rail-btn"
          onClick={() => {
            void handleToggleCollapsed(false).then(() => setPaletteOpen(true));
          }}
          title="展开并打开快捷命令面板 (Ctrl+K)"
        >
          <Command size={14} />
        </button>
      </div>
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
        minimizeToTray={Boolean(config?.preferences.minimizeToTray)}
        onToggleDock={() => void handleToggleDock()}
        onArrangeSplit={() => void handleArrangeSplit()}
        onToggleDockSide={() => void handleToggleDockSide()}
        onCollapse={() => void handleToggleCollapsed(true)}
        onOpenPalette={() => setPaletteOpen(true)}
        onToggleTop={() => void handleToggleTop()}
        onToggleWide={() => void handleToggleWide()}
        onMinimize={() => void window.workbenchAPI.minimizeWindow()}
        onClose={() => void window.workbenchAPI.closeWindow()}
      />

      <ContextBar
        context={context}
        targetWindowValue={targetWindowValue}
        undoAvailable={context?.undoAvailable || 0}
        onChangeTargetWindow={(val) => {
          setTargetWindowValue(val);
          const { app, hwnd } = parseTargetWindowValue(val);
          void window.workbenchAPI.setTargetWindow(app, hwnd).then(() => refreshContext(val));
        }}
        onRefresh={() => void refreshContext()}
        onOpenDemoExcel={() => void handleOpenDemoExcel()}
        onUndo={() => void handleUndo()}
        onQuickAction={async (actions, label) => {
          const res = await handleExecuteActions(actions);
          if (res.ok && !res.results[0]?.message) {
            showToast(`已完成「${label}」（支持随时撤销）`, 'success');
          }
        }}
        onNotify={(msg) => showToast(msg)}
      />

      <div className="nav-bar-wrap">
        <nav className="nav-segmented">
          {!hasAnyProvider && (
            <button
              type="button"
              className={`nav-tab ${activeTab === 'welcome' ? 'active' : ''}`}
              onClick={() => void handleSwitchTab('welcome')}
            >
              <Sparkles size={14} />
              <span>开始使用</span>
            </button>
          )}

          {hasApiModels && (
            <button
              type="button"
              className={`nav-tab ${activeTab === 'api' ? 'active' : ''}`}
              onClick={() => void handleSwitchTab('api')}
            >
              <MessageSquareCode size={14} />
              <span>AI 操控</span>
              <span className="nav-badge">{readyApiModels.length}</span>
            </button>
          )}

          {hasWebSites && (
            <button
              type="button"
              className={`nav-tab ${activeTab === 'web' ? 'active' : ''}`}
              onClick={() => void handleSwitchTab('web')}
            >
              <Globe size={14} />
              <span>网页 AI</span>
              <span className="nav-badge">{readyWebSites.length}</span>
            </button>
          )}

          <button
            type="button"
            className={`nav-tab ${activeTab === 'settings' ? 'active' : ''}`}
            onClick={() => openSettingsWithFocus(null)}
          >
            <SlidersHorizontal size={14} />
            <span>账号与设置</span>
            {latestUpdate?.hasUpdate && <span className="nav-badge">新</span>}
          </button>
        </nav>
      </div>

      <CommandPalette
        open={paletteOpen}
        commands={paletteCommands}
        activeApp={officeApp}
        onClose={() => setPaletteOpen(false)}
      />

      {toast && (
        <div className={`toast-banner toast-${toast.tone}`}>
          <span className="toast-text">{toast.text}</span>
          <div className="toast-actions">
            {toast.text.length > 24 && (
              <button
                type="button"
                className="toast-icon-btn"
                title="复制提示内容"
                onClick={() => void window.workbenchAPI.writeClipboardText(toast.text)}
              >
                <Copy size={12} />
              </button>
            )}
            <button
              type="button"
              className="toast-icon-btn"
              title="关闭提示"
              onClick={() => setToast(null)}
            >
              <X size={12} />
            </button>
          </div>
        </div>
      )}

      <main className="main-body">
        {config && !hasAnyProvider && activeTab === 'welcome' && (
          <div className="onboarding-wrap">
            <div className="onboarding-hero">
              <span className="onboarding-badge">
                <Sparkles size={12} />
                尚未添加 AI 账号或 API
              </span>
              <h2>请先在设置中添加账号或 API</h2>
              <p>
                本机暂未登录网页 AI 账号，也未配置可用的 API Key。为保持工作台纯净，主界面不显示未添加的第三方选项；请前往设置一键启用内置国内网页反代，或填写你的 API。
              </p>

              <div className="onboarding-capabilities">
                <div className="cap-item">
                  <FileText size={15} color="var(--accent)" style={{ flexShrink: 0, marginTop: '2px' }} />
                  <div>
                    <strong>文件主体全面操控：</strong>不仅限于选区单元格，支持整张工作表、整篇 Word 文档与全套 PPT 页面的读写、结构重构与全局替换。
                  </div>
                </div>
                <div className="cap-item">
                  <Layers size={15} color="var(--accent)" style={{ flexShrink: 0, marginTop: '2px' }} />
                  <div>
                    <strong>专业排版与美化：</strong>一键整表美化、页面打印设置、Word 智能公文/商务/学术排版、表格美化及 PPT 全套统一主题排版。
                  </div>
                </div>
              </div>
            </div>

            <div className="onboarding-actions">
              <button
                type="button"
                className="setup-card-btn primary-card"
                onClick={() => openSettingsWithFocus('web')}
              >
                <div className="setup-card-title">
                  <Globe size={15} color="var(--accent)" />
                  <span>添加网页反代账号</span>
                </div>
                <div className="setup-card-desc">
                  内置国内常用网页 AI 直连反代，无需 API Key，登录后即可在主界面使用
                </div>
              </button>

              <button
                type="button"
                className="setup-card-btn"
                onClick={() => openSettingsWithFocus('api')}
              >
                <div className="setup-card-title">
                  <KeyRound size={15} color="var(--accent)" />
                  <span>添加 API Key</span>
                </div>
                <div className="setup-card-desc">
                  配置你的接口密钥或本地离线模型，启用原生流式直连操控文档
                </div>
              </button>
            </div>
          </div>
        )}

        {config && hasApiModels && (
          <div style={{ display: activeTab === 'api' ? 'flex' : 'none', flexDirection: 'column', flex: 1, minHeight: 0 }}>
            <ApiChatPanel
              context={context}
              scope={contextScope}
              profiles={readyApiModels}
              activeModelId={
                readyApiModels.some((m) => m.id === config.activeModelId)
                  ? config.activeModelId
                  : readyApiModels[0].id
              }
              confirmBeforeApply={config.preferences.confirmBeforeApply}
              undoAvailable={context?.undoAvailable || 0}
              redactBeforeSend={redactBeforeSend}
              onToggleRedact={handleToggleRedact}
              onChangeScope={(s) => void handleChangeScope(s)}
              onSelectModel={(id) => void updateConfig({ ...config, activeModelId: id })}
              onToggleConfirmMode={(confirm) =>
                void updateConfig({
                  ...config,
                  preferences: { ...config.preferences, confirmBeforeApply: confirm },
                })
              }
              onExecuteActions={handleExecuteActions}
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
              activeSiteId={
                readyWebSites.some((s) => s.id === config.activeWebSiteId)
                  ? config.activeWebSiteId
                  : readyWebSites[0].id
              }
              wideMode={config.preferences.wideMode}
              undoAvailable={context?.undoAvailable || 0}
              redactBeforeSend={redactBeforeSend}
              onToggleRedact={handleToggleRedact}
              onChangeScope={(s) => void handleChangeScope(s)}
              onSelectSite={(id) => void updateConfig({ ...config, activeWebSiteId: id })}
              onToggleWide={() => void handleToggleWide()}
              onExecuteActions={handleExecuteActions}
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
            onConsumeFocus={() => setSettingsFocus(null)}
            onSaveConfig={updateConfig}
            onProviderAdded={(kind) => {
              if (kind === 'api') {
                void handleSwitchTab('api');
              } else {
                void handleSwitchTab('web');
              }
            }}
            onNotify={showToast}
          />
        )}
      </main>
    </div>
  );
}
export default App;
