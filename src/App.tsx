import { useEffect, useState } from 'react';
import { Globe, MessageSquareCode, SlidersHorizontal } from 'lucide-react';
import { ActionExecuteResponse, ModelPresetTemplate, OfficeAction, OfficeContext, WorkbenchConfig } from './types';
import { TitleBar } from './components/TitleBar';
import { ContextBar } from './components/ContextBar';
import { ApiChatPanel } from './components/ApiChatPanel';
import { WebAiPanel } from './components/WebAiPanel';
import { SettingsPanel } from './components/SettingsPanel';

type ActiveTab = 'api' | 'web' | 'settings';

export function App() {
  const [config, setConfig] = useState<WorkbenchConfig | null>(null);
  const [presets, setPresets] = useState<ModelPresetTemplate[]>([]);
  const [context, setContext] = useState<OfficeContext | null>(null);
  const [targetAppFilter, setTargetAppFilter] = useState<string>('auto');
  const [activeTab, setActiveTab] = useState<ActiveTab>('api');
  const [webVisited, setWebVisited] = useState(false);
  const [toast, setToast] = useState<string>('');

  useEffect(() => {
    void (async () => {
      const [cfg, presetList, initCtx] = await Promise.all([
        window.workbenchAPI.getConfig(),
        window.workbenchAPI.getModelPresets(),
        window.workbenchAPI.getOfficeContext('auto'),
      ]);
      setConfig(cfg);
      setPresets(presetList);
      setContext(initCtx);
    })();

    const unsub = window.workbenchAPI.onContextUpdate((ctx) => {
      if (targetAppFilter === 'auto') {
        setContext(ctx);
      }
    });
    return unsub;
  }, [targetAppFilter]);

  const showToast = (msg: string) => {
    setToast(msg);
    setTimeout(() => {
      setToast((prev) => (prev === msg ? '' : prev));
    }, 3600);
  };

  const refreshContext = async (overrideApp?: string) => {
    const appArg = overrideApp ?? targetAppFilter;
    const ctx = await window.workbenchAPI.getOfficeContext(appArg);
    setContext(ctx);
  };

  const updateConfig = async (next: WorkbenchConfig) => {
    const saved = await window.workbenchAPI.saveConfig(next);
    setConfig(saved);
  };

  const handleToggleDock = async () => {
    if (!config) return;
    const nextAuto = !config.preferences.autoDock;
    await updateConfig({
      ...config,
      preferences: { ...config.preferences, autoDock: nextAuto },
    });
    if (nextAuto) {
      await window.workbenchAPI.dockToOfficeNow();
    }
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
      showToast(`已成功执行 ${res.results.length} 项操作`);
    } else {
      const firstErr = res.results.find((r) => !r.ok)?.error || res.error || '部分操作执行失败';
      showToast(firstErr);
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
        void refreshContext('excel');
      }, 600);
    } else {
      showToast(res.error || '未能启动 Excel，请确认本机已安装 Microsoft Excel。');
    }
  };

  const officeApp = context?.connected ? context.app : 'none';

  return (
    <div className="app-shell" data-office-app={officeApp}>
      <TitleBar
        activeApp={context?.app || 'none'}
        connected={Boolean(context?.connected)}
        autoDock={Boolean(config?.preferences.autoDock)}
        alwaysOnTop={Boolean(config?.preferences.alwaysOnTop)}
        wideMode={Boolean(config?.preferences.wideMode)}
        onToggleDock={() => void handleToggleDock()}
        onDockNow={() => void window.workbenchAPI.dockToOfficeNow()}
        onToggleTop={() => void handleToggleTop()}
        onToggleWide={() => void handleToggleWide()}
        onMinimize={() => void window.workbenchAPI.minimizeWindow()}
        onClose={() => void window.workbenchAPI.closeWindow()}
      />

      <ContextBar
        context={context}
        targetAppFilter={targetAppFilter}
        onChangeTargetApp={(appVal) => {
          setTargetAppFilter(appVal);
          void refreshContext(appVal);
        }}
        onRefresh={() => void refreshContext()}
        onOpenDemoExcel={() => void handleOpenDemoExcel()}
      />

      <nav className="nav-tabs">
        <button
          type="button"
          className={`nav-tab ${activeTab === 'api' ? 'active' : ''}`}
          onClick={() => setActiveTab('api')}
        >
          <MessageSquareCode size={14} />
          <span>API 直连操控</span>
        </button>

        <button
          type="button"
          className={`nav-tab ${activeTab === 'web' ? 'active' : ''}`}
          onClick={() => {
            setWebVisited(true);
            setActiveTab('web');
          }}
        >
          <Globe size={14} />
          <span>免费网页 AI</span>
        </button>

        <button
          type="button"
          className={`nav-tab ${activeTab === 'settings' ? 'active' : ''}`}
          onClick={() => setActiveTab('settings')}
        >
          <SlidersHorizontal size={14} />
          <span>模型与设置</span>
        </button>
      </nav>

      {toast && (
        <div
          style={{
            padding: '5px 12px',
            background: 'var(--accent-soft)',
            borderBottom: '1px solid var(--accent-border)',
            color: 'var(--accent)',
            fontSize: '12px',
            flexShrink: 0,
          }}
        >
          {toast}
        </div>
      )}

      <main className="main-body">
        {config && (
          <div style={{ display: activeTab === 'api' ? 'flex' : 'none', flexDirection: 'column', flex: 1, minHeight: 0 }}>
            <ApiChatPanel
              context={context}
              profiles={config.modelProfiles}
              activeModelId={config.activeModelId}
              confirmBeforeApply={config.preferences.confirmBeforeApply}
              undoAvailable={context?.undoAvailable || 0}
              onSelectModel={(id) => void updateConfig({ ...config, activeModelId: id })}
              onToggleConfirmMode={(confirm) =>
                void updateConfig({
                  ...config,
                  preferences: { ...config.preferences, confirmBeforeApply: confirm },
                })
              }
              onExecuteActions={handleExecuteActions}
              onUndo={handleUndo}
              onOpenSettings={() => setActiveTab('settings')}
            />
          </div>
        )}

        {config && webVisited && (
          <div style={{ display: activeTab === 'web' ? 'flex' : 'none', flexDirection: 'column', flex: 1, minHeight: 0 }}>
            <WebAiPanel
              context={context}
              sites={config.webAiSites}
              activeSiteId={config.activeWebSiteId}
              wideMode={config.preferences.wideMode}
              undoAvailable={context?.undoAvailable || 0}
              onSelectSite={(id) => void updateConfig({ ...config, activeWebSiteId: id })}
              onToggleWide={() => void handleToggleWide()}
              onExecuteActions={handleExecuteActions}
              onUndo={handleUndo}
              onOpenSettings={() => setActiveTab('settings')}
            />
          </div>
        )}

        {config && activeTab === 'settings' && (
          <SettingsPanel config={config} presets={presets} onSaveConfig={updateConfig} />
        )}
      </main>
    </div>
  );
}
export default App;
