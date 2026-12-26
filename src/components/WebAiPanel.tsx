import { useEffect, useRef, useState } from 'react';
import {
  ArrowLeft,
  ChevronDown,
  ChevronUp,
  ClipboardCheck,
  ExternalLink,
  LogIn,
  Maximize2,
  Plus,
  RefreshCw,
  SendToBack,
  Sparkles,
  X,
  ZoomIn,
  ZoomOut,
} from 'lucide-react';
import { WEB_QUICK_PILLS } from '../config/actionsCatalog';
import type {
  ActionExecuteItemResult,
  ActionPlan,
  ContextScope,
  OfficeAction,
  OfficeAppType,
  OfficeContext,
  RemoteRegistryConfig,
  WebAiSite,
} from '../types';
import { parseAiResponseToActionPlan } from '../utils/actionParser';
import { formatRedactionSummary, redactSensitiveText } from '../utils/privacyRedactor';
import { buildWebAiPrompt } from '../utils/promptBuilder';
import { buildExtractReplyScript, buildInjectPromptScript, resolveSelectorsForSite } from '../utils/webAiScripts';
import { ActionPreviewCard } from './ActionPreviewCard';

interface WebAiPanelProps {
  context: OfficeContext | null;
  scope: ContextScope;
  sites: WebAiSite[];
  activeSiteId: string;
  wideMode: boolean;
  undoAvailable: number;
  redactBeforeSend: boolean;
  webAutoSend: boolean;
  webZoomFactor: number;
  registry: RemoteRegistryConfig | null;
  onChangeAutoSend: (next: boolean) => void;
  onChangeZoomFactor: (next: number) => void;
  onToggleRedact: (next: boolean) => void;
  onChangeScope: (scope: ContextScope) => void;
  onSelectSite: (id: string) => void;
  onToggleWide: () => void;
  onExecuteActions: (actions: OfficeAction[]) => Promise<{ ok: boolean; results: ActionExecuteItemResult[]; undoAvailable: number }>;
  onUndo: () => Promise<void>;
  onOpenSettings: () => void;
  onNotify?: (msg: string) => void;
}

export function WebAiPanel({
  context,
  scope,
  sites,
  activeSiteId,
  wideMode,
  undoAvailable,
  redactBeforeSend,
  webAutoSend,
  webZoomFactor,
  registry,
  onChangeAutoSend,
  onChangeZoomFactor,
  onToggleRedact,
  onChangeScope,
  onSelectSite,
  onToggleWide,
  onExecuteActions,
  onUndo,
  onOpenSettings,
  onNotify,
}: WebAiPanelProps) {
  const currentSite = sites.find((s) => s.id === activeSiteId) || sites[0];

  const webviewRefs = useRef<Record<string, Electron.WebviewTag | null>>({});
  const [mountedIds, setMountedIds] = useState<string[]>(() => (currentSite ? [currentSite.id] : []));
  const [loadingMap, setLoadingMap] = useState<Record<string, boolean>>({});
  const [errorMap, setErrorMap] = useState<Record<string, string>>({});
  const [barCollapsed, setBarCollapsed] = useState(false);

  const [instruction, setInstruction] = useState('');
  const [statusTip, setStatusTip] = useState<string>('');
  const [parsedPlan, setParsedPlan] = useState<ActionPlan | null>(null);
  const [planStatus, setPlanStatus] = useState<'pending' | 'applied' | 'failed' | 'undone'>('pending');
  const [planResults, setPlanResults] = useState<ActionExecuteItemResult[] | undefined>(undefined);

  // Lazy-mount webviews only when a site is first visited
  useEffect(() => {
    if (currentSite && !mountedIds.includes(currentSite.id)) {
      setMountedIds((prev) => [...prev, currentSite.id]);
    }
  }, [currentSite, mountedIds]);

  // Clean up unmounted sites if user removed them in Settings
  useEffect(() => {
    const valid = new Set(sites.map((s) => s.id));
    setMountedIds((prev) => prev.filter((id) => valid.has(id)));
  }, [sites]);

  const activeWebview = currentSite ? webviewRefs.current[currentSite.id] : null;
  const appKey: OfficeAppType = context?.connected ? context.app : 'none';
  const quickPills = WEB_QUICK_PILLS[appKey] || WEB_QUICK_PILLS.none;
  const isLoadingCurrent = currentSite ? Boolean(loadingMap[currentSite.id]) : false;
  const errorCurrent = currentSite ? errorMap[currentSite.id] : '';

  const applyZoomToView = (wv: Electron.WebviewTag | null, factor: number) => {
    if (!wv) return;
    try {
      wv.setZoomFactor(factor);
    } catch {
      // webview still initializing
    }
  };

  useEffect(() => {
    Object.values(webviewRefs.current).forEach((wv) => applyZoomToView(wv, webZoomFactor));
  }, [webZoomFactor]);

  useEffect(() => {
    const cleanups: Array<() => void> = [];
    mountedIds.forEach((siteId) => {
      const wv = webviewRefs.current[siteId];
      if (!wv) return;
      const onStart = () => {
        setLoadingMap((prev) => ({ ...prev, [siteId]: true }));
        setErrorMap((prev) => ({ ...prev, [siteId]: '' }));
      };
      const onStop = () => {
        setLoadingMap((prev) => ({ ...prev, [siteId]: false }));
      };
      const onReady = () => applyZoomToView(wv, webZoomFactor);
      const onFail = (evt: Event) => {
        const e = evt as unknown as { errorCode?: number; errorDescription?: string; isMainFrame?: boolean };
        if (e.isMainFrame && e.errorCode !== -3) {
          setLoadingMap((prev) => ({ ...prev, [siteId]: false }));
          setErrorMap((prev) => ({ ...prev, [siteId]: e.errorDescription || `加载失败 (${e.errorCode})` }));
        }
      };
      wv.addEventListener('did-start-loading', onStart);
      wv.addEventListener('did-stop-loading', onStop);
      wv.addEventListener('dom-ready', onReady);
      wv.addEventListener('did-fail-load', onFail);
      cleanups.push(() => {
        wv.removeEventListener('did-start-loading', onStart);
        wv.removeEventListener('did-stop-loading', onStop);
        wv.removeEventListener('dom-ready', onReady);
        wv.removeEventListener('did-fail-load', onFail);
      });
    });
    return () => cleanups.forEach((fn) => fn());
  }, [mountedIds, webZoomFactor]);

  const changeZoom = (delta: number | 'reset') => {
    if (delta === 'reset') {
      onChangeZoomFactor(1);
      return;
    }
    onChangeZoomFactor(Math.max(0.75, Math.min(1.25, Number((webZoomFactor + delta).toFixed(2)))));
  };

  const handleReloginCurrent = async () => {
    if (!currentSite) return;
    await window.workbenchAPI.openWebAiLoginWindow({
      name: currentSite.name,
      url: currentSite.url,
      partition: currentSite.partition,
    });
    activeWebview?.reload();
    onNotify?.(`已刷新「${currentSite.name}」登录会话`);
  };

  const handleInjectPrompt = async (customAsk?: string) => {
    const ask =
      (customAsk ?? instruction).trim() ||
      '请分析我当前的 Office 文档内容并给出优化或排版修改方案（附带操作指令）';
    let fullPrompt = buildWebAiPrompt(ask, context, scope);
    let redTip = '';
    if (redactBeforeSend) {
      const r = redactSensitiveText(fullPrompt);
      fullPrompt = r.redactedText;
      redTip = formatRedactionSummary(r);
    }
    await window.workbenchAPI.writeClipboardText(fullPrompt);
    if (redTip) onNotify?.(redTip);

    if (!activeWebview) {
      setStatusTip('已组装文档上下文并复制到剪贴板，请直接在网页输入框 Ctrl+V 粘贴发送。');
      return;
    }

    const selectors = resolveSelectorsForSite(currentSite, registry);
    try {
      activeWebview.focus();
      const res = (await activeWebview.executeJavaScript(
        buildInjectPromptScript(fullPrompt, selectors, webAutoSend),
        true
      )) as { injected?: boolean; sent?: boolean } | null;
      if (res?.injected && res?.sent) {
        setStatusTip('已填入文档上下文并尝试自动发送（如未发出请按回车）。回复完成后点击「2. 解析网页回复」。');
      } else if (res?.injected) {
        setStatusTip('已将当前文档上下文与指令填入网页输入框（并同步剪贴板），请按回车或点击发送！');
      } else {
        setStatusTip('网页当前未定位到输入框，提示词已复制到剪贴板，请直接 Ctrl+V 粘贴发送。');
      }
    } catch {
      setStatusTip('提示词已复制到剪贴板，请点击网页输入框并按 Ctrl+V 粘贴发送。');
    }
  };

  const applyParsedText = (raw: string, sourceHint: string) => {
    const plan = parseAiResponseToActionPlan(raw, context?.app || 'excel', true);
    if (!plan) {
      setStatusTip(`从${sourceHint}未识别到可执行的表格/公式/排版操作指令，请确认回复中包含代码块或表格。`);
      return;
    }
    setParsedPlan(plan);
    setPlanStatus('pending');
    setPlanResults(undefined);
    setStatusTip(`已从${sourceHint}解析出 ${plan.actions.length} 项待应用更改，请在下方预览确认后应用。`);
  };

  const handleExtractFromPage = async () => {
    if (!activeWebview) {
      setStatusTip('网页视图尚未就绪，可点击「从剪贴板解析」作为替代。');
      return;
    }
    const selectors = resolveSelectorsForSite(currentSite, registry);
    try {
      const text = (await activeWebview.executeJavaScript(buildExtractReplyScript(selectors), true)) as string | null;
      if (!text || !text.trim()) {
        setStatusTip('未能从当前网页自动提取到回复，请复制 AI 的回复内容后点击「从剪贴板解析」。');
        return;
      }
      applyParsedText(text, '网页最新回复');
    } catch {
      setStatusTip('读取网页回复受限，请直接复制回复内容后点击「从剪贴板解析」。');
    }
  };

  const handleParseClipboard = async () => {
    const text = await window.workbenchAPI.readClipboardText();
    if (!text.trim()) {
      setStatusTip('系统剪贴板为空，请先在网页中复制 AI 的回复或代码块。');
      return;
    }
    applyParsedText(text, '剪贴板');
  };

  const handleApplyPlan = async (actions: OfficeAction[]) => {
    const res = await onExecuteActions(actions);
    setPlanResults(res.results);
    setPlanStatus(res.ok ? 'applied' : 'failed');
  };

  return (
    <div className="webai-panel">
      <div className="webai-sites-bar">
        <div className="webai-tabs">
          {sites.map((site) => (
            <button
              key={site.id}
              type="button"
              className={`site-pill ${currentSite?.id === site.id ? 'active' : ''}`}
              onClick={() => onSelectSite(site.id)}
            >
              {site.name}
            </button>
          ))}
          <button
            type="button"
            className="site-pill"
            onClick={onOpenSettings}
            title="前往设置添加或管理网页反代账号"
            style={{ display: 'inline-flex', alignItems: 'center', gap: '3px' }}
          >
            <Plus size={11} />
            <span>添加</span>
          </button>
        </div>

        <div style={{ display: 'flex', alignItems: 'center', gap: '3px', flexShrink: 0 }}>
          <button
            type="button"
            className="icon-btn"
            onClick={() => setBarCollapsed((v) => !v)}
            title={barCollapsed ? '展开联动工具栏' : '折叠联动工具栏以放大网页阅读区域'}
          >
            {barCollapsed ? <ChevronDown size={13} /> : <ChevronUp size={13} />}
          </button>
          <div className="webai-zoom-group" title="调整网页缩放比例（75%–125%）">
            <button type="button" className="icon-btn" onClick={() => changeZoom(-0.1)} title="缩小网页">
              <ZoomOut size={12} />
            </button>
            <button type="button" className="webai-zoom-val" onClick={() => changeZoom('reset')} title="点击重置为 100%">
              {Math.round(webZoomFactor * 100)}%
            </button>
            <button type="button" className="icon-btn" onClick={() => changeZoom(0.1)} title="放大网页">
              <ZoomIn size={12} />
            </button>
          </div>
          <button type="button" className="icon-btn" onClick={() => void handleReloginCurrent()} title="弹窗重新登录当前网页账号">
            <LogIn size={13} />
          </button>
          <button
            type="button"
            className="icon-btn"
            onClick={() => {
              try {
                if (activeWebview?.canGoBack()) activeWebview.goBack();
              } catch {
                // ignore
              }
            }}
            title="后退"
          >
            <ArrowLeft size={13} />
          </button>
          <button
            type="button"
            className="icon-btn"
            onClick={() => {
              try {
                if (currentSite) setErrorMap((prev) => ({ ...prev, [currentSite.id]: '' }));
                activeWebview?.reload();
              } catch {
                // ignore
              }
            }}
            title="刷新网页"
          >
            <RefreshCw size={13} />
          </button>
          {!wideMode && (
            <button type="button" className="icon-btn" onClick={onToggleWide} title="展开宽屏查看网页更清楚">
              <Maximize2 size={13} />
            </button>
          )}
          <button
            type="button"
            className="icon-btn"
            onClick={() => currentSite && void window.workbenchAPI.openExternalUrl(currentSite.url)}
            title="在系统浏览器中打开"
          >
            <ExternalLink size={13} />
          </button>
        </div>
      </div>

      {!barCollapsed && (
        <div className="webai-bridge-bar">
          <div className="webai-quick-pills">
            {quickPills.map((item) => (
              <button
                key={item.label}
                type="button"
                className="quick-pill"
                onClick={() => {
                  setInstruction(item.prompt);
                  void handleInjectPrompt(item.prompt);
                }}
                title={item.prompt}
              >
                {item.label}
              </button>
            ))}
          </div>

          <div className="webai-input-line">
            <input
              type="text"
              className="text-input"
              placeholder="输入想让网页 AI 对文档或排版做什么（或点上方快捷胶囊）"
              value={instruction}
              onChange={(e) => setInstruction(e.target.value)}
              onKeyDown={(e) => {
                if (e.key === 'Enter') void handleInjectPrompt();
              }}
            />
            <label style={{ display: 'inline-flex', alignItems: 'center', gap: '4px', fontSize: '11px', color: 'var(--text-secondary)', cursor: 'pointer', whiteSpace: 'nowrap' }}>
              <input type="checkbox" checked={webAutoSend} onChange={(e) => onChangeAutoSend(e.target.checked)} />
              <span>自动发送</span>
            </label>
            <label style={{ display: 'inline-flex', alignItems: 'center', gap: '4px', fontSize: '11px', color: 'var(--text-secondary)', cursor: 'pointer', whiteSpace: 'nowrap' }}>
              <input type="checkbox" checked={redactBeforeSend} onChange={(e) => onToggleRedact(e.target.checked)} />
              <span>脱敏</span>
            </label>
            <div className="safety-toggle">
              <button type="button" className={`safety-opt ${scope === 'document' ? 'active' : ''}`} onClick={() => onChangeScope('document')}>
                全文
              </button>
              <button type="button" className={`safety-opt ${scope === 'selection' ? 'active' : ''}`} onClick={() => onChangeScope('selection')}>
                选区
              </button>
            </div>
          </div>

          <div className="webai-btn-row">
            <button type="button" className="mini-btn primary" onClick={() => void handleInjectPrompt()}>
              <SendToBack size={12} />
              <span>1. 填入文档指令</span>
            </button>
            <button type="button" className="mini-btn" onClick={() => void handleExtractFromPage()}>
              <Sparkles size={12} />
              <span>2. 解析网页回复</span>
            </button>
            <button
              type="button"
              className="mini-btn"
              onClick={async () => {
                let ctxPrompt = buildWebAiPrompt('（仅附带当前文档上下文，请在下方补充你的具体要求）', context, scope);
                let redTip = '';
                if (redactBeforeSend) {
                  const r = redactSensitiveText(ctxPrompt);
                  ctxPrompt = r.redactedText;
                  redTip = formatRedactionSummary(r);
                }
                await window.workbenchAPI.writeClipboardText(ctxPrompt);
                if (redTip) onNotify?.(redTip);
                setStatusTip(redTip ? `已脱敏并复制当前文档上下文到剪贴板（${redTip}）。` : '已将当前文档上下文复制到剪贴板，可直接粘贴到任意网页 AI。');
              }}
            >
              <span>复制上下文</span>
            </button>
            <button type="button" className="mini-btn" onClick={() => void handleParseClipboard()}>
              <ClipboardCheck size={12} />
              <span>从剪贴板解析</span>
            </button>
          </div>

          {statusTip && <div className="webai-status-msg">{statusTip}</div>}
        </div>
      )}

      <div className="webai-progress-track">
        {isLoadingCurrent && <div className="webai-progress-bar" />}
      </div>

      <div className="webview-container">
        {sites
          .filter((site) => mountedIds.includes(site.id))
          .map((site) => (
            <webview
              key={site.id}
              ref={(el) => {
                webviewRefs.current[site.id] = el as unknown as Electron.WebviewTag | null;
              }}
              src={site.url}
              partition={site.partition}
              allowpopups={true}
              className={`webview-frame ${currentSite?.id === site.id ? '' : 'hidden'}`}
            />
          ))}

        {errorCurrent && currentSite && (
          <div className="webview-error-overlay">
            <strong style={{ color: 'var(--danger)' }}>网页加载失败</strong>
            <span style={{ fontSize: '12px', color: 'var(--text-secondary)' }}>{errorCurrent}</span>
            <div style={{ display: 'flex', gap: '8px' }}>
              <button
                type="button"
                className="mini-btn primary"
                onClick={() => {
                  setErrorMap((prev) => ({ ...prev, [currentSite.id]: '' }));
                  activeWebview?.reload();
                }}
              >
                <RefreshCw size={12} />
                <span>重新加载</span>
              </button>
              <button
                type="button"
                className="mini-btn"
                onClick={() => void window.workbenchAPI.openExternalUrl(currentSite.url)}
              >
                <ExternalLink size={12} />
                <span>浏览器打开</span>
              </button>
            </div>
          </div>
        )}
      </div>

      {parsedPlan && (
        <div className="webai-drawer">
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '6px' }}>
            <span style={{ fontSize: '12px', fontWeight: 600 }}>网页 AI 变更预览确认</span>
            <button type="button" className="mini-btn" onClick={() => setParsedPlan(null)}>
              <X size={12} />
              <span>收起</span>
            </button>
          </div>
          <ActionPreviewCard
            plan={parsedPlan}
            status={planStatus}
            results={planResults}
            undoAvailable={undoAvailable}
            canUndo={planStatus === 'applied'}
            onApply={handleApplyPlan}
            onUndo={async () => {
              await onUndo();
              setPlanStatus('undone');
            }}
          />
        </div>
      )}
    </div>
  );
}
