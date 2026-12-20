import { useEffect, useRef, useState } from 'react';
import {
  ArrowLeft,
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
import type {
  ActionExecuteItemResult,
  ActionPlan,
  ContextScope,
  OfficeAction,
  OfficeAppType,
  OfficeContext,
  WebAiSite,
} from '../types';
import { parseAiResponseToActionPlan } from '../utils/actionParser';
import { buildWebAiPrompt } from '../utils/promptBuilder';
import { formatRedactionSummary, redactSensitiveText } from '../utils/privacyRedactor';
import { ActionPreviewCard } from './ActionPreviewCard';

interface WebAiPanelProps {
  context: OfficeContext | null;
  scope: ContextScope;
  sites: WebAiSite[];
  activeSiteId: string;
  wideMode: boolean;
  undoAvailable: number;
  redactBeforeSend: boolean;
  onToggleRedact: (next: boolean) => void;
  onChangeScope: (scope: ContextScope) => void;
  onSelectSite: (id: string) => void;
  onToggleWide: () => void;
  onExecuteActions: (actions: OfficeAction[]) => Promise<{ ok: boolean; results: ActionExecuteItemResult[]; undoAvailable: number }>;
  onUndo: () => Promise<void>;
  onOpenSettings: () => void;
  onNotify?: (msg: string) => void;
}

const WEB_QUICK_PILLS: Record<OfficeAppType, Array<{ label: string; prompt: string }>> = {
  excel: [
    { label: '整表一键排版', prompt: '使用 excel.format_sheet 对整张工作表进行商务美化排版（统一字体、深色表头、斑马纹、边框、冻结首行与自动列宽）' },
    { label: '横向打印排版', prompt: '使用 excel.page_setup 设置横向纸张、所有列适应一页宽、窄边距与打印网格线' },
    { label: '+ 合计公式', prompt: '在表格右侧或下方自动写入动态 SUM 合计公式并设置千分位格式' },
    { label: '清洗去重', prompt: '清洗整表数据：去除多余空格、统一日期并删除重复行' },
    { label: '生成柱状图', prompt: '基于表格数据在右侧空白处生成原生 Excel 柱状对比图' },
  ],
  word: [
    { label: '全文智能排版', prompt: '使用 word.auto_typeset 对整篇 Word 文档执行商务风格一键排版并添加页码、美化表格' },
    { label: '学术/公文排版', prompt: '使用 word.auto_typeset 对整篇文档执行学术规范排版（宋体小四、1.5倍行距、首行缩进2字符）' },
    { label: '美化全文表格', prompt: '使用 word.format_tables 统一美化文档中的全部表格并自适应列宽' },
    { label: '重构润色全文', prompt: '优化整篇文档的逻辑结构与标题层级，并通过 word.replace_document 写回文档主体' },
  ],
  ppt: [
    { label: '全套统一排版', prompt: '使用 ppt.auto_typeset 对全套 PPT 执行统一商务蓝排版（统一背景、标题与正文字体字号及行距）' },
    { label: '提炼当前页要点', prompt: '把当前幻灯片正文精炼成条理清晰的汇报要点并更新文本框' },
    { label: '新建总结页', prompt: '结合全套 PPT 大纲在末尾新建总结幻灯片并写演讲备注' },
    { label: '插入数据表格', prompt: '将当前页信息整理成结构化表格并通过 ppt.add_table 插入幻灯片' },
  ],
  none: [
    { label: '生成操作方案', prompt: '帮我分析当前办公需求并生成标准化 Office 操作方案' },
  ],
};

const INJECT_PROMPT_SCRIPT = (promptText: string, autoSend = false) => `
(() => {
  const text = ${JSON.stringify(promptText)};
  const shouldSend = ${autoSend ? 'true' : 'false'};
  const candidates = Array.from(document.querySelectorAll('textarea, [contenteditable="true"]'))
    .filter((el) => {
      const rect = el.getBoundingClientRect();
      return rect.width > 80 && rect.height > 20 && el.offsetParent !== null;
    });
  if (candidates.length === 0) {
    return { injected: false, sent: false, reason: 'no_input' };
  }
  const target = candidates[candidates.length - 1];
  target.focus();
  let injected = false;
  if (target.tagName === 'TEXTAREA' || target.tagName === 'INPUT') {
    const proto = Object.getOwnPropertyDescriptor(window.HTMLTextAreaElement.prototype, 'value')
      || Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, 'value');
    if (proto && proto.set) {
      proto.set.call(target, text);
    } else {
      target.value = text;
    }
    target.dispatchEvent(new Event('input', { bubbles: true }));
    target.dispatchEvent(new Event('change', { bubbles: true }));
    injected = true;
  } else if (target.isContentEditable) {
    document.execCommand('selectAll', false);
    document.execCommand('insertText', false, text);
    target.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText', data: text }));
    injected = true;
  }
  if (!injected) {
    return { injected: false, sent: false, reason: 'unsupported_input' };
  }
  if (!shouldSend) {
    return { injected: true, sent: false };
  }
  setTimeout(() => {
    const btnSelectors = [
      'button[type="submit"]:not([disabled])',
      'button[aria-label*="发送"]:not([disabled])',
      'button[aria-label*="Send"]:not([disabled])',
      '[data-testid*="send"]:not([disabled])',
    ];
    for (const sel of btnSelectors) {
      const btns = Array.from(document.querySelectorAll(sel)).filter((b) => b.offsetParent !== null);
      if (btns.length > 0) {
        btns[btns.length - 1].click();
        return;
      }
    }
    target.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', code: 'Enter', keyCode: 13, which: 13, bubbles: true }));
  }, 180);
  return { injected: true, sent: true };
})();
`;

const EXTRACT_LAST_REPLY_SCRIPT = `
(() => {
  const tableToMarkdown = (tbl) => {
    const rows = Array.from(tbl.querySelectorAll('tr'));
    if (rows.length === 0) return '';
    const matrix = rows.map((tr) =>
      Array.from(tr.querySelectorAll('th, td')).map((c) =>
        (c.innerText || '').trim().replace(/\\r?\\n+/g, ' ').replace(/\\|/g, '\\\\|')
      )
    ).filter((r) => r.length > 0);
    if (matrix.length === 0) return '';
    const cols = Math.max(...matrix.map((r) => r.length));
    const pad = (r) => Array.from({ length: cols }, (_, i) => r[i] ?? '');
    const head = '| ' + pad(matrix[0]).join(' | ') + ' |';
    const sep = '| ' + Array.from({ length: cols }, () => '---').join(' | ') + ' |';
    const body = matrix.slice(1).map((r) => '| ' + pad(r).join(' | ') + ' |');
    return [head, sep, ...body].join('\\n');
  };

  const selectors = [
    '.ds-markdown',
    '[data-testid*="message_text_content"]',
    '[class*="flow-markdown"]',
    '[class*="segment-content"]',
    '[class*="tongyi-markdown"]',
    '[class*="hyc-content-markdown"]',
    '[class*="markdown-body"]',
    '[class*="answer-content"]',
    '[class*="custom-html"]',
    '[class*="markdown"]',
    '[data-testid*="message"]',
    '[class*="assistant"]',
    '[class*="message-content"]',
    'article',
  ];

  for (const sel of selectors) {
    const nodes = Array.from(document.querySelectorAll(sel))
      .filter((el) => el.innerText && el.innerText.trim().length > 8);
    if (nodes.length > 0) {
      const last = nodes[nodes.length - 1];
      const codeEls = Array.from(last.querySelectorAll('pre code')).reverse();
      for (const codeEl of codeEls) {
        const codeTxt = (codeEl.innerText || '').trim();
        if (codeTxt.includes('"actions"') || codeTxt.startsWith('{') || codeTxt.startsWith('[')) {
          return codeTxt;
        }
      }
      const tables = Array.from(last.querySelectorAll('table'));
      if (tables.length > 0) {
        const mdTbl = tableToMarkdown(tables[tables.length - 1]);
        if (mdTbl) return mdTbl;
      }
      return last.innerText.trim();
    }
  }
  return '';
})();
`;

export function WebAiPanel({
  context,
  scope,
  sites,
  activeSiteId,
  wideMode,
  undoAvailable,
  redactBeforeSend,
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
  const [instruction, setInstruction] = useState('');
  const [autoSend, setAutoSend] = useState<boolean>(() => {
    try {
      return localStorage.getItem('officemate_web_autosend') === '1';
    } catch {
      return false;
    }
  });
  const [zoomFactor, setZoomFactor] = useState<number>(() => {
    try {
      const saved = Number(localStorage.getItem('officemate_web_zoom'));
      if (Number.isFinite(saved) && saved >= 0.75 && saved <= 1.25) return Number(saved.toFixed(2));
    } catch {
      // ignore
    }
    return 1;
  });
  const [statusTip, setStatusTip] = useState<string>('');
  const [parsedPlan, setParsedPlan] = useState<ActionPlan | null>(null);
  const [planStatus, setPlanStatus] = useState<'pending' | 'applied' | 'failed' | 'undone'>('pending');
  const [planResults, setPlanResults] = useState<ActionExecuteItemResult[] | undefined>(undefined);

  const activeWebview = currentSite ? webviewRefs.current[currentSite.id] : null;
  const appKey: OfficeAppType = context?.connected ? context.app : 'none';
  const quickPills = WEB_QUICK_PILLS[appKey] || WEB_QUICK_PILLS.none;

  const applyZoomToView = (wv: Electron.WebviewTag | null, factor: number) => {
    if (!wv) return;
    try {
      wv.setZoomFactor(factor);
    } catch {
      // ignore when webview is still initializing
    }
  };

  useEffect(() => {
    try {
      localStorage.setItem('officemate_web_zoom', String(zoomFactor));
    } catch {
      // ignore
    }
    Object.values(webviewRefs.current).forEach((wv) => applyZoomToView(wv, zoomFactor));
  }, [zoomFactor]);

  useEffect(() => {
    const cleanups: Array<() => void> = [];
    sites.forEach((site) => {
      const wv = webviewRefs.current[site.id];
      if (!wv) return;
      const onReady = () => applyZoomToView(wv, zoomFactor);
      wv.addEventListener('dom-ready', onReady);
      cleanups.push(() => wv.removeEventListener('dom-ready', onReady));
    });
    return () => {
      cleanups.forEach((fn) => fn());
    };
  }, [sites, zoomFactor]);

  const changeZoom = (delta: number | 'reset') => {
    if (delta === 'reset') {
      setZoomFactor(1);
      return;
    }
    setZoomFactor((prev) => Math.max(0.75, Math.min(1.25, Number((prev + delta).toFixed(2)))));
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
    if (redTip) {
      onNotify?.(redTip);
    }

    if (!activeWebview) {
      setStatusTip('已组装文档上下文并复制到剪贴板，请直接在网页输入框 Ctrl+V 粘贴发送。');
      return;
    }

    try {
      activeWebview.focus();
      const res = (await activeWebview.executeJavaScript(
        INJECT_PROMPT_SCRIPT(fullPrompt, autoSend),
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
    try {
      const text = (await activeWebview.executeJavaScript(EXTRACT_LAST_REPLY_SCRIPT, true)) as string | null;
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
            <span>添加账号</span>
          </button>
        </div>

        <div style={{ display: 'flex', alignItems: 'center', gap: '3px', flexShrink: 0 }}>
          <div className="webai-zoom-group" title="调整网页缩放比例（75%–125%）">
            <button type="button" className="icon-btn" onClick={() => changeZoom(-0.1)} title="缩小网页">
              <ZoomOut size={12} />
            </button>
            <button
              type="button"
              className="webai-zoom-val"
              onClick={() => changeZoom('reset')}
              title="点击重置为 100%"
            >
              {Math.round(zoomFactor * 100)}%
            </button>
            <button type="button" className="icon-btn" onClick={() => changeZoom(0.1)} title="放大网页">
              <ZoomIn size={12} />
            </button>
          </div>
          <button
            type="button"
            className="icon-btn"
            onClick={() => void handleReloginCurrent()}
            title="弹窗重新登录当前网页账号"
          >
            <LogIn size={13} />
          </button>
          <button
            type="button"
            className="icon-btn"
            onClick={() => {
              try {
                if (activeWebview && activeWebview.canGoBack()) {
                  activeWebview.goBack();
                }
              } catch {
                // ignore when webview is not yet ready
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
                activeWebview?.reload();
              } catch {
                // ignore when webview is not yet ready
              }
            }}
            title="刷新网页"
          >
            <RefreshCw size={13} />
          </button>
          {!wideMode && (
            <button
              type="button"
              className="icon-btn"
              onClick={onToggleWide}
              title="展开宽屏查看网页更清楚"
            >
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
              if (e.key === 'Enter') {
                void handleInjectPrompt();
              }
            }}
          />
          <label
            style={{ display: 'inline-flex', alignItems: 'center', gap: '4px', fontSize: '11px', color: 'var(--text-secondary)', cursor: 'pointer', whiteSpace: 'nowrap' }}
            title="填入文档指令后尝试自动点击网页发送按钮（默认关闭，更稳妥）"
          >
            <input
              type="checkbox"
              checked={autoSend}
              onChange={(e) => {
                const next = e.target.checked;
                setAutoSend(next);
                try {
                  localStorage.setItem('officemate_web_autosend', next ? '1' : '0');
                } catch {
                  // ignore
                }
              }}
            />
            <span>自动发送</span>
          </label>
          <label
            style={{ display: 'inline-flex', alignItems: 'center', gap: '4px', fontSize: '11px', color: 'var(--text-secondary)', cursor: 'pointer', whiteSpace: 'nowrap' }}
            title="发送给网页 AI 前在本地自动脱敏手机号、身份证号、银行卡号与邮箱"
          >
            <input
              type="checkbox"
              checked={redactBeforeSend}
              onChange={(e) => onToggleRedact(e.target.checked)}
            />
            <span>脱敏</span>
          </label>
          <div className="safety-toggle" title="切换发送给网页 AI 的文档范围">
            <button
              type="button"
              className={`safety-opt ${scope === 'document' ? 'active' : ''}`}
              onClick={() => onChangeScope('document')}
            >
              全文
            </button>
            <button
              type="button"
              className={`safety-opt ${scope === 'selection' ? 'active' : ''}`}
              onClick={() => onChangeScope('selection')}
            >
              选区
            </button>
          </div>
        </div>

        <div className="webai-btn-row">
          <button
            type="button"
            className="mini-btn primary"
            onClick={() => void handleInjectPrompt()}
            title="自动读取当前 Office 文档内容并填入网页输入框（同时复制剪贴板）"
          >
            <SendToBack size={12} />
            <span>1. 填入文档指令</span>
          </button>

          <button
            type="button"
            className="mini-btn"
            onClick={() => void handleExtractFromPage()}
            title="读取当前网页最后一条 AI 回复（支持排版指令、表格、代码块与文字）"
          >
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
              if (redTip) {
                onNotify?.(redTip);
              }
              setStatusTip(
                redTip
                  ? `已脱敏并复制当前文档上下文到剪贴板（${redTip}）。`
                  : '已将当前文档上下文复制到剪贴板，可直接粘贴到任意网页 AI。'
              );
            }}
            title="仅复制当前 Office 文档上下文到剪贴板"
          >
            <span>复制上下文</span>
          </button>

          <button
            type="button"
            className="mini-btn"
            onClick={() => void handleParseClipboard()}
            title="通用兜底：复制网页 AI 回复的文本、表格或 JSON 后点此直接预览应用"
          >
            <ClipboardCheck size={12} />
            <span>从剪贴板解析</span>
          </button>
        </div>

        {statusTip && <div className="webai-status-msg">{statusTip}</div>}
      </div>

      <div className="webview-container">
        {sites.map((site) => (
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
      </div>

      {parsedPlan && (
        <div className="webai-drawer">
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '6px' }}>
            <span style={{ fontSize: '12px', fontWeight: 600 }}>网页 AI 变更预览确认</span>
            <button
              type="button"
              className="mini-btn"
              onClick={() => setParsedPlan(null)}
            >
              <X size={12} />
              <span>收起</span>
            </button>
          </div>
          <ActionPreviewCard
            plan={parsedPlan}
            status={planStatus}
            results={planResults}
            undoAvailable={undoAvailable}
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
