import { useRef, useState } from 'react';
import {
  ArrowLeft,
  ClipboardCheck,
  ExternalLink,
  Maximize2,
  RefreshCw,
  SendToBack,
  Sparkles,
  X,
} from 'lucide-react';
import type { ActionExecuteItemResult, ActionPlan, OfficeAction, OfficeAppType, OfficeContext, WebAiSite } from '../types';
import { parseAiResponseToActionPlan } from '../utils/actionParser';
import { buildWebAiPrompt } from '../utils/promptBuilder';
import { ActionPreviewCard } from './ActionPreviewCard';

interface WebAiPanelProps {
  context: OfficeContext | null;
  sites: WebAiSite[];
  activeSiteId: string;
  wideMode: boolean;
  undoAvailable: number;
  onSelectSite: (id: string) => void;
  onToggleWide: () => void;
  onExecuteActions: (actions: OfficeAction[]) => Promise<{ ok: boolean; results: ActionExecuteItemResult[]; undoAvailable: number }>;
  onUndo: () => Promise<void>;
  onOpenSettings: () => void;
}

const WEB_QUICK_PILLS: Record<OfficeAppType, Array<{ label: string; prompt: string }>> = {
  excel: [
    { label: '+ 合计公式', prompt: '在选区右侧或下方自动写入动态 SUM 合计公式并设置千分位格式' },
    { label: '标红低于均值', prompt: '将选区数值列中低于平均值的单元格高亮标红加粗' },
    { label: '清洗去重', prompt: '清洗选区数据：去除前后及多余空格、统一日期并删除重复行' },
    { label: '生成柱状图', prompt: '基于选区数据在右侧空白处生成原生 Excel 柱状对比图' },
    { label: '清除杂乱格式', prompt: '清除选区的背景底色、字体颜色和多余边框样式' },
  ],
  word: [
    { label: '润色精简', prompt: '润色并精简选中段落，保持原意并替换写回文档' },
    { label: '整理成表格', prompt: '将选中文本要点提取为二维结构化表格并插入 Word' },
    { label: '添加审阅批注', prompt: '对选中段落给出专业审阅建议并插入 Word 批注' },
  ],
  ppt: [
    { label: '提炼要点', prompt: '把当前幻灯片正文精炼成条理清晰的汇报要点并更新文本框' },
    { label: '新建总结页', prompt: '基于当前页主题在下一页新建总结幻灯片并写演讲备注' },
    { label: '写演讲备注', prompt: '为当前幻灯片生成约 120 字口语化演讲稿并写入备注栏' },
  ],
  none: [
    { label: '生成示例指令', prompt: '帮我分析当前办公需求并生成标准化操作方案' },
  ],
};

const INJECT_PROMPT_SCRIPT = (promptText: string) => `
(() => {
  const text = ${JSON.stringify(promptText)};
  const candidates = Array.from(document.querySelectorAll('textarea, [contenteditable="true"]'))
    .filter((el) => {
      const rect = el.getBoundingClientRect();
      return rect.width > 80 && rect.height > 20 && el.offsetParent !== null;
    });
  if (candidates.length === 0) {
    return { injected: false, reason: 'no_input' };
  }
  const target = candidates[candidates.length - 1];
  target.focus();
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
    return { injected: true };
  }
  if (target.isContentEditable) {
    document.execCommand('selectAll', false);
    document.execCommand('insertText', false, text);
    target.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText', data: text }));
    return { injected: true };
  }
  return { injected: false, reason: 'unsupported_input' };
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
  sites,
  activeSiteId,
  wideMode,
  undoAvailable,
  onSelectSite,
  onToggleWide,
  onExecuteActions,
  onUndo,
  onOpenSettings,
}: WebAiPanelProps) {
  const enabledSites = sites.filter((s) => s.enabled);
  const currentSite =
    enabledSites.find((s) => s.id === activeSiteId) || enabledSites[0] || sites[0];

  const webviewRefs = useRef<Record<string, Electron.WebviewTag | null>>({});
  const [instruction, setInstruction] = useState('');
  const [statusTip, setStatusTip] = useState<string>('');
  const [parsedPlan, setParsedPlan] = useState<ActionPlan | null>(null);
  const [planStatus, setPlanStatus] = useState<'pending' | 'applied' | 'failed' | 'undone'>('pending');
  const [planResults, setPlanResults] = useState<ActionExecuteItemResult[] | undefined>(undefined);

  const activeWebview = currentSite ? webviewRefs.current[currentSite.id] : null;
  const appKey: OfficeAppType = context?.connected ? context.app : 'none';
  const quickPills = WEB_QUICK_PILLS[appKey] || WEB_QUICK_PILLS.none;

  const handleInjectSelectionPrompt = async (customAsk?: string) => {
    const ask = (customAsk ?? instruction).trim() || '请分析我当前选中的数据并给出优化修改建议（附带操作指令）';
    const fullPrompt = buildWebAiPrompt(ask, context);
    await window.workbenchAPI.writeClipboardText(fullPrompt);

    if (!activeWebview) {
      setStatusTip('已组装选区上下文并复制到剪贴板，请直接在网页输入框 Ctrl+V 粘贴发送。');
      return;
    }

    try {
      const res = (await activeWebview.executeJavaScript(
        INJECT_PROMPT_SCRIPT(fullPrompt),
        true
      )) as { injected?: boolean } | null;
      if (res?.injected) {
        setStatusTip('已将当前选区内容与指令填入网页输入框（并同步剪贴板），请按回车或点击发送！');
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
      setStatusTip(`从${sourceHint}未识别到可执行的表格/公式/操作指令，请确认回复中包含代码块、表格或正文。`);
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
          {enabledSites.map((site) => (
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
            title="开启豆包、Kimi、通义千问或添加自定义免费网页 AI"
          >
            + 更多网站
          </button>
        </div>

        <div style={{ display: 'flex', alignItems: 'center', gap: '3px' }}>
          <button
            type="button"
            className="icon-btn"
            onClick={() => activeWebview?.goBack()}
            title="后退"
          >
            <ArrowLeft size={13} />
          </button>
          <button
            type="button"
            className="icon-btn"
            onClick={() => activeWebview?.reload()}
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
                void handleInjectSelectionPrompt(item.prompt);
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
            placeholder="输入想让免费网页 AI 对当前选区做什么（或直接点上方快捷胶囊）"
            value={instruction}
            onChange={(e) => setInstruction(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter') {
                void handleInjectSelectionPrompt();
              }
            }}
          />
        </div>

        <div className="webai-btn-row">
          <button
            type="button"
            className="mini-btn primary"
            onClick={() => void handleInjectSelectionPrompt()}
            title="自动读取当前 Office 选区数据并填入网页输入框（同时复制剪贴板）"
          >
            <SendToBack size={12} />
            <span>1. 填入选区指令</span>
          </button>

          <button
            type="button"
            className="mini-btn"
            onClick={() => void handleExtractFromPage()}
            title="读取当前网页最后一条 AI 回复（支持表格、代码块与文字），解析出变更预览"
          >
            <Sparkles size={12} />
            <span>2. 解析网页回复</span>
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
        {enabledSites.map((site) => (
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
