import { useEffect, useMemo, useRef, useState } from 'react';
import { ArrowRight, BookmarkPlus, Check, Copy, Download, RefreshCw, RotateCcw, Send, Settings2, Square, Trash2, X } from 'lucide-react';
import type {
  ChatMessage,
  ContextScope,
  ModelProfile,
  OfficeAction,
  OfficeAppType,
  OfficeContext,
} from '../types';
import { parseAiResponseToActionPlan, splitThinkTags, stripOfficeActionBlocks } from '../utils/actionParser';
import { buildApiSystemPrompt, serializeOfficeContext } from '../utils/promptBuilder';
import { formatRedactionSummary, redactSensitiveText } from '../utils/privacyRedactor';
import { ActionPreviewCard } from './ActionPreviewCard';
import { FormattedMessage } from './FormattedMessage';

interface ApiChatPanelProps {
  context: OfficeContext | null;
  scope: ContextScope;
  profiles: ModelProfile[];
  activeModelId: string;
  confirmBeforeApply: boolean;
  undoAvailable: number;
  redactBeforeSend: boolean;
  onToggleRedact: (next: boolean) => void;
  onChangeScope: (scope: ContextScope) => void;
  onSelectModel: (id: string) => void;
  onToggleConfirmMode: (confirm: boolean) => void;
  onExecuteActions: (actions: OfficeAction[]) => Promise<{ ok: boolean; results: any[]; undoAvailable: number; error?: string }>;
  onUndo: () => Promise<void>;
  onOpenSettings: () => void;
}

const QUICK_PROMPTS: Record<OfficeAppType, Array<{ title: string; desc: string; prompt: string }>> = {
  excel: [
    {
      title: '整表一键排版美化',
      desc: '统一字体、深色表头、斑马纹、细边框、冻结首行与自动列宽',
      prompt: '请使用 excel.format_sheet 对当前整张工作表（USED_RANGE）进行专业商务排版美化：统一微软雅黑字体、深蓝表头白字、斑马纹底色、细边框、冻结首行并自动调整列宽与筛选。',
    },
    {
      title: '设置打印排版（横向适应一页宽）',
      desc: '配置横向纸张、所有列缩放到一页、打印表头行与页码',
      prompt: '请帮我通过 excel.page_setup 配置当前工作表的打印排版：横向纸张、所有列适应一页宽、窄边距、水平居中、打印网格线、重复首行表头并添加页码。',
    },
    {
      title: '自动生成合计公式并生成柱状图',
      desc: '添加动态 SUM 合计行列，并在空白处生成原生图表',
      prompt: '请根据当前工作表数据，自动生成动态 SUM 合计公式，并在表格旁创建一个标题清晰的原生 Excel 柱状对比图。',
    },
    {
      title: '整表清洗去重并按数值排序',
      desc: '清理空格换行、统一日期、去重并降序排列',
      prompt: '请帮我清洗整张工作表的数据：去除多余空格与换行、统一日期格式、删除重复行，并按最后一列数值降序排列。',
    },
    {
      title: '低于平均值自动高亮标红',
      desc: '自动识别数值列中的薄弱项并高亮标记',
      prompt: '请将当前数据区域中低于平均值的数值单元格高亮标红加粗，方便快速定位薄弱项。',
    },
    {
      title: '跨文档提炼一页 PPT 汇报',
      desc: '把当前表格核心结论直接生成 PowerPoint 总结页',
      prompt: '请根据当前工作表数据提炼关键结论与亮点，通过 ppt.add_slide 在 PowerPoint 中生成一页结构化汇报幻灯片并附演讲备注。',
    },
  ],
  word: [
    {
      title: '全文一键智能排版（商务风）',
      desc: '统一标题层级、正文微软雅黑/行距、页边距、页码与表格美化',
      prompt: '请使用 word.auto_typeset 对整篇 Word 文档执行商务风格的一键智能排版（preset: "business"），统一标题层级、正文字体行距、页边距、添加页码并自动美化全文表格。',
    },
    {
      title: '公文/学术规范排版',
      desc: '按中文规范设置宋体/仿宋、1.5倍行距、首行缩进2字符',
      prompt: '请对整篇 Word 文档执行学术规范排版（word.auto_typeset，preset: "academic"），正文宋体小四、1.5倍行距、首行缩进2字符、两端对齐并添加页码。',
    },
    {
      title: '重构并润色整篇文档主体',
      desc: '优化全文逻辑结构、提炼小标题并直接更新文档主体',
      prompt: '请阅读整篇 Word 文档内容，帮我优化逻辑结构、提炼清晰的各级标题与精炼表达，并通过 word.replace_document 或分段更新直接优化文档主体。',
    },
    {
      title: '统一美化全文所有表格',
      desc: '自适应窗口列宽、表头底纹加粗与斑马纹样式',
      prompt: '请使用 word.format_tables 统一美化当前文档中的所有表格，启用窗口自适应列宽、深色表头与浅灰斑马纹。',
    },
    {
      title: '润色选中段落或添加审阅批注',
      desc: '针对当前选中段落进行专业表达优化',
      prompt: '请帮我润色并精简当前选中的 Word 段落，使语气更专业流畅，并用替换选区直接写回。',
    },
  ],
  ppt: [
    {
      title: '全套 PPT 一键统一排版',
      desc: '统一全部幻灯片背景色、标题/正文字体字号与行距',
      prompt: '请使用 ppt.auto_typeset 对全套 PowerPoint 演示文稿执行一键统一商务蓝排版（theme: "corporate_blue"），统一所有页面的背景、标题与正文字体字号及行距。',
    },
    {
      title: '提炼优化当前页文案结构',
      desc: '精简为适合演示的高冲击力要点并直接更新',
      prompt: '请把当前幻灯片正文精炼成条理清晰的演示要点（每条不超过 15 字），并直接更新到文本框。',
    },
    {
      title: '基于全文大纲新建总结页',
      desc: '结合整套 PPT 大纲在末尾生成结构化总结幻灯片',
      prompt: '请结合全套演示文稿的大纲内容，在末尾新建一页结构化的核心总结幻灯片，并附带约 120 字的演讲者备注。',
    },
    {
      title: '插入结构化数据对比表格',
      desc: '在当前页插入带深色表头的原生 PPT 表格',
      prompt: '请将当前幻灯片的核心对比信息整理成清晰的表格，使用 ppt.add_table 直接插入到幻灯片中。',
    },
  ],
  none: [
    {
      title: '了解全文操控与智能排版能力',
      desc: '打开任意 Excel / Word / PowerPoint 文档即可直接操控',
      prompt: '请简洁介绍你可以帮我完成哪些 Excel、Word、PowerPoint 的文件主体操控与一键排版功能？',
    },
  ],
};

const CHAT_STORAGE_KEY = 'officemate_chat_history_v1';
const CUSTOM_PROMPTS_KEY = 'officemate_custom_prompts_v1';

interface CustomPromptItem {
  id: string;
  title: string;
  prompt: string;
}

function loadSavedMessages(): ChatMessage[] {
  try {
    const raw = localStorage.getItem(CHAT_STORAGE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed.slice(-60) : [];
  } catch {
    return [];
  }
}

function loadCustomPrompts(): CustomPromptItem[] {
  try {
    const raw = localStorage.getItem(CUSTOM_PROMPTS_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed.slice(0, 20) : [];
  } catch {
    return [];
  }
}

export function ApiChatPanel({
  context,
  scope,
  profiles,
  activeModelId,
  confirmBeforeApply,
  undoAvailable,
  redactBeforeSend,
  onToggleRedact,
  onChangeScope,
  onSelectModel,
  onToggleConfirmMode,
  onExecuteActions,
  onUndo,
  onOpenSettings,
}: ApiChatPanelProps) {
  const [messages, setMessages] = useState<ChatMessage[]>(() => loadSavedMessages());
  const [customPrompts, setCustomPrompts] = useState<CustomPromptItem[]>(() => loadCustomPrompts());
  const [input, setInput] = useState('');
  const [includeContext, setIncludeContext] = useState(true);
  const [pinnedRef, setPinnedRef] = useState<{ label: string; text: string } | null>(null);
  const [privacyNotice, setPrivacyNotice] = useState('');
  const [streamingReqId, setStreamingReqId] = useState<string | null>(null);
  const [copiedId, setCopiedId] = useState<string | null>(null);
  const [exportedTip, setExportedTip] = useState(false);
  const listRef = useRef<HTMLDivElement | null>(null);
  const textareaRef = useRef<HTMLTextAreaElement | null>(null);
  const isNearBottomRef = useRef(true);
  const activeMsgIdRef = useRef<string | null>(null);
  const streamAccRef = useRef<{ reqId: string; content: string; reasoning: string }>({
    reqId: '',
    content: '',
    reasoning: '',
  });
  const confirmModeRef = useRef(confirmBeforeApply);
  const contextRef = useRef(context);

  confirmModeRef.current = confirmBeforeApply;
  contextRef.current = context;

  const activeProfile = useMemo(
    () => profiles.find((p) => p.id === activeModelId) || profiles[0],
    [profiles, activeModelId]
  );

  const needsApiKey = useMemo(() => {
    if (!activeProfile) return true;
    const isLocal =
      activeProfile.baseUrl.includes('127.0.0.1') || activeProfile.baseUrl.includes('localhost');
    return !isLocal && !activeProfile.apiKey.trim();
  }, [activeProfile]);

  useEffect(() => {
    if (listRef.current && isNearBottomRef.current) {
      listRef.current.scrollTop = listRef.current.scrollHeight;
    }
  }, [messages]);

  useEffect(() => {
    if (streamingReqId) return;
    try {
      if (messages.length === 0) {
        localStorage.removeItem(CHAT_STORAGE_KEY);
      } else {
        localStorage.setItem(CHAT_STORAGE_KEY, JSON.stringify(messages.slice(-60)));
      }
    } catch {
      // ignore quota errors
    }
  }, [messages, streamingReqId]);

  useEffect(() => {
    const el = textareaRef.current;
    if (!el) return;
    el.style.height = 'auto';
    const next = Math.min(136, Math.max(54, el.scrollHeight));
    el.style.height = `${next}px`;
  }, [input]);

  useEffect(() => {
    try {
      localStorage.setItem(CUSTOM_PROMPTS_KEY, JSON.stringify(customPrompts));
    } catch {
      // ignore quota errors
    }
  }, [customPrompts]);

  const handleExportMarkdown = async () => {
    if (messages.length === 0) return;
    const lines: string[] = [
      `# OfficeMate AI 对话记录`,
      `- 导出时间：${new Date().toLocaleString()}`,
      context?.connected ? `- 关联文档：${context.app.toUpperCase()} (${context.workbookName || context.documentName || context.presentationName || ''})` : '',
      '',
    ].filter(Boolean);
    for (const m of messages) {
      const roleLabel = m.role === 'user' ? '## 我' : '## AI 助手';
      const body = m.actionPlan ? stripOfficeActionBlocks(m.content) : m.content;
      lines.push(roleLabel, '', body || m.error || '(无正文)', '');
      if (m.actionPlan?.actions?.length) {
        lines.push(`> 附带 ${m.actionPlan.actions.length} 项 Office 操作指令（状态：${m.actionStatus || 'pending'}）`, '');
      }
    }
    const md = lines.join('\n');
    await window.workbenchAPI.writeClipboardText(md);
    const blob = new Blob([md], { type: 'text/markdown;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `officemate-chat-${new Date().toISOString().slice(0, 10)}.md`;
    a.click();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    setExportedTip(true);
    setTimeout(() => setExportedTip(false), 1800);
  };

  const handleSaveCustomPrompt = () => {
    const text = input.trim();
    if (!text) return;
    const title = text.length > 16 ? `${text.slice(0, 16)}…` : text;
    if (customPrompts.some((p) => p.prompt === text)) return;
    setCustomPrompts((prev) => [{ id: `cp_${Date.now()}`, title, prompt: text }, ...prev].slice(0, 20));
  };

  useEffect(() => {
    const unsubscribe = window.workbenchAPI.onChatStreamChunk((payload) => {
      const targetMsgId = activeMsgIdRef.current;
      if (!targetMsgId || payload.requestId !== streamAccRef.current.reqId) return;

      streamAccRef.current.content += payload.delta || '';
      streamAccRef.current.reasoning += payload.reasoningDelta || '';
      const rawContent = streamAccRef.current.content;
      const rawReasoning = streamAccRef.current.reasoning;
      const split = splitThinkTags(rawContent);
      const mergedReasoning = [rawReasoning.trim(), split.thinking].filter(Boolean).join('\n\n');
      const fullContent = split.answer;

      const parsedPlan =
        payload.done && !payload.error
          ? parseAiResponseToActionPlan(fullContent, contextRef.current?.app || 'excel', false)
          : null;

      setMessages((prev) =>
        prev.map((m) => {
          if (m.id !== targetMsgId) return m;
          return {
            ...m,
            content: fullContent,
            reasoning: mergedReasoning || undefined,
            error: payload.error,
            actionPlan: payload.done ? parsedPlan : m.actionPlan,
            actionStatus: parsedPlan ? 'pending' : m.actionStatus,
          };
        })
      );

      if (payload.done) {
        setStreamingReqId(null);
        activeMsgIdRef.current = null;
        if (parsedPlan && !confirmModeRef.current) {
          void applyMessagePlan(targetMsgId, parsedPlan.actions);
        }
      }
    });
    return unsubscribe;
  }, []);

  const applyMessagePlan = async (msgId: string, actions: OfficeAction[]) => {
    const res = await onExecuteActions(actions);
    setMessages((prev) =>
      prev.map((m) => {
        if (m.id !== msgId) return m;
        return {
          ...m,
          actionStatus: res.ok ? 'applied' : 'failed',
          actionResults: res.results,
        };
      })
    );
  };

  const handleSend = async (customText?: string, replaceErrorMsgId?: string) => {
    const text = (customText ?? input).trim();
    if (!text || streamingReqId) return;
    if (!activeProfile) {
      onOpenSettings();
      return;
    }
    if (needsApiKey) {
      setMessages((prev) => [
        ...prev,
        {
          id: `sys_${Date.now()}`,
          role: 'assistant',
          content: '',
          error: `当前模型「${activeProfile.name}」尚未填写 API Key，请前往「AI 与设置」补充 Key。`,
          timestamp: Date.now(),
        },
      ]);
      return;
    }

    const baseMessages = replaceErrorMsgId
      ? messages.filter((m, idx) => {
          if (m.id === replaceErrorMsgId) return false;
          const next = messages[idx + 1];
          if (next && next.id === replaceErrorMsgId && m.role === 'user' && m.content.trim() === text) {
            return false;
          }
          return true;
        })
      : messages;

    const userMsg: ChatMessage = {
      id: `u_${Date.now()}`,
      role: 'user',
      content: text,
      timestamp: Date.now(),
    };
    const assistantMsgId = `a_${Date.now() + 1}`;
    const assistantMsg: ChatMessage = {
      id: assistantMsgId,
      role: 'assistant',
      content: '',
      timestamp: Date.now() + 1,
    };

    const historyForApi = [...baseMessages, userMsg]
      .filter((m) => !m.error && (m.content.trim() || m.role === 'user'))
      .slice(-10)
      .map((m) => ({
        role: m.role,
        content: m.content,
      }));

    let sysPrompt = buildApiSystemPrompt(includeContext ? context : null, scope);
    if (pinnedRef?.text) {
      sysPrompt += `\n\n【用户钉选的跨文档参考资料：${pinnedRef.label}】\n${pinnedRef.text.slice(0, 6000)}`;
    }
    let outboundHistory = historyForApi;
    if (redactBeforeSend) {
      const sysRed = redactSensitiveText(sysPrompt);
      sysPrompt = sysRed.redactedText;
      let totalRed = sysRed.count;
      const merged: Record<string, number> = { ...sysRed.countsByType };
      outboundHistory = historyForApi.map((m) => {
        const r = redactSensitiveText(m.content);
        totalRed += r.count;
        for (const [k, v] of Object.entries(r.countsByType)) {
          merged[k] = (merged[k] || 0) + v;
        }
        return { ...m, content: r.redactedText };
      });
      const summary = formatRedactionSummary({ redactedText: '', count: totalRed, countsByType: merged });
      setPrivacyNotice(summary);
    } else {
      setPrivacyNotice('');
    }
    const reqId = `req_${Date.now()}`;
    activeMsgIdRef.current = assistantMsgId;
    streamAccRef.current = { reqId, content: '', reasoning: '' };
    isNearBottomRef.current = true;
    setStreamingReqId(reqId);
    if (!customText) setInput('');
    setMessages([...baseMessages, userMsg, assistantMsg]);

    const res = await window.workbenchAPI.startChatStream(reqId, activeProfile.id, [
      { role: 'system', content: sysPrompt },
      ...outboundHistory,
    ]);
    if (!res.ok) {
      setStreamingReqId(null);
      activeMsgIdRef.current = null;
      setMessages((prev) =>
        prev.map((m) => (m.id === assistantMsgId ? { ...m, error: res.error || '启动流式请求失败' } : m))
      );
    }
  };

  const handleStop = async () => {
    if (streamingReqId) {
      await window.workbenchAPI.abortChatStream(streamingReqId);
      setStreamingReqId(null);
    }
  };

  const appKey: OfficeAppType = context?.connected ? context.app : 'none';
  const suggestions = QUICK_PROMPTS[appKey] || QUICK_PROMPTS.excel;

  return (
    <div className="chat-panel">
      <div className="chat-toolbar">
        <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
          <select
            className="model-select"
            value={activeProfile?.id || ''}
            onChange={(e) => onSelectModel(e.target.value)}
            title="切换已添加的 API 模型"
          >
            {profiles.map((p) => (
              <option key={p.id} value={p.id}>
                {p.name} ({p.model || '未填模型'})
              </option>
            ))}
          </select>
          <button type="button" className="mini-btn" onClick={onOpenSettings} title="管理已添加的模型">
            <Settings2 size={12} />
            <span>管理</span>
          </button>
        </div>

        <div style={{ display: 'flex', alignItems: 'center', gap: '5px' }}>
          <button
            type="button"
            className="mini-btn"
            disabled={undoAvailable <= 0}
            onClick={onUndo}
            title="撤销上一批写入 Office 的修改"
          >
            <RotateCcw size={12} />
            <span>撤销{undoAvailable > 0 ? ` (${undoAvailable})` : ''}</span>
          </button>

          {messages.length > 0 && (
            <>
              <button
                type="button"
                className="mini-btn"
                onClick={() => void handleExportMarkdown()}
                title="导出当前对话为 Markdown 文件并同步复制剪贴板"
              >
                {exportedTip ? <Check size={12} /> : <Download size={12} />}
                <span>{exportedTip ? '已导出' : '导出'}</span>
              </button>
              <button
                type="button"
                className="mini-btn"
                onClick={() => setMessages([])}
                title="清空当前对话（含本地历史）"
              >
                <Trash2 size={12} />
              </button>
            </>
          )}
        </div>
      </div>

      <div
        className="chat-messages"
        ref={listRef}
        onScroll={(e) => {
          const el = e.currentTarget;
          isNearBottomRef.current = el.scrollHeight - el.scrollTop - el.clientHeight < 96;
        }}
      >
        {needsApiKey && activeProfile && (
          <div className="msg-error" style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: '8px' }}>
            <span>当前模型「{activeProfile.name}」未配置 API Key，请前往设置填写。</span>
            <button type="button" className="mini-btn" onClick={onOpenSettings}>
              去填写
            </button>
          </div>
        )}

        {messages.length === 0 ? (
          <div className="empty-guide">
            <div className="guide-banner">
              <h3>全文主体操控与智能排版</h3>
              <p>
                {context?.connected
                  ? `已连接 ${context.app.toUpperCase()}（当前模式：${scope === 'document' ? '整个文档主体' : '仅当前选区'}），可直接下达内容编辑、公式图表或全文排版指令。`
                  : '打开任意 Excel / Word / PowerPoint 文档，工作台会自动同步文档主体与选区。'}
              </p>
            </div>

            <div className="quick-grid">
              {suggestions.map((item, idx) => (
                <button
                  key={idx}
                  type="button"
                  className="quick-chip"
                  onClick={() => void handleSend(item.prompt)}
                >
                  <div>
                    <div className="quick-chip-title">{item.title}</div>
                    <div className="quick-chip-desc">{item.desc}</div>
                  </div>
                  <ArrowRight size={14} color="var(--accent)" style={{ flexShrink: 0 }} />
                </button>
              ))}
            </div>
          </div>
        ) : (
          messages.map((msg) => {
            const splitMsg = msg.role === 'assistant' ? splitThinkTags(msg.content) : { thinking: '', answer: msg.content };
            const effectiveReasoning =
              msg.reasoning || splitMsg.thinking || undefined;
            const displayContent = msg.actionPlan
              ? stripOfficeActionBlocks(splitMsg.answer)
              : splitMsg.answer;
            return (
              <div key={msg.id} className={`msg-item ${msg.role}`}>
                {effectiveReasoning && (
                  <details className="reasoning-box">
                    <summary>思考过程</summary>
                    <div className="reasoning-body">{effectiveReasoning}</div>
                  </details>
                )}

                {(displayContent || (msg.role === 'assistant' && !msg.error && !msg.actionPlan)) && (
                  <div className="msg-bubble">
                    {msg.role === 'assistant' && displayContent ? (
                      <FormattedMessage text={displayContent} />
                    ) : (
                      displayContent || (streamingReqId ? '正在分析文档内容与排版结构...' : '')
                    )}
                    {msg.role === 'assistant' && displayContent && !streamingReqId && (
                      <div className="msg-footer-actions">
                        <button
                          type="button"
                          className="msg-mini-action"
                          onClick={() => {
                            void window.workbenchAPI.writeClipboardText(displayContent);
                            setCopiedId(msg.id);
                            setTimeout(() => setCopiedId((prev) => (prev === msg.id ? null : prev)), 1800);
                          }}
                        >
                          {copiedId === msg.id ? <Check size={11} /> : <Copy size={11} />}
                          <span>{copiedId === msg.id ? '已复制' : '复制'}</span>
                        </button>
                      </div>
                    )}
                  </div>
                )}

                {msg.error && (
                  <div className="msg-error" style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: '8px' }}>
                    <span>{msg.error}</span>
                    {!streamingReqId && (
                      <button
                        type="button"
                        className="mini-btn"
                        onClick={() => {
                          const msgIdx = messages.findIndex((m) => m.id === msg.id);
                          const prevUser = msgIdx > 0 ? [...messages.slice(0, msgIdx)].reverse().find((m) => m.role === 'user') : undefined;
                          const lastUser = prevUser || [...messages].reverse().find((m) => m.role === 'user');
                          if (lastUser) void handleSend(lastUser.content, msg.id);
                        }}
                      >
                        <RefreshCw size={11} />
                        <span>重试</span>
                      </button>
                    )}
                  </div>
                )}

                {msg.actionPlan && (
                  <ActionPreviewCard
                    plan={msg.actionPlan}
                    status={msg.actionStatus}
                    results={msg.actionResults}
                    undoAvailable={undoAvailable}
                    onApply={(acts) => applyMessagePlan(msg.id, acts)}
                    onUndo={async () => {
                      await onUndo();
                      setMessages((prev) =>
                        prev.map((m) => (m.id === msg.id ? { ...m, actionStatus: 'undone' } : m))
                      );
                    }}
                  />
                )}
              </div>
            );
          })
        )}
      </div>

      <div className="composer">
        {customPrompts.length > 0 && (
          <div className="custom-prompt-strip">
            {customPrompts.map((cp) => (
              <span key={cp.id} className="custom-prompt-chip">
                <button
                  type="button"
                  className="custom-prompt-fire"
                  title={cp.prompt}
                  onClick={() => void handleSend(cp.prompt)}
                >
                  {cp.title}
                </button>
                <button
                  type="button"
                  className="custom-prompt-del"
                  title="删除收藏指令"
                  onClick={() => setCustomPrompts((prev) => prev.filter((x) => x.id !== cp.id))}
                >
                  <X size={10} />
                </button>
              </span>
            ))}
          </div>
        )}
        <div className="composer-meta">
          <div style={{ display: 'inline-flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
            <label style={{ display: 'inline-flex', alignItems: 'center', gap: '4px', color: 'var(--text-secondary)', cursor: 'pointer' }}>
              <input
                type="checkbox"
                checked={includeContext}
                onChange={(e) => setIncludeContext(e.target.checked)}
              />
              <span>携带文档</span>
            </label>

            <label
              style={{ display: 'inline-flex', alignItems: 'center', gap: '4px', color: 'var(--text-secondary)', cursor: 'pointer' }}
              title="发送给云端 API 前在本地自动脱敏手机号、身份证号、银行卡号与邮箱"
            >
              <input
                type="checkbox"
                checked={redactBeforeSend}
                onChange={(e) => onToggleRedact(e.target.checked)}
              />
              <span>发送前脱敏</span>
            </label>

            {context?.connected && (
              <button
                type="button"
                className="mini-btn"
                title="把当前文档钉选为跨文档参考，再切换到另一份 Word/Excel/PPT 即可引用写入"
                onClick={() => {
                  const label = context.workbookName || context.documentName || context.presentationName || context.app.toUpperCase();
                  const snippet = serializeOfficeContext(context, scope);
                  setPinnedRef({ label, text: snippet.slice(0, 6000) });
                  setPrivacyNotice(`已钉选「${label}」为跨文档参考，切换到其他文档即可联动引用。`);
                }}
              >
                <span>{pinnedRef ? '更新参考' : '钉选参考'}</span>
              </button>
            )}

            {pinnedRef && (
              <button
                type="button"
                className="mini-btn"
                title={`点击取消跨文档参考：${pinnedRef.label}`}
                onClick={() => setPinnedRef(null)}
              >
                <span>已钉选: {pinnedRef.label.slice(0, 10)} ×</span>
              </button>
            )}

            {includeContext && (
              <div className="safety-toggle" title="切换发送给 AI 的文档范围">
                <button
                  type="button"
                  className={`safety-opt ${scope === 'document' ? 'active' : ''}`}
                  onClick={() => onChangeScope('document')}
                >
                  整个文档
                </button>
                <button
                  type="button"
                  className={`safety-opt ${scope === 'selection' ? 'active' : ''}`}
                  onClick={() => onChangeScope('selection')}
                >
                  仅选区
                </button>
              </div>
            )}
          </div>

          <div className="safety-toggle" title="切换 AI 生成操作后的写入方式">
            <button
              type="button"
              className={`safety-opt ${confirmBeforeApply ? 'active' : ''}`}
              onClick={() => onToggleConfirmMode(true)}
            >
              先预览确认
            </button>
            <button
              type="button"
              className={`safety-opt ${!confirmBeforeApply ? 'active' : ''}`}
              onClick={() => onToggleConfirmMode(false)}
            >
              全自动写入
            </button>
          </div>
        </div>

        {privacyNotice && (
          <div style={{ fontSize: '11px', color: 'var(--accent)', marginBottom: '4px' }}>{privacyNotice}</div>
        )}
        <div className="composer-input-row">
          <textarea
            ref={textareaRef}
            className="composer-textarea"
            placeholder="输入需求，例如：帮我把整篇文档按商务风格排版并加页码，或对整张表美化并设置横向打印（Enter 发送）"
            value={input}
            onChange={(e) => setInput(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter' && !e.shiftKey) {
                e.preventDefault();
                void handleSend();
              }
            }}
          />

          {!streamingReqId && input.trim() && (
            <button
              type="button"
              className="mini-btn"
              style={{ alignSelf: 'flex-end', height: '34px' }}
              onClick={handleSaveCustomPrompt}
              title="将当前输入框内容收藏为常用快捷指令"
            >
              <BookmarkPlus size={14} />
            </button>
          )}

          {streamingReqId ? (
            <button type="button" className="send-btn stop" onClick={handleStop}>
              <Square size={14} />
              <span>停止</span>
            </button>
          ) : (
            <button
              type="button"
              className="send-btn"
              disabled={!input.trim()}
              onClick={() => void handleSend()}
            >
              <Send size={14} />
              <span>发送</span>
            </button>
          )}
        </div>
      </div>
    </div>
  );
}
