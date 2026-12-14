import { useEffect, useMemo, useRef, useState } from 'react';
import { ArrowRight, RotateCcw, Send, Settings2, Square, Trash2 } from 'lucide-react';
import type { ChatMessage, ModelProfile, OfficeAction, OfficeAppType, OfficeContext } from '../types';
import { parseAiResponseToActionPlan, stripOfficeActionBlocks } from '../utils/actionParser';
import { buildApiSystemPrompt } from '../utils/promptBuilder';
import { ActionPreviewCard } from './ActionPreviewCard';

interface ApiChatPanelProps {
  context: OfficeContext | null;
  profiles: ModelProfile[];
  activeModelId: string;
  confirmBeforeApply: boolean;
  undoAvailable: number;
  onSelectModel: (id: string) => void;
  onToggleConfirmMode: (confirm: boolean) => void;
  onExecuteActions: (actions: OfficeAction[]) => Promise<{ ok: boolean; results: any[]; undoAvailable: number; error?: string }>;
  onUndo: () => Promise<void>;
  onOpenSettings: () => void;
}

const QUICK_PROMPTS: Record<OfficeAppType, Array<{ title: string; desc: string; prompt: string }>> = {
  excel: [
    {
      title: '右侧新增合计与均值公式',
      desc: '用标准 SUM / AVERAGE 动态公式写入选区右侧',
      prompt: '请根据我当前选中的表格数据，在选区右侧紧邻列自动写入每行的动态 SUM 合计公式，并在表头补上“合计”二字及千分位数字格式。',
    },
    {
      title: '低于平均值自动标红高亮',
      desc: '自动识别选区数值并标注异常低值',
      prompt: '请将当前选区数值列中低于平均值的单元格高亮标红（浅红底深红字加粗），方便快速排查薄弱项。',
    },
    {
      title: '清洗空格、统一日期并去重',
      desc: '批量清理杂乱文本与重复记录',
      prompt: '请帮我清洗当前选区的数据：去除前后和多余空格、消除换行符、统一日期格式并删除重复行。',
    },
    {
      title: '基于当前选区生成柱状图',
      desc: '在表格旁自动插入原生 Excel 图表',
      prompt: '请基于我当前选定的数据区域，在右侧空白处生成一个标题清晰的原生 Excel 柱状图。',
    },
    {
      title: '按数值列降序排列并美化表头',
      desc: '排序并添加网格边框与自动列宽',
      prompt: '请按当前选区最后一列数值从高到低排序（保留首行表头），并为选区加上细边框和自动调整列宽。',
    },
    {
      title: '将选中 Excel 数据生成一页 PPT 汇报',
      desc: '跨文档联动：把表格提炼成 PPT 要点页（需已打开 PPT）',
      prompt: '请根据我当前选中的 Excel 数据提炼关键结论与亮点，直接通过 ppt.add_slide 在 PowerPoint 中生成一页总结汇报幻灯片并附演讲备注。',
    },
    {
      title: '清除选区杂乱底色与多余格式',
      desc: '保留全部数值与公式，一键还原干净白底',
      prompt: '请使用 excel.clear_formatting 清除我当前选区的背景色、字体颜色和多余边框。',
    },
  ],
  word: [
    {
      title: '润色并精简当前选中段落',
      desc: '保持原意，提升商务表达专业度',
      prompt: '请帮我润色并精简当前选中的 Word 段落，使逻辑更清晰、语气更专业，并用替换选区操作直接写回。',
    },
    {
      title: '将选中文本整理成 Word 表格',
      desc: '提取关键维度并插入原生表格',
      prompt: '请把当前选中内容提取归纳为结构清晰的二维对比表格，并直接插入到 Word 文档中。',
    },
    {
      title: '为选中内容添加审阅批注',
      desc: '不改正文，给出专业审阅意见',
      prompt: '请审阅我选中的段落，指出逻辑或数据漏洞，并用 word.add_comment 添加一条简洁具体的审阅批注。',
    },
  ],
  ppt: [
    {
      title: '提炼优化当前幻灯片文案',
      desc: '精简为更适合演示的要点表达',
      prompt: '请把当前幻灯片正文精炼成条理清晰的演示要点（每条不超过 15 字），并直接更新到当前文本框。',
    },
    {
      title: '生成一页总结 PPT',
      desc: '在当前页后新建“标题+要点”页面',
      prompt: '请基于当前幻灯片主题，在下一页新建一页结构化的总结幻灯片，并附带演讲者备注。',
    },
    {
      title: '撰写当前页演讲稿备注',
      desc: '生成自然口语化的汇报词写入备注栏',
      prompt: '请为当前这一页幻灯片写一段约 120 字的自然流畅演讲稿，直接写入演讲者备注栏。',
    },
  ],
  none: [
    {
      title: 'Excel 选中单元格常用指令说明',
      desc: '打开 Excel 并选中任意表格区域即可直接操控',
      prompt: '请简洁介绍我可以用你来帮我做哪些 Excel、Word 和 PPT 操作？',
    },
  ],
};

export function ApiChatPanel({
  context,
  profiles,
  activeModelId,
  confirmBeforeApply,
  undoAvailable,
  onSelectModel,
  onToggleConfirmMode,
  onExecuteActions,
  onUndo,
  onOpenSettings,
}: ApiChatPanelProps) {
  const [messages, setMessages] = useState<ChatMessage[]>([]);
  const [input, setInput] = useState('');
  const [includeContext, setIncludeContext] = useState(true);
  const [streamingReqId, setStreamingReqId] = useState<string | null>(null);
  const listRef = useRef<HTMLDivElement | null>(null);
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
    const isOllama = activeProfile.baseUrl.includes('127.0.0.1') || activeProfile.baseUrl.includes('localhost');
    return !isOllama && !activeProfile.apiKey.trim();
  }, [activeProfile]);

  useEffect(() => {
    if (listRef.current) {
      listRef.current.scrollTop = listRef.current.scrollHeight;
    }
  }, [messages]);

  useEffect(() => {
    const unsubscribe = window.workbenchAPI.onChatStreamChunk((payload) => {
      const targetMsgId = activeMsgIdRef.current;
      if (!targetMsgId || payload.requestId !== streamAccRef.current.reqId) return;

      streamAccRef.current.content += payload.delta || '';
      streamAccRef.current.reasoning += payload.reasoningDelta || '';
      const fullContent = streamAccRef.current.content;
      const fullReasoning = streamAccRef.current.reasoning;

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
            reasoning: fullReasoning || undefined,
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

  const handleSend = async (customText?: string) => {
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
          error: `当前模型「${activeProfile.name}」尚未填写 API Key。请点击右上角「模型与设置」填写 Key，或切换到「DeepSeek 网页版」免费使用。`,
          timestamp: Date.now(),
        },
      ]);
      return;
    }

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

    const historyForApi = [...messages, userMsg]
      .filter((m) => !m.error && (m.content.trim() || m.role === 'user'))
      .slice(-10)
      .map((m) => ({
        role: m.role,
        content: m.content,
      }));

    const sysPrompt = buildApiSystemPrompt(includeContext ? context : null);
    const reqId = `req_${Date.now()}`;
    activeMsgIdRef.current = assistantMsgId;
    streamAccRef.current = { reqId, content: '', reasoning: '' };
    setStreamingReqId(reqId);
    if (!customText) setInput('');
    setMessages((prev) => [...prev, userMsg, assistantMsg]);

    const res = await window.workbenchAPI.startChatStream(reqId, activeProfile.id, [
      { role: 'system', content: sysPrompt },
      ...historyForApi,
    ]);
    if (!res.ok) {
      setStreamingReqId(null);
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
            title="选择当前使用的自定义 API 模型"
          >
            {profiles.map((p) => (
              <option key={p.id} value={p.id}>
                {p.name} ({p.model || '未填模型'})
              </option>
            ))}
          </select>
          <button type="button" className="mini-btn" onClick={onOpenSettings} title="管理模型与 API Key">
            <Settings2 size={12} />
            <span>配置</span>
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
            <button
              type="button"
              className="mini-btn"
              onClick={() => setMessages([])}
              title="清空当前对话"
            >
              <Trash2 size={12} />
            </button>
          )}
        </div>
      </div>

      <div className="chat-messages" ref={listRef}>
        {needsApiKey && (
          <div className="msg-error" style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: '8px' }}>
            <span>当前模型未配置 API Key：可去设置填入任意兼容接口 Key，或直接切到顶部「免费网页 AI」标签免费用 DeepSeek。</span>
            <button type="button" className="mini-btn" onClick={onOpenSettings}>
              去填写
            </button>
          </div>
        )}

        {messages.length === 0 ? (
          <div className="empty-guide">
            <div className="guide-banner">
              <h3>直接操控你选中的 Office 内容</h3>
              <p>
                {context?.connected
                  ? `已读取 ${context.app.toUpperCase()} 当前选区，点下方快捷指令或直接输入需求，默认先生成变更预览清单供你确认。`
                  : '在 Excel / Word / PowerPoint 中选中要处理的单元格或段落，工作台会自动同步选区。'}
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
                  <ArrowRight size={14} color="var(--accent)" />
                </button>
              ))}
            </div>
          </div>
        ) : (
          messages.map((msg) => {
            const displayContent = msg.actionPlan
              ? stripOfficeActionBlocks(msg.content)
              : msg.content;
            return (
              <div key={msg.id} className={`msg-item ${msg.role}`}>
                {msg.reasoning && (
                  <details className="reasoning-box">
                    <summary>思考过程</summary>
                    <div className="reasoning-body">{msg.reasoning}</div>
                  </details>
                )}

                {(displayContent || (msg.role === 'assistant' && !msg.error && !msg.actionPlan)) && (
                  <div className="msg-bubble">
                    {displayContent || (streamingReqId ? '正在思考并分析选区...' : '')}
                  </div>
                )}

                {msg.error && <div className="msg-error">{msg.error}</div>}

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
        <div className="composer-meta">
          <label style={{ display: 'inline-flex', alignItems: 'center', gap: '5px', color: 'var(--text-secondary)' }}>
            <input
              type="checkbox"
              checked={includeContext}
              onChange={(e) => setIncludeContext(e.target.checked)}
            />
            <span>自动携带当前选区</span>
          </label>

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

        <div className="composer-input-row">
          <textarea
            className="composer-textarea"
            placeholder="输入需求，例如：在右侧加一列同比增长公式，把负增长标红（Enter 发送，Shift+Enter 换行）"
            value={input}
            onChange={(e) => setInput(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter' && !e.shiftKey) {
                e.preventDefault();
                void handleSend();
              }
            }}
          />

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
