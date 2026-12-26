import { useEffect, useMemo, useRef, useState } from 'react';
import {
  ArrowRight,
  BookmarkPlus,
  Check,
  Copy,
  Download,
  MessageSquarePlus,
  Pencil,
  RefreshCw,
  RotateCcw,
  Send,
  Settings2,
  Square,
  Trash2,
  X,
} from 'lucide-react';
import { QUICK_PROMPTS } from '../config/actionsCatalog';
import type {
  ActionExecuteItemResult,
  ChatMessage,
  ChatSession,
  ContextScope,
  ModelProfile,
  OfficeAction,
  OfficeAppType,
  OfficeContext,
} from '../types';
import { parseAiResponseToActionPlan, splitThinkTags, stripOfficeActionBlocks } from '../utils/actionParser';
import { createEmptySession, deriveSessionTitle, loadChatSessions, saveChatSessions } from '../utils/chatStorage';
import { formatRedactionSummary, redactSensitiveText } from '../utils/privacyRedactor';
import { buildApiSystemPrompt, serializeOfficeContext } from '../utils/promptBuilder';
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
  onExecuteActions: (actions: OfficeAction[]) => Promise<{ ok: boolean; results: ActionExecuteItemResult[]; undoAvailable: number; error?: string }>;
  onUndo: () => Promise<void>;
  onOpenSettings: () => void;
}

const CUSTOM_PROMPTS_KEY = 'officemate_custom_prompts_v1';

interface CustomPromptItem {
  id: string;
  title: string;
  prompt: string;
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
  const [sessions, setSessions] = useState<ChatSession[]>(() => loadChatSessions());
  const [activeSessionId, setActiveSessionId] = useState<string>(() => sessions[0]?.id || '');
  const [customPrompts, setCustomPrompts] = useState<CustomPromptItem[]>(() => loadCustomPrompts());
  const [input, setInput] = useState('');
  const [includeContext, setIncludeContext] = useState(true);
  const [pinnedRef, setPinnedRef] = useState<{ label: string; text: string } | null>(null);
  const [privacyNotice, setPrivacyNotice] = useState('');
  const [streamingReqId, setStreamingReqId] = useState<string | null>(null);
  const [copiedId, setCopiedId] = useState<string | null>(null);
  const [exportedTip, setExportedTip] = useState(false);
  const [lastAppliedMsgId, setLastAppliedMsgId] = useState<string | null>(null);

  const listRef = useRef<HTMLDivElement | null>(null);
  const textareaRef = useRef<HTMLTextAreaElement | null>(null);
  const isNearBottomRef = useRef(true);
  const activeStreamMetaRef = useRef<{ sessionId: string; msgId: string; reqId: string; content: string; reasoning: string }>({
    sessionId: '',
    msgId: '',
    reqId: '',
    content: '',
    reasoning: '',
  });
  const confirmModeRef = useRef(confirmBeforeApply);
  const contextRef = useRef(context);

  confirmModeRef.current = confirmBeforeApply;
  contextRef.current = context;

  const activeSession = useMemo(
    () => sessions.find((s) => s.id === activeSessionId) || sessions[0],
    [sessions, activeSessionId]
  );
  const messages = activeSession?.messages || [];

  const activeProfile = useMemo(
    () => profiles.find((p) => p.id === activeModelId) || profiles[0],
    [profiles, activeModelId]
  );

  const needsApiKey = useMemo(() => {
    if (!activeProfile) return true;
    const isLocal = activeProfile.baseUrl.includes('127.0.0.1') || activeProfile.baseUrl.includes('localhost');
    return !isLocal && !activeProfile.apiKey.trim();
  }, [activeProfile]);

  const updateSessionMessages = (sessionId: string, updater: (prev: ChatMessage[]) => ChatMessage[]) => {
    setSessions((prev) =>
      prev.map((s) => {
        if (s.id !== sessionId) return s;
        const nextMsgs = updater(s.messages);
        return {
          ...s,
          title: deriveSessionTitle(nextMsgs, s.docLabel),
          updatedAt: Date.now(),
          messages: nextMsgs,
        };
      })
    );
  };

  useEffect(() => {
    if (listRef.current && isNearBottomRef.current) {
      listRef.current.scrollTop = listRef.current.scrollHeight;
    }
  }, [messages, activeSession?.id]);

  useEffect(() => {
    if (streamingReqId) return;
    saveChatSessions(sessions);
  }, [sessions, streamingReqId]);

  useEffect(() => {
    const el = textareaRef.current;
    if (!el) return;
    el.style.height = 'auto';
    el.style.height = `${Math.min(136, Math.max(54, el.scrollHeight))}px`;
  }, [input]);

  useEffect(() => {
    try {
      localStorage.setItem(CUSTOM_PROMPTS_KEY, JSON.stringify(customPrompts));
    } catch {
      // ignore quota errors
    }
  }, [customPrompts]);

  const applyMessagePlan = async (sessionId: string, msgId: string, actions: OfficeAction[]) => {
    const res = await onExecuteActions(actions);
    if (res.ok) setLastAppliedMsgId(msgId);
    updateSessionMessages(sessionId, (prev) =>
      prev.map((m) =>
        m.id === msgId
          ? {
              ...m,
              actionStatus: res.ok ? 'applied' : 'failed',
              actionResults: res.results,
            }
          : m
      )
    );
  };

  useEffect(() => {
    const unsubscribe = window.workbenchAPI.onChatStreamChunk((payload) => {
      const meta = activeStreamMetaRef.current;
      if (!meta.msgId || payload.requestId !== meta.reqId) return;

      meta.content += payload.delta || '';
      meta.reasoning += payload.reasoningDelta || '';
      const split = splitThinkTags(meta.content);
      const mergedReasoning = [meta.reasoning.trim(), split.thinking].filter(Boolean).join('\n\n');
      const fullContent = split.answer;

      const parsedPlan =
        payload.done && !payload.error
          ? parseAiResponseToActionPlan(fullContent, contextRef.current?.app || 'excel', false)
          : null;

      updateSessionMessages(meta.sessionId, (prev) =>
        prev.map((m) =>
          m.id === meta.msgId
            ? {
                ...m,
                content: fullContent,
                reasoning: mergedReasoning || undefined,
                error: payload.error,
                actionPlan: payload.done ? parsedPlan : m.actionPlan,
                actionStatus: parsedPlan ? 'pending' : m.actionStatus,
              }
            : m
        )
      );

      if (payload.done) {
        const finishedSessionId = meta.sessionId;
        const finishedMsgId = meta.msgId;
        setStreamingReqId(null);
        activeStreamMetaRef.current = { sessionId: '', msgId: '', reqId: '', content: '', reasoning: '' };
        if (parsedPlan && !confirmModeRef.current) {
          void applyMessagePlan(finishedSessionId, finishedMsgId, parsedPlan.actions);
        }
      }
    });
    return unsubscribe;
  }, []);

  const handleNewSession = () => {
    if (streamingReqId) return;
    const docLabel = context?.connected
      ? context.workbookName || context.documentName || context.presentationName || context.app.toUpperCase()
      : undefined;
    const next = createEmptySession(context?.connected ? context.app : undefined, docLabel);
    setSessions((prev) => [next, ...prev].slice(0, 25));
    setActiveSessionId(next.id);
    setLastAppliedMsgId(null);
  };

  const handleDeleteCurrentSession = () => {
    if (streamingReqId || !activeSession) return;
    const remaining = sessions.filter((s) => s.id !== activeSession.id);
    if (remaining.length === 0) {
      const fresh = createEmptySession();
      setSessions([fresh]);
      setActiveSessionId(fresh.id);
    } else {
      setSessions(remaining);
      setActiveSessionId(remaining[0].id);
    }
    setLastAppliedMsgId(null);
  };

  const handleExportMarkdown = async () => {
    if (messages.length === 0) return;
    const lines: string[] = [
      `# OfficeMate AI 对话记录（${activeSession?.title || '未命名会话'}）`,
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

  const handleSend = async (customText?: string, replaceFromMsgId?: string) => {
    const text = (customText ?? input).trim();
    if (!text || streamingReqId || !activeSession) return;
    if (!activeProfile) {
      onOpenSettings();
      return;
    }
    if (needsApiKey) {
      updateSessionMessages(activeSession.id, (prev) => [
        ...prev,
        {
          id: `sys_${Date.now()}`,
          role: 'assistant',
          content: '',
          error: `当前模型「${activeProfile.name}」尚未填写 API Key，请前往「账号与设置」补充 Key。`,
          timestamp: Date.now(),
        },
      ]);
      return;
    }

    let baseMessages = messages;
    if (replaceFromMsgId) {
      const idx = messages.findIndex((m) => m.id === replaceFromMsgId);
      if (idx >= 0) {
        const target = messages[idx];
        if (target.role === 'assistant' && idx > 0 && messages[idx - 1].role === 'user') {
          baseMessages = messages.slice(0, idx - 1);
        } else {
          baseMessages = messages.slice(0, idx);
        }
      }
    }

    const userMsg: ChatMessage = { id: `u_${Date.now()}`, role: 'user', content: text, timestamp: Date.now() };
    const assistantMsgId = `a_${Date.now() + 1}`;
    const assistantMsg: ChatMessage = { id: assistantMsgId, role: 'assistant', content: '', timestamp: Date.now() + 1 };

    const historyForApi = [...baseMessages, userMsg]
      .filter((m) => !m.error && (m.content.trim() || m.role === 'user'))
      .slice(-10)
      .map((m) => ({ role: m.role, content: m.content }));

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
        for (const [k, v] of Object.entries(r.countsByType)) merged[k] = (merged[k] || 0) + v;
        return { ...m, content: r.redactedText };
      });
      setPrivacyNotice(formatRedactionSummary({ redactedText: '', count: totalRed, countsByType: merged }));
    } else {
      setPrivacyNotice('');
    }

    const reqId = `req_${Date.now()}`;
    activeStreamMetaRef.current = { sessionId: activeSession.id, msgId: assistantMsgId, reqId, content: '', reasoning: '' };
    isNearBottomRef.current = true;
    setStreamingReqId(reqId);
    if (!customText) setInput('');
    updateSessionMessages(activeSession.id, () => [...baseMessages, userMsg, assistantMsg]);

    const res = await window.workbenchAPI.startChatStream(reqId, activeProfile.id, [
      { role: 'system', content: sysPrompt },
      ...outboundHistory,
    ]);
    if (!res.ok) {
      setStreamingReqId(null);
      activeStreamMetaRef.current = { sessionId: '', msgId: '', reqId: '', content: '', reasoning: '' };
      updateSessionMessages(activeSession.id, (prev) =>
        prev.map((m) => (m.id === assistantMsgId ? { ...m, error: res.error || '启动流式请求失败' } : m))
      );
    }
  };

  const handleStop = async () => {
    if (streamingReqId) {
      await window.workbenchAPI.abortChatStream(streamingReqId);
      setStreamingReqId(null);
      activeStreamMetaRef.current = { sessionId: '', msgId: '', reqId: '', content: '', reasoning: '' };
    }
  };

  const appKey: OfficeAppType = context?.connected ? context.app : 'none';
  const suggestions = QUICK_PROMPTS[appKey] || QUICK_PROMPTS.excel;

  return (
    <div className="chat-panel">
      <div className="chat-toolbar">
        <div style={{ display: 'flex', alignItems: 'center', gap: '5px', minWidth: 0 }}>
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
          <button type="button" className="mini-btn" disabled={undoAvailable <= 0} onClick={onUndo} title="撤销上一批写入 Office 的修改">
            <RotateCcw size={12} />
            <span>撤销{undoAvailable > 0 ? ` (${undoAvailable})` : ''}</span>
          </button>

          {messages.length > 0 && (
            <button type="button" className="mini-btn" onClick={() => void handleExportMarkdown()} title="导出当前对话为 Markdown 并复制剪贴板">
              {exportedTip ? <Check size={12} /> : <Download size={12} />}
              <span>{exportedTip ? '已导出' : '导出'}</span>
            </button>
          )}
        </div>
      </div>

      <div className="chat-session-row">
        <select
          className="session-select"
          value={activeSession?.id || ''}
          onChange={(e) => {
            if (!streamingReqId) setActiveSessionId(e.target.value);
          }}
          title="切换历史对话会话"
        >
          {sessions.map((s) => (
            <option key={s.id} value={s.id}>
              {s.title} ({s.messages.length}条)
            </option>
          ))}
        </select>
        <button type="button" className="mini-btn" disabled={Boolean(streamingReqId)} onClick={handleNewSession} title="新建空白对话">
          <MessageSquarePlus size={12} />
          <span>新建</span>
        </button>
        <button type="button" className="mini-btn" disabled={Boolean(streamingReqId)} onClick={handleDeleteCurrentSession} title="删除当前对话">
          <Trash2 size={12} />
        </button>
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
                <button key={idx} type="button" className="quick-chip" onClick={() => void handleSend(item.prompt)}>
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
          messages.map((msg, msgIdx) => {
            const splitMsg = msg.role === 'assistant' ? splitThinkTags(msg.content) : { thinking: '', answer: msg.content };
            const effectiveReasoning = msg.reasoning || splitMsg.thinking || undefined;
            const displayContent = msg.actionPlan ? stripOfficeActionBlocks(splitMsg.answer) : splitMsg.answer;
            const prevUserMsg = msg.role === 'assistant' && msgIdx > 0 ? messages[msgIdx - 1] : null;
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
                        {prevUserMsg?.role === 'user' && (
                          <button
                            type="button"
                            className="msg-mini-action"
                            onClick={() => void handleSend(prevUserMsg.content, msg.id)}
                            title="重新生成此回答"
                          >
                            <RefreshCw size={11} />
                            <span>重新生成</span>
                          </button>
                        )}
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

                {msg.role === 'user' && !streamingReqId && (
                  <div className="msg-user-actions">
                    <button
                      type="button"
                      className="msg-mini-action"
                      onClick={() => setInput(msg.content)}
                      title="填入输入框编辑重发"
                    >
                      <Pencil size={11} />
                      <span>编辑重发</span>
                    </button>
                  </div>
                )}

                {msg.error && (
                  <div className="msg-error" style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: '8px' }}>
                    <span>{msg.error}</span>
                    {!streamingReqId && prevUserMsg?.role === 'user' && (
                      <button type="button" className="mini-btn" onClick={() => void handleSend(prevUserMsg.content, msg.id)}>
                        <RefreshCw size={11} />
                        <span>重试</span>
                      </button>
                    )}
                  </div>
                )}

                {msg.actionPlan && activeSession && (
                  <ActionPreviewCard
                    plan={msg.actionPlan}
                    status={msg.actionStatus}
                    results={msg.actionResults}
                    undoAvailable={undoAvailable}
                    canUndo={lastAppliedMsgId === msg.id}
                    onApply={(acts) => applyMessagePlan(activeSession.id, msg.id, acts)}
                    onUndo={async () => {
                      await onUndo();
                      setLastAppliedMsgId(null);
                      updateSessionMessages(activeSession.id, (prev) =>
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
                <button type="button" className="custom-prompt-fire" title={cp.prompt} onClick={() => void handleSend(cp.prompt)}>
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
              <input type="checkbox" checked={includeContext} onChange={(e) => setIncludeContext(e.target.checked)} />
              <span>携带文档</span>
            </label>

            <label
              style={{ display: 'inline-flex', alignItems: 'center', gap: '4px', color: 'var(--text-secondary)', cursor: 'pointer' }}
              title="发送给云端 API 前在本地自动脱敏手机号、身份证号、银行卡号与邮箱"
            >
              <input type="checkbox" checked={redactBeforeSend} onChange={(e) => onToggleRedact(e.target.checked)} />
              <span>脱敏</span>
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
              <button type="button" className="mini-btn" title={`点击取消跨文档参考：${pinnedRef.label}`} onClick={() => setPinnedRef(null)}>
                <span>参考: {pinnedRef.label.slice(0, 9)} ×</span>
              </button>
            )}

            {includeContext && (
              <div className="safety-toggle" title="切换发送给 AI 的文档范围">
                <button type="button" className={`safety-opt ${scope === 'document' ? 'active' : ''}`} onClick={() => onChangeScope('document')}>
                  整个文档
                </button>
                <button type="button" className={`safety-opt ${scope === 'selection' ? 'active' : ''}`} onClick={() => onChangeScope('selection')}>
                  仅选区
                </button>
              </div>
            )}
          </div>

          <div className="safety-toggle" title="切换 AI 生成操作后的写入方式">
            <button type="button" className={`safety-opt ${confirmBeforeApply ? 'active' : ''}`} onClick={() => onToggleConfirmMode(true)}>
              先预览确认
            </button>
            <button type="button" className={`safety-opt ${!confirmBeforeApply ? 'active' : ''}`} onClick={() => onToggleConfirmMode(false)}>
              全自动写入
            </button>
          </div>
        </div>

        {privacyNotice && <div style={{ fontSize: '11px', color: 'var(--accent)' }}>{privacyNotice}</div>}

        <div className="composer-input-row">
          <textarea
            ref={textareaRef}
            className="composer-textarea"
            placeholder="输入需求，例如：把整篇文档按商务风排版并加页码（Enter 发送，Shift+Enter 换行）"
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
              style={{ alignSelf: 'flex-end', height: '38px' }}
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
            <button type="button" className="send-btn" disabled={!input.trim()} onClick={() => void handleSend()}>
              <Send size={14} />
              <span>发送</span>
            </button>
          )}
        </div>
      </div>
    </div>
  );
}
