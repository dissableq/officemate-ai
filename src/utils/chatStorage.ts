import type { ChatMessage, ChatSession } from '../types';

const SESSIONS_KEY = 'officemate_chat_sessions_v2';
const LEGACY_CHAT_KEY = 'officemate_chat_history_v1';
const MAX_SESSIONS = 25;
const MAX_MESSAGES_PER_SESSION = 60;

export function createEmptySession(docKey?: string, docLabel?: string): ChatSession {
  return {
    id: `sess_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
    title: docLabel ? `${docLabel.slice(0, 18)}` : '新对话',
    docKey,
    docLabel,
    updatedAt: Date.now(),
    messages: [],
  };
}

export function loadChatSessions(): ChatSession[] {
  try {
    const raw = localStorage.getItem(SESSIONS_KEY);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed) && parsed.length > 0) {
        return parsed.slice(0, MAX_SESSIONS).map((s) => ({
          id: String(s.id || `sess_${Date.now()}`),
          title: String(s.title || '新对话'),
          docKey: typeof s.docKey === 'string' ? s.docKey : undefined,
          docLabel: typeof s.docLabel === 'string' ? s.docLabel : undefined,
          updatedAt: typeof s.updatedAt === 'number' ? s.updatedAt : Date.now(),
          messages: Array.isArray(s.messages) ? (s.messages as ChatMessage[]).slice(-MAX_MESSAGES_PER_SESSION) : [],
        }));
      }
    }

    // Seamless one-time migration from legacy single-array history
    const legacyRaw = localStorage.getItem(LEGACY_CHAT_KEY);
    if (legacyRaw) {
      const legacyMsgs = JSON.parse(legacyRaw);
      if (Array.isArray(legacyMsgs) && legacyMsgs.length > 0) {
        const migrated: ChatSession = {
          id: `sess_migrated_${Date.now()}`,
          title: '历史对话（已迁移）',
          updatedAt: Date.now(),
          messages: legacyMsgs.slice(-MAX_MESSAGES_PER_SESSION),
        };
        saveChatSessions([migrated]);
        localStorage.removeItem(LEGACY_CHAT_KEY);
        return [migrated];
      }
    }
  } catch {
    // ignore storage read error
  }
  return [createEmptySession()];
}

export function saveChatSessions(sessions: ChatSession[]): void {
  const trimmed = sessions
    .slice(0, MAX_SESSIONS)
    .map((s) => ({ ...s, messages: s.messages.slice(-MAX_MESSAGES_PER_SESSION) }));
  try {
    localStorage.setItem(SESSIONS_KEY, JSON.stringify(trimmed));
  } catch {
    // Retry with fewer messages if localStorage quota exceeded
    try {
      const compact = trimmed.slice(0, 8).map((s) => ({ ...s, messages: s.messages.slice(-20) }));
      localStorage.setItem(SESSIONS_KEY, JSON.stringify(compact));
    } catch {
      // give up gracefully
    }
  }
}

export function deriveSessionTitle(messages: ChatMessage[], fallbackLabel?: string): string {
  const firstUser = messages.find((m) => m.role === 'user' && m.content.trim());
  if (firstUser) {
    const clean = firstUser.content.trim().replace(/\s+/g, ' ');
    return clean.length > 18 ? `${clean.slice(0, 18)}…` : clean;
  }
  return fallbackLabel ? fallbackLabel.slice(0, 18) : '新对话';
}
