import type { ModelProfile } from '../src/types';

function cleanBaseUrl(rawUrl: string): string {
  return (rawUrl || '').trim().replace(/\/+$/, '');
}

function cleanAnthropicBaseUrl(rawUrl: string): string {
  return cleanBaseUrl(rawUrl).replace(/\/v1$/i, '');
}

export function isFixedTempReasoningModel(model: string): boolean {
  const m = (model || '').trim().toLowerCase();
  return (
    /^(o1|o3|o4|gpt-5)([-._]|$)/.test(m) ||
    m.includes('/o1') ||
    m.includes('/o3') ||
    m.includes('/o4') ||
    m.includes('/gpt-5') ||
    m.includes('deepseek-reasoner')
  );
}

function mergeCustomHeaders(base: Record<string, string>, custom?: Record<string, string>): Record<string, string> {
  if (!custom || typeof custom !== 'object') return base;
  const merged = { ...base };
  for (const [k, v] of Object.entries(custom)) {
    if (k.trim() && typeof v === 'string') {
      merged[k.trim()] = v;
    }
  }
  return merged;
}

function buildEndpointCandidates(baseUrl: string, suffix: string): string[] {
  const clean = cleanBaseUrl(baseUrl);
  if (!clean) return [];
  const primary = `${clean}${suffix}`;
  try {
    const parsed = new URL(clean);
    if (parsed.pathname === '' || parsed.pathname === '/') {
      return [primary, `${clean}/v1${suffix}`];
    }
  } catch {
    // ignore malformed URL here; fetch will report clear error
  }
  return [primary];
}

function formatHttpError(status: number, bodyText: string): string {
  let detail = bodyText;
  try {
    const parsed = JSON.parse(bodyText);
    detail = parsed?.error?.message || parsed?.message || bodyText;
  } catch {
    // keep raw text
  }
  if (status === 401 || status === 403) {
    return `鉴权失败 (${status})：请检查 API Key 是否正确或已过期。详情：${detail.slice(0, 180)}`;
  }
  if (status === 404) {
    return `接口或模型不存在 (404)：请检查 Base URL 与模型名称。详情：${detail.slice(0, 180)}`;
  }
  if (status === 429) {
    return `请求限流或账户余额不足 (429)：${detail.slice(0, 180)}`;
  }
  return `请求失败 (HTTP ${status})：${detail.slice(0, 220)}`;
}

const ANTHROPIC_DEFAULT_MODELS = [
  'claude-sonnet-4-20250514',
  'claude-opus-4-20250514',
  'claude-3-7-sonnet-latest',
  'claude-3-5-haiku-latest',
];

export async function fetchModels(profile: ModelProfile): Promise<{ ok: boolean; models: string[]; error?: string }> {
  const baseUrl = cleanBaseUrl(profile.baseUrl);
  if (!baseUrl) {
    return { ok: false, models: [], error: '请先填写 API Base URL。' };
  }

  if (profile.provider === 'anthropic') {
    const url = `${cleanAnthropicBaseUrl(baseUrl)}/v1/models`;
    try {
      const resp = await fetch(url, {
        method: 'GET',
        headers: mergeCustomHeaders(
          {
            'x-api-key': profile.apiKey || '',
            'anthropic-version': '2023-06-01',
          },
          profile.customHeaders
        ),
        signal: AbortSignal.timeout(12000),
      });
      if (resp.ok) {
        const json = (await resp.json()) as { data?: Array<{ id?: string }> };
        const ids = (json.data || []).map((m) => m.id).filter((x): x is string => Boolean(x));
        if (ids.length > 0) {
          return { ok: true, models: ids };
        }
        return { ok: true, models: ANTHROPIC_DEFAULT_MODELS };
      }
      // Only fall back to curated list when relay endpoint does not expose /v1/models
      if (resp.status === 404 || resp.status === 405 || resp.status === 501) {
        return { ok: true, models: ANTHROPIC_DEFAULT_MODELS };
      }
      return { ok: false, models: [], error: formatHttpError(resp.status, await resp.text()) };
    } catch (err) {
      return {
        ok: false,
        models: [],
        error: `拉取 Anthropic 模型列表失败：${err instanceof Error ? err.message : String(err)}`,
      };
    }
  }

  const candidates = buildEndpointCandidates(baseUrl, '/models');
  let lastError = '未能从服务器获取模型列表。';
  for (const url of candidates) {
    try {
      const baseHeaders: Record<string, string> = {};
      if (profile.apiKey) {
        baseHeaders.Authorization = `Bearer ${profile.apiKey}`;
      }
      const resp = await fetch(url, {
        method: 'GET',
        headers: mergeCustomHeaders(baseHeaders, profile.customHeaders),
        signal: AbortSignal.timeout(15000),
      });
      if (!resp.ok) {
        const txt = await resp.text();
        lastError = formatHttpError(resp.status, txt);
        if (resp.status === 404) continue;
        return { ok: false, models: [], error: lastError };
      }
      const json = (await resp.json()) as { data?: Array<{ id?: string }>; models?: Array<{ name?: string; id?: string }> };
      const rawList = Array.isArray(json.data)
        ? json.data.map((m) => m.id)
        : Array.isArray(json.models)
          ? json.models.map((m) => m.id || m.name)
          : [];
      const unique = Array.from(new Set(rawList.filter((x): x is string => Boolean(x)))).sort();
      if (unique.length === 0) {
        return { ok: false, models: [], error: '接口返回成功，但模型列表为空，请手动输入模型名。' };
      }
      return { ok: true, models: unique };
    } catch (err) {
      lastError = err instanceof Error ? err.message : String(err);
    }
  }
  return { ok: false, models: [], error: lastError };
}

export async function testModelConnection(
  profile: ModelProfile
): Promise<{ ok: boolean; latencyMs?: number; reply?: string; error?: string }> {
  const baseUrl = cleanBaseUrl(profile.baseUrl);
  if (!baseUrl) {
    return { ok: false, error: '请填写 Base URL。' };
  }
  if (!profile.model.trim()) {
    return { ok: false, error: '请先填写或拉取并选择一个模型名称。' };
  }

  const started = Date.now();
  try {
    if (profile.provider === 'anthropic') {
      const resp = await fetch(`${cleanAnthropicBaseUrl(baseUrl)}/v1/messages`, {
        method: 'POST',
        headers: mergeCustomHeaders(
          {
            'Content-Type': 'application/json',
            'x-api-key': profile.apiKey || '',
            'anthropic-version': '2023-06-01',
          },
          profile.customHeaders
        ),
        body: JSON.stringify({
          model: profile.model.trim(),
          max_tokens: 16,
          messages: [{ role: 'user', content: 'Reply OK' }],
        }),
        signal: AbortSignal.timeout(20000),
      });
      if (!resp.ok) {
        return { ok: false, error: formatHttpError(resp.status, await resp.text()) };
      }
      const data = (await resp.json()) as { content?: Array<{ text?: string }> };
      return { ok: true, latencyMs: Date.now() - started, reply: data.content?.[0]?.text || 'OK' };
    }

    const candidates = buildEndpointCandidates(baseUrl, '/chat/completions');
    const modelName = profile.model.trim();
    const fixedTemp = isFixedTempReasoningModel(modelName);
    let lastErr = '连接失败';
    for (const url of candidates) {
      const baseHeaders: Record<string, string> = { 'Content-Type': 'application/json' };
      if (profile.apiKey) {
        baseHeaders.Authorization = `Bearer ${profile.apiKey}`;
      }
      const payload: Record<string, unknown> = {
        model: modelName,
        messages: [{ role: 'user', content: 'Reply OK' }],
      };
      if (fixedTemp) {
        payload.max_completion_tokens = 32;
      } else {
        payload.max_tokens = 16;
        payload.temperature = 0;
      }
      const resp = await fetch(url, {
        method: 'POST',
        headers: mergeCustomHeaders(baseHeaders, profile.customHeaders),
        body: JSON.stringify(payload),
        signal: AbortSignal.timeout(20000),
      });
      if (!resp.ok) {
        lastErr = formatHttpError(resp.status, await resp.text());
        if (resp.status === 404) continue;
        return { ok: false, error: lastErr };
      }
      const data = (await resp.json()) as { choices?: Array<{ message?: { content?: string } }> };
      return { ok: true, latencyMs: Date.now() - started, reply: data.choices?.[0]?.message?.content || 'OK' };
    }
    return { ok: false, error: lastErr };
  } catch (err) {
    return { ok: false, error: err instanceof Error ? err.message : String(err) };
  }
}

export async function streamChatCompletion(
  profile: ModelProfile,
  messages: Array<{ role: 'system' | 'user' | 'assistant'; content: string }>,
  onChunk: (delta?: string, reasoningDelta?: string) => void,
  signal: AbortSignal
): Promise<void> {
  const baseUrl = cleanBaseUrl(profile.baseUrl);
  if (!baseUrl) {
    throw new Error('模型 Base URL 为空，请前往设置页配置。');
  }
  if (!profile.model.trim()) {
    throw new Error('模型名称为空，请前往设置页填写或拉取模型列表。');
  }

  const maxTokens =
    typeof profile.maxTokens === 'number' && profile.maxTokens >= 64
      ? Math.round(profile.maxTokens)
      : undefined;

  if (profile.provider === 'anthropic') {
    const systemParts = messages.filter((m) => m.role === 'system').map((m) => m.content);
    const chatMessages = messages
      .filter((m) => m.role !== 'system')
      .map((m) => ({ role: m.role, content: m.content }));

    const resp = await fetch(`${cleanAnthropicBaseUrl(baseUrl)}/v1/messages`, {
      method: 'POST',
      headers: mergeCustomHeaders(
        {
          'Content-Type': 'application/json',
          'x-api-key': profile.apiKey || '',
          'anthropic-version': '2023-06-01',
        },
        profile.customHeaders
      ),
      body: JSON.stringify({
        model: profile.model.trim(),
        max_tokens: maxTokens || 8192,
        temperature: profile.temperature ?? 0.2,
        system: systemParts.join('\n\n'),
        messages: chatMessages,
        stream: true,
      }),
      signal,
    });

    if (!resp.ok) {
      throw new Error(formatHttpError(resp.status, await resp.text()));
    }
    await readSseLines(resp, (dataStr) => {
      if (!dataStr || dataStr === '[DONE]') return;
      let evt: {
        type?: string;
        delta?: { type?: string; text?: string; thinking?: string };
        error?: { message?: string };
      };
      try {
        evt = JSON.parse(dataStr) as typeof evt;
      } catch {
        return;
      }
      if (evt.type === 'error' || evt.error?.message) {
        throw new Error(evt.error?.message || '模型流式响应发生错误。');
      }
      if (evt.type === 'content_block_delta') {
        if (evt.delta?.thinking) onChunk(undefined, evt.delta.thinking);
        if (evt.delta?.text) onChunk(evt.delta.text, undefined);
      }
    });
    return;
  }

  const candidates = buildEndpointCandidates(baseUrl, '/chat/completions');
  const modelName = profile.model.trim();
  const fixedTemp = isFixedTempReasoningModel(modelName);
  let resp: Response | null = null;
  let lastErr = '连接模型接口失败';
  for (const url of candidates) {
    const baseHeaders: Record<string, string> = { 'Content-Type': 'application/json' };
    if (profile.apiKey) {
      baseHeaders.Authorization = `Bearer ${profile.apiKey}`;
    }
    const payload: Record<string, unknown> = {
      model: modelName,
      messages,
      stream: true,
    };
    if (!fixedTemp) {
      payload.temperature = profile.temperature ?? 0.2;
    }
    if (maxTokens) {
      if (fixedTemp) payload.max_completion_tokens = maxTokens;
      else payload.max_tokens = maxTokens;
    }
    const attempt = await fetch(url, {
      method: 'POST',
      headers: mergeCustomHeaders(baseHeaders, profile.customHeaders),
      body: JSON.stringify(payload),
      signal,
    });
    if (attempt.ok) {
      resp = attempt;
      break;
    }
    lastErr = formatHttpError(attempt.status, await attempt.text());
    if (attempt.status !== 404) {
      throw new Error(lastErr);
    }
  }

  if (!resp) {
    throw new Error(lastErr);
  }

  await readSseLines(resp, (dataStr) => {
    if (!dataStr || dataStr === '[DONE]') return;
    let evt: {
      choices?: Array<{
        delta?: { content?: string; reasoning_content?: string; reasoning?: string };
      }>;
      error?: { message?: string };
    };
    try {
      evt = JSON.parse(dataStr) as typeof evt;
    } catch {
      return;
    }
    if (evt.error?.message) {
      throw new Error(evt.error.message);
    }
    const delta = evt.choices?.[0]?.delta;
    const reasoning = delta?.reasoning_content || delta?.reasoning;
    if (reasoning) onChunk(undefined, reasoning);
    if (delta?.content) onChunk(delta.content, undefined);
  });
}

async function readSseLines(resp: Response, onData: (dataStr: string) => void): Promise<void> {
  if (!resp.body) {
    throw new Error('模型服务返回了空响应体。');
  }
  const reader = resp.body.getReader();
  const decoder = new TextDecoder('utf-8');
  let buffer = '';

  while (true) {
    const { done, value } = await reader.read();
    if (done) break;
    buffer += decoder.decode(value, { stream: true });
    const lines = buffer.split(/\r?\n/);
    buffer = lines.pop() ?? '';
    for (const line of lines) {
      const trimmed = line.trim();
      if (!trimmed || !trimmed.startsWith('data:')) continue;
      onData(trimmed.slice(5).trim());
    }
  }
  if (buffer.trim().startsWith('data:')) {
    onData(buffer.trim().slice(5).trim());
  }
}
