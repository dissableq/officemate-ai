import { app, safeStorage } from 'electron';
import fs from 'node:fs';
import path from 'node:path';
import type { ModelPresetTemplate, ModelProfile, WebAiSite, WorkbenchConfig } from '../src/types';

export const MODEL_PRESET_TEMPLATES: ModelPresetTemplate[] = [
  {
    key: 'deepseek',
    name: 'DeepSeek 官方 API',
    provider: 'openai',
    baseUrl: 'https://api.deepseek.com/v1',
    defaultModel: 'deepseek-chat',
    hint: '填写 DeepSeek 开放平台 API Key，支持 deepseek-chat / deepseek-reasoner',
  },
  {
    key: 'qwen',
    name: '通义千问 (阿里云百炼)',
    provider: 'openai',
    baseUrl: 'https://dashscope.aliyuncs.com/compatible-mode/v1',
    defaultModel: 'qwen-plus',
    hint: '使用阿里云百炼 DashScope API Key',
  },
  {
    key: 'zhipu',
    name: '智谱 GLM',
    provider: 'openai',
    baseUrl: 'https://open.bigmodel.cn/api/paas/v4',
    defaultModel: 'glm-4-plus',
    hint: '使用智谱开放平台 API Key',
  },
  {
    key: 'doubao',
    name: '豆包 (火山方舟)',
    provider: 'openai',
    baseUrl: 'https://ark.cn-beijing.volces.com/api/v3',
    defaultModel: 'doubao-1-5-pro-32k-250115',
    hint: '填写火山方舟 API Key，模型名填推理接入点 ID (ep-...) 或模型名',
  },
  {
    key: 'kimi',
    name: 'Moonshot Kimi',
    provider: 'openai',
    baseUrl: 'https://api.moonshot.cn/v1',
    defaultModel: 'moonshot-v1-8k',
    hint: '使用 Moonshot 开放平台 API Key',
  },
  {
    key: 'siliconflow',
    name: '硅基流动 SiliconFlow',
    provider: 'openai',
    baseUrl: 'https://api.siliconflow.cn/v1',
    defaultModel: 'deepseek-ai/DeepSeek-V3',
    hint: '聚合多家开源免费/高性价比模型，支持一键拉取列表',
  },
  {
    key: 'openai',
    name: 'OpenAI',
    provider: 'openai',
    baseUrl: 'https://api.openai.com/v1',
    defaultModel: 'gpt-4o',
    hint: '支持 OpenAI 官方及兼容中转地址',
  },
  {
    key: 'gemini',
    name: 'Google Gemini (OpenAI 兼容)',
    provider: 'openai',
    baseUrl: 'https://generativelanguage.googleapis.com/v1beta/openai',
    defaultModel: 'gemini-2.5-flash',
    hint: '使用 Google AI Studio API Key',
  },
  {
    key: 'anthropic',
    name: 'Anthropic Claude',
    provider: 'anthropic',
    baseUrl: 'https://api.anthropic.com',
    defaultModel: 'claude-sonnet-4-20250514',
    hint: '使用 Anthropic Claude API Key',
  },
  {
    key: 'ollama',
    name: '本地 Ollama',
    provider: 'openai',
    baseUrl: 'http://127.0.0.1:11434/v1',
    defaultModel: 'qwen2.5:7b',
    hint: '本地离线大模型，无需 API Key，可直接拉取本地已下载模型',
  },
  {
    key: 'custom',
    name: '自定义 OpenAI 兼容端点',
    provider: 'openai',
    baseUrl: 'https://',
    defaultModel: '',
    hint: '任意兼容 /v1/chat/completions 与 /v1/models 的私有部署或中转接口',
  },
];

const DEFAULT_WEB_AI_SITES: WebAiSite[] = [
  {
    id: 'deepseek-web',
    name: 'DeepSeek 网页版',
    url: 'https://chat.deepseek.com',
    partition: 'persist:webai-deepseek',
    enabled: true,
    builtin: true,
  },
  {
    id: 'doubao-web',
    name: '豆包网页版',
    url: 'https://www.doubao.com/chat/',
    partition: 'persist:webai-doubao',
    enabled: false,
    builtin: true,
  },
  {
    id: 'kimi-web',
    name: 'Kimi 网页版',
    url: 'https://kimi.moonshot.cn/',
    partition: 'persist:webai-kimi',
    enabled: false,
    builtin: true,
  },
  {
    id: 'qwen-web',
    name: '通义千问网页版',
    url: 'https://tongyi.aliyun.com/qianwen/',
    partition: 'persist:webai-qwen',
    enabled: false,
    builtin: true,
  },
  {
    id: 'yuanbao-web',
    name: '腾讯元宝',
    url: 'https://yuanbao.tencent.com/chat/',
    partition: 'persist:webai-yuanbao',
    enabled: false,
    builtin: true,
  },
];

const DEFAULT_MODEL_PROFILES: ModelProfile[] = [
  {
    id: 'preset-deepseek',
    name: 'DeepSeek API',
    provider: 'openai',
    baseUrl: 'https://api.deepseek.com/v1',
    apiKey: '',
    model: 'deepseek-chat',
    temperature: 0.2,
  },
];

export function getDefaultConfig(): WorkbenchConfig {
  return {
    modelProfiles: DEFAULT_MODEL_PROFILES,
    activeModelId: 'preset-deepseek',
    webAiSites: DEFAULT_WEB_AI_SITES,
    activeWebSiteId: 'deepseek-web',
    preferences: {
      confirmBeforeApply: true,
      autoDock: true,
      alwaysOnTop: true,
      wideMode: false,
      pollIntervalMs: 450,
      minimizeToTray: true,
      autoWideOnWebAi: true,
      globalShortcut: 'Alt+Shift+O',
    },
  };
}

interface StoredModelProfile extends Omit<ModelProfile, 'apiKey'> {
  apiKeyEncrypted?: string;
  apiKeyPlain?: string;
}

interface StoredConfig extends Omit<WorkbenchConfig, 'modelProfiles'> {
  modelProfiles: StoredModelProfile[];
}

function getConfigPath(): string {
  return path.join(app.getPath('userData'), 'workbench-config.json');
}

function encryptSecret(secret: string): { apiKeyEncrypted?: string; apiKeyPlain?: string } {
  if (!secret) return { apiKeyPlain: '' };
  try {
    if (safeStorage.isEncryptionAvailable()) {
      const buf = safeStorage.encryptString(secret);
      return { apiKeyEncrypted: buf.toString('base64') };
    }
  } catch {
    // Fallback to plain when OS keyring is unavailable
  }
  return { apiKeyPlain: secret };
}

function decryptSecret(item: StoredModelProfile): string {
  if (item.apiKeyEncrypted) {
    try {
      if (safeStorage.isEncryptionAvailable()) {
        return safeStorage.decryptString(Buffer.from(item.apiKeyEncrypted, 'base64'));
      }
    } catch {
      return '';
    }
  }
  return item.apiKeyPlain || '';
}

function mergeBuiltinSites(savedSites?: WebAiSite[]): WebAiSite[] {
  if (!savedSites || !Array.isArray(savedSites) || savedSites.length === 0) {
    return DEFAULT_WEB_AI_SITES;
  }
  const byId = new Map(savedSites.map((s) => [s.id, s]));
  const merged: WebAiSite[] = [];
  for (const builtin of DEFAULT_WEB_AI_SITES) {
    const existing = byId.get(builtin.id);
    if (existing) {
      merged.push({ ...builtin, ...existing, builtin: true });
      byId.delete(builtin.id);
    } else {
      merged.push(builtin);
    }
  }
  for (const custom of byId.values()) {
    merged.push(custom);
  }
  return merged;
}

export function loadConfig(): WorkbenchConfig {
  const defaults = getDefaultConfig();
  const filePath = getConfigPath();
  if (!fs.existsSync(filePath)) {
    saveConfig(defaults);
    return defaults;
  }
  try {
    const raw = fs.readFileSync(filePath, 'utf-8');
    const parsed = JSON.parse(raw) as Partial<StoredConfig>;
    const profiles: ModelProfile[] = Array.isArray(parsed.modelProfiles)
      ? parsed.modelProfiles.map((p) => ({
          id: p.id,
          name: p.name,
          provider: p.provider || 'openai',
          baseUrl: p.baseUrl || '',
          apiKey: decryptSecret(p),
          model: p.model || '',
          temperature: typeof p.temperature === 'number' ? p.temperature : 0.2,
        }))
      : defaults.modelProfiles;

    const sites = mergeBuiltinSites(parsed.webAiSites);
    const activeWebExists = sites.some((s) => s.id === parsed.activeWebSiteId && s.enabled);
    const firstEnabled = sites.find((s) => s.enabled);

    return {
      modelProfiles: profiles.length > 0 ? profiles : defaults.modelProfiles,
      activeModelId: parsed.activeModelId || profiles[0]?.id || defaults.activeModelId,
      webAiSites: sites,
      activeWebSiteId: activeWebExists
        ? (parsed.activeWebSiteId as string)
        : (firstEnabled?.id || 'deepseek-web'),
      preferences: {
        ...defaults.preferences,
        ...(parsed.preferences || {}),
        pollIntervalMs:
          parsed.preferences?.pollIntervalMs === 1200
            ? 450
            : (parsed.preferences?.pollIntervalMs ?? defaults.preferences.pollIntervalMs),
        minimizeToTray: parsed.preferences?.minimizeToTray ?? defaults.preferences.minimizeToTray,
        autoWideOnWebAi: parsed.preferences?.autoWideOnWebAi ?? defaults.preferences.autoWideOnWebAi,
        globalShortcut: parsed.preferences?.globalShortcut ?? defaults.preferences.globalShortcut,
      },
    };
  } catch {
    return defaults;
  }
}

export function saveConfig(config: WorkbenchConfig): WorkbenchConfig {
  const filePath = getConfigPath();
  fs.mkdirSync(path.dirname(filePath), { recursive: true });
  const stored: StoredConfig = {
    ...config,
    modelProfiles: config.modelProfiles.map((p) => {
      const { apiKey, ...rest } = p;
      return {
        ...rest,
        ...encryptSecret(apiKey || ''),
      };
    }),
  };
  fs.writeFileSync(filePath, JSON.stringify(stored, null, 2), 'utf-8');
  return config;
}
