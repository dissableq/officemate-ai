import { app, safeStorage } from 'electron';
import fs from 'node:fs';
import path from 'node:path';
import type {
  ModelPresetTemplate,
  ModelProfile,
  WebAiPresetTemplate,
  WebAiSite,
  WorkbenchConfig,
} from '../src/types';
import { logger } from './logger';
import { getActiveRegistry } from './registryClient';

export const CONFIG_VERSION = 2;

export function getModelPresetTemplates(): ModelPresetTemplate[] {
  return getActiveRegistry().modelPresets;
}

export function getWebAiPresetTemplates(): WebAiPresetTemplate[] {
  return getActiveRegistry().webAiPresets;
}

export function getDefaultConfig(): WorkbenchConfig {
  return {
    configVersion: CONFIG_VERSION,
    modelProfiles: [],
    activeModelId: '',
    webAiSites: [],
    activeWebSiteId: '',
    preferences: {
      confirmBeforeApply: true,
      autoDock: true,
      dockSide: 'right',
      alwaysOnTop: true,
      wideMode: false,
      pollIntervalMs: 450,
      minimizeToTray: true,
      autoWideOnWebAi: true,
      globalShortcut: 'Alt+Shift+O',
      defaultScope: 'document',
      redactBeforeSend: false,
      themeMode: 'system',
      updateNetworkMode: 'auto',
      customUpdateMirror: '',
      autoCheckUpdate: true,
      webAutoSend: false,
      webZoomFactor: 1,
      compactContextBar: false,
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

function getConfigBackupPath(): string {
  return `${getConfigPath()}.bak`;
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

function normalizeSavedSites(savedSites?: WebAiSite[]): WebAiSite[] {
  if (!Array.isArray(savedSites)) {
    return [];
  }
  return savedSites
    .filter((s) => s && typeof s.id === 'string' && typeof s.url === 'string' && s.url.trim())
    .map((s) => ({
      id: s.id,
      name: s.name || s.url,
      url: s.url,
      partition: s.partition || `persist:webai-${s.id}`,
      enabled: s.enabled !== false,
      builtin: Boolean(s.builtin),
      presetKey: s.presetKey,
      accountBound: s.accountBound !== false,
    }));
}

function normalizeConfigObject(parsed: Partial<StoredConfig>): WorkbenchConfig {
  const defaults = getDefaultConfig();
  const profiles: ModelProfile[] = Array.isArray(parsed.modelProfiles)
    ? parsed.modelProfiles
        .filter((p) => p && typeof p.id === 'string')
        .map((p) => ({
          id: p.id,
          name: p.name || p.model || '未命名模型',
          provider: p.provider === 'anthropic' ? 'anthropic' : 'openai',
          baseUrl: p.baseUrl || '',
          apiKey: decryptSecret(p),
          model: p.model || '',
          temperature: typeof p.temperature === 'number' ? p.temperature : 0.2,
          maxTokens: typeof p.maxTokens === 'number' && p.maxTokens > 0 ? Math.round(p.maxTokens) : undefined,
          customHeaders: p.customHeaders && typeof p.customHeaders === 'object' ? p.customHeaders : undefined,
        }))
    : [];

  const sites = normalizeSavedSites(parsed.webAiSites);
  const activeModelExists = profiles.some((p) => p.id === parsed.activeModelId);
  const activeWebExists = sites.some(
    (s) => s.id === parsed.activeWebSiteId && s.enabled && s.accountBound !== false
  );
  const firstEnabledSite = sites.find((s) => s.enabled && s.accountBound !== false);
  const rawZoom = parsed.preferences?.webZoomFactor;
  const webZoomFactor =
    typeof rawZoom === 'number' && Number.isFinite(rawZoom) && rawZoom >= 0.75 && rawZoom <= 1.25
      ? Number(rawZoom.toFixed(2))
      : defaults.preferences.webZoomFactor;

  return {
    configVersion: CONFIG_VERSION,
    modelProfiles: profiles,
    activeModelId: activeModelExists ? (parsed.activeModelId as string) : (profiles[0]?.id || ''),
    webAiSites: sites,
    activeWebSiteId: activeWebExists
      ? (parsed.activeWebSiteId as string)
      : (firstEnabledSite?.id || ''),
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
      defaultScope: parsed.preferences?.defaultScope === 'selection' ? 'selection' : 'document',
      dockSide: parsed.preferences?.dockSide === 'left' ? 'left' : 'right',
      redactBeforeSend: Boolean(parsed.preferences?.redactBeforeSend),
      themeMode:
        parsed.preferences?.themeMode === 'dark' || parsed.preferences?.themeMode === 'light'
          ? parsed.preferences.themeMode
          : 'system',
      updateNetworkMode:
        parsed.preferences?.updateNetworkMode === 'direct' || parsed.preferences?.updateNetworkMode === 'mirror'
          ? parsed.preferences.updateNetworkMode
          : 'auto',
      customUpdateMirror:
        typeof parsed.preferences?.customUpdateMirror === 'string'
          ? parsed.preferences.customUpdateMirror.trim()
          : '',
      autoCheckUpdate: parsed.preferences?.autoCheckUpdate !== false,
      webAutoSend: Boolean(parsed.preferences?.webAutoSend),
      webZoomFactor,
      compactContextBar: Boolean(parsed.preferences?.compactContextBar),
    },
  };
}

function tryReadConfigFile(filePath: string): WorkbenchConfig | null {
  if (!fs.existsSync(filePath)) return null;
  try {
    const raw = fs.readFileSync(filePath, 'utf-8');
    const parsed = JSON.parse(raw) as Partial<StoredConfig>;
    if (!parsed || typeof parsed !== 'object') return null;
    return normalizeConfigObject(parsed);
  } catch (err) {
    logger.warn('store', `Failed reading ${filePath}: ${err instanceof Error ? err.message : String(err)}`);
    return null;
  }
}

export function loadConfig(): WorkbenchConfig {
  const filePath = getConfigPath();
  const primary = tryReadConfigFile(filePath);
  if (primary) return primary;

  const backup = tryReadConfigFile(getConfigBackupPath());
  if (backup) {
    logger.warn('store', 'Recovered configuration from .bak backup.');
    saveConfig(backup);
    return backup;
  }

  const defaults = getDefaultConfig();
  saveConfig(defaults);
  return defaults;
}

export function saveConfig(config: WorkbenchConfig): WorkbenchConfig {
  const filePath = getConfigPath();
  const backupPath = getConfigBackupPath();
  const tmpPath = `${filePath}.tmp`;
  fs.mkdirSync(path.dirname(filePath), { recursive: true });

  const normalized: WorkbenchConfig = {
    ...config,
    configVersion: CONFIG_VERSION,
  };
  const stored: StoredConfig = {
    ...normalized,
    modelProfiles: normalized.modelProfiles.map((p) => {
      const { apiKey, ...rest } = p;
      return {
        ...rest,
        ...encryptSecret(apiKey || ''),
      };
    }),
  };

  fs.writeFileSync(tmpPath, JSON.stringify(stored, null, 2), 'utf-8');
  if (fs.existsSync(filePath)) {
    try {
      fs.copyFileSync(filePath, backupPath);
    } catch {
      // ignore backup copy error
    }
  }
  fs.renameSync(tmpPath, filePath);
  return normalized;
}

export function exportConfigJson(current: WorkbenchConfig, includeSecrets = false): string {
  const payload = {
    format: 'officemate-ai-config',
    configVersion: CONFIG_VERSION,
    exportedAt: new Date().toISOString(),
    secretsIncluded: includeSecrets,
    modelProfiles: current.modelProfiles.map((p) => ({
      ...p,
      apiKey: includeSecrets ? p.apiKey : '',
    })),
    activeModelId: current.activeModelId,
    webAiSites: current.webAiSites,
    activeWebSiteId: current.activeWebSiteId,
    preferences: current.preferences,
  };
  return JSON.stringify(payload, null, 2);
}

export function parseAndMergeImportedConfig(
  rawJson: string,
  current: WorkbenchConfig
): { ok: boolean; config?: WorkbenchConfig; error?: string } {
  let parsed: Record<string, unknown>;
  try {
    parsed = JSON.parse(rawJson) as Record<string, unknown>;
  } catch (err) {
    return { ok: false, error: `配置文件不是合法 JSON：${err instanceof Error ? err.message : String(err)}` };
  }
  if (!parsed || typeof parsed !== 'object') {
    return { ok: false, error: '配置文件格式无效。' };
  }
  if (parsed.format && parsed.format !== 'officemate-ai-config') {
    return { ok: false, error: '不是受支持的 OfficeMate AI 配置文件。' };
  }

  const existingKeys = new Map(current.modelProfiles.map((p) => [p.id, p.apiKey]));
  const rawProfiles = Array.isArray(parsed.modelProfiles) ? parsed.modelProfiles : [];
  const mergedProfiles: StoredModelProfile[] = rawProfiles
    .filter((p): p is Record<string, unknown> => Boolean(p && typeof p === 'object' && typeof p.id === 'string'))
    .map((p) => {
      const id = String(p.id);
      const incomingKey = typeof p.apiKey === 'string' ? p.apiKey : '';
      return {
        id,
        name: String(p.name || p.model || '导入模型'),
        provider: p.provider === 'anthropic' ? 'anthropic' : 'openai',
        baseUrl: String(p.baseUrl || ''),
        apiKeyPlain: incomingKey || existingKeys.get(id) || '',
        model: String(p.model || ''),
        temperature: typeof p.temperature === 'number' ? p.temperature : 0.2,
        maxTokens: typeof p.maxTokens === 'number' && p.maxTokens > 0 ? Math.round(p.maxTokens) : undefined,
      };
    });

  const merged = normalizeConfigObject({
    modelProfiles: mergedProfiles,
    activeModelId: typeof parsed.activeModelId === 'string' ? parsed.activeModelId : current.activeModelId,
    webAiSites: Array.isArray(parsed.webAiSites) ? (parsed.webAiSites as WebAiSite[]) : current.webAiSites,
    activeWebSiteId: typeof parsed.activeWebSiteId === 'string' ? parsed.activeWebSiteId : current.activeWebSiteId,
    preferences: {
      ...current.preferences,
      ...(parsed.preferences && typeof parsed.preferences === 'object' ? (parsed.preferences as Record<string, unknown>) : {}),
    },
  });

  return { ok: true, config: merged };
}
