import { app, net } from 'electron';
import fs from 'node:fs';
import path from 'node:path';
import builtinRegistryRaw from '../config/registry.json';
import type {
  ModelPresetTemplate,
  RegistryMetadataMirrorEntry,
  RegistryMirrorEntry,
  RegistrySnapshot,
  RemoteRegistryConfig,
  UpdateNetworkMode,
  WebAiPresetTemplate,
  WebAiSelectors,
} from '../src/types';
import { logger } from './logger';
import { normalizeMirrorPrefix } from './updateUtils';

export { normalizeMirrorPrefix };

const BUILTIN_REGISTRY = builtinRegistryRaw as unknown as RemoteRegistryConfig;
const REGISTRY_RAW_PATH = 'config/registry.json';
const RAW_REGISTRY_URL = `https://raw.githubusercontent.com/dissableq/officemate-ai/main/${REGISTRY_RAW_PATH}`;

let activeRegistry: RemoteRegistryConfig = BUILTIN_REGISTRY;
let activeSource: RegistrySnapshot['source'] = 'builtin';
let lastRefreshedAt: string | undefined;
let lastError: string | undefined;
let cacheLoaded = false;

function getCachePath(): string {
  return path.join(app.getPath('userData'), 'registry-cache.json');
}

function isStringArray(val: unknown): val is string[] {
  return Array.isArray(val) && val.every((x) => typeof x === 'string' && x.trim().length > 0);
}

function isValidUrl(raw: unknown): raw is string {
  return typeof raw === 'string' && /^https?:\/\//i.test(raw.trim());
}

export function validateRegistryConfig(raw: unknown): RemoteRegistryConfig | null {
  if (!raw || typeof raw !== 'object') return null;
  const obj = raw as Record<string, unknown>;
  if (typeof obj.schemaVersion !== 'number' || obj.schemaVersion < 1) return null;
  if (typeof obj.updatedAt !== 'string' || !obj.updatedAt.trim()) return null;

  const releaseMirrors: RegistryMirrorEntry[] = Array.isArray(obj.releaseMirrors)
    ? obj.releaseMirrors
        .filter((m): m is RegistryMirrorEntry => Boolean(m && typeof m.label === 'string' && isValidUrl(m.prefix)))
        .map((m) => ({ label: m.label.trim(), prefix: normalizeMirrorPrefix(m.prefix) }))
        .filter((m) => Boolean(m.prefix))
    : [];

  const metadataMirrors: RegistryMetadataMirrorEntry[] = Array.isArray(obj.metadataMirrors)
    ? obj.metadataMirrors
        .filter(
          (m): m is RegistryMetadataMirrorEntry =>
            Boolean(m && typeof m.label === 'string' && isValidUrl(m.urlTemplate) && m.urlTemplate.includes('{path}'))
        )
        .map((m) => ({ label: m.label.trim(), urlTemplate: m.urlTemplate.trim() }))
    : [];

  const modelPresets: ModelPresetTemplate[] = Array.isArray(obj.modelPresets)
    ? obj.modelPresets.filter(
        (m): m is ModelPresetTemplate =>
          Boolean(
            m &&
              typeof m.key === 'string' &&
              typeof m.name === 'string' &&
              (m.provider === 'openai' || m.provider === 'anthropic') &&
              typeof m.baseUrl === 'string'
          )
      )
    : [];

  const webAiPresets: WebAiPresetTemplate[] = Array.isArray(obj.webAiPresets)
    ? obj.webAiPresets.filter(
        (w): w is WebAiPresetTemplate =>
          Boolean(
            w &&
              typeof w.key === 'string' &&
              typeof w.name === 'string' &&
              isValidUrl(w.url) &&
              typeof w.partition === 'string' &&
              w.partition.startsWith('persist:')
          )
      )
    : [];

  if (releaseMirrors.length === 0 || modelPresets.length === 0 || webAiPresets.length === 0) {
    return null;
  }

  const rawDefaultSel = (obj.defaultWebSelectors || {}) as Partial<WebAiSelectors>;
  const defaultWebSelectors: WebAiSelectors = {
    input: isStringArray(rawDefaultSel.input) ? rawDefaultSel.input : BUILTIN_REGISTRY.defaultWebSelectors.input,
    sendButton: isStringArray(rawDefaultSel.sendButton)
      ? rawDefaultSel.sendButton
      : BUILTIN_REGISTRY.defaultWebSelectors.sendButton,
    reply: isStringArray(rawDefaultSel.reply) ? rawDefaultSel.reply : BUILTIN_REGISTRY.defaultWebSelectors.reply,
  };

  return {
    schemaVersion: obj.schemaVersion,
    updatedAt: obj.updatedAt.trim(),
    releaseMirrors,
    metadataMirrors: metadataMirrors.length > 0 ? metadataMirrors : BUILTIN_REGISTRY.metadataMirrors,
    defaultWebSelectors,
    modelPresets,
    webAiPresets,
  };
}

function ensureCacheLoaded(): void {
  if (cacheLoaded) return;
  cacheLoaded = true;
  try {
    const cacheFile = getCachePath();
    if (!fs.existsSync(cacheFile)) return;
    const raw = JSON.parse(fs.readFileSync(cacheFile, 'utf-8')) as {
      registry?: unknown;
      fetchedAt?: string;
    };
    const valid = validateRegistryConfig(raw?.registry);
    if (valid && valid.updatedAt >= BUILTIN_REGISTRY.updatedAt) {
      activeRegistry = valid;
      activeSource = 'cache';
      lastRefreshedAt = typeof raw.fetchedAt === 'string' ? raw.fetchedAt : undefined;
      logger.info('registry', `Loaded cached registry updatedAt=${valid.updatedAt}`);
    }
  } catch (err) {
    logger.warn('registry', `Failed to read registry cache: ${err instanceof Error ? err.message : String(err)}`);
  }
}

export function getActiveRegistry(): RemoteRegistryConfig {
  ensureCacheLoaded();
  return activeRegistry;
}

export function getRegistrySnapshot(): RegistrySnapshot {
  ensureCacheLoaded();
  return {
    registry: activeRegistry,
    source: activeSource,
    lastRefreshedAt,
    lastError,
  };
}

async function fetchJsonWithTimeout(url: string, timeoutMs: number): Promise<unknown> {
  const ctrl = new AbortController();
  const timer = setTimeout(() => ctrl.abort(), timeoutMs);
  try {
    const resp = await net.fetch(url, {
      method: 'GET',
      credentials: 'omit',
      headers: { 'User-Agent': `OfficeMate-AI/${app.getVersion()}` },
      signal: ctrl.signal,
    });
    if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
    return await resp.json();
  } finally {
    clearTimeout(timer);
  }
}

function writeCacheAtomic(registry: RemoteRegistryConfig, fetchedAt: string): void {
  const filePath = getCachePath();
  const dir = path.dirname(filePath);
  fs.mkdirSync(dir, { recursive: true });
  const tmpPath = `${filePath}.tmp`;
  fs.writeFileSync(tmpPath, JSON.stringify({ registry, fetchedAt }, null, 2), 'utf-8');
  fs.renameSync(tmpPath, filePath);
}

export async function refreshRegistry(
  mode: UpdateNetworkMode = 'auto',
  customMirrorRaw = ''
): Promise<RegistrySnapshot> {
  ensureCacheLoaded();
  const customPrefix = normalizeMirrorPrefix(customMirrorRaw);
  const mirrorUrls = activeRegistry.metadataMirrors.map((m) => m.urlTemplate.replace('{path}', REGISTRY_RAW_PATH));

  const urls: string[] = [];
  if (mode === 'direct') {
    urls.push(RAW_REGISTRY_URL);
  } else if (mode === 'mirror') {
    if (customPrefix) urls.push(`${customPrefix}${RAW_REGISTRY_URL}`);
    urls.push(...mirrorUrls);
  } else {
    urls.push(RAW_REGISTRY_URL);
    if (customPrefix) urls.push(`${customPrefix}${RAW_REGISTRY_URL}`);
    urls.push(...mirrorUrls);
  }

  let fetched: RemoteRegistryConfig | null = null;
  let lastErr = '';
  for (const url of urls) {
    try {
      const json = await fetchJsonWithTimeout(url, 5000);
      const valid = validateRegistryConfig(json);
      if (valid) {
        fetched = valid;
        break;
      }
      lastErr = '远程配置清单校验未通过';
    } catch (err) {
      lastErr = err instanceof Error ? err.message : String(err);
    }
  }

  if (fetched) {
    const nowIso = new Date().toISOString();
    activeRegistry = fetched;
    activeSource = 'remote';
    lastRefreshedAt = nowIso;
    lastError = undefined;
    try {
      writeCacheAtomic(fetched, nowIso);
    } catch {
      // ignore cache persist failure
    }
    logger.info('registry', `Refreshed remote registry updatedAt=${fetched.updatedAt}`);
  } else {
    lastError = lastErr || '暂无法获取远程热配置';
    logger.warn('registry', `Refresh failed: ${lastError}`);
  }

  return getRegistrySnapshot();
}
