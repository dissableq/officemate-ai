import { net, session } from 'electron';
import type { UpdateCheckResult, UpdateMirrorOption, UpdateNetworkMode } from '../src/types';

const REPO_SLUG = 'dissableq/officemate-ai';
const GITHUB_API_LATEST = `https://api.github.com/repos/${REPO_SLUG}/releases/latest`;
const RAW_PACKAGE_URL = `https://raw.githubusercontent.com/${REPO_SLUG}/main/package.json`;
const RELEASE_PAGE_BASE = `https://github.com/${REPO_SLUG}/releases/tag/`;
const RELEASE_DL_BASE = `https://github.com/${REPO_SLUG}/releases/download/`;

const MIN_INSTALLER_BYTES = 10_000_000;

interface MirrorEntry {
  label: string;
  prefix: string;
}

const RELEASE_MIRRORS: MirrorEntry[] = [
  { label: 'gh-proxy.org 公益加速', prefix: 'https://gh-proxy.org/' },
  { label: 'EdgeOne 公益加速', prefix: 'https://edgeone.gh-proxy.com/' },
  { label: 'gh-proxy 双栈节点', prefix: 'https://v6.gh-proxy.com/' },
  { label: 'Geekertao 公益加速', prefix: 'https://ghfile.geekertao.top/' },
  { label: 'gh-proxy.com 公益加速', prefix: 'https://gh-proxy.com/' },
  { label: 'HK 公益加速', prefix: 'https://hk.gh-proxy.com/' },
  { label: 'Wget.la 公益加速', prefix: 'https://wget.la/' },
  { label: 'GHProxy VIP 公益', prefix: 'https://ghproxy.vip/' },
];

const METADATA_MIRRORS: Array<{ label: string; url: string }> = [
  { label: 'jsDelivr Fastly', url: `https://fastly.jsdelivr.net/gh/${REPO_SLUG}@main/package.json` },
  { label: 'jsDelivr Gcore', url: `https://gcore.jsdelivr.net/gh/${REPO_SLUG}@main/package.json` },
  { label: 'gh-proxy.org', url: `https://gh-proxy.org/${RAW_PACKAGE_URL}` },
  { label: 'edgeone.gh-proxy.com', url: `https://edgeone.gh-proxy.com/${RAW_PACKAGE_URL}` },
  { label: 'v6.gh-proxy.com', url: `https://v6.gh-proxy.com/${RAW_PACKAGE_URL}` },
  { label: 'ghfile.geekertao.top', url: `https://ghfile.geekertao.top/${RAW_PACKAGE_URL}` },
  { label: 'gh-proxy.com', url: `https://gh-proxy.com/${RAW_PACKAGE_URL}` },
];

export function isNewerVersion(latest: string, current: string): boolean {
  const parse = (v: string): [number, number, number] => {
    const parts = v.replace(/^v/i, '').trim().split('.').map((n) => Number.parseInt(n, 10) || 0);
    return [parts[0] || 0, parts[1] || 0, parts[2] || 0];
  };
  const a = parse(latest);
  const b = parse(current);
  for (let i = 0; i < 3; i++) {
    if (a[i] !== b[i]) return a[i] > b[i];
  }
  return false;
}

export function normalizeMirrorPrefix(raw?: string): string {
  const trimmed = (raw || '').trim();
  if (!trimmed || !/^https?:\/\//i.test(trimmed)) return '';
  return trimmed.endsWith('/') ? trimmed : `${trimmed}/`;
}

async function fetchWithTimeout(
  url: string,
  init: RequestInit,
  timeoutMs: number
): Promise<Response> {
  const ctrl = new AbortController();
  const timer = setTimeout(() => ctrl.abort(), timeoutMs);
  try {
    return await net.fetch(url, {
      ...init,
      credentials: 'omit',
      signal: ctrl.signal,
    });
  } finally {
    clearTimeout(timer);
  }
}

async function detectSystemProxy(): Promise<boolean> {
  try {
    const proxyStr = await session.defaultSession.resolveProxy('https://api.github.com');
    const clean = (proxyStr || '').trim().toUpperCase();
    return Boolean(clean && clean !== 'DIRECT');
  } catch {
    return false;
  }
}

async function fetchDirectLatest(
  currentVersion: string,
  timeoutMs: number
): Promise<{
  latestVersion: string;
  releaseUrl: string;
  directExeUrl: string;
  releaseNotes?: string;
  latencyMs: number;
}> {
  const started = Date.now();
  const resp = await fetchWithTimeout(
    GITHUB_API_LATEST,
    {
      method: 'GET',
      headers: {
        Accept: 'application/vnd.github+json',
        'User-Agent': `OfficeMate-AI/${currentVersion}`,
      },
    },
    timeoutMs
  );
  if (!resp.ok) {
    throw new Error(`HTTP ${resp.status}`);
  }
  const data = (await resp.json()) as {
    tag_name?: string;
    html_url?: string;
    body?: string;
    assets?: Array<{ name?: string; browser_download_url?: string }>;
  };
  const tag = (data.tag_name || '').trim();
  const latestVersion = tag.replace(/^v/i, '');
  if (!/^\d+\.\d+\.\d+$/.test(latestVersion)) {
    throw new Error('GitHub API 返回的版本号格式无效');
  }
  const exeAsset = (data.assets || []).find(
    (a) => typeof a.name === 'string' && a.name.toLowerCase().endsWith('.exe')
  );
  const defaultExeUrl = `${RELEASE_DL_BASE}v${latestVersion}/OfficeMate-AI-Setup-${latestVersion}.exe`;
  return {
    latestVersion,
    releaseUrl: data.html_url || `${RELEASE_PAGE_BASE}v${latestVersion}`,
    directExeUrl: exeAsset?.browser_download_url || defaultExeUrl,
    releaseNotes: typeof data.body === 'string' ? data.body.slice(0, 600) : undefined,
    latencyMs: Date.now() - started,
  };
}

async function fetchMetadataFromMirrors(
  currentVersion: string,
  customPrefix: string
): Promise<{ latestVersion: string; mirrorLabel: string; latencyMs: number }> {
  const candidates = customPrefix
    ? [{ label: '自定义镜像', url: `${customPrefix}${RAW_PACKAGE_URL}` }, ...METADATA_MIRRORS]
    : METADATA_MIRRORS;

  const tasks = candidates.map(async (item) => {
    const started = Date.now();
    const resp = await fetchWithTimeout(
      item.url,
      {
        method: 'GET',
        headers: { 'User-Agent': `OfficeMate-AI/${currentVersion}` },
      },
      6000
    );
    if (!resp.ok) {
      throw new Error(`${item.label} HTTP ${resp.status}`);
    }
    const json = (await resp.json()) as { name?: string; version?: string };
    const ver = (json?.version || '').trim();
    if (json?.name !== 'officemate-ai' || !/^\d+\.\d+\.\d+$/.test(ver)) {
      throw new Error(`${item.label} 返回内容校验失败`);
    }
    return {
      latestVersion: ver,
      mirrorLabel: item.label,
      latencyMs: Date.now() - started,
    };
  });

  try {
    return await Promise.any(tasks);
  } catch {
    throw new Error('所有国内公益镜像源均暂时不可达，请检查网络连接或稍后再试。');
  }
}

async function probeDownloadUrl(
  label: string,
  url: string,
  isDirect: boolean,
  currentVersion: string,
  timeoutMs: number
): Promise<UpdateMirrorOption | null> {
  const started = Date.now();
  try {
    const resp = await fetchWithTimeout(
      url,
      {
        method: 'HEAD',
        headers: { 'User-Agent': `OfficeMate-AI/${currentVersion}` },
      },
      timeoutMs
    );
    if (!resp.ok) return null;
    const ct = (resp.headers.get('content-type') || '').toLowerCase();
    if (ct.includes('text/html') || ct.includes('text/plain')) return null;
    const clRaw = resp.headers.get('content-length');
    if (clRaw) {
      const len = Number.parseInt(clRaw, 10);
      if (Number.isFinite(len) && len > 0 && len < MIN_INSTALLER_BYTES) {
        return null;
      }
    }
    return {
      label,
      url,
      latencyMs: Date.now() - started,
      isDirect,
    };
  } catch {
    return null;
  }
}

async function rankDownloadCandidates(
  directExeUrl: string,
  customPrefix: string,
  currentVersion: string,
  includeDirect: boolean
): Promise<UpdateMirrorOption[]> {
  const mirrors: MirrorEntry[] = customPrefix
    ? [{ label: '自定义加速节点', prefix: customPrefix }, ...RELEASE_MIRRORS]
    : RELEASE_MIRRORS;

  const probeTasks: Array<Promise<UpdateMirrorOption | null>> = mirrors.map((m) =>
    probeDownloadUrl(m.label, `${m.prefix}${directExeUrl}`, false, currentVersion, 5000)
  );
  if (includeDirect) {
    probeTasks.push(probeDownloadUrl('GitHub 直连', directExeUrl, true, currentVersion, 4500));
  }

  const results = await Promise.all(probeTasks);
  const healthy = results.filter((x): x is UpdateMirrorOption => x !== null);
  healthy.sort((a, b) => a.latencyMs - b.latencyMs);

  const top = healthy.slice(0, 4);
  if (includeDirect && !top.some((item) => item.isDirect)) {
    top.push({
      label: 'GitHub 直连',
      url: directExeUrl,
      latencyMs: 0,
      isDirect: true,
    });
  }
  return top;
}

export async function checkUpdatesSmart(
  currentVersion: string,
  mode: UpdateNetworkMode = 'auto',
  customMirrorRaw = ''
): Promise<UpdateCheckResult> {
  const customPrefix = normalizeMirrorPrefix(customMirrorRaw);
  const hasSystemProxy = await detectSystemProxy();

  // Mode 1: Strict GitHub Direct only
  if (mode === 'direct') {
    try {
      const direct = await fetchDirectLatest(currentVersion, 10000);
      const hasUpdate = isNewerVersion(direct.latestVersion, currentVersion);
      return {
        ok: true,
        currentVersion,
        latestVersion: direct.latestVersion,
        hasUpdate,
        releaseUrl: direct.releaseUrl,
        downloadUrl: direct.directExeUrl,
        releaseNotes: direct.releaseNotes,
        networkEnv: hasSystemProxy ? 'system_proxy' : 'direct',
        latencyMs: direct.latencyMs,
        usedMirror: hasSystemProxy ? '系统代理直连' : 'GitHub 直连',
        networkSummary: `${hasSystemProxy ? '系统代理直连' : 'GitHub 直连'} · ${direct.latencyMs}ms`,
        downloadCandidates: hasUpdate
          ? [{ label: 'GitHub 直连', url: direct.directExeUrl, latencyMs: direct.latencyMs, isDirect: true }]
          : [],
      };
    } catch (err) {
      return {
        ok: false,
        currentVersion,
        networkEnv: hasSystemProxy ? 'system_proxy' : 'direct',
        networkSummary: hasSystemProxy ? '系统代理直连失败' : 'GitHub 直连失败（可切换为「智能自动」使用公益加速）',
        error: `直连 GitHub 失败：${err instanceof Error ? err.message : String(err)}`,
      };
    }
  }

  // Mode 2: Force domestic public-welfare mirrors
  if (mode === 'mirror') {
    try {
      const meta = await fetchMetadataFromMirrors(currentVersion, customPrefix);
      const hasUpdate = isNewerVersion(meta.latestVersion, currentVersion);
      const directExeUrl = `${RELEASE_DL_BASE}v${meta.latestVersion}/OfficeMate-AI-Setup-${meta.latestVersion}.exe`;
      const candidates = hasUpdate
        ? await rankDownloadCandidates(directExeUrl, customPrefix, currentVersion, true)
        : [];
      const best = candidates.find((c) => !c.isDirect) || candidates[0];
      const fallbackUrl = customPrefix ? `${customPrefix}${directExeUrl}` : `${RELEASE_MIRRORS[0].prefix}${directExeUrl}`;
      return {
        ok: true,
        currentVersion,
        latestVersion: meta.latestVersion,
        hasUpdate,
        releaseUrl: `${RELEASE_PAGE_BASE}v${meta.latestVersion}`,
        downloadUrl: best?.url || fallbackUrl,
        networkEnv: 'china_mirror',
        usedMirror: best?.label || meta.mirrorLabel,
        latencyMs: best?.latencyMs || meta.latencyMs,
        networkSummary: `国内公益加速（${best?.label || meta.mirrorLabel} · ${best?.latencyMs || meta.latencyMs}ms）`,
        downloadCandidates: candidates,
      };
    } catch (err) {
      return {
        ok: false,
        currentVersion,
        networkEnv: 'china_mirror',
        networkSummary: '国内公益镜像暂不可达',
        error: err instanceof Error ? err.message : String(err),
      };
    }
  }

  // Mode 3: Smart Auto-Detect (fast direct probe -> automatic mirror fallback & fastest download ranking)
  try {
    const direct = await fetchDirectLatest(currentVersion, 3500);
    const hasUpdate = isNewerVersion(direct.latestVersion, currentVersion);
    const envKind: 'system_proxy' | 'direct' = hasSystemProxy ? 'system_proxy' : 'direct';
    const envLabel = hasSystemProxy ? '系统代理直连' : 'GitHub 直连';

    let downloadUrl = direct.directExeUrl;
    let usedMirror = envLabel;
    let usedLatency = direct.latencyMs;
    let downloadCandidates: UpdateMirrorOption[] = [];

    if (hasUpdate) {
      downloadCandidates = await rankDownloadCandidates(direct.directExeUrl, customPrefix, currentVersion, true);
      if (downloadCandidates.length > 0) {
        const best = downloadCandidates[0];
        downloadUrl = best.url;
        usedMirror = best.label;
        usedLatency = best.latencyMs || direct.latencyMs;
      }
    }

    const summary =
      hasUpdate && downloadCandidates.length > 0 && !downloadCandidates[0].isDirect
        ? `${envLabel}可达，下载已优选 ${usedMirror} · ${usedLatency}ms`
        : `${envLabel} · ${direct.latencyMs}ms`;

    return {
      ok: true,
      currentVersion,
      latestVersion: direct.latestVersion,
      hasUpdate,
      releaseUrl: direct.releaseUrl,
      downloadUrl,
      releaseNotes: direct.releaseNotes,
      networkEnv: hasUpdate && downloadCandidates[0] && !downloadCandidates[0].isDirect ? 'china_mirror' : envKind,
      usedMirror,
      latencyMs: usedLatency,
      networkSummary: summary,
      downloadCandidates,
    };
  } catch {
    // Direct check failed/slow -> automatically fall back to domestic public-welfare mirrors
    try {
      const meta = await fetchMetadataFromMirrors(currentVersion, customPrefix);
      const hasUpdate = isNewerVersion(meta.latestVersion, currentVersion);
      const directExeUrl = `${RELEASE_DL_BASE}v${meta.latestVersion}/OfficeMate-AI-Setup-${meta.latestVersion}.exe`;
      const candidates = hasUpdate
        ? await rankDownloadCandidates(directExeUrl, customPrefix, currentVersion, true)
        : [];
      const best = candidates[0];
      const fallbackUrl = customPrefix ? `${customPrefix}${directExeUrl}` : `${RELEASE_MIRRORS[0].prefix}${directExeUrl}`;
      return {
        ok: true,
        currentVersion,
        latestVersion: meta.latestVersion,
        hasUpdate,
        releaseUrl: `${RELEASE_PAGE_BASE}v${meta.latestVersion}`,
        downloadUrl: best?.url || fallbackUrl,
        networkEnv: 'china_mirror',
        usedMirror: best?.label || meta.mirrorLabel,
        latencyMs: best?.latencyMs || meta.latencyMs,
        networkSummary: `国内网络 · 已自动切换公益加速（${best?.label || meta.mirrorLabel} · ${best?.latencyMs || meta.latencyMs}ms）`,
        downloadCandidates: candidates,
      };
    } catch (mirrorErr) {
      return {
        ok: false,
        currentVersion,
        networkEnv: 'china_mirror',
        networkSummary: '直连与国内公益加速均暂不可达',
        error: mirrorErr instanceof Error ? mirrorErr.message : String(mirrorErr),
      };
    }
  }
}
