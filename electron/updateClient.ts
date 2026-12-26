import { net, session } from 'electron';
import type {
  RegistryMirrorEntry,
  UpdateCheckResult,
  UpdateMirrorOption,
  UpdateNetworkMode,
} from '../src/types';
import { getActiveRegistry } from './registryClient';
import {
  isNewerVersion,
  normalizeMirrorPrefix,
  parseLatestManifest,
  parseSha256Sums,
  type LatestManifest,
} from './updateUtils';

const REPO_SLUG = 'dissableq/officemate-ai';
const GITHUB_API_LATEST = `https://api.github.com/repos/${REPO_SLUG}/releases/latest`;
const LATEST_MANIFEST_PATH = 'config/latest.json';
const RAW_PACKAGE_PATH = 'package.json';
const RAW_BASE = `https://raw.githubusercontent.com/${REPO_SLUG}/main/`;
const RELEASE_PAGE_BASE = `https://github.com/${REPO_SLUG}/releases/tag/`;
const RELEASE_DL_BASE = `https://github.com/${REPO_SLUG}/releases/download/`;

const MIN_INSTALLER_BYTES = 10_000_000;

export { isNewerVersion, normalizeMirrorPrefix, parseLatestManifest, parseSha256Sums, type LatestManifest };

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
  fileName: string;
  fileSize?: number;
  sha256?: string;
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
    assets?: Array<{ name?: string; size?: number; browser_download_url?: string }>;
  };
  const tag = (data.tag_name || '').trim();
  const latestVersion = tag.replace(/^v/i, '');
  if (!/^\d+\.\d+\.\d+$/.test(latestVersion)) {
    throw new Error('GitHub API 返回的版本号格式无效');
  }
  const assets = data.assets || [];
  const exeAsset = assets.find((a) => typeof a.name === 'string' && a.name.toLowerCase().endsWith('.exe'));
  const fileName = exeAsset?.name || `OfficeMate-AI-Setup-${latestVersion}.exe`;
  const directExeUrl = exeAsset?.browser_download_url || `${RELEASE_DL_BASE}v${latestVersion}/${fileName}`;
  let sha256: string | undefined;
  let releaseNotes = typeof data.body === 'string' ? data.body.slice(0, 1200) : undefined;
  let fileSize = typeof exeAsset?.size === 'number' && exeAsset.size > 0 ? exeAsset.size : undefined;

  const latestJsonAsset = assets.find((a) => a.name?.toLowerCase() === 'latest.json');
  if (latestJsonAsset?.browser_download_url) {
    try {
      const mResp = await fetchWithTimeout(latestJsonAsset.browser_download_url, { method: 'GET' }, 3500);
      if (mResp.ok) {
        const parsed = parseLatestManifest(await mResp.json());
        if (parsed) {
          sha256 = parsed.sha256 || sha256;
          fileSize = parsed.fileSize || fileSize;
          if (parsed.releaseNotes) releaseNotes = parsed.releaseNotes;
        }
      }
    } catch {
      // ignore optional manifest fetch failure
    }
  }

  if (!sha256) {
    const sumAsset = assets.find((a) => a.name?.toLowerCase() === 'sha256sums.txt');
    if (sumAsset?.browser_download_url) {
      try {
        const sResp = await fetchWithTimeout(sumAsset.browser_download_url, { method: 'GET' }, 3000);
        if (sResp.ok) {
          sha256 = parseSha256Sums(await sResp.text(), fileName);
        }
      } catch {
        // ignore optional checksum fetch failure
      }
    }
  }

  return {
    latestVersion,
    releaseUrl: data.html_url || `${RELEASE_PAGE_BASE}v${latestVersion}`,
    directExeUrl,
    fileName,
    fileSize,
    sha256,
    releaseNotes,
    latencyMs: Date.now() - started,
  };
}

function buildMetadataCandidates(relPath: string, customPrefix: string): Array<{ label: string; url: string }> {
  const reg = getActiveRegistry();
  const base = reg.metadataMirrors.map((m) => ({
    label: m.label,
    url: m.urlTemplate.replace('{path}', relPath),
  }));
  if (customPrefix) {
    return [{ label: '自定义镜像', url: `${customPrefix}${RAW_BASE}${relPath}` }, ...base];
  }
  return base;
}

async function fetchMetadataFromMirrors(
  currentVersion: string,
  customPrefix: string
): Promise<{
  latestVersion: string;
  fileName: string;
  fileSize?: number;
  sha256?: string;
  releaseNotes?: string;
  mirrorLabel: string;
  latencyMs: number;
}> {
  const manifestTasks = buildMetadataCandidates(LATEST_MANIFEST_PATH, customPrefix).map(async (item) => {
    const started = Date.now();
    const resp = await fetchWithTimeout(
      item.url,
      { method: 'GET', headers: { 'User-Agent': `OfficeMate-AI/${currentVersion}` } },
      5500
    );
    if (!resp.ok) throw new Error(`${item.label} HTTP ${resp.status}`);
    const parsed = parseLatestManifest(await resp.json());
    if (!parsed) throw new Error(`${item.label} latest.json 校验失败`);
    return {
      latestVersion: parsed.version,
      fileName: parsed.fileName,
      fileSize: parsed.fileSize,
      sha256: parsed.sha256,
      releaseNotes: parsed.releaseNotes,
      mirrorLabel: item.label,
      latencyMs: Date.now() - started,
    };
  });

  try {
    return await Promise.any(manifestTasks);
  } catch {
    // Graceful fallback to legacy package.json check
  }

  const pkgTasks = buildMetadataCandidates(RAW_PACKAGE_PATH, customPrefix).map(async (item) => {
    const started = Date.now();
    const resp = await fetchWithTimeout(
      item.url,
      { method: 'GET', headers: { 'User-Agent': `OfficeMate-AI/${currentVersion}` } },
      5500
    );
    if (!resp.ok) throw new Error(`${item.label} HTTP ${resp.status}`);
    const json = (await resp.json()) as { name?: string; version?: string };
    const ver = (json?.version || '').trim();
    if (json?.name !== 'officemate-ai' || !/^\d+\.\d+\.\d+$/.test(ver)) {
      throw new Error(`${item.label} 返回内容校验失败`);
    }
    return {
      latestVersion: ver,
      fileName: `OfficeMate-AI-Setup-${ver}.exe`,
      mirrorLabel: item.label,
      latencyMs: Date.now() - started,
    };
  });

  try {
    return await Promise.any(pkgTasks);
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
      { method: 'HEAD', headers: { 'User-Agent': `OfficeMate-AI/${currentVersion}` } },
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
    return { label, url, latencyMs: Date.now() - started, isDirect };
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
  const baseMirrors: RegistryMirrorEntry[] = getActiveRegistry().releaseMirrors;
  const mirrors: RegistryMirrorEntry[] = customPrefix
    ? [{ label: '自定义加速节点', prefix: customPrefix }, ...baseMirrors]
    : baseMirrors;

  const probeTasks: Array<Promise<UpdateMirrorOption | null>> = mirrors.map((m) =>
    probeDownloadUrl(m.label, `${m.prefix}${directExeUrl}`, false, currentVersion, 5000)
  );
  if (includeDirect) {
    probeTasks.push(probeDownloadUrl('GitHub 直连', directExeUrl, true, currentVersion, 4500));
  }

  const results = await Promise.all(probeTasks);
  const healthy = results.filter((x): x is UpdateMirrorOption => x !== null);
  healthy.sort((a, b) => a.latencyMs - b.latencyMs);

  const top = healthy.slice(0, 5);
  if (includeDirect && !top.some((item) => item.isDirect)) {
    top.push({ label: 'GitHub 直连', url: directExeUrl, latencyMs: 0, isDirect: true });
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
        fileName: direct.fileName,
        fileSize: direct.fileSize,
        sha256: direct.sha256,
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

  if (mode === 'mirror') {
    try {
      const meta = await fetchMetadataFromMirrors(currentVersion, customPrefix);
      const hasUpdate = isNewerVersion(meta.latestVersion, currentVersion);
      const directExeUrl = `${RELEASE_DL_BASE}v${meta.latestVersion}/${meta.fileName}`;
      const candidates = hasUpdate
        ? await rankDownloadCandidates(directExeUrl, customPrefix, currentVersion, true)
        : [];
      const best = candidates.find((c) => !c.isDirect) || candidates[0];
      const firstMirror = getActiveRegistry().releaseMirrors[0]?.prefix || 'https://gh-proxy.org/';
      const fallbackUrl = customPrefix ? `${customPrefix}${directExeUrl}` : `${firstMirror}${directExeUrl}`;
      return {
        ok: true,
        currentVersion,
        latestVersion: meta.latestVersion,
        hasUpdate,
        releaseUrl: `${RELEASE_PAGE_BASE}v${meta.latestVersion}`,
        downloadUrl: best?.url || fallbackUrl,
        fileName: meta.fileName,
        fileSize: meta.fileSize,
        sha256: meta.sha256,
        releaseNotes: meta.releaseNotes,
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

  // Smart Auto-Detect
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
        downloadUrl = downloadCandidates[0].url;
        usedMirror = downloadCandidates[0].label;
        usedLatency = downloadCandidates[0].latencyMs || direct.latencyMs;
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
      fileName: direct.fileName,
      fileSize: direct.fileSize,
      sha256: direct.sha256,
      releaseNotes: direct.releaseNotes,
      networkEnv: hasUpdate && downloadCandidates[0] && !downloadCandidates[0].isDirect ? 'china_mirror' : envKind,
      usedMirror,
      latencyMs: usedLatency,
      networkSummary: summary,
      downloadCandidates,
    };
  } catch {
    try {
      const meta = await fetchMetadataFromMirrors(currentVersion, customPrefix);
      const hasUpdate = isNewerVersion(meta.latestVersion, currentVersion);
      const directExeUrl = `${RELEASE_DL_BASE}v${meta.latestVersion}/${meta.fileName}`;
      const candidates = hasUpdate
        ? await rankDownloadCandidates(directExeUrl, customPrefix, currentVersion, true)
        : [];
      const best = candidates[0];
      const firstMirror = getActiveRegistry().releaseMirrors[0]?.prefix || 'https://gh-proxy.org/';
      const fallbackUrl = customPrefix ? `${customPrefix}${directExeUrl}` : `${firstMirror}${directExeUrl}`;
      return {
        ok: true,
        currentVersion,
        latestVersion: meta.latestVersion,
        hasUpdate,
        releaseUrl: `${RELEASE_PAGE_BASE}v${meta.latestVersion}`,
        downloadUrl: best?.url || fallbackUrl,
        fileName: meta.fileName,
        fileSize: meta.fileSize,
        sha256: meta.sha256,
        releaseNotes: meta.releaseNotes,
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
