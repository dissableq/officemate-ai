import { app, net, shell } from 'electron';
import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import type { UpdateDownloadProgress, UpdateMirrorOption } from '../src/types';
import { logger } from './logger';

const activeDownloads = new Map<string, AbortController>();
const MIN_VALID_BYTES = 10_000_000;
const STALL_TIMEOUT_MS = 30_000;

function sanitizeFileName(raw?: string): string {
  const base = path.basename((raw || 'OfficeMate-AI-Setup.exe').trim());
  const cleaned = base.replace(/[^a-zA-Z0-9._-]/g, '_');
  return cleaned.toLowerCase().endsWith('.exe') ? cleaned : `${cleaned}.exe`;
}

function getUpdateTempDir(): string {
  const dir = path.join(app.getPath('temp'), 'officemate-updates');
  fs.mkdirSync(dir, { recursive: true });
  return dir;
}

async function downloadFromSingleUrl(
  downloadId: string,
  candidate: UpdateMirrorOption,
  targetPath: string,
  expectedSize: number | undefined,
  expectedSha256: string | undefined,
  signal: AbortSignal,
  onProgress: (p: UpdateDownloadProgress) => void
): Promise<{ sha256Verified: boolean }> {
  const tmpPath = `${targetPath}.part`;
  const localCtrl = new AbortController();
  const onParentAbort = () => localCtrl.abort();
  signal.addEventListener('abort', onParentAbort, { once: true });

  let stallTimer = setTimeout(() => localCtrl.abort(), STALL_TIMEOUT_MS);
  const resetStall = () => {
    clearTimeout(stallTimer);
    stallTimer = setTimeout(() => localCtrl.abort(), STALL_TIMEOUT_MS);
  };

  let fileStream: fs.WriteStream | null = null;
  try {
    onProgress({
      downloadId,
      status: 'starting',
      percent: 0,
      receivedBytes: 0,
      totalBytes: expectedSize || 0,
      bytesPerSec: 0,
      activeMirror: candidate.label,
    });

    const resp = await net.fetch(candidate.url, {
      method: 'GET',
      credentials: 'omit',
      headers: { 'User-Agent': `OfficeMate-AI/${app.getVersion()}` },
      signal: localCtrl.signal,
    });
    if (!resp.ok || !resp.body) {
      throw new Error(`HTTP ${resp.status}`);
    }

    const ct = (resp.headers.get('content-type') || '').toLowerCase();
    if (ct.includes('text/html')) {
      throw new Error('镜像返回了异常网页，已自动切换下一节点');
    }

    const headerLen = Number.parseInt(resp.headers.get('content-length') || '0', 10);
    const totalBytes = headerLen > 0 ? headerLen : (expectedSize || 0);
    if (totalBytes > 0 && totalBytes < MIN_VALID_BYTES) {
      throw new Error(`下载体积异常（${totalBytes} 字节）`);
    }

    fileStream = fs.createWriteStream(tmpPath);
    const hasher = crypto.createHash('sha256');
    const reader = resp.body.getReader();

    let receivedBytes = 0;
    const startedAt = Date.now();
    let lastEmitAt = 0;

    while (true) {
      resetStall();
      const { done, value } = await reader.read();
      if (done) break;
      if (value && value.byteLength > 0) {
        const buf = Buffer.from(value);
        hasher.update(buf);
        if (!fileStream.write(buf)) {
          await new Promise<void>((resolve) => fileStream?.once('drain', resolve));
        }
        receivedBytes += buf.byteLength;
        const now = Date.now();
        if (now - lastEmitAt >= 200) {
          lastEmitAt = now;
          const elapsedSec = Math.max(0.1, (now - startedAt) / 1000);
          onProgress({
            downloadId,
            status: 'downloading',
            percent: totalBytes > 0 ? Math.min(99, Math.round((receivedBytes / totalBytes) * 100)) : 0,
            receivedBytes,
            totalBytes,
            bytesPerSec: Math.round(receivedBytes / elapsedSec),
            activeMirror: candidate.label,
          });
        }
      }
    }

    await new Promise<void>((resolve, reject) => {
      fileStream?.end((err?: Error | null) => (err ? reject(err) : resolve()));
    });
    fileStream = null;

    if (receivedBytes < MIN_VALID_BYTES) {
      throw new Error('安装包下载不完整（文件过小）');
    }

    onProgress({
      downloadId,
      status: 'verifying',
      percent: 99,
      receivedBytes,
      totalBytes: totalBytes || receivedBytes,
      bytesPerSec: 0,
      activeMirror: candidate.label,
    });

    const actualHash = hasher.digest('hex').toLowerCase();
    let sha256Verified = false;
    if (expectedSha256) {
      if (actualHash !== expectedSha256.trim().toLowerCase()) {
        throw new Error('安装包 SHA256 校验未通过，已丢弃文件并切换线路');
      }
      sha256Verified = true;
    }

    if (fs.existsSync(targetPath)) fs.unlinkSync(targetPath);
    fs.renameSync(tmpPath, targetPath);

    onProgress({
      downloadId,
      status: 'ready',
      percent: 100,
      receivedBytes,
      totalBytes: totalBytes || receivedBytes,
      bytesPerSec: 0,
      activeMirror: candidate.label,
      filePath: targetPath,
      sha256Verified,
    });
    return { sha256Verified };
  } catch (err) {
    if (fileStream) {
      try {
        fileStream.destroy();
      } catch {
        // ignore
      }
    }
    if (fs.existsSync(tmpPath)) {
      try {
        fs.unlinkSync(tmpPath);
      } catch {
        // ignore
      }
    }
    throw err;
  } finally {
    clearTimeout(stallTimer);
    signal.removeEventListener('abort', onParentAbort);
  }
}

export async function startUpdateDownload(
  args: {
    downloadId: string;
    candidates: UpdateMirrorOption[];
    fallbackUrl?: string;
    fileName?: string;
    expectedSha256?: string;
    expectedSize?: number;
  },
  onProgress: (p: UpdateDownloadProgress) => void
): Promise<{ ok: boolean; filePath?: string; sha256Verified?: boolean; error?: string }> {
  const { downloadId } = args;
  const existing = activeDownloads.get(downloadId);
  if (existing) existing.abort();

  const ctrl = new AbortController();
  activeDownloads.set(downloadId, ctrl);

  const list: UpdateMirrorOption[] = [...(args.candidates || [])];
  if (list.length === 0 && args.fallbackUrl) {
    list.push({ label: '默认线路', url: args.fallbackUrl, latencyMs: 0, isDirect: false });
  }
  if (list.length === 0) {
    activeDownloads.delete(downloadId);
    return { ok: false, error: '没有可用的下载线路。' };
  }

  const targetPath = path.join(getUpdateTempDir(), sanitizeFileName(args.fileName));
  let lastError = '下载失败';

  try {
    for (const candidate of list) {
      if (ctrl.signal.aborted) {
        onProgress({
          downloadId,
          status: 'cancelled',
          percent: 0,
          receivedBytes: 0,
          totalBytes: args.expectedSize || 0,
          bytesPerSec: 0,
        });
        return { ok: false, error: '已取消下载' };
      }
      try {
        logger.info('updater', `Downloading update via ${candidate.label}: ${candidate.url}`);
        const res = await downloadFromSingleUrl(
          downloadId,
          candidate,
          targetPath,
          args.expectedSize,
          args.expectedSha256,
          ctrl.signal,
          onProgress
        );
        logger.info('updater', `Update downloaded ready at ${targetPath} (sha256Verified=${res.sha256Verified})`);
        return { ok: true, filePath: targetPath, sha256Verified: res.sha256Verified };
      } catch (err) {
        if (ctrl.signal.aborted) {
          onProgress({
            downloadId,
            status: 'cancelled',
            percent: 0,
            receivedBytes: 0,
            totalBytes: args.expectedSize || 0,
            bytesPerSec: 0,
          });
          return { ok: false, error: '已取消下载' };
        }
        lastError = `${candidate.label}: ${err instanceof Error ? err.message : String(err)}`;
        logger.warn('updater', `Mirror failed -> ${lastError}`);
      }
    }

    onProgress({
      downloadId,
      status: 'error',
      percent: 0,
      receivedBytes: 0,
      totalBytes: args.expectedSize || 0,
      bytesPerSec: 0,
      error: lastError,
    });
    return { ok: false, error: lastError };
  } finally {
    activeDownloads.delete(downloadId);
  }
}

export function cancelUpdateDownload(downloadId: string): void {
  const ctrl = activeDownloads.get(downloadId);
  if (ctrl) {
    ctrl.abort();
    activeDownloads.delete(downloadId);
  }
}

export async function installDownloadedUpdate(
  filePath: string,
  quitApp: () => void
): Promise<{ ok: boolean; error?: string }> {
  const normalized = path.resolve(String(filePath || ''));
  const tempRoot = path.resolve(getUpdateTempDir());
  if (!normalized.startsWith(tempRoot + path.sep) || !fs.existsSync(normalized)) {
    return { ok: false, error: '安装包文件不存在或路径无效，请重新下载。' };
  }
  try {
    logger.info('updater', `Launching installer: ${normalized}`);
    const openErr = await shell.openPath(normalized);
    if (openErr) {
      return { ok: false, error: `启动安装程序失败：${openErr}` };
    }
    setTimeout(() => quitApp(), 350);
    return { ok: true };
  } catch (err) {
    return { ok: false, error: `启动安装程序失败：${err instanceof Error ? err.message : String(err)}` };
  }
}
