export interface LatestManifest {
  version: string;
  tag: string;
  fileName: string;
  fileSize?: number;
  sha256?: string;
  releaseNotes?: string;
}

export function normalizeMirrorPrefix(raw?: string): string {
  const trimmed = (raw || '').trim();
  if (!trimmed || !/^https?:\/\//i.test(trimmed)) return '';
  return trimmed.endsWith('/') ? trimmed : `${trimmed}/`;
}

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

export function parseLatestManifest(raw: unknown): LatestManifest | null {
  if (!raw || typeof raw !== 'object') return null;
  const obj = raw as Record<string, unknown>;
  const ver = String(obj.version || obj.tag || '').replace(/^v/i, '').trim();
  if (!/^\d+\.\d+\.\d+$/.test(ver)) return null;
  const fileName =
    typeof obj.fileName === 'string' && obj.fileName.trim().toLowerCase().endsWith('.exe')
      ? obj.fileName.trim()
      : `OfficeMate-AI-Setup-${ver}.exe`;
  const sha = typeof obj.sha256 === 'string' && /^[a-f0-9]{64}$/i.test(obj.sha256.trim())
    ? obj.sha256.trim().toLowerCase()
    : undefined;
  const fileSize = typeof obj.fileSize === 'number' && Number.isFinite(obj.fileSize) && obj.fileSize > 0
    ? Math.round(obj.fileSize)
    : undefined;
  return {
    version: ver,
    tag: typeof obj.tag === 'string' && obj.tag.trim() ? obj.tag.trim() : `v${ver}`,
    fileName,
    fileSize,
    sha256: sha,
    releaseNotes: typeof obj.releaseNotes === 'string' ? obj.releaseNotes.slice(0, 2000) : undefined,
  };
}

export function parseSha256Sums(content: string, targetFileName?: string): string | undefined {
  const lines = String(content || '').split(/\r?\n/);
  const targetLow = (targetFileName || '').trim().toLowerCase();
  for (const line of lines) {
    const match = /^([a-f0-9]{64})\s+\*?(.+)$/i.exec(line.trim());
    if (!match) continue;
    const hash = match[1].toLowerCase();
    const fname = match[2].trim().toLowerCase();
    if (!targetLow || fname === targetLow || fname.endsWith(`/${targetLow}`)) {
      return hash;
    }
  }
  return undefined;
}
