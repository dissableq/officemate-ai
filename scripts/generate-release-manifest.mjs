import { execSync } from 'node:child_process';
import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';

function parseArgs(argv) {
  const args = { version: '', tag: '', exe: '', outDir: 'release', writeConfig: true };
  for (let i = 0; i < argv.length; i++) {
    const cur = argv[i];
    if (cur === '--version' && argv[i + 1]) {
      args.version = argv[++i].replace(/^v/i, '').trim();
    } else if (cur === '--tag' && argv[i + 1]) {
      args.tag = argv[++i].trim();
    } else if (cur === '--exe' && argv[i + 1]) {
      args.exe = argv[++i].trim();
    } else if (cur === '--out-dir' && argv[i + 1]) {
      args.outDir = argv[++i].trim();
    } else if (cur === '--no-config') {
      args.writeConfig = false;
    }
  }
  return args;
}

function collectReleaseNotes(currentTag) {
  try {
    const tagsRaw = execSync('git tag --sort=-v:refname -l "v*"', { encoding: 'utf8' });
    const prevTag = tagsRaw
      .split(/\r?\n/)
      .map((s) => s.trim())
      .find((s) => s && s !== currentTag);
    const range = prevTag ? `${prevTag}..HEAD` : 'HEAD~10..HEAD';
    let logRaw = '';
    try {
      logRaw = execSync(`git log --no-merges --pretty=format:"- %s" ${range}`, { encoding: 'utf8' });
    } catch {
      logRaw = execSync('git log -n 10 --no-merges --pretty=format:"- %s"', { encoding: 'utf8' });
    }
    const lines = logRaw
      .split(/\r?\n/)
      .map((s) => s.trim())
      .filter((s) => s && !s.includes('chore(release):'));
    if (lines.length > 0) {
      return lines.slice(0, 20).join('\n');
    }
  } catch {
    // ignore git inspection errors in minimal environments
  }
  return `智伴办公 OfficeMate AI ${currentTag} 正式发布。`;
}

function sha256File(filePath) {
  const hash = crypto.createHash('sha256');
  hash.update(fs.readFileSync(filePath));
  return hash.digest('hex').toLowerCase();
}

const args = parseArgs(process.argv.slice(2));
const pkg = JSON.parse(fs.readFileSync('package.json', 'utf8'));
const version = args.version || String(pkg.version || '').replace(/^v/i, '').trim();
if (!/^\d+\.\d+\.\d+$/.test(version)) {
  throw new Error(`Invalid version: ${version}`);
}
const tag = args.tag || `v${version}`;
const outDir = path.resolve(args.outDir);
fs.mkdirSync(outDir, { recursive: true });

let exePath = args.exe ? path.resolve(args.exe) : path.join(outDir, `OfficeMate-AI-Setup-${version}.exe`);
if (!fs.existsSync(exePath)) {
  const matches = fs
    .readdirSync(outDir)
    .filter((name) => name.toLowerCase().endsWith('.exe'));
  if (matches.length === 0) {
    throw new Error(`No installer .exe found at ${exePath} or inside ${outDir}`);
  }
  exePath = path.join(outDir, matches[0]);
}

const fileName = path.basename(exePath);
const fileSize = fs.statSync(exePath).size;
const sha256 = sha256File(exePath);
const releaseNotes = collectReleaseNotes(tag);

const manifest = {
  version,
  tag,
  publishedAt: new Date().toISOString(),
  fileName,
  fileSize,
  sha256,
  releaseNotes,
};

const sumsPath = path.join(outDir, 'SHA256SUMS.txt');
const releaseManifestPath = path.join(outDir, 'latest.json');
fs.writeFileSync(sumsPath, `${sha256}  ${fileName}\n`, 'utf8');
fs.writeFileSync(releaseManifestPath, JSON.stringify(manifest, null, 2) + '\n', 'utf8');

if (args.writeConfig) {
  const configDir = path.resolve('config');
  fs.mkdirSync(configDir, { recursive: true });
  fs.writeFileSync(path.join(configDir, 'latest.json'), JSON.stringify(manifest, null, 2) + '\n', 'utf8');
}

console.log(
  `MANIFEST_READY version=${version} tag=${tag} file=${fileName} size=${fileSize} sha256=${sha256}`
);
