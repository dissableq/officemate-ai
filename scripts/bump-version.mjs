import { execSync } from 'node:child_process';
import fs from 'node:fs';

function parseSemver(str) {
  const cleaned = String(str || '').trim().replace(/^v/, '');
  const match = /^(\d+)\.(\d+)\.(\d+)$/.exec(cleaned);
  if (!match) return null;
  return [Number(match[1]), Number(match[2]), Number(match[3])];
}

function compareSemver(a, b) {
  for (let i = 0; i < 3; i++) {
    if (a[i] !== b[i]) return a[i] < b[i] ? -1 : 1;
  }
  return 0;
}

const pkg = JSON.parse(fs.readFileSync('package.json', 'utf8'));
const pkgVer = parseSemver(pkg.version);
if (!pkgVer) {
  throw new Error(`Invalid package.json version: ${pkg.version}`);
}

const ref = process.env.GITHUB_REF || '';
let version = '';
let tagName = '';
let shouldCommit = 'false';

if (ref.startsWith('refs/tags/v')) {
  tagName = process.env.GITHUB_REF_NAME || ref.slice('refs/tags/'.length);
  version = tagName.replace(/^v/, '');
  shouldCommit = 'false';
} else {
  const rawTags = execSync('git tag -l "v*"', { encoding: 'utf8' });
  let maxTagVer = [0, 0, 0];
  for (const line of rawTags.split(/\r?\n/)) {
    const parsed = parseSemver(line);
    if (parsed && compareSemver(parsed, maxTagVer) > 0) {
      maxTagVer = parsed;
    }
  }

  let nextTuple;
  if (compareSemver(pkgVer, maxTagVer) > 0) {
    nextTuple = pkgVer;
  } else {
    const base = compareSemver(pkgVer, maxTagVer) >= 0 ? pkgVer : maxTagVer;
    let headMsg = '';
    try {
      headMsg = execSync('git log -1 --pretty=%B', { encoding: 'utf8' });
    } catch {
      headMsg = '';
    }
    if (/\[major\]/i.test(headMsg)) {
      nextTuple = [base[0] + 1, 0, 0];
    } else if (/\[minor\]/i.test(headMsg)) {
      nextTuple = [base[0], base[1] + 1, 0];
    } else {
      nextTuple = [base[0], base[1], base[2] + 1];
    }
  }

  version = nextTuple.join('.');
  tagName = `v${version}`;
  shouldCommit = 'true';
}

console.log(`Resolved version: ${version}, tag: ${tagName}, should_commit: ${shouldCommit}`);

if (process.env.GITHUB_OUTPUT) {
  fs.appendFileSync(
    process.env.GITHUB_OUTPUT,
    `version=${version}\ntag=${tagName}\nshould_commit=${shouldCommit}\n`,
    'utf8'
  );
}
