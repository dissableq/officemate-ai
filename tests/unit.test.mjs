import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { test } from 'node:test';
import { buildSync } from 'esbuild';

const outDir = path.resolve('dist-electron', '_unit_tests');
fs.mkdirSync(outDir, { recursive: true });

function loadTsModule(relEntry, outName) {
  const outfile = path.join(outDir, outName);
  buildSync({
    entryPoints: [relEntry],
    bundle: true,
    platform: 'node',
    format: 'cjs',
    outfile,
  });
  return import(`file:///${outfile.replace(/\\/g, '/')}?t=${Date.now()}`);
}

const [
  privacyMod,
  promptMod,
  readyMod,
  webScriptMod,
  updateUtilsMod,
] = await Promise.all([
  loadTsModule('src/utils/privacyRedactor.ts', 'privacyRedactor.cjs'),
  loadTsModule('src/utils/promptBuilder.ts', 'promptBuilder.cjs'),
  loadTsModule('src/utils/providerReady.ts', 'providerReady.cjs'),
  loadTsModule('src/utils/webAiScripts.ts', 'webAiScripts.cjs'),
  loadTsModule('electron/updateUtils.ts', 'updateUtils.cjs'),
]);

test('privacyRedactor masks phone, id card, bank card, and email', () => {
  const raw = '联系手机 13812345678，邮箱 test.user@example.com，身份证 110101199001011234，银行卡 6222021234567890123';
  const res = privacyMod.redactSensitiveText(raw);
  assert.equal(res.count, 4);
  assert.ok(!res.redactedText.includes('13812345678'));
  assert.ok(!res.redactedText.includes('test.user@example.com'));
  assert.ok(!res.redactedText.includes('110101199001011234'));
  assert.ok(!res.redactedText.includes('6222021234567890123'));
  const summary = privacyMod.formatRedactionSummary(res);
  assert.ok(summary.includes('4 处'));
});

test('promptBuilder uses usedStartRow and usedStartCol for non-A1 Excel preview', () => {
  const ctx = {
    app: 'excel',
    connected: true,
    openApps: ['excel'],
    activeWindow: null,
    undoAvailable: 0,
    workbookName: 'report.xlsx',
    sheetName: 'Data',
    sheetNames: ['Data'],
    selectionAddress: 'C5:D6',
    effectiveAddress: 'C5:D6',
    usedRangeAddress: 'C5:E8',
    usedStartRow: 5,
    usedStartCol: 3,
    usedRowCount: 4,
    usedColCount: 3,
    startRow: 5,
    startCol: 3,
    rowCount: 2,
    colCount: 2,
    values: [['项目', '数值'], ['A', 100]],
    sheetPreviewValues: [['项目', '数值', '备注'], ['A', 100, 'ok']],
  };
  const serialized = promptMod.serializeOfficeContext(ctx, 'document');
  assert.ok(serialized.includes('列坐标: | 行号 | C | D | E |'), `Unexpected sheet preview coords in:\n${serialized}`);
  assert.ok(serialized.includes('| 5 | 项目 | 数值 | 备注 |'));
  assert.ok(serialized.includes('| 6 | A | 100 | ok |'));
});

test('providerReady gates local endpoints and API keys properly', () => {
  assert.equal(readyMod.isLocalEndpoint('http://127.0.0.1:11434/v1'), true);
  assert.equal(readyMod.isLocalEndpoint('https://api.deepseek.com/v1'), false);
  assert.equal(
    readyMod.isModelProfileReady({ id: '1', name: 'Ollama', provider: 'openai', baseUrl: 'http://localhost:11434/v1', apiKey: '', model: 'qwen2.5' }),
    true
  );
  assert.equal(
    readyMod.isModelProfileReady({ id: '2', name: 'DeepSeek', provider: 'openai', baseUrl: 'https://api.deepseek.com/v1', apiKey: '', model: 'deepseek-chat' }),
    false
  );
  assert.equal(
    readyMod.isModelProfileReady({ id: '3', name: 'DeepSeek', provider: 'openai', baseUrl: 'https://api.deepseek.com/v1', apiKey: 'sk-123', model: 'deepseek-chat' }),
    true
  );
  assert.equal(
    readyMod.isWebAiSiteReady({ id: 'w1', name: 'DS', url: 'https://chat.deepseek.com', partition: 'persist:ds', enabled: true, accountBound: false }),
    false
  );
  assert.equal(
    readyMod.isWebAiSiteReady({ id: 'w2', name: 'DS', url: 'https://chat.deepseek.com', partition: 'persist:ds', enabled: true, accountBound: true }),
    true
  );
});

test('webAiScripts merges preset selectors with defaults and generates valid JS snippets', () => {
  const registry = {
    schemaVersion: 1,
    updatedAt: '2026-12-26',
    releaseMirrors: [],
    metadataMirrors: [],
    defaultWebSelectors: {
      input: ['textarea'],
      sendButton: ['button[type="submit"]'],
      reply: ['.markdown'],
    },
    modelPresets: [],
    webAiPresets: [
      {
        key: 'deepseek-web',
        name: 'DeepSeek',
        url: 'https://chat.deepseek.com',
        partition: 'persist:webai-deepseek',
        hint: '',
        selectors: {
          input: ['#chat-input'],
          reply: ['.ds-markdown'],
        },
      },
    ],
  };
  const sel = webScriptMod.resolveSelectorsForSite(
    { id: 'builtin_deepseek-web', name: 'DS', url: 'https://chat.deepseek.com', partition: 'persist:webai-deepseek', enabled: true, presetKey: 'deepseek-web', accountBound: true },
    registry
  );
  assert.deepEqual(sel.input, ['#chat-input', 'textarea']);
  assert.deepEqual(sel.reply, ['.ds-markdown', '.markdown']);
  const injectJs = webScriptMod.buildInjectPromptScript('你好 "world"', sel, true);
  assert.ok(injectJs.includes('#chat-input'));
  assert.ok(injectJs.includes('const shouldSend = true;'));
  const extractJs = webScriptMod.buildExtractReplyScript(sel);
  assert.ok(extractJs.includes('.ds-markdown'));
});

test('updateUtils handles semver comparison, mirror prefix normalization, manifest & SHA256SUMS', () => {
  assert.equal(updateUtilsMod.isNewerVersion('0.3.0', '0.2.4'), true);
  assert.equal(updateUtilsMod.isNewerVersion('v1.0.0', '0.9.9'), true);
  assert.equal(updateUtilsMod.isNewerVersion('0.2.4', '0.2.4'), false);
  assert.equal(updateUtilsMod.isNewerVersion('0.2.3', '0.2.4'), false);

  assert.equal(updateUtilsMod.normalizeMirrorPrefix('https://gh-proxy.org'), 'https://gh-proxy.org/');
  assert.equal(updateUtilsMod.normalizeMirrorPrefix('ftp://bad.host'), '');
  assert.equal(updateUtilsMod.normalizeMirrorPrefix(''), '');

  const validHash = 'a'.repeat(64);
  const manifest = updateUtilsMod.parseLatestManifest({
    version: 'v0.3.1',
    fileName: 'OfficeMate-AI-Setup-0.3.1.exe',
    fileSize: 95000000,
    sha256: validHash.toUpperCase(),
    releaseNotes: 'Fix bugs',
  });
  assert.ok(manifest);
  assert.equal(manifest.version, '0.3.1');
  assert.equal(manifest.sha256, validHash);
  assert.equal(manifest.fileSize, 95000000);
  assert.equal(updateUtilsMod.parseLatestManifest({ version: 'invalid' }), null);

  const sums = `${validHash}  OfficeMate-AI-Setup-0.3.1.exe\n${'b'.repeat(64)}  other.exe\n`;
  assert.equal(updateUtilsMod.parseSha256Sums(sums, 'OfficeMate-AI-Setup-0.3.1.exe'), validHash);
  assert.equal(updateUtilsMod.parseSha256Sums(sums, 'missing.exe'), undefined);
});

test('promptBuilder serializes Word activeTable cursor, tablesPreview, pageLayout, and new schemas', () => {
  const ctx = {
    app: 'word',
    connected: true,
    openApps: ['word'],
    activeWindow: null,
    undoAvailable: 0,
    documentName: '合同.docx',
    hasSelection: false,
    paragraphCount: 12,
    tableCount: 1,
    pageCount: 2,
    wordCount: 520,
    inTable: true,
    activeTable: {
      tableIndex: 1,
      rowCount: 3,
      colCount: 2,
      startRow: 2,
      endRow: 2,
      startCol: 2,
      endCol: 2,
      cellText: '第一条 第二条',
      cellCursorOffset: 4,
      cellCursorEndOffset: 4,
      cellTextWithCursor: '第一条 │第二条',
    },
    tablesPreview: [
      {
        tableIndex: 1,
        rowCount: 3,
        colCount: 2,
        uniform: true,
        allowBreakAcrossPages: true,
        repeatHeaderRow: true,
        previewRows: [['项目', '条款'], ['交付', '第一条 第二条']],
      },
    ],
    pageLayout: {
      orientation: 'portrait',
      paperSize: 'A4',
      pageWidthCm: 21,
      pageHeightCm: 29.7,
      columns: 2,
      marginsCm: { top: 2.54, bottom: 2.54, left: 3.18, right: 3.18 },
    },
  };
  const serialized = promptMod.serializeOfficeContext(ctx, 'document');
  assert.ok(serialized.includes('表格 #1（共 3 行 × 2 列），当前位置：第 2 行第 2 列'));
  assert.ok(serialized.includes('第一条 │第二条'));
  assert.ok(serialized.includes('允许跨页断行，表头跨页重复'));
  assert.ok(serialized.includes('分栏 2 栏'));

  const sysPrompt = promptMod.buildApiSystemPrompt(ctx, 'document');
  assert.ok(sysPrompt.includes('word.insert_break'));
  assert.ok(sysPrompt.includes('word.edit_table_structure'));
  assert.ok(sysPrompt.includes('word.update_table_cells'));
  assert.ok(sysPrompt.includes('splitAtCursor'));
});

test.after(() => {
  fs.rmSync(outDir, { recursive: true, force: true });
});
