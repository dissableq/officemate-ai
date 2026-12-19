import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { buildSync } from 'esbuild';

const outFile = path.resolve('dist-electron', '_verify_parser.cjs');
buildSync({
  entryPoints: ['src/utils/actionParser.ts'],
  bundle: true,
  platform: 'node',
  format: 'cjs',
  outfile: outFile,
});

const { parseAiResponseToActionPlan, stripOfficeActionBlocks } = await import(`file:///${outFile.replace(/\\/g, '/')}`);

// 1. office-actions JSON fenced block
const r1 = `这是你要的公式说明：\n\`\`\`office-actions\n{\n  "summary": "在 G 列添加合计",\n  "actions": [\n    { "type": "excel.write_formulas", "title": "写入 SUM", "params": { "range": "G2:G7", "formulas": [["=SUM(C2:F2)"]] } }\n  ]\n}\n\`\`\``;
const p1 = parseAiResponseToActionPlan(r1, 'excel');
assert.ok(p1, 'Should parse office-actions block');
assert.equal(p1.summary, '在 G 列添加合计');
assert.equal(p1.actions.length, 1);
assert.equal(p1.actions[0].type, 'excel.write_formulas');
assert.equal(stripOfficeActionBlocks(r1), '这是你要的公式说明：');

// 2. Markdown table fallback for Excel
const r2 = `| 区域 | 销售额 |\n| --- | --- |\n| 华东 | 128000 |\n| 华南 | 154000 |`;
const p2 = parseAiResponseToActionPlan(r2, 'excel');
assert.ok(p2, 'Should parse Markdown table for Excel');
assert.equal(p2.actions[0].type, 'excel.write_values');
assert.deepEqual(p2.actions[0].params.values, [
  ['区域', '销售额'],
  ['华东', 128000],
  ['华南', 154000],
]);

// 3. Markdown table fallback for Word & PPT
const p3 = parseAiResponseToActionPlan(r2, 'word');
assert.ok(p3, 'Should parse Markdown table for Word');
assert.equal(p3.actions[0].type, 'word.insert_table');

const p3Ppt = parseAiResponseToActionPlan(r2, 'ppt');
assert.ok(p3Ppt, 'Should parse Markdown table for PPT');
assert.equal(p3Ppt.actions[0].type, 'ppt.add_table');

// 4. Formula lines extraction
const r4 = `可以用下面三条公式：\n=SUM(B2:E2)\n=SUM(B3:E3)\n=AVERAGE(B2:B3)`;
const p4 = parseAiResponseToActionPlan(r4, 'excel');
assert.ok(p4, 'Should extract Excel formula lines');
assert.equal(p4.actions[0].type, 'excel.write_formulas');
assert.equal((p4.actions[0].params.formulas || []).length, 3);

// 5. Plain text fallback for Word when enabled
const p5 = parseAiResponseToActionPlan('经修订后的合同条款如下。', 'word', true);
assert.ok(p5, 'Should allow text fallback for Word');
assert.equal(p5.actions[0].type, 'word.replace_selection');

// 6. Relaxed JSON with trailing commas in json block & clean stripping
const r6 = `已完成排版方案：\n\`\`\`json\n{\n  "summary": "商务一键排版",\n  "actions": [\n    { "type": "word.auto_typeset", "params": { "preset": "business", }, },\n  ],\n}\n\`\`\``;
const p6 = parseAiResponseToActionPlan(r6, 'word');
assert.ok(p6, 'Should parse relaxed trailing-comma JSON');
assert.equal(p6.actions[0].type, 'word.auto_typeset');
assert.equal(stripOfficeActionBlocks(r6), '已完成排版方案：');

// 7. Embedded unfenced JSON containing actions
const r7 = `好的，操作如下：{"summary":"整表美化","actions":[{"type":"excel.format_sheet","params":{"range":"USED_RANGE"}}]} 请确认。`;
const p7 = parseAiResponseToActionPlan(r7, 'excel');
assert.ok(p7, 'Should extract embedded unfenced JSON actions');
assert.equal(p7.actions[0].type, 'excel.format_sheet');

fs.unlinkSync(outFile);
console.log('ALL_PARSER_TESTS_PASSED');
