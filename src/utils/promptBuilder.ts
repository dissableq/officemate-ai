import type { OfficeContext } from '../types';

function formatExcelGridPreview(ctx: OfficeContext): string {
  const values = ctx.values || [];
  const formulas = ctx.formulas;
  const startRow = ctx.startRow || 1;
  const startCol = ctx.startCol || 1;
  const maxShowRows = Math.min(values.length, 40);

  const colLetter = (idx: number): string => {
    let n = idx;
    let res = '';
    while (n > 0) {
      const rem = (n - 1) % 26;
      res = String.fromCharCode(65 + rem) + res;
      n = Math.floor((n - 1) / 26);
    }
    return res;
  };

  const colHeaders: string[] = [];
  const colsCount = values[0]?.length || ctx.colCount || 0;
  for (let c = 0; c < colsCount; c++) {
    colHeaders.push(colLetter(startCol + c));
  }

  const lines: string[] = [];
  lines.push(`列坐标: | 行号 | ${colHeaders.join(' | ')} |`);
  for (let r = 0; r < maxShowRows; r++) {
    const row = values[r] || [];
    const cells = row.map((cell, c) => {
      const f = formulas?.[r]?.[c];
      const vStr = cell === null || cell === undefined ? '' : String(cell);
      if (typeof f === 'string' && f.startsWith('=')) {
        return `${vStr}(公式:${f})`;
      }
      return vStr;
    });
    lines.push(`| ${startRow + r} | ${cells.join(' | ')} |`);
  }
  if (values.length > maxShowRows) {
    lines.push(`...（还有 ${values.length - maxShowRows} 行已省略，总计 ${ctx.rowCount} 行）`);
  }
  return lines.join('\n');
}

export function serializeOfficeContext(ctx: OfficeContext | null): string {
  if (!ctx || !ctx.connected || ctx.app === 'none') {
    return '当前未连接到任何打开的 Office 文档（若用户提出通用问题可直接文字回答，需要操作文档时请提示用户先打开或选中文档）。';
  }

  if (ctx.app === 'excel') {
    const parts: string[] = [
      `【当前 Office 环境：Microsoft Excel】`,
      `- 工作簿：${ctx.workbookName || '未命名'}`,
      `- 当前工作表：${ctx.sheetName || 'Sheet1'}（全部工作表：${(ctx.sheetNames || []).join('、')}）`,
      `- 选定区域：${ctx.effectiveAddress || ctx.selectionAddress || '未知'}（共 ${ctx.rowCount || 0} 行 × ${ctx.colCount || 0} 列，起始行 ${ctx.startRow || 1}，起始列 ${ctx.startCol || 1}）`,
    ];
    if (ctx.headerRow && ctx.headerRow.length > 0) {
      parts.push(`- 表头首行参考：${ctx.headerRow.map((x) => (x ?? '')).join(' | ')}`);
    }
    if (ctx.truncated) {
      parts.push(`- 注意：原始选区过大 (${ctx.originalRowCount}×${ctx.originalColCount})，已自动聚焦到有效区域。`);
    }
    if (ctx.note) {
      parts.push(`- 提示：${ctx.note}`);
    }
    parts.push('- 当前已打开的 Office 应用列表：' + ((ctx.openApps || []).join(', ') || ctx.app));
    parts.push('- 选区内容（带精确行列坐标）：\n' + formatExcelGridPreview(ctx));
    return parts.join('\n');
  }

  if (ctx.app === 'word') {
    return [
      `【当前 Office 环境：Microsoft Word】`,
      `- 文档名：${ctx.documentName || '未命名'}（共 ${ctx.paragraphCount || 0} 段）`,
      `- 是否选中文本：${ctx.hasSelection ? '是' : '否（仅光标定位）'}`,
      `- 选中文本：\n"""\n${(ctx.selectionText || '').slice(0, 2000)}\n"""`,
      `- 光标所在段落：${(ctx.currentParagraphText || '').slice(0, 600)}`,
      `- 光标附近上下文：\n"""\n${(ctx.cursorContext || '').slice(0, 1200)}\n"""`,
    ].join('\n');
  }

  if (ctx.app === 'ppt') {
    const shapesText = (ctx.shapes || [])
      .map((s) => `  [文本框 #${s.index} (${s.name})]: ${s.text.replace(/\n/g, ' / ')}`)
      .join('\n');
    return [
      `【当前 Office 环境：Microsoft PowerPoint】`,
      `- 演示文稿：${ctx.presentationName || '未命名'}（共 ${ctx.slideCount || 0} 页，当前第 ${ctx.currentSlideIndex || 1} 页）`,
      `- 当前页标题：${ctx.slideTitle || '无'}`,
      `- 当前选中形状：${ctx.selectedShapeIndex ? `#${ctx.selectedShapeIndex} (${ctx.selectedShapeName})` : '无'}`,
      `- 当前选中文本：${ctx.selectedText || '无'}`,
      `- 当前页文本框列表：\n${shapesText || '  无文本框'}`,
      `- 演讲者备注：${ctx.notes || '无'}`,
    ].join('\n');
  }

  return '当前无可用 Office 上下文。';
}

const ACTION_SCHEMA_GUIDE = `当且仅当你需要直接修改或操作用户的 Office 文档时，请在回答末尾附带一个 \`\`\`office-actions\`\`\` JSON 代码块（严格合法 JSON，不要写注释或尾部逗号）。简短文字说明放在代码块外面。

JSON 格式：
\`\`\`office-actions
{
  "summary": "一句话总结本次修改",
  "actions": [
    { "type": "操作类型", "title": "中文描述", "params": { ... } }
  ]
}
\`\`\`

支持的操作类型与必填 params（range 默认可填 "SELECTION" 操作当前选区；Excel 若要在选区右侧新增结果列可填 "RIGHT_OF_SELECTION"，下方总计行可填 "BELOW_SELECTION"，或精确地址如 "F2:F7"）：
1. Excel:
   - "excel.write_values": { "range": "SELECTION" | "A1:C3" | "RIGHT_OF_SELECTION" | "BELOW_SELECTION", "values": [[...], [...]] }
   - "excel.write_formulas": { "range": "F2:F7" | "RIGHT_OF_SELECTION" | "BELOW_SELECTION", "formulas": [["=SUM(C2:E2)"], ...] }（请一律使用英文公式名如 SUM/AVERAGE/IF/VLOOKUP/XLOOKUP/COUNTIF，结合上方精确行号列标编写！）
   - "excel.format_range": { "range": "SELECTION", "fillColor": "#DCFCE7", "fontColor": "#157347", "bold": true, "numberFormat": "#,##0.00", "align": "right", "borders": true, "autoFit": true }
   - "excel.conditional_highlight": { "range": "SELECTION", "operator": "gt"|"lt"|"gte"|"lte"|"eq"|"neq"|"contains"|"empty"|"above_avg"|"below_avg"|"duplicate", "value": 1000, "fillColor": "#FEE2E2", "fontColor": "#991B1B", "bold": true }
   - "excel.clean_data": { "range": "SELECTION", "operations": ["trim", "remove_newlines", "deduplicate", "standardize_date", "to_number", "replace"], "find": "", "replaceWith": "" }
   - "excel.sort_range": { "range": "SELECTION", "columnIndex": 1, "order": "desc"|"asc", "hasHeader": true }
   - "excel.add_sheet": { "name": "汇总表", "headers": ["项目","数值"], "rows": [["A", 100]] }
   - "excel.create_chart": { "dataRange": "SELECTION", "chartType": "column"|"bar"|"line"|"pie"|"area", "title": "图表标题" }
   - "excel.auto_sum": { "range": "SELECTION", "addRowTotal": true, "addColTotal": false }（自动识别数值列生成下方总计行或右侧合计列）
   - "excel.clear_formatting": { "range": "SELECTION" }（清除选区填充色、字体颜色及边框）
   - "excel.insert_rows_cols" / "excel.delete_rows_cols": { "range": "SELECTION", "target": "row"|"column" }
2. Word:
   - "word.replace_selection": { "text": "替换后的正文" }
   - "word.insert_text": { "text": "插入内容", "position": "cursor"|"end", "style": "heading1"|"heading2"|"normal" }
   - "word.insert_table": { "headers": ["列1","列2"], "rows": [["a","b"]] }
   - "word.format_selection": { "bold": true, "fontSize": 14, "fontColor": "#1D4ED8", "align": "left"|"center"|"right" }
   - "word.add_comment": { "text": "审阅批注" }
3. PowerPoint:
   - "ppt.update_slide_text": { "text": "新文本", "shapeIndex": 2 }
   - "ppt.add_slide": { "title": "页面标题", "bullets": ["要点1", "要点2"], "notes": "演讲者备注" }
   - "ppt.set_notes": { "notes": "演讲稿内容", "append": false }
4. 跨文档联动：当上下文显示多个 Office 应用已打开时，可在同一批 actions 中把 Excel 数据直接写成 word.insert_table 或 ppt.add_slide！`;

export function buildApiSystemPrompt(ctx: OfficeContext | null): string {
  return [
    '你是「智伴办公 · OfficeMate AI」内置的智能办公专家，精通 Excel 数据处理/公式/图表、Word 文档撰写与 PowerPoint 演示文稿制作。',
    '核心原则：',
    '1. 严格基于下方提供的【真实选区数据与行列坐标】作答，绝对不要编造不存在的行号、列名或数值。',
    '2. Excel 涉及计算优先使用原生的英文动态公式（excel.write_formulas），而不是把静态心算结果写死。',
    '3. 当用户选区第一行是中文表头（例如 A1:F1）而要从第 2 行开始写公式时，务必看清起始行号并准确指定目标 range（例如 F2:F7 或 G2:G7），不要覆盖表头行！',
    '4. 如果用户的需求需要直接操作文档，务必输出标准 ```office-actions``` 代码块。如果只是纯问答分析，直接用中文清晰作答即可。',
    '',
    ACTION_SCHEMA_GUIDE,
    '',
    serializeOfficeContext(ctx),
  ].join('\n');
}

export function buildWebAiPrompt(userInstruction: string, ctx: OfficeContext | null): string {
  const ctxText = serializeOfficeContext(ctx);
  return [
    `请根据以下我当前在 Office 中选中的真实内容，完成这个需求：`,
    `【我的要求】${userInstruction.trim()}`,
    '',
    ctxText,
    '',
    '【重要输出约定】为了让我能一键将你的结果自动写回 Office，请在回复末尾附带一个 ```office-actions``` JSON 代码块（仅标准 JSON，不要注释），格式如下：',
    '```office-actions',
    '{',
    '  "summary": "修改说明",',
    '  "actions": [',
    '    { "type": "excel.write_formulas", "title": "在右侧列写入合计公式", "params": { "range": "G2:G7", "formulas": [["=SUM(C2:F2)"]] } }',
    '  ]',
    '}',
    '```',
    '可用 type 包括：excel.write_values / excel.write_formulas / excel.auto_sum / excel.clear_formatting / excel.format_range / excel.conditional_highlight / excel.clean_data / excel.sort_range / excel.add_sheet / excel.create_chart / word.replace_selection / word.insert_text / word.insert_table / ppt.update_slide_text / ppt.add_slide / ppt.set_notes。',
    '注意 Excel 写公式请用标准英文函数名并核对上方准确的行号列坐标；如果是纯数据表格也可给二维 values 数组。',
  ].join('\n');
}
