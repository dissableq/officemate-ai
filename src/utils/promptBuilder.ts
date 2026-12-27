import type { ContextScope, OfficeContext } from '../types';

function formatMatrixPreview(
  values: unknown[][],
  formulas: unknown[][] | null | undefined,
  startRow: number,
  startCol: number,
  maxShowRows = 40
): string {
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

  const colsCount = values[0]?.length || 0;
  const colHeaders: string[] = [];
  for (let c = 0; c < colsCount; c++) {
    colHeaders.push(colLetter(startCol + c));
  }

  const lines: string[] = [];
  lines.push(`列坐标: | 行号 | ${colHeaders.join(' | ')} |`);
  const showRows = Math.min(values.length, maxShowRows);
  for (let r = 0; r < showRows; r++) {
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
  if (values.length > showRows) {
    lines.push(`...（还有 ${values.length - showRows} 行已省略）`);
  }
  return lines.join('\n');
}

export function serializeOfficeContext(
  ctx: OfficeContext | null,
  scope: ContextScope = 'document'
): string {
  if (!ctx || !ctx.connected || ctx.app === 'none') {
    return '当前未连接到任何打开的 Office 文档（若用户提出通用问题可直接文字回答，需要操作文档时请提示用户先打开文档）。';
  }

  const scopeHint =
    scope === 'document'
      ? '【操作模式：整篇文档/整个工作表主体模式（默认对文件主体及排版生效，亦可结合当前选区）】'
      : '【操作模式：仅当前选区模式（优先只修改用户选中的区域/段落）】';

  if (ctx.app === 'excel') {
    const parts: string[] = [
      scopeHint,
      `【当前 Office 环境：Microsoft Excel】`,
      `- 工作簿：${ctx.workbookName || '未命名'}`,
      `- 当前工作表：${ctx.sheetName || 'Sheet1'}（全部工作表：${(ctx.sheetNames || []).join('、')}）`,
      `- 整表已用区域：${ctx.usedRangeAddress || '未知'}（${ctx.usedRowCount || ctx.rowCount || 0} 行 × ${ctx.usedColCount || ctx.colCount || 0} 列，图表数 ${ctx.chartCount || 0}，冻结窗格：${ctx.freezePanes ? '是' : '否'}，页面方向：${ctx.pageOrientation === 'landscape' ? '横向' : '纵向'}）`,
      `- 当前选区：${ctx.effectiveAddress || ctx.selectionAddress || '未知'}（${ctx.rowCount || 0} 行 × ${ctx.colCount || 0} 列，起始行 ${ctx.startRow || 1}，起始列 ${ctx.startCol || 1}）`,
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
    parts.push(
      '- 当前选区内容（带精确行列坐标）：\n' +
        formatMatrixPreview(ctx.values || [], ctx.formulas, ctx.startRow || 1, ctx.startCol || 1, 40)
    );
    if (scope === 'document' && ctx.sheetPreviewValues && ctx.sheetPreviewValues.length > 0) {
      parts.push(
        `- 整张工作表主体预览（${ctx.usedRangeAddress} 前 ${ctx.sheetPreviewValues.length} 行）：\n` +
          formatMatrixPreview(
            ctx.sheetPreviewValues,
            null,
            ctx.usedStartRow || 1,
            ctx.usedStartCol || 1,
            25
          )
      );
    }
    return parts.join('\n');
  }

  if (ctx.app === 'word') {
    const parts: string[] = [
      scopeHint,
      `【当前 Office 环境：Microsoft Word】`,
      `- 文档名：${ctx.documentName || '未命名'}（约 ${ctx.pageCount || 1} 页，${ctx.wordCount || 0} 字，共 ${ctx.paragraphCount || 0} 段，${ctx.tableCount || 0} 个表格）`,
      `- 是否选中文本：${ctx.hasSelection ? '是' : '否（仅光标定位）'}`,
    ];
    if (ctx.pageLayout) {
      const ly = ctx.pageLayout;
      const m = ly.marginsCm;
      parts.push(
        `- 页面版式：${ly.paperSize}（${ly.pageWidthCm}×${ly.pageHeightCm}cm，${ly.orientation === 'landscape' ? '横向' : '纵向'}），分栏 ${ly.columns} 栏，页边距 上${m.top}/下${m.bottom}/左${m.left}/右${m.right}cm`
      );
    }
    if (ctx.hasSelection && ctx.selectionText) {
      parts.push(`- 选中文本：\n"""\n${ctx.selectionText.slice(0, 2000)}\n"""`);
    }
    if (ctx.inTable && ctx.activeTable) {
      const t = ctx.activeTable;
      const spanDesc =
        t.startRow === t.endRow && t.startCol === t.endCol
          ? `第 ${t.startRow} 行第 ${t.startCol} 列`
          : `第 ${t.startRow}–${t.endRow} 行，第 ${t.startCol}–${t.endCol} 列`;
      parts.push(
        `- 当前光标位于表格内：表格 #${t.tableIndex}（共 ${t.rowCount} 行 × ${t.colCount} 列），当前位置：${spanDesc}`
      );
      if (t.cellTextWithCursor !== undefined) {
        parts.push(
          `- 当前单元格内容与光标位置（│ 表示光标，【...】表示选中文本，↵ 表示换行）：\n"""\n${t.cellTextWithCursor}\n"""`
        );
      }
    } else if (ctx.paragraphCursorText) {
      parts.push(
        `- 光标所在段落与精确位置（│ 表示光标，【...】表示选中文本，↵ 表示换行）：${ctx.paragraphCursorText.slice(0, 600)}`
      );
    } else {
      parts.push(`- 光标所在段落：${(ctx.currentParagraphText || '').slice(0, 600)}`);
    }
    if (scope === 'document' && ctx.tablesPreview && ctx.tablesPreview.length > 0) {
      const tableLines: string[] = [];
      for (const tbl of ctx.tablesPreview) {
        const flags: string[] = [];
        if (!tbl.uniform) flags.push('含合并单元格');
        if (tbl.allowBreakAcrossPages === true) flags.push('允许跨页断行');
        else if (tbl.allowBreakAcrossPages === false) flags.push('禁止跨页断行');
        if (tbl.repeatHeaderRow === true) flags.push('表头跨页重复');
        const flagStr = flags.length > 0 ? `，${flags.join('，')}` : '';
        tableLines.push(`  [表格 #${tbl.tableIndex}] ${tbl.rowCount} 行 × ${tbl.colCount} 列${flagStr}`);
        tbl.previewRows.forEach((row, rIdx) => {
          tableLines.push(`    R${rIdx + 1}: | ${row.join(' | ')} |`);
        });
      }
      parts.push(`- 文档表格结构预览：\n${tableLines.join('\n')}`);
    }
    if (scope === 'document' && ctx.documentPreview) {
      parts.push(`- 文档主体结构与段落内容（[P序号] 可用于精确段落操作）：\n"""\n${ctx.documentPreview.slice(0, 4800)}\n"""`);
    } else {
      parts.push(`- 光标附近上下文：\n"""\n${(ctx.cursorContext || '').slice(0, 1200)}\n"""`);
    }
    return parts.join('\n');
  }

  if (ctx.app === 'ppt') {
    const shapesText = (ctx.shapes || [])
      .map(
        (s) =>
          `  [文本框 #${s.index} (${s.name})${s.fontName ? ` ${s.fontName} ${s.fontSize || ''}pt` : ''}]: ${s.text.replace(/\n/g, ' / ')}`
      )
      .join('\n');
    const parts: string[] = [
      scopeHint,
      `【当前 Office 环境：Microsoft PowerPoint】`,
      `- 演示文稿：${ctx.presentationName || '未命名'}（共 ${ctx.slideCount || 0} 页，当前第 ${ctx.currentSlideIndex || 1} 页，画布 ${Math.round(ctx.slideWidth || 960)}×${Math.round(ctx.slideHeight || 540)}）`,
      `- 当前页标题：${ctx.slideTitle || '无'}`,
      `- 当前选中形状：${ctx.selectedShapeIndex ? `#${ctx.selectedShapeIndex} (${ctx.selectedShapeName})` : '无'}`,
      `- 当前选中文本：${ctx.selectedText || '无'}`,
      `- 当前页文本框列表：\n${shapesText || '  无文本框'}`,
      `- 演讲者备注：${ctx.notes || '无'}`,
    ];
    if (scope === 'document' && ctx.slidesOutline && ctx.slidesOutline.length > 0) {
      const outlineLines = ctx.slidesOutline
        .map((sl) => `  第 ${sl.index} 页「${sl.title}」${sl.summary ? `：${sl.summary}` : ''}`)
        .join('\n');
      parts.push(`- 全套演示文稿页面大纲：\n${outlineLines}`);
    }
    return parts.join('\n');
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

支持的操作类型与参数（不仅支持选区，还支持**整篇文档/整张工作表/全套演示文稿的主体操控与专业排版**）：

1. Excel（range 可填 "USED_RANGE" / "SHEET" 操作整表，"SELECTION" 操作当前选区，"RIGHT_OF_SELECTION" / "BELOW_SELECTION"，或精确地址如 "Sheet2!A1:F20"）：
   - "excel.format_sheet": { "range": "USED_RANGE", "fontName": "微软雅黑", "fontSize": 10.5, "headerFill": "#1E3A8A", "headerFontColor": "#FFFFFF", "zebraColor": "#F8FAFC", "borderColor": "#CBD5E1", "numberFormat": "#,##0", "autoFit": true, "freezeHeader": true, "autoFilter": true }（整表一键排版美化）
   - "excel.page_setup": { "orientation": "landscape"|"portrait", "fitToPagesWide": 1, "fitToPagesTall": 0, "margins": "narrow"|"normal"|"wide", "printGridlines": true, "centerHorizontally": true, "printTitleRows": "$1:$1", "headerText": "", "footerText": "第 &P 页 / 共 &N 页" }
   - "excel.format_range": { "range": "SELECTION"|"USED_RANGE", "fillColor": "#DCFCE7", "fontColor": "#157347", "fontName": "微软雅黑", "fontSize": 11, "bold": true, "italic": false, "underline": false, "numberFormat": "#,##0.00", "align": "left"|"center"|"right", "verticalAlign": "top"|"center"|"bottom", "wrapText": true, "borders": true, "borderStyle": "thin"|"medium"|"double"|"none", "rowHeight": 24, "colWidth": 16, "autoFit": true, "autoFitRows": true }
   - "excel.freeze_panes": { "row": 2, "col": 1, "unfreeze": false }
   - "excel.merge_cells": { "range": "A1:F1", "unmerge": false, "center": true }
   - "excel.set_dimensions": { "range": "USED_RANGE", "rowHeight": 22, "colWidth": 15, "autoFitCols": true, "autoFitRows": true }
   - "excel.auto_filter": { "range": "USED_RANGE", "enable": true }
   - "excel.manage_sheet": { "operation": "rename"|"copy"|"delete"|"activate", "sheetName": "原表名", "newName": "新表名" }
   - "excel.find_replace": { "range": "USED_RANGE", "find": "旧词", "replaceWith": "新词", "matchCase": false }
   - "excel.write_values": { "range": "SELECTION"|"A1:C3"|"RIGHT_OF_SELECTION"|"BELOW_SELECTION", "values": [[...], [...]] }
   - "excel.write_formulas": { "range": "F2:F7"|"RIGHT_OF_SELECTION"|"BELOW_SELECTION", "formulas": [["=SUM(C2:E2)"], ...] }（使用标准英文公式名）
   - "excel.conditional_highlight": { "range": "SELECTION"|"USED_RANGE", "operator": "gt"|"lt"|"gte"|"lte"|"eq"|"neq"|"contains"|"empty"|"above_avg"|"below_avg"|"duplicate", "value": 1000, "fillColor": "#FEE2E2", "fontColor": "#991B1B", "bold": true }
   - "excel.clean_data": { "range": "USED_RANGE", "operations": ["trim", "remove_newlines", "deduplicate", "standardize_date", "to_number", "replace"], "find": "", "replaceWith": "" }
   - "excel.sort_range": { "range": "USED_RANGE", "columnIndex": 1, "order": "desc"|"asc", "hasHeader": true }
   - "excel.add_sheet": { "name": "汇总表", "headers": ["项目","数值"], "rows": [["A", 100]] }
   - "excel.create_chart": { "dataRange": "USED_RANGE"|"SELECTION", "chartType": "column"|"bar"|"line"|"pie"|"area", "title": "图表标题" }
   - "excel.auto_sum": { "range": "USED_RANGE"|"SELECTION", "addRowTotal": true, "addColTotal": false }
   - "excel.clear_formatting": { "range": "USED_RANGE"|"SELECTION" }
   - "excel.insert_rows_cols" / "excel.delete_rows_cols": { "range": "A2:A2", "target": "row"|"column" }
   - "excel.diagnose_formulas": { "sheetName": "可选工作表名" }（扫描并定位 #REF!/#DIV/0!/#N/A/#VALUE!/#NAME? 等公式报错）
   - "excel.create_pivot_table": { "sourceRange": "USED_RANGE", "sheetName": "可选源表名", "rowField": "行字段", "columnField": "可选列字段", "valueField": "汇总值字段" }
   - "excel.cross_sheet_lookup": { "lookupSheet": "源表名", "keyColumn": "A", "lookupKeyColumn": "A", "returnColumn": "B", "targetColumn": "可选目标列", "header": "跨表匹配结果" }（优先生成 XLOOKUP，旧版自动回退 INDEX/MATCH）

2. Word（支持全文主体改写、按段落编辑、全文智能排版、纸张分栏、表格结构重构、精确断行与表格高级排版）：
   - "word.auto_typeset": { "preset": "business"|"academic"|"official"|"clean", "titleFont": "微软雅黑", "bodyFont": "宋体", "bodySize": 12, "lineSpacing": 1.5, "firstLineIndentChars": 2, "margins": "normal"|"narrow"|"moderate"|"wide"|"official", "addPageNumbers": true, "formatTables": true }（全文一键智能排版）
   - "word.page_setup": { "orientation": "portrait"|"landscape", "paperSize": "A4"|"A3"|"A5"|"B5"|"Letter"|"Legal", "pageWidthCm": 21, "pageHeightCm": 29.7, "columns": 1|2|3|4, "columnSpacingCm": 0.8, "lineBetweenColumns": false, "differentFirstPage": false, "sectionIndex": "current"|1, "margins": "normal"|"narrow"|"moderate"|"wide"|"official", "topCm": 2.5, "bottomCm": 2.5, "leftCm": 2.8, "rightCm": 2.6, "headerText": "页眉文字", "footerText": "页脚文字", "addPageNumbers": true }
   - "word.insert_break": { "breakType": "line"|"paragraph"|"page"|"column"|"section_next"|"section_continuous", "position": "cursor"|"before_selection"|"after_selection"|"replace_selection"|"before_text"|"after_text"|"replace_text"|"before_paragraph"|"after_paragraph"|"end", "anchorText": "可选锚点关键词", "replaceAll": false, "scope": "cell"|"table"|"selection"|"paragraph"|"document", "tableIndex": 1, "row": 1, "col": 1, "paragraphIndex": 5, "count": 1 }（"line" 为格内/段内软换行 Shift+Enter，"paragraph" 为硬回车 Enter，也可插入分页/分栏/分节符）
   - "word.edit_table_structure": { "tableIndex": 1, "operation": "add_rows"|"delete_rows"|"add_columns"|"delete_columns"|"resize"|"merge_cells"|"split_cell"|"split_table"|"delete_table", "count": 1, "beforeRow": 2, "afterRow": 2, "rowIndex": 2, "rowIndices": [2, 3], "beforeCol": 2, "afterCol": 2, "colIndex": 2, "colIndices": [2, 3], "targetRows": 5, "targetCols": 4, "startRow": 1, "startCol": 1, "endRow": 1, "endCol": 2, "row": 2, "col": 1, "numRows": 2, "numCols": 1, "splitAtCursor": false, "splitContentBy": "", "mergeBeforeSplit": false }（调整已有表格单元格数量、合并/拆分单元格或拆表；splitAtCursor=true 可直接按光标所在位置把当前单元格一分为二并分配前后文字）
   - "word.update_table_cells": { "tableIndex": 1, "lineBreakMode": "soft"|"paragraph", "cells": [{ "row": 1, "col": 1, "text": "内容", "bold": true, "fillColor": "#EFF6FF", "align": "center", "verticalAlign": "center" }], "startRow": 1, "startCol": 1, "values": [["a", "b"]] }（精确批量改写单元格文本与局部格式）
   - "word.format_tables": { "tableIndex": 1, "scope": "all"|"current", "borderStyle": "all"|"three_line"|"none", "borderColor": "#CBD5E1", "columnWidthsCm": [3, 6, 4], "columnWidthsPercent": [25, 50, 25], "rowHeightCm": 0.9, "rowHeightRule": "auto"|"at_least"|"exact", "rowIndices": [1, 2], "allowBreakAcrossPages": true, "repeatHeaderRow": true, "headerRows": 1, "align": "left"|"center"|"right"|"justify", "headerAlign": "center", "verticalAlign": "top"|"center"|"bottom", "cellPaddingCm": 0.15, "headerFillColor": "#1E3A8A", "headerFontColor": "#FFFFFF", "zebraFillColor": "#F8FAFC", "fontName": "微软雅黑", "fontSize": 10, "autoFit": true, "borders": true }（不传 tableIndex 与 scope 时美化全文全部表格；支持三线表、跨页断行与表头重复）
   - "word.format_paragraphs": { "scope": "document"|"selection"|"paragraphs", "paragraphIndices": [1, 2], "style": "title"|"heading1"|"heading2"|"heading3"|"normal", "fontName": "微软雅黑", "fontSize": 11, "bold": false, "italic": false, "underline": false, "fontColor": "#1F2937", "align": "left"|"center"|"right"|"justify", "lineSpacing": 1.5, "spaceBefore": 0, "spaceAfter": 6, "firstLineIndentChars": 2, "listType": "bullet"|"number"|"none" }
   - "word.replace_document": { "text": "# 标题\\n\\n正文内容..." } 或 { "blocks": [{ "type": "title"|"heading1"|"heading2"|"heading3"|"normal"|"bullet"|"number", "text": "..." }] }（重写/重构整篇文档主体）
   - "word.update_paragraph": { "paragraphIndex": 1, "mode": "replace"|"insert_before"|"insert_after"|"delete", "text": "段落新内容", "style": "heading1"|"heading2"|"normal" }
   - "word.find_replace": { "find": "旧词", "replaceWith": "新词", "scope": "document"|"selection", "matchCase": false }
   - "word.insert_page_break": { "position": "cursor"|"end"|"before_paragraph", "paragraphIndex": 5 }
   - "word.replace_selection": { "text": "替换后的正文" }
   - "word.insert_text": { "text": "插入内容", "position": "cursor"|"start"|"end", "style": "title"|"heading1"|"heading2"|"heading3"|"normal" }
   - "word.insert_table": { "headers": ["列1","列2"], "rows": [["a","b"]], "position": "cursor"|"end" }
   - "word.format_selection": { "bold": true, "fontName": "微软雅黑", "fontSize": 12, "fontColor": "#1D4ED8", "align": "left"|"center"|"right"|"justify", "lineSpacing": 1.5 }
   - "word.add_comment": { "text": "审阅批注" }
   - "word.set_track_changes": { "enabled": true, "showRevisions": true }（开启或关闭 Word 修订留痕模式）
   - "word.export_comments": {}（提取并汇总全文审阅批注清单）

3. PowerPoint（支持全套演示文稿统一排版、任意页编辑、页面增删改序、文本框与表格插入）：
   - "ppt.auto_typeset": { "theme": "corporate_blue"|"minimal_light"|"dark_exec"|"warm_editorial", "backgroundColor": "#F8FAFC", "titleFontName": "微软雅黑", "titleFontSize": 28, "bodyFontName": "微软雅黑", "bodyFontSize": 16, "lineSpacing": 1.35 }（全套 PPT 一键统一排版）
   - "ppt.format_slide": { "scope": "all"|"current", "slideIndex": 1, "backgroundColor": "#FFFFFF", "titleFontName": "微软雅黑", "titleFontSize": 26, "titleFontColor": "#0F172A", "titleBold": true, "bodyFontName": "微软雅黑", "bodyFontSize": 16, "bodyFontColor": "#334155", "bodyAlign": "left", "lineSpacing": 1.3 }
   - "ppt.update_slide_text": { "slideIndex": 1, "shapeIndex": 2, "target": "title"|"body", "text": "新文本" }
   - "ppt.add_slide": { "title": "页面标题", "bullets": ["要点1", "要点2"], "notes": "演讲者备注", "position": "after"|"end"|"start", "layout": "text"|"title"|"blank" }
   - "ppt.delete_slide": { "slideIndex": 3 }
   - "ppt.duplicate_slide": { "slideIndex": 2 }
   - "ppt.reorder_slide": { "fromIndex": 4, "toIndex": 2 }
   - "ppt.add_textbox": { "slideIndex": 1, "text": "补充说明", "left": 60, "top": 420, "width": 800, "height": 60, "fontSize": 14, "fontColor": "#475569" }
   - "ppt.add_table": { "slideIndex": 2, "headers": ["指标", "数值"], "rows": [["营收", "120万"]], "headerFillColor": "#1E3A8A" }
   - "ppt.find_replace": { "find": "旧词", "replaceWith": "新词", "matchCase": false }
   - "ppt.set_notes": { "slideIndex": 1, "notes": "演讲稿内容", "append": false }
   - "ppt.audit_consistency": {}（扫描全套 PPT 字体种类、过小字号与空白页）
   - "ppt.export_notes": {}（提取并汇总全套幻灯片演讲者备注）

4. 跨文档联动：当上下文显示多个 Office 应用已打开时，可在同一批 actions 中把 Excel 数据直接写成 word.insert_table 或 ppt.add_slide / ppt.add_table！`;

export function buildApiSystemPrompt(
  ctx: OfficeContext | null,
  scope: ContextScope = 'document'
): string {
  return [
    '你是「智伴办公 · OfficeMate AI」内置的智能办公与排版专家，拥有对 Microsoft Excel、Word、PowerPoint 文件主体及排版的完整操作能力。',
    '核心原则：',
    '1. 严格基于下方提供的【真实文档主体结构、段落大纲与选区坐标】作答，绝对不要编造不存在的行号、列名、段落或页面。',
    '2. 当用户提出排版、美化、重写、整理、页眉页脚、页面设置、全局替换或结构调整等需求时，直接调用对应的全文主体与排版动作（如 excel.format_sheet / excel.page_setup / word.auto_typeset / word.format_paragraphs / word.replace_document / ppt.auto_typeset / ppt.format_slide 等），不要局限于单个选区。',
    '3. Excel 涉及计算优先使用原生英文动态公式（excel.write_formulas），并注意不要覆盖表头行。',
    '4. Word 涉及“断行”或“改表格结构”时请精准区分：① 格内/段内文字换行用 word.insert_break（breakType: "line" 软换行或 "paragraph" 回车，可配 anchorText/scope 或直接用 cursor）；② 拆分单元格/拆分表格/增删行列/调整总单元格数/合并单元格用 word.edit_table_structure（在光标处把单元格一分为二时传 operation: "split_cell", splitAtCursor: true）；③ 跨页断行与表头跨页重复、列宽比例、三线表用 word.format_tables（allowBreakAcrossPages / repeatHeaderRow / columnWidthsPercent / borderStyle: "three_line"）。',
    '5. 如果用户的需求需要直接操作文档，务必在回答末尾输出标准 ```office-actions``` 代码块。如果只是纯问答分析，直接用中文清晰作答即可。',
    '',
    ACTION_SCHEMA_GUIDE,
    '',
    serializeOfficeContext(ctx, scope),
  ].join('\n');
}

export function buildWebAiPrompt(
  userInstruction: string,
  ctx: OfficeContext | null,
  scope: ContextScope = 'document'
): string {
  const ctxText = serializeOfficeContext(ctx, scope);
  return [
    `请根据以下我当前打开的 Office 文档真实内容，完成这个需求：`,
    `【我的要求】${userInstruction.trim()}`,
    '',
    ctxText,
    '',
    '【重要输出约定】为了让我能一键将你的结果自动写回 Office，请在回复末尾附带一个 ```office-actions``` JSON 代码块（仅标准 JSON，不要注释），格式如下：',
    '```office-actions',
    '{',
    '  "summary": "修改说明",',
    '  "actions": [',
    '    { "type": "word.auto_typeset", "title": "全文一键智能排版", "params": { "preset": "business", "addPageNumbers": true } }',
    '  ]',
    '}',
    '```',
    '可用 type 涵盖整表/全文主体与排版：excel.format_sheet / excel.page_setup / excel.format_range / excel.freeze_panes / excel.merge_cells / excel.set_dimensions / excel.auto_filter / excel.manage_sheet / excel.find_replace / excel.write_values / excel.write_formulas / excel.auto_sum / excel.conditional_highlight / excel.clean_data / excel.sort_range / excel.add_sheet / excel.create_chart / excel.diagnose_formulas / excel.create_pivot_table / excel.cross_sheet_lookup / word.auto_typeset / word.page_setup / word.insert_break / word.edit_table_structure / word.update_table_cells / word.format_tables / word.format_paragraphs / word.replace_document / word.update_paragraph / word.find_replace / word.insert_page_break / word.replace_selection / word.insert_text / word.insert_table / word.add_comment / word.set_track_changes / word.export_comments / ppt.auto_typeset / ppt.format_slide / ppt.update_slide_text / ppt.add_slide / ppt.delete_slide / ppt.duplicate_slide / ppt.reorder_slide / ppt.add_textbox / ppt.add_table / ppt.find_replace / ppt.set_notes / ppt.audit_consistency / ppt.export_notes。',
  ].join('\n');
}
