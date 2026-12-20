import type { ActionPlan, OfficeAction, OfficeAppType } from '../types';

export function splitThinkTags(raw: string): { thinking: string; answer: string } {
  const input = raw || '';
  const thinkParts: string[] = [];
  let answer = input.replace(/<think>([\s\S]*?)<\/think>/gi, (_m, inner: string) => {
    const trimmed = inner.trim();
    if (trimmed) thinkParts.push(trimmed);
    return '';
  });

  // Handle unclosed <think> tag during live streaming
  const openMatch = /<think>/i.exec(answer);
  if (openMatch && openMatch.index !== undefined) {
    const tail = answer.slice(openMatch.index + openMatch[0].length).trim();
    if (tail) thinkParts.push(tail);
    answer = answer.slice(0, openMatch.index);
  }

  return {
    thinking: thinkParts.join('\n\n').trim(),
    answer: answer.trim(),
  };
}

function stripJsonLineComments(raw: string): string {
  let out = '';
  let inStr = false;
  let escape = false;
  for (let i = 0; i < raw.length; i++) {
    const ch = raw[i];
    const next = raw[i + 1];
    if (inStr) {
      out += ch;
      if (escape) {
        escape = false;
      } else if (ch === '\\') {
        escape = true;
      } else if (ch === '"') {
        inStr = false;
      }
      continue;
    }
    if (ch === '"') {
      inStr = true;
      out += ch;
      continue;
    }
    if (ch === '/' && next === '/') {
      while (i < raw.length && raw[i] !== '\n') i++;
      if (i < raw.length && raw[i] === '\n') out += '\n';
      continue;
    }
    out += ch;
  }
  return out;
}

function sanitizeRelaxedJson(raw: string): string {
  // Strip BOM, single-line // comments outside strings, and trailing commas before } or ]
  return stripJsonLineComments(raw.replace(/^\uFEFF/, ''))
    .replace(/,\s*([}\]])/g, '$1')
    .trim();
}

function tryParseActionJson(raw: string): ActionPlan | null {
  const trimmed = raw.trim();
  if (!trimmed) return null;

  const parseCandidate = (text: string): unknown | null => {
    try {
      return JSON.parse(text);
    } catch {
      try {
        return JSON.parse(sanitizeRelaxedJson(text));
      } catch {
        return null;
      }
    }
  };

  const parsed = parseCandidate(trimmed);
  if (!parsed) return null;

  if (Array.isArray(parsed)) {
    const valid = normalizeActions(parsed);
    if (valid.length > 0) {
      return { summary: `解析到 ${valid.length} 项待应用操作`, actions: valid };
    }
    return null;
  }
  if (typeof parsed === 'object') {
    const obj = parsed as { summary?: unknown; actions?: unknown; type?: unknown; params?: unknown };
    if (Array.isArray(obj.actions)) {
      const valid = normalizeActions(obj.actions);
      if (valid.length > 0) {
        return {
          summary:
            typeof obj.summary === 'string' && obj.summary.trim()
              ? obj.summary.trim()
              : `解析到 ${valid.length} 项操作`,
          actions: valid,
        };
      }
    }
    if (typeof obj.type === 'string') {
      const valid = normalizeActions([obj]);
      if (valid.length > 0) {
        return { summary: '解析到 1 项操作', actions: valid };
      }
    }
  }
  return null;
}

function extractEmbeddedActionsJson(text: string): ActionPlan | null {
  const keyIdx = text.lastIndexOf('"actions"');
  if (keyIdx < 0) return null;
  const start = text.lastIndexOf('{', keyIdx);
  if (start < 0) return null;
  let depth = 0;
  let inStr = false;
  let escape = false;
  for (let i = start; i < text.length; i++) {
    const ch = text[i];
    if (escape) {
      escape = false;
      continue;
    }
    if (ch === '\\' && inStr) {
      escape = true;
      continue;
    }
    if (ch === '"') {
      inStr = !inStr;
      continue;
    }
    if (!inStr) {
      if (ch === '{') depth++;
      else if (ch === '}') {
        depth--;
        if (depth === 0) {
          const slice = text.slice(start, i + 1);
          const plan = tryParseActionJson(slice);
          if (plan) return plan;
          break;
        }
      }
    }
  }
  return null;
}

function normalizeActions(items: unknown[]): OfficeAction[] {
  const result: OfficeAction[] = [];
  items.forEach((item, idx) => {
    if (!item || typeof item !== 'object') return;
    const rec = item as Record<string, unknown>;
    if (typeof rec.type !== 'string' || !rec.type.includes('.')) return;
    const params = rec.params && typeof rec.params === 'object' ? (rec.params as Record<string, unknown>) : {};
    result.push({
      id: typeof rec.id === 'string' ? rec.id : `act_${Date.now()}_${idx}`,
      type: rec.type.trim(),
      title: typeof rec.title === 'string' ? rec.title : undefined,
      params,
    });
  });
  return result;
}

function extractCodeBlocks(text: string): Array<{ lang: string; body: string }> {
  const blocks: Array<{ lang: string; body: string }> = [];
  const regex = /```([a-zA-Z0-9_-]*)\s*\r?\n([\s\S]*?)```/g;
  let match: RegExpExecArray | null;
  while ((match = regex.exec(text)) !== null) {
    blocks.push({ lang: (match[1] || '').toLowerCase(), body: match[2].trim() });
  }
  return blocks;
}

function parseMarkdownTable(text: string): { headers: string[]; rows: string[][] } | null {
  const lines = text
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter((l) => l.startsWith('|') && l.endsWith('|'));
  if (lines.length < 2) return null;

  const parseRow = (line: string): string[] =>
    line
      .slice(1, -1)
      .split('|')
      .map((cell) => cell.trim());

  const isSeparator = (cells: string[]): boolean =>
    cells.every((c) => /^:?-{2,}:?$/.test(c));

  const firstCells = parseRow(lines[0]);
  const secondCells = parseRow(lines[1]);

  if (isSeparator(secondCells)) {
    const dataRows = lines.slice(2).map(parseRow);
    return { headers: firstCells, rows: dataRows };
  }
  return { headers: [], rows: lines.map(parseRow) };
}

function parseCellValue(raw: string): string | number {
  const cleaned = raw.trim();
  if (/^-?\d+(\.\d+)?$/.test(cleaned)) {
    const num = Number(cleaned);
    if (Number.isFinite(num)) return num;
  }
  return cleaned;
}

function extractFormulaLines(text: string): string[] {
  const lines = text
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter((l) => /^=[A-Z0-9_]+\(/i.test(l));
  return lines;
}

export function parseAiResponseToActionPlan(
  rawText: string,
  activeApp: OfficeAppType = 'excel',
  allowTextFallback = false
): ActionPlan | null {
  const text = splitThinkTags(rawText || '').answer.trim();
  if (!text) return null;

  // 1. Prioritize fenced ```office-actions``` or ```json``` blocks (last match first if multiple)
  const blocks = extractCodeBlocks(text);
  const prioritized = [
    ...blocks.filter((b) => b.lang === 'office-actions').reverse(),
    ...blocks.filter((b) => b.lang === 'json' || b.lang === '').reverse(),
  ];
  for (const blk of prioritized) {
    const plan = tryParseActionJson(blk.body);
    if (plan) {
      return { ...plan, sourceLabel: '结构化指令' };
    }
  }

  // 2. Try raw JSON directly or embedded JSON object containing "actions"
  const direct = tryParseActionJson(text);
  if (direct) {
    return { ...direct, sourceLabel: 'JSON 指令' };
  }
  const embedded = extractEmbeddedActionsJson(text);
  if (embedded) {
    return { ...embedded, sourceLabel: 'JSON 指令' };
  }

  // 3. Detect Markdown table -> convert to Excel values, Word table, or PPT table
  const mdTable = parseMarkdownTable(text);
  if (mdTable && (mdTable.headers.length > 0 || mdTable.rows.length > 0)) {
    if (activeApp === 'word') {
      return {
        summary: '从回复表格提取：插入 Word 表格',
        sourceLabel: 'Markdown 表格识别',
        actions: [
          {
            id: `tbl_${Date.now()}`,
            type: 'word.insert_table',
            title: `插入 ${mdTable.rows.length + (mdTable.headers.length ? 1 : 0)} 行表格`,
            params: {
              headers: mdTable.headers,
              rows: mdTable.rows,
            },
          },
        ],
      };
    }
    if (activeApp === 'ppt') {
      return {
        summary: '从回复表格提取：插入 PPT 幻灯片表格',
        sourceLabel: 'Markdown 表格识别',
        actions: [
          {
            id: `ppt_tbl_${Date.now()}`,
            type: 'ppt.add_table',
            title: `在当前幻灯片插入 ${mdTable.rows.length + (mdTable.headers.length ? 1 : 0)} 行表格`,
            params: {
              headers: mdTable.headers,
              rows: mdTable.rows,
            },
          },
        ],
      };
    }
    const matrix: Array<Array<string | number>> = [];
    if (mdTable.headers.length > 0) matrix.push(mdTable.headers);
    for (const r of mdTable.rows) {
      matrix.push(r.map(parseCellValue));
    }
    return {
      summary: `从回复表格提取 ${matrix.length} 行数据，写入当前选区`,
      sourceLabel: 'Markdown 表格识别',
      actions: [
        {
          id: `xl_tbl_${Date.now()}`,
          type: 'excel.write_values',
          title: `将识别到的 ${matrix.length} 行表格写入选定单元格`,
          params: {
            range: 'SELECTION',
            values: matrix,
          },
        },
      ],
    };
  }

  // 4. Detect standalone Excel formula lines when Excel is active
  if (activeApp === 'excel') {
    const formulas = extractFormulaLines(text);
    if (formulas.length > 0) {
      return {
        summary: `从回复中识别到 ${formulas.length} 条公式`,
        sourceLabel: '公式识别',
        actions: [
          {
            id: `xl_fml_${Date.now()}`,
            type: 'excel.write_formulas',
            title: `向当前选区写入 ${formulas.length} 条公式`,
            params: {
              range: 'SELECTION',
              formulas: formulas.map((f) => [f]),
            },
          },
        ],
      };
    }
  }

  // 5. Optional plain-text fallback (typically when user explicitly clicks "Parse from Web/Clipboard")
  if (allowTextFallback) {
    if (activeApp === 'word') {
      return {
        summary: '将文本内容替换/写入 Word 当前位置',
        sourceLabel: '纯文本识别',
        actions: [
          {
            id: `wd_txt_${Date.now()}`,
            type: 'word.replace_selection',
            title: '将文本写入 Word 当前选区',
            params: { text },
          },
        ],
      };
    }
    if (activeApp === 'ppt') {
      return {
        summary: '将文本内容写入当前幻灯片文本框',
        sourceLabel: '纯文本识别',
        actions: [
          {
            id: `ppt_txt_${Date.now()}`,
            type: 'ppt.update_slide_text',
            title: '更新当前幻灯片文本框内容',
            params: { text },
          },
        ],
      };
    }
  }

  return null;
}

export function stripOfficeActionBlocks(content: string): string {
  return splitThinkTags(content)
    .answer
    .replace(/```office-actions[\s\S]*?```/gi, '')
    .replace(/```json\s*\r?\n[\s\S]*?"actions"[\s\S]*?```/gi, '')
    .trim();
}
