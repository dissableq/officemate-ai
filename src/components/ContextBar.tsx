import { useState } from 'react';
import { ChevronDown, ChevronUp, Copy, FileSpreadsheet, RefreshCw, RotateCcw, Wand2 } from 'lucide-react';
import type { OfficeAction, OfficeAppType, OfficeContext } from '../types';

interface ContextBarProps {
  context: OfficeContext | null;
  targetWindowValue: string;
  undoAvailable?: number;
  onChangeTargetWindow: (val: string) => void;
  onRefresh: () => void;
  onOpenDemoExcel: () => void;
  onUndo?: () => void;
  onQuickAction?: (actions: OfficeAction[], label: string) => Promise<void>;
  onNotify: (msg: string) => void;
}

const INSTANT_ACTIONS: Record<OfficeAppType, Array<{ label: string; desc: string; actions: OfficeAction[] }>> = {
  excel: [
    {
      label: '商务美化整表',
      desc: '免等待 AI，直接统一字体、深蓝表头、斑马纹、边框、冻结首行与自动列宽（可撤销）',
      actions: [
        {
          type: 'excel.format_sheet',
          title: '商务美化整表',
          params: { range: 'USED_RANGE', style: 'business', freezeHeader: true, autoFilter: true, autoFit: true },
        },
      ],
    },
    {
      label: '横向一页宽打印',
      desc: '免等待 AI，直接配置横向纸张、所有列适应一页宽、窄边距与打印表头',
      actions: [
        {
          type: 'excel.page_setup',
          title: '横向一页宽打印排版',
          params: {
            orientation: 'landscape',
            fitToPagesWide: 1,
            fitToPagesTall: 0,
            margins: 'narrow',
            centerHorizontally: true,
            printGridlines: true,
            printTitleRows: '$1:$1',
          },
        },
      ],
    },
    {
      label: '智能去重',
      desc: '按当前已用数据区域快速清除完全重复的数据行（可撤销）',
      actions: [
        {
          type: 'excel.clean_data',
          title: '整表去重',
          params: { range: 'USED_RANGE', operations: ['deduplicate'] },
        },
      ],
    },
    {
      label: '公式报错诊断',
      desc: '扫描整张工作表中的 #REF! / #DIV/0! / #N/A / #VALUE! 等错误并定位公式',
      actions: [
        {
          type: 'excel.diagnose_formulas',
          title: '公式报错诊断',
          params: {},
        },
      ],
    },
  ],
  word: [
    {
      label: '商务一键排版',
      desc: '免等待 AI，直接按商务规范统一标题层级、正文行距、页边距、页码与表格样式（可撤销）',
      actions: [
        {
          type: 'word.auto_typeset',
          title: '商务一键排版',
          params: { preset: 'business', addPageNumbers: true, formatTables: true },
        },
      ],
    },
    {
      label: '公文/学术排版',
      desc: '免等待 AI，按宋体小四、1.5 倍行距、首行缩进 2 字符与两端对齐规范排版（可撤销）',
      actions: [
        {
          type: 'word.auto_typeset',
          title: '公文/学术规范排版',
          params: { preset: 'academic', addPageNumbers: true, formatTables: true },
        },
      ],
    },
    {
      label: '美化全文表格',
      desc: '统一美化文档中所有表格为深色表头 + 斑马纹并自适应窗口列宽',
      actions: [
        {
          type: 'word.format_tables',
          title: '美化全文表格',
          params: {
            style: 'business',
            headerFillColor: '#1E3A8A',
            headerFontColor: '#FFFFFF',
            zebraFillColor: '#F8FAFC',
            fontName: '微软雅黑',
            fontSize: 10,
            autoFit: true,
          },
        },
      ],
    },
    {
      label: '开启修订模式',
      desc: '开启 Word 修订留痕（Track Changes），方便修改合同/公文时逐条核对',
      actions: [
        {
          type: 'word.set_track_changes',
          title: '开启修订留痕',
          params: { enabled: true },
        },
      ],
    },
  ],
  ppt: [
    {
      label: '全套商务蓝排版',
      desc: '免等待 AI，统一全部幻灯片背景、标题与正文字体字号及行距（可撤销）',
      actions: [
        {
          type: 'ppt.auto_typeset',
          title: '全套商务蓝排版',
          params: { theme: 'corporate_blue' },
        },
      ],
    },
    {
      label: '一致性体检',
      desc: '扫描全套 PPT 的字体种类、过小字号(<12pt)与空白页',
      actions: [
        {
          type: 'ppt.audit_consistency',
          title: 'PPT 一致性体检',
          params: {},
        },
      ],
    },
  ],
  none: [],
};

function colLetter(idx: number): string {
  let n = idx;
  let res = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    res = String.fromCharCode(65 + rem) + res;
    n = Math.floor((n - 1) / 26);
  }
  return res;
}

function cleanWindowTitle(title: string): string {
  return title
    .replace(/\s*-\s*(Microsoft\s+)?(Excel|Word|PowerPoint)$/i, '')
    .trim();
}

function buildCopyText(ctx: OfficeContext): string {
  if (ctx.app === 'excel') {
    const vals = ctx.values || [];
    if (vals.length === 1 && (vals[0]?.length || 0) === 1) {
      return vals[0][0] === null || vals[0][0] === undefined ? '' : String(vals[0][0]);
    }
    if (vals.length === 0) return '';
    const cols = Math.max(...vals.map((r) => r.length));
    const padRow = (r: unknown[]) =>
      Array.from({ length: cols }, (_, i) => {
        const cell = r[i];
        return cell === null || cell === undefined ? '' : String(cell).replace(/\|/g, '\\|');
      });
    const header = `| ${padRow(vals[0]).join(' | ')} |`;
    const sep = `| ${Array.from({ length: cols }, () => '---').join(' | ')} |`;
    const body = vals.slice(1).map((r) => `| ${padRow(r).join(' | ')} |`);
    return [header, sep, ...body].join('\n');
  }
  if (ctx.app === 'word') {
    return (ctx.selectionText || ctx.documentPreview || ctx.currentParagraphText || '').trim();
  }
  if (ctx.app === 'ppt') {
    if (ctx.selectedText?.trim()) return ctx.selectedText.trim();
    const lines = (ctx.shapes || []).map((s) => s.text.trim()).filter(Boolean);
    return lines.join('\n\n');
  }
  return '';
}

export function ContextBar({
  context,
  targetWindowValue,
  undoAvailable = 0,
  onChangeTargetWindow,
  onRefresh,
  onOpenDemoExcel,
  onUndo,
  onQuickAction,
  onNotify,
}: ContextBarProps) {
  const [expanded, setExpanded] = useState(false);
  const [runningLabel, setRunningLabel] = useState<string | null>(null);

  const windows = context?.windows || [];
  const connected = Boolean(context?.connected);
  const instantActions = connected && context ? INSTANT_ACTIONS[context.app] || [] : [];

  const handleCopySelection = async () => {
    if (!context || !connected) return;
    const text = buildCopyText(context);
    if (!text) {
      onNotify('当前文档内容为空，暂无可复制内容');
      return;
    }
    await window.workbenchAPI.writeClipboardText(text);
    onNotify(context.app === 'excel' ? '已将选区复制为 Markdown 表格' : '已复制当前文档内容');
  };

  const renderSummary = () => {
    if (!context || !connected) {
      return (
        <span className="context-doc" style={{ color: 'var(--text-secondary)', fontWeight: 400, maxWidth: 'none' }}>
          {context?.reason || '打开 Excel / Word / PowerPoint 即可自动同步文档主体与选区'}
        </span>
      );
    }

    if (context.app === 'excel') {
      return (
        <>
          <span className="context-doc" title={`${context.workbookName} · ${context.sheetName}`}>
            {context.workbookName} · {context.sheetName}
          </span>
          <span className="context-addr" title={`当前选区 ${context.effectiveAddress || context.selectionAddress}`}>
            选区 {context.effectiveAddress || context.selectionAddress}
          </span>
          {context.usedRangeAddress && (
            <span className="context-pill-muted" title="整张工作表已用数据范围">
              整表 {context.usedRangeAddress}
            </span>
          )}
        </>
      );
    }

    if (context.app === 'word') {
      return (
        <>
          <span className="context-doc" title={context.documentName}>
            {context.documentName}
          </span>
          <span className="context-addr">
            {context.hasSelection
              ? `已选 ${(context.selectionText || '').length} 字`
              : `${context.pageCount || 1} 页 · ${context.wordCount || 0} 字`}
          </span>
          <span className="context-pill-muted">
            {context.paragraphCount || 0} 段{(context.tableCount || 0) > 0 ? ` · ${context.tableCount} 表` : ''}
          </span>
        </>
      );
    }

    if (context.app === 'ppt') {
      return (
        <>
          <span className="context-doc" title={context.presentationName}>
            {context.presentationName}
          </span>
          <span className="context-addr">
            第 {context.currentSlideIndex || 1}/{context.slideCount || 0} 页
          </span>
          {context.selectedShapeName && (
            <span className="context-pill-muted">{context.selectedShapeName}</span>
          )}
        </>
      );
    }

    return <span className="context-doc">未连接</span>;
  };

  const values = context?.values || [];
  const previewRows = values.slice(0, 5);
  const startRow = context?.startRow || 1;
  const startCol = context?.startCol || 1;
  const colsCount = Math.min(values[0]?.length || 0, 6);
  const isSingleCell = (context?.rowCount || 0) === 1 && (context?.colCount || 0) === 1;

  return (
    <section className="context-bar">
      <div className="context-row">
        <div className="context-summary">{renderSummary()}</div>

        <div className="context-controls">
          {(windows.length >= 2 || targetWindowValue !== 'auto') && (
            <select
              className="mini-btn"
              style={{ maxWidth: '140px' }}
              value={targetWindowValue}
              onChange={(e) => onChangeTargetWindow(e.target.value)}
              title="多文档并开时可手动锁定具体文档窗口，或选自动跟随"
            >
              <option value="auto">自动跟随</option>
              {windows.map((w) => {
                const shortTitle = cleanWindowTitle(w.title) || `${w.app.toUpperCase()} 窗口`;
                return (
                  <option key={w.hwnd} value={`${w.app}:${w.hwnd}`}>
                    [{w.app.toUpperCase()}] {shortTitle}
                  </option>
                );
              })}
            </select>
          )}

          {!connected && (
            <button
              type="button"
              className="mini-btn primary"
              onClick={onOpenDemoExcel}
              title="立即打开一个示例销售表格体验"
            >
              <FileSpreadsheet size={12} />
              <span>示例表格</span>
            </button>
          )}

          {connected && undoAvailable > 0 && onUndo && (
            <button
              type="button"
              className="mini-btn"
              onClick={onUndo}
              title={`撤销上一批写入 Office 的修改（可撤销 ${undoAvailable} 步）`}
            >
              <RotateCcw size={12} />
              <span>撤销 ({undoAvailable})</span>
            </button>
          )}

          {connected && (
            <button
              type="button"
              className="mini-btn"
              onClick={() => void handleCopySelection()}
              title="复制当前内容"
            >
              <Copy size={12} />
            </button>
          )}

          {connected && (
            <button
              type="button"
              className="mini-btn"
              onClick={() => setExpanded((v) => !v)}
              title="展开或收起实时内容预览"
            >
              {expanded ? <ChevronUp size={12} /> : <ChevronDown size={12} />}
              <span>{expanded ? '收起' : '预览'}</span>
            </button>
          )}

          <button type="button" className="mini-btn" onClick={onRefresh} title="立即刷新文档上下文">
            <RefreshCw size={12} />
          </button>
        </div>
      </div>

      {connected && onQuickAction && instantActions.length > 0 && (
        <div className="instant-action-strip">
          <span className="instant-action-tag">
            <Wand2 size={11} />
            <span>免 AI 直出</span>
          </span>
          {instantActions.map((item) => (
            <button
              key={item.label}
              type="button"
              className="mini-btn"
              disabled={runningLabel !== null}
              title={item.desc}
              onClick={async () => {
                setRunningLabel(item.label);
                try {
                  await onQuickAction(item.actions, item.label);
                } finally {
                  setRunningLabel(null);
                }
              }}
            >
              {runningLabel === item.label ? '执行中...' : item.label}
            </button>
          ))}
        </div>
      )}

      {context?.note && <div className="context-note">{context.note}</div>}

      {expanded && connected && context?.app === 'excel' && previewRows.length > 0 && (
        isSingleCell ? (
          <div className="word-preview-box" style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
            <span style={{ fontWeight: 600, color: 'var(--accent)', fontFamily: 'var(--font-mono)' }}>
              {context.effectiveAddress || context.selectionAddress}
            </span>
            <span style={{ color: 'var(--text-primary)' }}>
              {previewRows[0]?.[0] === null || previewRows[0]?.[0] === undefined || previewRows[0]?.[0] === ''
                ? '（空白单元格）'
                : String(previewRows[0]?.[0])}
            </span>
            {typeof context.formulas?.[0]?.[0] === 'string' &&
              (context.formulas[0][0] as string).startsWith('=') && (
                <span style={{ color: 'var(--accent)', fontFamily: 'var(--font-mono)', fontSize: '11px' }}>
                  公式：{context.formulas[0][0] as string}
                </span>
              )}
          </div>
        ) : (
          <div className="preview-grid-wrap">
            <table className="preview-grid">
              <thead>
                <tr>
                  <th>#</th>
                  {Array.from({ length: colsCount }).map((_, idx) => (
                    <th key={idx}>{colLetter(startCol + idx)}</th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {previewRows.map((row, rIdx) => (
                  <tr key={rIdx}>
                    <td className="row-num">{startRow + rIdx}</td>
                    {Array.from({ length: colsCount }).map((__, cIdx) => {
                      const val = row[cIdx];
                      const formula = context.formulas?.[rIdx]?.[cIdx];
                      const isFormula = typeof formula === 'string' && formula.startsWith('=');
                      return (
                        <td
                          key={cIdx}
                          className={isFormula ? 'has-formula' : ''}
                          title={isFormula ? `公式: ${formula}\n值: ${String(val ?? '')}` : String(val ?? '')}
                        >
                          {val === null || val === undefined ? '' : String(val)}
                        </td>
                      );
                    })}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )
      )}

      {expanded && connected && context?.app === 'word' && (
        <div className="word-preview-box">
          {context.hasSelection && context.selectionText?.trim() ? (
            <>
              <span style={{ fontWeight: 600, color: 'var(--accent)' }}>【当前选中】</span>
              {context.selectionText.trim().slice(0, 280)}
            </>
          ) : (
            <>
              <span style={{ fontWeight: 600, color: 'var(--text-secondary)' }}>【文档主体预览】</span>
              {(context.documentPreview || context.currentParagraphText || '当前文档为空').slice(0, 320)}
            </>
          )}
        </div>
      )}

      {expanded && connected && context?.app === 'ppt' && (
        <div className="word-preview-box">
          {context.selectedText?.trim() ? (
            <>
              <span style={{ fontWeight: 600, color: 'var(--accent)' }}>
                【已选{context.selectedShapeName ? ` · ${context.selectedShapeName}` : ''}】
              </span>
              {context.selectedText.trim().slice(0, 260)}
            </>
          ) : (
            (context.slidesOutline && context.slidesOutline.length > 0
              ? context.slidesOutline.map((s) => `P${s.index} ${s.title}`).join('  |  ')
              : (context.shapes || [])
                  .map((s) => `[#${s.index} ${s.name}] ${s.text.trim() || '（空）'}`)
                  .join('\n')) || '当前幻灯片无文本框内容'
          )}
        </div>
      )}
    </section>
  );
}
