import { useState } from 'react';
import { ChevronDown, ChevronUp, Copy, FileSpreadsheet, RefreshCw, RotateCcw, Wand2 } from 'lucide-react';
import { INSTANT_ACTIONS } from '../config/actionsCatalog';
import type { OfficeAction, OfficeContext } from '../types';

interface ContextBarProps {
  context: OfficeContext | null;
  targetWindowValue: string;
  undoAvailable?: number;
  compact?: boolean;
  onToggleCompact?: () => void;
  onChangeTargetWindow: (val: string) => void;
  onRefresh: () => void;
  onOpenDemoExcel: () => void;
  onUndo?: () => void;
  onQuickAction?: (actions: OfficeAction[], label: string) => Promise<void>;
  onNotify: (msg: string) => void;
}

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
  return title.replace(/\s*-\s*(Microsoft\s+)?(Excel|Word|PowerPoint)$/i, '').trim();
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
    return (ctx.shapes || []).map((s) => s.text.trim()).filter(Boolean).join('\n\n');
  }
  return '';
}

export function ContextBar({
  context,
  targetWindowValue,
  undoAvailable = 0,
  compact = false,
  onToggleCompact,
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
          {!compact && context.usedRangeAddress && (
            <span className="context-pill-muted" title="整张工作表已用数据范围">
              整表 {context.usedRangeAddress}
            </span>
          )}
        </>
      );
    }

    if (context.app === 'word') {
      const tbl = context.inTable && context.activeTable ? context.activeTable : null;
      const tblCoord = tbl
        ? tbl.startRow === tbl.endRow && tbl.startCol === tbl.endCol
          ? `表#${tbl.tableIndex} R${tbl.startRow}C${tbl.startCol}`
          : `表#${tbl.tableIndex} R${tbl.startRow}-${tbl.endRow}C${tbl.startCol}-${tbl.endCol}`
        : null;
      return (
        <>
          <span className="context-doc" title={context.documentName}>
            {context.documentName}
          </span>
          {tblCoord ? (
            <span className="context-addr" title={`当前位于表格 #${tbl?.tableIndex}（${tbl?.rowCount}×${tbl?.colCount}）`}>
              {tblCoord}
            </span>
          ) : (
            <span className="context-addr">
              {context.hasSelection
                ? `已选 ${(context.selectionText || '').length} 字`
                : `${context.pageCount || 1} 页 · ${context.wordCount || 0} 字`}
            </span>
          )}
          {!compact && (
            <span className="context-pill-muted">
              {context.paragraphCount || 0} 段{(context.tableCount || 0) > 0 ? ` · ${context.tableCount} 表` : ''}
            </span>
          )}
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
          {!compact && context.selectedShapeName && (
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
              style={{ maxWidth: '132px' }}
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
            <button type="button" className="mini-btn primary" onClick={onOpenDemoExcel} title="立即打开一个示例销售表格体验">
              <FileSpreadsheet size={12} />
              <span>示例表格</span>
            </button>
          )}

          {connected && undoAvailable > 0 && onUndo && (
            <button type="button" className="mini-btn" onClick={onUndo} title={`撤销上一批写入 Office 的修改（可撤销 ${undoAvailable} 步）`}>
              <RotateCcw size={12} />
              <span>{undoAvailable}</span>
            </button>
          )}

          {connected && (
            <button type="button" className="mini-btn" onClick={() => void handleCopySelection()} title="复制当前内容">
              <Copy size={12} />
            </button>
          )}

          {connected && onToggleCompact && (
            <button
              type="button"
              className={`mini-btn ${compact ? '' : 'active'}`}
              onClick={onToggleCompact}
              title={compact ? '展开「免 AI 直出」快捷条' : '折叠「免 AI 直出」快捷条释放空间'}
            >
              <Wand2 size={12} />
            </button>
          )}

          {connected && (
            <button type="button" className="mini-btn" onClick={() => setExpanded((v) => !v)} title="展开或收起实时内容预览">
              {expanded ? <ChevronUp size={12} /> : <ChevronDown size={12} />}
            </button>
          )}

          <button type="button" className="mini-btn" onClick={onRefresh} title="立即刷新文档上下文">
            <RefreshCw size={12} />
          </button>
        </div>
      </div>

      {connected && !compact && onQuickAction && instantActions.length > 0 && (
        <div className="instant-action-strip">
          <span className="instant-action-tag">
            <Wand2 size={11} />
            <span>免 AI 直出</span>
          </span>
          {instantActions.map((item) => (
            <button
              key={item.id}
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
            {typeof context.formulas?.[0]?.[0] === 'string' && (context.formulas[0][0] as string).startsWith('=') && (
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
          {context.inTable && context.activeTable?.cellTextWithCursor !== undefined ? (
            <>
              <span style={{ fontWeight: 600, color: 'var(--accent)' }}>
                {`【表格 #${context.activeTable.tableIndex} · 第 ${context.activeTable.startRow} 行第 ${context.activeTable.startCol} 列】`}
              </span>
              {context.activeTable.cellTextWithCursor.slice(0, 280) || '（空白单元格）'}
            </>
          ) : context.hasSelection && context.selectionText?.trim() ? (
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
              : (context.shapes || []).map((s) => `[#${s.index} ${s.name}] ${s.text.trim() || '（空）'}`).join('\n')) ||
            '当前幻灯片无文本框内容'
          )}
        </div>
      )}
    </section>
  );
}
