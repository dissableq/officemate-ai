import { useState } from 'react';
import { ChevronDown, ChevronUp, FileSpreadsheet, RefreshCw } from 'lucide-react';
import type { OfficeContext } from '../types';

interface ContextBarProps {
  context: OfficeContext | null;
  targetAppFilter: string;
  onChangeTargetApp: (app: string) => void;
  onRefresh: () => void;
  onOpenDemoExcel: () => void;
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

export function ContextBar({
  context,
  targetAppFilter,
  onChangeTargetApp,
  onRefresh,
  onOpenDemoExcel,
}: ContextBarProps) {
  const [expanded, setExpanded] = useState(true);

  const openApps = context?.openApps || [];
  const connected = Boolean(context?.connected);

  const renderSummary = () => {
    if (!context || !connected) {
      return (
        <span className="context-doc" style={{ color: 'var(--text-secondary)', fontWeight: 400 }}>
          {context?.reason || '请打开 Excel / Word / PowerPoint 并选中内容（支持先开软件后开文档）'}
        </span>
      );
    }

    if (context.app === 'excel') {
      return (
        <>
          <span className="context-doc" title={`${context.workbookName} · ${context.sheetName}`}>
            {context.workbookName} · {context.sheetName}
          </span>
          <span className="context-addr">
            {context.effectiveAddress || context.selectionAddress} ({context.rowCount}×{context.colCount})
          </span>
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
              : `光标定位 · 共 ${context.paragraphCount || 0} 段`}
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
            {context.selectedShapeName ? ` · ${context.selectedShapeName}` : ''}
          </span>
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
          {openApps.length > 1 && (
            <select
              className="mini-btn"
              value={targetAppFilter}
              onChange={(e) => onChangeTargetApp(e.target.value)}
              title="切换当前操控的 Office 应用"
            >
              <option value="auto">自动跟随</option>
              {openApps.map((a) => (
                <option key={a} value={a}>
                  {a.toUpperCase()}
                </option>
              ))}
            </select>
          )}

          {!connected && (
            <button
              type="button"
              className="mini-btn primary"
              onClick={onOpenDemoExcel}
              title="立即打开一个示例销售表格，体验 AI 操作选定单元格"
            >
              <FileSpreadsheet size={12} />
              <span>打开示例 Excel</span>
            </button>
          )}

          {connected && (
            <button
              type="button"
              className="mini-btn"
              onClick={() => setExpanded((v) => !v)}
              title="展开或收起实时选区预览"
            >
              {expanded ? <ChevronUp size={12} /> : <ChevronDown size={12} />}
              <span>{expanded ? '收起' : '选区预览'}</span>
            </button>
          )}

          <button type="button" className="mini-btn" onClick={onRefresh} title="立即刷新当前选区">
            <RefreshCw size={12} />
          </button>
        </div>
      </div>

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
              <span style={{ fontWeight: 600, color: 'var(--text-secondary)' }}>【光标所在段】</span>
              {context.currentParagraphText?.trim() || context.cursorContext?.trim() || '当前段落为空'}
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
            (context.shapes || [])
              .map((s) => `[#${s.index} ${s.name}] ${s.text.trim() || '（空）'}`)
              .join('\n') || '当前幻灯片无文本框内容'
          )}
        </div>
      )}
    </section>
  );
}
