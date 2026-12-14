import { useEffect, useState } from 'react';
import { CheckCircle2, Play, RotateCcw, AlertTriangle } from 'lucide-react';
import type { ActionExecuteItemResult, ActionPlan, ActionPreviewItem, OfficeAction } from '../types';

interface ActionPreviewCardProps {
  plan: ActionPlan;
  status?: 'pending' | 'applied' | 'failed' | 'undone';
  results?: ActionExecuteItemResult[];
  undoAvailable: number;
  onApply: (actions: OfficeAction[]) => Promise<void>;
  onUndo: () => Promise<void>;
}

const RISK_LABEL: Record<ActionPreviewItem['risk'], string> = {
  low: '安全写入',
  medium: '内容改写',
  high: '结构变动',
};

export function ActionPreviewCard({
  plan,
  status = 'pending',
  results,
  undoAvailable,
  onApply,
  onUndo,
}: ActionPreviewCardProps) {
  const [previewItems, setPreviewItems] = useState<ActionPreviewItem[]>([]);
  const [selectedIds, setSelectedIds] = useState<Record<string, boolean>>({});
  const [applying, setApplying] = useState(false);

  useEffect(() => {
    const initialChecked: Record<string, boolean> = {};
    plan.actions.forEach((act, idx) => {
      initialChecked[act.id || `idx_${idx}`] = true;
    });
    setSelectedIds(initialChecked);

    void window.workbenchAPI
      .previewActions(plan.actions)
      .then((res) => {
        if (res.ok && Array.isArray(res.items)) {
          setPreviewItems(res.items);
        }
      })
      .catch(() => {
        setPreviewItems([]);
      });
  }, [plan]);

  const toggleItem = (key: string) => {
    setSelectedIds((prev) => ({ ...prev, [key]: !prev[key] }));
  };

  const selectedActions = plan.actions.filter((act, idx) => selectedIds[act.id || `idx_${idx}`]);

  const handleApplyClick = async () => {
    if (selectedActions.length === 0 || applying) return;
    setApplying(true);
    try {
      await onApply(selectedActions);
    } finally {
      setApplying(false);
    }
  };

  return (
    <div className="action-card">
      <div className="action-card-header">
        <span className="action-card-title">{plan.summary}</span>
        {plan.sourceLabel && <span className="action-source-tag">{plan.sourceLabel}</span>}
      </div>

      <div className="action-list">
        {plan.actions.map((act, idx) => {
          const key = act.id || `idx_${idx}`;
          const preview = previewItems[idx];
          const risk = preview?.risk || 'low';
          const title = preview?.title || act.title || act.type;
          const target = preview?.target || String(act.params?.range || '当前选区');
          return (
            <label key={key} className="action-row">
              <input
                type="checkbox"
                checked={Boolean(selectedIds[key])}
                disabled={status === 'applied' || applying}
                onChange={() => toggleItem(key)}
              />
              <div className="action-row-body">
                <div className="action-row-title">{title}</div>
                <div className="action-row-meta">
                  <span>范围: {target}</span>
                  <span className={`risk-pill risk-${risk}`}>{RISK_LABEL[risk]}</span>
                  <span>{act.type}</span>
                </div>
              </div>
            </label>
          );
        })}
      </div>

      {results && results.length > 0 && (
        <div className="action-results">
          {results.map((r, i) => (
            <div key={r.id || i} className={r.ok ? 'result-ok' : 'result-err'}>
              {r.ok ? `✓ ${r.message}` : `✕ ${r.error}`}
            </div>
          ))}
        </div>
      )}

      <div className="action-card-footer">
        <span style={{ fontSize: '11.5px', color: 'var(--text-secondary)', display: 'inline-flex', alignItems: 'center', gap: '4px' }}>
          {status === 'applied' ? (
            <>
              <CheckCircle2 size={13} color="#157347" /> 已写入文档
            </>
          ) : status === 'undone' ? (
            <>
              <RotateCcw size={13} /> 已撤销变更
            </>
          ) : status === 'failed' ? (
            <>
              <AlertTriangle size={13} color="#b91c1c" /> 执行出现错误，可重试
            </>
          ) : (
            `已勾选 ${selectedActions.length}/${plan.actions.length} 项`
          )}
        </span>

        <div style={{ display: 'flex', gap: '6px' }}>
          {status === 'applied' && undoAvailable > 0 && (
            <button type="button" className="mini-btn" onClick={onUndo}>
              <RotateCcw size={12} />
              <span>撤销本次更改</span>
            </button>
          )}

          {status !== 'applied' && (
            <button
              type="button"
              className="mini-btn primary"
              disabled={selectedActions.length === 0 || applying}
              onClick={handleApplyClick}
            >
              <Play size={12} />
              <span>{applying ? '应用中...' : `确认应用 (${selectedActions.length} 项)`}</span>
            </button>
          )}
        </div>
      </div>
    </div>
  );
}
