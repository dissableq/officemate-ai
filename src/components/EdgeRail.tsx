import { Columns2, Command, PanelLeftOpen, PanelRightOpen, Pin, PinOff, RotateCcw } from 'lucide-react';
import type { OfficeContext, WindowUiState } from '../types';
import logoImg from '../assets/logo.png';

interface EdgeRailProps {
  officeApp: string;
  context: OfficeContext | null;
  windowState: WindowUiState;
  alwaysOnTop: boolean;
  onExpand: () => void;
  onArrangeSplit: () => void;
  onUndo: () => void;
  onToggleTop: () => void;
  onOpenPalette: () => void;
}

export function EdgeRail({
  officeApp,
  context,
  windowState,
  alwaysOnTop,
  onExpand,
  onArrangeSplit,
  onUndo,
  onToggleTop,
  onOpenPalette,
}: EdgeRailProps) {
  return (
    <div className="edge-rail" data-office-app={officeApp}>
      <div className="edge-rail-drag" title="拖拽移动边缘悬浮条">
        <img src={logoImg} alt="智伴办公" className="brand-logo" />
      </div>

      <button type="button" className="edge-rail-btn primary" onClick={onExpand} title="展开智伴办公工作台">
        {windowState.dockSide === 'right' ? <PanelLeftOpen size={15} /> : <PanelRightOpen size={15} />}
      </button>

      <div className="edge-rail-status" title={context?.connected ? `已连接 ${context.app.toUpperCase()}` : '未连接 Office'}>
        <span className={`status-dot ${context?.connected ? 'connected' : ''}`} />
      </div>

      <button type="button" className="edge-rail-btn" onClick={onArrangeSplit} title="展开并与 Office 并排分屏">
        <Columns2 size={14} />
      </button>

      {(context?.undoAvailable || 0) > 0 && (
        <button
          type="button"
          className="edge-rail-btn"
          onClick={onUndo}
          title={`撤销上一批 Office 修改 (${context?.undoAvailable || 0})`}
        >
          <RotateCcw size={14} />
          <span className="edge-rail-badge">{context?.undoAvailable}</span>
        </button>
      )}

      <button
        type="button"
        className={`edge-rail-btn ${alwaysOnTop ? 'active' : ''}`}
        onClick={onToggleTop}
        title={alwaysOnTop ? '取消置顶' : '置顶'}
      >
        {alwaysOnTop ? <Pin size={14} /> : <PinOff size={14} />}
      </button>

      <button type="button" className="edge-rail-btn" onClick={onOpenPalette} title="展开并打开快捷命令面板 (Ctrl+K)">
        <Command size={14} />
      </button>
    </div>
  );
}
