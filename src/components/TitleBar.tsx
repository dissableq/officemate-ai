import {
  Anchor,
  Columns2,
  Command,
  Maximize2,
  Minimize2,
  Minus,
  PanelLeft,
  PanelLeftClose,
  PanelRight,
  PanelRightClose,
  Pin,
  PinOff,
  X,
} from 'lucide-react';
import type { DockSide, OfficeAppType } from '../types';
import logoImg from '../assets/logo.png';

interface TitleBarProps {
  activeApp: OfficeAppType;
  connected: boolean;
  autoDock: boolean;
  dockSide: DockSide;
  dockPaused: boolean;
  alwaysOnTop: boolean;
  wideMode: boolean;
  minimizeToTray: boolean;
  onToggleDock: () => void;
  onArrangeSplit: () => void;
  onToggleDockSide: () => void;
  onCollapse: () => void;
  onOpenPalette: () => void;
  onToggleTop: () => void;
  onToggleWide: () => void;
  onMinimize: () => void;
  onClose: () => void;
}

const APP_LABEL: Record<OfficeAppType, string> = {
  excel: 'Excel 已连接',
  word: 'Word 已连接',
  ppt: 'PPT 已连接',
  none: '未连接 Office',
};

export function TitleBar({
  activeApp,
  connected,
  autoDock,
  dockSide,
  dockPaused,
  alwaysOnTop,
  wideMode,
  minimizeToTray,
  onToggleDock,
  onArrangeSplit,
  onToggleDockSide,
  onCollapse,
  onOpenPalette,
  onToggleTop,
  onToggleWide,
  onMinimize,
  onClose,
}: TitleBarProps) {
  const badgeText =
    activeApp === 'none'
      ? '等待连接'
      : connected
        ? APP_LABEL[activeApp]
        : `${activeApp.toUpperCase()} 待打开`;

  const dockTitle = autoDock
    ? dockPaused
      ? '已手动移动，点击立即重新吸附到 Office'
      : '贴边自动吸附已开启（点击关闭）'
    : '点击开启自动贴边吸附到 Office';

  return (
    <header className="title-bar">
      <div className="title-left">
        <img src={logoImg} alt="智伴办公" className="brand-logo" />
        <span className="brand-title" title="智伴办公 · OfficeMate AI">智伴办公</span>
        <span className="app-badge" title="当前连接的 Office 应用">
          <span className={`status-dot ${connected ? 'connected' : ''}`} />
          {badgeText}
        </span>
      </div>

      <div className="title-actions">
        <button
          type="button"
          className="icon-btn"
          onClick={onOpenPalette}
          title="快捷命令面板 (Ctrl+K)"
        >
          <Command size={13} />
        </button>

        <button
          type="button"
          className="icon-btn"
          onClick={onArrangeSplit}
          title="一键与 Office 并排分屏（不遮挡表格/文档）"
        >
          <Columns2 size={13} />
        </button>

        <button
          type="button"
          className={`icon-btn ${autoDock ? (dockPaused ? 'paused' : 'active') : ''}`}
          onClick={onToggleDock}
          title={dockTitle}
        >
          <Anchor size={13} />
        </button>

        <button
          type="button"
          className="icon-btn"
          onClick={onToggleDockSide}
          title={dockSide === 'right' ? '切换为左侧停靠（当前靠右）' : '切换为右侧停靠（当前靠左）'}
        >
          {dockSide === 'right' ? <PanelLeft size={13} /> : <PanelRight size={13} />}
        </button>

        <button
          type="button"
          className="icon-btn"
          onClick={onCollapse}
          title="收起到屏幕边缘悬浮条"
        >
          {dockSide === 'right' ? <PanelRightClose size={13} /> : <PanelLeftClose size={13} />}
        </button>

        <button
          type="button"
          className={`icon-btn ${alwaysOnTop ? 'active' : ''}`}
          onClick={onToggleTop}
          title={alwaysOnTop ? '取消窗口置顶' : '窗口置顶'}
        >
          {alwaysOnTop ? <Pin size={13} /> : <PinOff size={13} />}
        </button>

        <button
          type="button"
          className={`icon-btn ${wideMode ? 'active' : ''}`}
          onClick={onToggleWide}
          title={wideMode ? '恢复窄栏伴随视图' : '展开宽屏视图'}
        >
          {wideMode ? <Minimize2 size={13} /> : <Maximize2 size={13} />}
        </button>

        <button type="button" className="icon-btn" onClick={onMinimize} title="最小化">
          <Minus size={14} />
        </button>

        <button
          type="button"
          className="icon-btn danger"
          onClick={onClose}
          title={minimizeToTray ? '最小化到系统托盘（右键托盘可退出）' : '关闭'}
        >
          <X size={14} />
        </button>
      </div>
    </header>
  );
}
