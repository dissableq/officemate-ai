import {
  Anchor,
  Maximize2,
  Minimize2,
  Minus,
  Pin,
  PinOff,
  X,
} from 'lucide-react';
import type { OfficeAppType } from '../types';
import logoImg from '../assets/logo.png';

interface TitleBarProps {
  activeApp: OfficeAppType;
  connected: boolean;
  autoDock: boolean;
  alwaysOnTop: boolean;
  wideMode: boolean;
  minimizeToTray: boolean;
  onToggleDock: () => void;
  onDockNow: () => void;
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
  alwaysOnTop,
  wideMode,
  minimizeToTray,
  onToggleDock,
  onDockNow,
  onToggleTop,
  onToggleWide,
  onMinimize,
  onClose,
}: TitleBarProps) {
  const badgeText =
    activeApp === 'none'
      ? '等待连接 Office'
      : connected
        ? APP_LABEL[activeApp]
        : `${activeApp.toUpperCase()} 待打开文档`;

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
          className={`icon-btn ${autoDock ? 'active' : ''}`}
          onClick={onToggleDock}
          onDoubleClick={onDockNow}
          title={autoDock ? '贴边自动吸附已开启（双击立即吸附）' : '点击开启贴边吸附'}
        >
          <Anchor size={13} />
          <span>吸附</span>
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
          title={minimizeToTray ? '最小化到系统托盘（右键托盘可退出，Alt+Shift+O 唤起）' : '关闭'}
        >
          <X size={14} />
        </button>
      </div>
    </header>
  );
}
