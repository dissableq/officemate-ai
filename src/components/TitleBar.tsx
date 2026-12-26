import {
  Anchor,
  Columns2,
  Command,
  LayoutGrid,
  Maximize2,
  Minimize2,
  Minus,
  Moon,
  PanelLeft,
  PanelLeftClose,
  PanelRight,
  PanelRightClose,
  Pin,
  PinOff,
  Sun,
  X,
} from 'lucide-react';
import { useEffect, useRef, useState } from 'react';
import type { DockSide, OfficeAppType, ThemeMode } from '../types';
import logoImg from '../assets/logo.png';

interface TitleBarProps {
  activeApp: OfficeAppType;
  connected: boolean;
  autoDock: boolean;
  dockSide: DockSide;
  dockPaused: boolean;
  alwaysOnTop: boolean;
  wideMode: boolean;
  themeMode: ThemeMode;
  minimizeToTray: boolean;
  onToggleDock: () => void;
  onArrangeSplit: () => void;
  onToggleDockSide: () => void;
  onCollapse: () => void;
  onOpenPalette: () => void;
  onToggleTop: () => void;
  onToggleWide: () => void;
  onCycleTheme: () => void;
  onMinimize: () => void;
  onClose: () => void;
}

const APP_LABEL: Record<OfficeAppType, string> = {
  excel: 'Excel 已连接',
  word: 'Word 已连接',
  ppt: 'PPT 已连接',
  none: '等待连接',
};

const THEME_LABEL: Record<ThemeMode, string> = {
  system: '跟随系统',
  light: '浅色',
  dark: '深色',
};

export function TitleBar({
  activeApp,
  connected,
  autoDock,
  dockSide,
  dockPaused,
  alwaysOnTop,
  wideMode,
  themeMode,
  minimizeToTray,
  onToggleDock,
  onArrangeSplit,
  onToggleDockSide,
  onCollapse,
  onOpenPalette,
  onToggleTop,
  onToggleWide,
  onCycleTheme,
  onMinimize,
  onClose,
}: TitleBarProps) {
  const [menuOpen, setMenuOpen] = useState(false);
  const menuRef = useRef<HTMLDivElement | null>(null);

  useEffect(() => {
    if (!menuOpen) return;
    const onDown = (e: MouseEvent) => {
      if (menuRef.current && !menuRef.current.contains(e.target as Node)) {
        setMenuOpen(false);
      }
    };
    window.addEventListener('mousedown', onDown);
    return () => window.removeEventListener('mousedown', onDown);
  }, [menuOpen]);

  const badgeText =
    activeApp === 'none'
      ? '等待连接'
      : connected
        ? APP_LABEL[activeApp]
        : `${activeApp.toUpperCase()} 待打开`;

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
        <button type="button" className="icon-btn" onClick={onOpenPalette} title="快捷命令面板 (Ctrl+K)">
          <Command size={13} />
        </button>

        <button type="button" className="icon-btn" onClick={onArrangeSplit} title="一键与 Office 并排分屏">
          <Columns2 size={13} />
        </button>

        <div className="layout-menu-wrap" ref={menuRef}>
          <button
            type="button"
            className={`icon-btn ${menuOpen || (autoDock && dockPaused) ? 'active' : ''}`}
            onClick={() => setMenuOpen((v) => !v)}
            title="窗口布局与主题菜单"
          >
            <LayoutGrid size={13} />
          </button>

          {menuOpen && (
            <div className="layout-popover" role="menu">
              <button
                type="button"
                className="layout-menu-item"
                onClick={() => {
                  setMenuOpen(false);
                  onToggleDock();
                }}
              >
                <span className="layout-menu-item-left">
                  <Anchor size={13} />
                  <span>{autoDock && dockPaused ? '重新吸附到 Office' : '自动贴边吸附'}</span>
                </span>
                <span className="layout-menu-state">{autoDock ? (dockPaused ? '已暂停' : '开') : '关'}</span>
              </button>

              <button
                type="button"
                className="layout-menu-item"
                onClick={() => {
                  setMenuOpen(false);
                  onToggleDockSide();
                }}
              >
                <span className="layout-menu-item-left">
                  {dockSide === 'right' ? <PanelLeft size={13} /> : <PanelRight size={13} />}
                  <span>切换停靠方向</span>
                </span>
                <span className="layout-menu-state">{dockSide === 'right' ? '右侧' : '左侧'}</span>
              </button>

              <button
                type="button"
                className="layout-menu-item"
                onClick={() => {
                  setMenuOpen(false);
                  onToggleWide();
                }}
              >
                <span className="layout-menu-item-left">
                  {wideMode ? <Minimize2 size={13} /> : <Maximize2 size={13} />}
                  <span>{wideMode ? '恢复窄栏视图' : '展开宽屏视图'}</span>
                </span>
                <span className="layout-menu-state">{wideMode ? '宽屏' : '窄栏'}</span>
              </button>

              <div className="layout-menu-sep" />

              <button
                type="button"
                className="layout-menu-item"
                onClick={() => {
                  setMenuOpen(false);
                  onCycleTheme();
                }}
              >
                <span className="layout-menu-item-left">
                  {themeMode === 'dark' ? <Moon size={13} /> : <Sun size={13} />}
                  <span>界面主题</span>
                </span>
                <span className="layout-menu-state">{THEME_LABEL[themeMode]}</span>
              </button>
            </div>
          )}
        </div>

        <button
          type="button"
          className={`icon-btn ${alwaysOnTop ? 'active' : ''}`}
          onClick={onToggleTop}
          title={alwaysOnTop ? '取消窗口置顶' : '窗口置顶'}
        >
          {alwaysOnTop ? <Pin size={13} /> : <PinOff size={13} />}
        </button>

        <button type="button" className="icon-btn" onClick={onCollapse} title="收起到屏幕边缘悬浮条">
          {dockSide === 'right' ? <PanelRightClose size={13} /> : <PanelLeftClose size={13} />}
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
