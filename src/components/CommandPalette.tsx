import { useEffect, useMemo, useRef, useState } from 'react';
import { Command, Search, X } from 'lucide-react';
import type { OfficeAppType } from '../types';

export interface PaletteCommand {
  id: string;
  group: string;
  title: string;
  subtitle?: string;
  keywords?: string;
  app?: OfficeAppType;
  run: () => void;
}

interface CommandPaletteProps {
  open: boolean;
  commands: PaletteCommand[];
  activeApp?: OfficeAppType;
  onClose: () => void;
}

export function CommandPalette({ open, commands, activeApp = 'none', onClose }: CommandPaletteProps) {
  const [query, setQuery] = useState('');
  const [activeIdx, setActiveIdx] = useState(0);
  const inputRef = useRef<HTMLInputElement | null>(null);
  const itemRefs = useRef<Array<HTMLButtonElement | null>>([]);

  useEffect(() => {
    if (open) {
      setQuery('');
      setActiveIdx(0);
      setTimeout(() => inputRef.current?.focus(), 20);
    }
  }, [open]);

  const filtered = useMemo(() => {
    const q = query.trim().toLowerCase();
    const matched = !q
      ? commands
      : commands.filter((cmd) => {
          const hay = `${cmd.group} ${cmd.title} ${cmd.subtitle || ''} ${cmd.keywords || ''}`.toLowerCase();
          return hay.includes(q);
        });
    if (!activeApp || activeApp === 'none') return matched;
    return [...matched].sort((a, b) => {
      const aMatch = a.app === activeApp ? 0 : 1;
      const bMatch = b.app === activeApp ? 0 : 1;
      return aMatch - bMatch;
    });
  }, [commands, query, activeApp]);

  useEffect(() => {
    setActiveIdx(0);
  }, [query]);

  useEffect(() => {
    if (open && itemRefs.current[activeIdx]) {
      itemRefs.current[activeIdx]?.scrollIntoView({ block: 'nearest' });
    }
  }, [activeIdx, open]);

  if (!open) return null;

  const execute = (cmd?: PaletteCommand) => {
    if (!cmd) return;
    onClose();
    cmd.run();
  };

  return (
    <div
      className="palette-backdrop"
      onClick={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <div className="palette-modal" role="dialog" aria-label="快捷命令面板">
        <div className="palette-search-row">
          <Search size={14} className="palette-search-icon" />
          <input
            ref={inputRef}
            className="palette-input"
            placeholder="输入命令名快速执行（排版、分屏、主题、更新、诊断…）"
            value={query}
            onChange={(e) => setQuery(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Escape') {
                e.preventDefault();
                onClose();
              } else if (e.key === 'ArrowDown') {
                e.preventDefault();
                setActiveIdx((i) => (filtered.length ? (i + 1) % filtered.length : 0));
              } else if (e.key === 'ArrowUp') {
                e.preventDefault();
                setActiveIdx((i) => (filtered.length ? (i - 1 + filtered.length) % filtered.length : 0));
              } else if (e.key === 'Enter') {
                e.preventDefault();
                execute(filtered[activeIdx]);
              }
            }}
          />
          <button type="button" className="icon-btn" onClick={onClose} title="关闭 (Esc)">
            <X size={13} />
          </button>
        </div>

        <div className="palette-list">
          {filtered.length === 0 ? (
            <div className="palette-empty">未找到匹配的命令</div>
          ) : (
            filtered.map((cmd, idx) => {
              const isCurrentApp = activeApp !== 'none' && cmd.app === activeApp;
              return (
                <button
                  key={cmd.id}
                  ref={(el) => {
                    itemRefs.current[idx] = el;
                  }}
                  type="button"
                  className={`palette-item ${idx === activeIdx ? 'active' : ''}`}
                  onMouseEnter={() => setActiveIdx(idx)}
                  onClick={() => execute(cmd)}
                >
                  <span className="palette-group">{cmd.group}</span>
                  <span className="palette-title">{cmd.title}</span>
                  {isCurrentApp && <span className="palette-current-tag">当前</span>}
                  {cmd.subtitle && <span className="palette-sub">{cmd.subtitle}</span>}
                </button>
              );
            })
          )}
        </div>

        <div className="palette-footer">
          <span><Command size={11} /> Ctrl+K 唤起</span>
          <span>↑↓ 选择 · Enter 执行 · Esc 关闭</span>
        </div>
      </div>
    </div>
  );
}
