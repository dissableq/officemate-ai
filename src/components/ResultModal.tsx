import { Check, Copy, X } from 'lucide-react';
import { useState } from 'react';

interface ResultModalProps {
  title: string;
  content: string;
  onClose: () => void;
}

export function ResultModal({ title, content, onClose }: ResultModalProps) {
  const [copied, setCopied] = useState(false);

  return (
    <div
      className="palette-backdrop"
      onClick={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <div className="palette-modal" role="dialog" aria-label={title}>
        <div className="palette-search-row" style={{ justifyContent: 'space-between' }}>
          <strong style={{ fontSize: '13px' }}>{title}</strong>
          <div style={{ display: 'flex', gap: '6px', alignItems: 'center' }}>
            <button
              type="button"
              className="mini-btn"
              onClick={() => {
                void window.workbenchAPI.writeClipboardText(content);
                setCopied(true);
                setTimeout(() => setCopied(false), 1600);
              }}
            >
              {copied ? <Check size={12} /> : <Copy size={12} />}
              <span>{copied ? '已复制' : '复制全文'}</span>
            </button>
            <button type="button" className="icon-btn" onClick={onClose} title="关闭">
              <X size={14} />
            </button>
          </div>
        </div>
        <div className="result-modal-body">{content}</div>
      </div>
    </div>
  );
}
