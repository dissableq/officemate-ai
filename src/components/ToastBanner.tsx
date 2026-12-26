import { Copy, Maximize2, X } from 'lucide-react';

interface ToastBannerProps {
  text: string;
  tone: 'info' | 'success' | 'error';
  onViewDetail?: () => void;
  onClose: () => void;
}

export function ToastBanner({ text, tone, onViewDetail, onClose }: ToastBannerProps) {
  const isLong = text.length > 60 || text.includes('\n');
  const displayText = isLong ? `${text.replace(/\n/g, ' ').slice(0, 72)}…` : text;
  return (
    <div className={`toast-banner toast-${tone}`}>
      <span className="toast-text">{displayText}</span>
      <div className="toast-actions">
        {isLong && onViewDetail && (
          <button type="button" className="toast-icon-btn" title="查看完整内容" onClick={onViewDetail}>
            <Maximize2 size={12} />
            <span>详情</span>
          </button>
        )}
        {text.length > 20 && (
          <button
            type="button"
            className="toast-icon-btn"
            title="复制提示内容"
            onClick={() => void window.workbenchAPI.writeClipboardText(text)}
          >
            <Copy size={12} />
          </button>
        )}
        <button type="button" className="toast-icon-btn" title="关闭提示" onClick={onClose}>
          <X size={12} />
        </button>
      </div>
    </div>
  );
}
