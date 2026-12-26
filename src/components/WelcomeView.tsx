import { FileText, Globe, KeyRound, Layers, Sparkles } from 'lucide-react';

interface WelcomeViewProps {
  onOpenWebSettings: () => void;
  onOpenApiSettings: () => void;
}

export function WelcomeView({ onOpenWebSettings, onOpenApiSettings }: WelcomeViewProps) {
  return (
    <div className="onboarding-wrap">
      <div className="onboarding-hero">
        <span className="onboarding-badge">
          <Sparkles size={12} />
          尚未添加 AI 账号或 API
        </span>
        <h2>请先在设置中添加账号或 API</h2>
        <p>
          本机暂未登录网页 AI 账号，也未配置可用的 API Key。为保持工作台纯净，主界面不显示未添加的第三方选项；请前往设置一键启用内置国内网页反代，或填写你的 API。
        </p>

        <div className="onboarding-capabilities">
          <div className="cap-item">
            <FileText size={15} color="var(--accent)" style={{ flexShrink: 0, marginTop: '2px' }} />
            <div>
              <strong>文件主体全面操控：</strong>不仅限于选区单元格，支持整张工作表、整篇 Word 文档与全套 PPT 页面的读写、结构重构与全局替换。
            </div>
          </div>
          <div className="cap-item">
            <Layers size={15} color="var(--accent)" style={{ flexShrink: 0, marginTop: '2px' }} />
            <div>
              <strong>专业排版与美化：</strong>一键整表美化、页面打印设置、Word 智能公文/商务/学术排版、表格美化及 PPT 全套统一主题排版。
            </div>
          </div>
        </div>
      </div>

      <div className="onboarding-actions">
        <button type="button" className="setup-card-btn primary-card" onClick={onOpenWebSettings}>
          <div className="setup-card-title">
            <Globe size={15} color="var(--accent)" />
            <span>添加网页反代账号</span>
          </div>
          <div className="setup-card-desc">内置国内常用网页 AI 直连反代，无需 API Key，登录后即可在主界面使用</div>
        </button>

        <button type="button" className="setup-card-btn" onClick={onOpenApiSettings}>
          <div className="setup-card-title">
            <KeyRound size={15} color="var(--accent)" />
            <span>添加 API Key</span>
          </div>
          <div className="setup-card-desc">配置你的接口密钥或本地离线模型，启用原生流式直连操控文档</div>
        </button>
      </div>
    </div>
  );
}
