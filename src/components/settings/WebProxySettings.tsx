import { useState } from 'react';
import { Globe, LogIn, Plus, RefreshCw, Trash2, X } from 'lucide-react';
import type { WebAiPresetTemplate, WebAiSite, WorkbenchConfig } from '../../types';
import { isWebAiSiteReady } from '../../utils/providerReady';

interface WebProxySettingsProps {
  config: WorkbenchConfig;
  webPresets: WebAiPresetTemplate[];
  hintFeedback?: { ok: boolean; text: string } | null;
  onSaveConfig: (next: WorkbenchConfig) => Promise<void>;
  onProviderAdded?: () => void;
  onNotify?: (msg: string) => void;
}

export function WebProxySettings({
  config,
  webPresets,
  hintFeedback = null,
  onSaveConfig,
  onProviderAdded,
  onNotify,
}: WebProxySettingsProps) {
  const [loggingInKey, setLoggingInKey] = useState<string | null>(null);
  const [isAddingCustomWeb, setIsAddingCustomWeb] = useState(false);
  const [customSiteName, setCustomSiteName] = useState('');
  const [customSiteUrl, setCustomSiteUrl] = useState('');
  const [webFeedback, setWebFeedback] = useState<{ ok: boolean; text: string } | null>(hintFeedback);

  const findBoundSiteForPreset = (tpl: WebAiPresetTemplate): WebAiSite | undefined =>
    config.webAiSites.find(
      (s) =>
        s.presetKey === tpl.key ||
        s.partition === tpl.partition ||
        s.url.replace(/\/+$/, '') === tpl.url.replace(/\/+$/, '')
    );

  const handleLoginAndBindPreset = async (tpl: WebAiPresetTemplate) => {
    setLoggingInKey(tpl.key);
    setWebFeedback({
      ok: true,
      text: `已打开「${tpl.name}」登录窗口，请扫码或输入账号完成登录，完成后关闭登录窗口即可自动启用。`,
    });
    try {
      const res = await window.workbenchAPI.openWebAiLoginWindow({
        name: tpl.name,
        url: tpl.url,
        partition: tpl.partition,
      });
      if (!res.ok) {
        setWebFeedback({ ok: false, text: `未能打开「${tpl.name}」登录窗口。` });
        return;
      }

      const existing = findBoundSiteForPreset(tpl);
      if (!res.loggedIn && res.newCookiesCount === 0 && !existing) {
        setWebFeedback({
          ok: false,
          text: `未检测到「${tpl.name}」产生新的登录会话 Cookie。请确认已完成登录后再关闭窗口（如站点无需登录亦可重试）。`,
        });
        return;
      }

      const hadReadyWeb = config.webAiSites.some(isWebAiSiteReady);
      let nextSites: WebAiSite[];
      let targetId: string;
      if (existing) {
        targetId = existing.id;
        nextSites = config.webAiSites.map((s) =>
          s.id === existing.id ? { ...s, enabled: true, accountBound: true, presetKey: tpl.key, builtin: true } : s
        );
      } else {
        targetId = `builtin_${tpl.key}`;
        nextSites = [
          ...config.webAiSites,
          {
            id: targetId,
            name: tpl.name,
            url: tpl.url,
            partition: tpl.partition,
            enabled: true,
            builtin: true,
            presetKey: tpl.key,
            accountBound: true,
          },
        ];
      }

      await onSaveConfig({ ...config, webAiSites: nextSites, activeWebSiteId: targetId });
      const msg = existing
        ? `已更新「${tpl.name}」登录状态`
        : `已登录并添加「${tpl.name}」（检测到 ${res.cookieCount} 项会话凭据），现在可在主界面直接使用`;
      setWebFeedback({ ok: true, text: msg });
      onNotify?.(msg);
      if (!hadReadyWeb && !existing) onProviderAdded?.();
    } finally {
      setLoggingInKey(null);
    }
  };

  const handleReloginCustomSite = async (site: WebAiSite) => {
    setLoggingInKey(site.id);
    try {
      await window.workbenchAPI.openWebAiLoginWindow({ name: site.name, url: site.url, partition: site.partition });
      setWebFeedback({ ok: true, text: `已更新「${site.name}」登录会话。` });
      onNotify?.(`已更新「${site.name}」登录状态`);
    } finally {
      setLoggingInKey(null);
    }
  };

  const handleAddCustomWebSite = async () => {
    const name = customSiteName.trim();
    const url = customSiteUrl.trim();
    if (!name || !/^https?:\/\//i.test(url)) {
      setWebFeedback({ ok: false, text: '请输入站点名称和以 http:// 或 https:// 开头的有效网址。' });
      return;
    }
    const partition = `persist:webai-custom-${Date.now()}`;
    setLoggingInKey('custom');
    setWebFeedback({ ok: true, text: `已打开「${name}」登录窗口，完成登录后关闭窗口即可添加到主界面。` });
    try {
      await window.workbenchAPI.openWebAiLoginWindow({ name, url, partition });
      const hadReadyWeb = config.webAiSites.some(isWebAiSiteReady);
      const newSite: WebAiSite = {
        id: `custom_web_${Date.now()}`,
        name,
        url,
        partition,
        enabled: true,
        builtin: false,
        accountBound: true,
      };
      await onSaveConfig({ ...config, webAiSites: [...config.webAiSites, newSite], activeWebSiteId: newSite.id });
      setCustomSiteName('');
      setCustomSiteUrl('');
      setIsAddingCustomWeb(false);
      setWebFeedback({ ok: true, text: `已添加自定义网页反代「${name}」。` });
      onNotify?.(`已添加「${name}」`);
      if (!hadReadyWeb) onProviderAdded?.();
    } finally {
      setLoggingInKey(null);
    }
  };

  const handleClearCache = async (site: WebAiSite) => {
    const res = await window.workbenchAPI.clearWebAiCache(site.partition);
    onNotify?.(res.ok ? `已清理「${site.name}」缓存（保留登录态）` : '清理缓存失败');
  };

  const handleRemoveWebSite = async (site: WebAiSite) => {
    await window.workbenchAPI.clearWebAiSession(site.partition);
    const nextSites = config.webAiSites.filter((s) => s.id !== site.id);
    const firstReady = nextSites.find(isWebAiSiteReady);
    await onSaveConfig({
      ...config,
      webAiSites: nextSites,
      activeWebSiteId: config.activeWebSiteId === site.id ? (firstReady?.id || '') : config.activeWebSiteId,
    });
    setWebFeedback({ ok: true, text: `已退出并移除「${site.name}」，主界面将不再显示该项。` });
    onNotify?.(`已移除「${site.name}」账号`);
  };

  const customWebSites = config.webAiSites.filter(
    (s) => !webPresets.some((tpl) => tpl.key === s.presetKey || tpl.partition === s.partition)
  );

  return (
    <section className="settings-section">
      <h3>
        <span style={{ display: 'inline-flex', alignItems: 'center', gap: '5px' }}>
          <Globe size={14} color="var(--accent)" />
          <span>内置国内网页反代（免 API Key · 登录即用）</span>
        </span>
        <button
          type="button"
          className="mini-btn"
          onClick={() => {
            setIsAddingCustomWeb((v) => !v);
            setWebFeedback(null);
          }}
        >
          <Plus size={12} />
          <span>自定义网址</span>
        </button>
      </h3>

      <div className="settings-subhint">
        仅当你点击「登录并添加」绑定账号后，对应入口才会出现在主界面；网页站点选择器支持从仓库远程热更新，无需重装客户端。
      </div>

      {webFeedback && (
        <div className={`webai-status-msg ${webFeedback.ok ? '' : 'error'}`}>{webFeedback.text}</div>
      )}

      <div className="proxy-grid">
        {webPresets.map((tpl) => {
          const boundSite = findBoundSiteForPreset(tpl);
          const isBound = Boolean(boundSite && isWebAiSiteReady(boundSite));
          const isBusy = loggingInKey === tpl.key;
          return (
            <div key={tpl.key} className={`proxy-card ${isBound ? 'bound' : ''}`}>
              <div className="proxy-card-head">
                <div style={{ display: 'flex', alignItems: 'center', gap: '6px', minWidth: 0 }}>
                  <span className="proxy-card-name">{tpl.name}</span>
                  {tpl.badge && <span className="proxy-badge">{tpl.badge}</span>}
                </div>
                <span className={`proxy-status-pill ${isBound ? 'ready' : ''}`}>{isBound ? '已添加' : '未添加'}</span>
              </div>
              <div className="proxy-card-hint">{tpl.hint}</div>
              <div className="proxy-card-actions">
                {isBound && boundSite ? (
                  <>
                    <button type="button" className="mini-btn" disabled={Boolean(loggingInKey)} onClick={() => void handleLoginAndBindPreset(tpl)}>
                      <LogIn size={12} />
                      <span>{isBusy ? '登录中...' : '重登'}</span>
                    </button>
                    <button type="button" className="mini-btn" title="清理页面缓存（不退出登录）" onClick={() => void handleClearCache(boundSite)}>
                      <RefreshCw size={12} />
                    </button>
                    <button type="button" className="mini-btn danger-outline" disabled={Boolean(loggingInKey)} onClick={() => void handleRemoveWebSite(boundSite)}>
                      <Trash2 size={12} />
                      <span>移除</span>
                    </button>
                  </>
                ) : (
                  <button type="button" className="mini-btn primary" disabled={Boolean(loggingInKey)} onClick={() => void handleLoginAndBindPreset(tpl)}>
                    <LogIn size={12} />
                    <span>{isBusy ? '等待登录窗口关闭...' : '登录并添加'}</span>
                  </button>
                )}
              </div>
            </div>
          );
        })}
      </div>

      {customWebSites.length > 0 && (
        <div style={{ display: 'flex', flexDirection: 'column', gap: '6px', marginTop: '4px' }}>
          <div style={{ fontSize: '11.5px', fontWeight: 600, color: 'var(--text-secondary)' }}>已添加的自定义网页反代</div>
          {customWebSites.map((site) => (
            <div key={site.id} className="site-card-row">
              <div style={{ display: 'flex', alignItems: 'center', gap: '7px', minWidth: 0 }}>
                <Globe size={13} color="var(--accent)" style={{ flexShrink: 0 }} />
                <div style={{ minWidth: 0 }}>
                  <div style={{ fontWeight: 600, fontSize: '12px' }}>{site.name}</div>
                  <div style={{ color: 'var(--text-muted)', fontSize: '11px', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap', maxWidth: '210px' }}>
                    {site.url}
                  </div>
                </div>
              </div>
              <div style={{ display: 'flex', gap: '5px', flexShrink: 0 }}>
                <button type="button" className="mini-btn" disabled={Boolean(loggingInKey)} onClick={() => void handleReloginCustomSite(site)}>
                  <LogIn size={12} />
                  <span>重登</span>
                </button>
                <button type="button" className="mini-btn danger-outline" disabled={Boolean(loggingInKey)} onClick={() => void handleRemoveWebSite(site)}>
                  <Trash2 size={12} />
                  <span>移除</span>
                </button>
              </div>
            </div>
          ))}
        </div>
      )}

      {isAddingCustomWeb && (
        <div className="editor-card">
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '6px' }}>
            <span style={{ fontSize: '12px', fontWeight: 600 }}>添加自定义网页 AI / 反代站点</span>
            <button type="button" className="icon-btn" onClick={() => setIsAddingCustomWeb(false)}>
              <X size={13} />
            </button>
          </div>
          <div className="form-grid">
            <label className="field-label">
              <span>显示名称</span>
              <input type="text" className="text-input" placeholder="例如：公司内网 AI / 自定义网页反代" value={customSiteName} onChange={(e) => setCustomSiteName(e.target.value)} />
            </label>
            <label className="field-label">
              <span>网址（http:// 或 https://）</span>
              <input type="text" className="text-input" placeholder="https://..." value={customSiteUrl} onChange={(e) => setCustomSiteUrl(e.target.value)} />
            </label>
          </div>
          <div style={{ display: 'flex', justifyContent: 'flex-end' }}>
            <button type="button" className="mini-btn primary" disabled={Boolean(loggingInKey)} onClick={() => void handleAddCustomWebSite()}>
              <LogIn size={12} />
              <span>{loggingInKey === 'custom' ? '等待登录完成...' : '打开登录并添加'}</span>
            </button>
          </div>
        </div>
      )}
    </section>
  );
}
