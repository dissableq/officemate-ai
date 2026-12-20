import { useEffect, useState } from 'react';
import {
  Check,
  Download,
  Eye,
  EyeOff,
  Globe,
  KeyRound,
  LogIn,
  Plus,
  RefreshCw,
  Trash2,
  X,
  Zap,
} from 'lucide-react';
import type {
  ModelPresetTemplate,
  ModelProfile,
  ThemeMode,
  UpdateCheckResult,
  UpdateNetworkMode,
  WebAiPresetTemplate,
  WebAiSite,
  WorkbenchConfig,
} from '../types';
import { isLocalEndpoint, isModelProfileReady, isWebAiSiteReady } from '../utils/providerReady';

interface SettingsPanelProps {
  config: WorkbenchConfig;
  modelPresets: ModelPresetTemplate[];
  webPresets: WebAiPresetTemplate[];
  initialFocus?: 'api' | 'web' | null;
  initialUpdateResult?: UpdateCheckResult | null;
  onUpdateChecked?: (res: UpdateCheckResult) => void;
  onConsumeFocus?: () => void;
  onSaveConfig: (next: WorkbenchConfig) => Promise<void>;
  onProviderAdded?: (kind: 'api' | 'web') => void;
  onNotify?: (msg: string) => void;
}

function createEmptyModelDraft(): ModelProfile {
  return {
    id: `m_${Date.now()}`,
    name: '',
    provider: 'openai',
    baseUrl: '',
    apiKey: '',
    model: '',
    temperature: 0.2,
  };
}

export function SettingsPanel({
  config,
  modelPresets,
  webPresets,
  initialFocus,
  initialUpdateResult = null,
  onUpdateChecked,
  onConsumeFocus,
  onSaveConfig,
  onProviderAdded,
  onNotify,
}: SettingsPanelProps) {
  const [editingModelId, setEditingModelId] = useState<string | null>(null);
  const [isAddingModel, setIsAddingModel] = useState(false);
  const [draft, setDraft] = useState<ModelProfile>(createEmptyModelDraft);

  const [showKey, setShowKey] = useState(false);
  const [fetchedModels, setFetchedModels] = useState<string[]>([]);
  const [modelFilter, setModelFilter] = useState('');
  const [fetching, setFetching] = useState(false);
  const [testing, setTesting] = useState(false);
  const [feedback, setFeedback] = useState<{ ok: boolean; text: string } | null>(null);

  const [loggingInKey, setLoggingInKey] = useState<string | null>(null);
  const [isAddingCustomWeb, setIsAddingCustomWeb] = useState(false);
  const [customSiteName, setCustomSiteName] = useState('');
  const [customSiteUrl, setCustomSiteUrl] = useState('');
  const [webFeedback, setWebFeedback] = useState<{ ok: boolean; text: string } | null>(null);
  const [appVersion, setAppVersion] = useState('');
  const [checkingUpdate, setCheckingUpdate] = useState(false);
  const [updateResult, setUpdateResult] = useState<UpdateCheckResult | null>(initialUpdateResult);
  const [mirrorDraft, setMirrorDraft] = useState(config.preferences.customUpdateMirror || '');

  useEffect(() => {
    if (initialUpdateResult && !updateResult) {
      setUpdateResult(initialUpdateResult);
    }
  }, [initialUpdateResult, updateResult]);

  useEffect(() => {
    void window.workbenchAPI
      .getAppVersion()
      .then((v) => setAppVersion(v))
      .catch(() => {});
  }, []);

  const handleCheckUpdate = async (overrideMode?: UpdateNetworkMode) => {
    setCheckingUpdate(true);
    try {
      const mode = overrideMode || config.preferences.updateNetworkMode || 'auto';
      const res = await window.workbenchAPI.checkForUpdates({
        mode,
        customMirror: mirrorDraft.trim(),
      });
      setUpdateResult(res);
      onUpdateChecked?.(res);
      if (res.ok && res.hasUpdate && res.latestVersion) {
        onNotify?.(`发现新版本 v${res.latestVersion}${res.networkSummary ? `（${res.networkSummary}）` : ''}`);
      } else if (res.ok) {
        onNotify?.(`当前已是最新版本 v${res.currentVersion}`);
      }
    } finally {
      setCheckingUpdate(false);
    }
  };

  useEffect(() => {
    if (initialFocus === 'api') {
      setIsAddingModel(true);
      setEditingModelId(null);
      setDraft(createEmptyModelDraft());
      setFeedback(null);
      onConsumeFocus?.();
    } else if (initialFocus === 'web') {
      setWebFeedback({
        ok: true,
        text: '点击下方任意内置国内网页 AI 的「登录并添加」，完成扫码或账号登录后即可在主界面直接使用。',
      });
      onConsumeFocus?.();
    }
  }, [initialFocus, onConsumeFocus]);

  const showModelEditor = isAddingModel || Boolean(editingModelId);

  const startAddingModel = () => {
    setIsAddingModel(true);
    setEditingModelId(null);
    setDraft(createEmptyModelDraft());
    setFetchedModels([]);
    setFeedback(null);
  };

  const selectProfileToEdit = (profile: ModelProfile) => {
    setIsAddingModel(false);
    setEditingModelId(profile.id);
    setDraft({ ...profile });
    setFetchedModels([]);
    setFeedback(null);
  };

  const closeModelEditor = () => {
    setIsAddingModel(false);
    setEditingModelId(null);
    setFetchedModels([]);
    setFeedback(null);
  };

  const applyModelTemplate = (presetKey: string) => {
    const tpl = modelPresets.find((p) => p.key === presetKey);
    if (!tpl) return;
    setDraft((prev) => ({
      ...prev,
      name: tpl.name,
      provider: tpl.provider,
      baseUrl: tpl.baseUrl,
      model: tpl.defaultModel,
    }));
    setFetchedModels([]);
    setFeedback({ ok: true, text: tpl.hint });
  };

  const handleSaveProfile = async () => {
    if (!draft.name.trim() || !draft.baseUrl.trim()) {
      setFeedback({ ok: false, text: '配置名称和 Base URL 不能为空。' });
      return;
    }
    const cleaned: ModelProfile = {
      ...draft,
      name: draft.name.trim(),
      baseUrl: draft.baseUrl.trim(),
      model: draft.model.trim(),
      apiKey: draft.apiKey.trim(),
    };

    const ready = isModelProfileReady(cleaned);
    const hadReadyApi = config.modelProfiles.some(isModelProfileReady);
    const exists = config.modelProfiles.some((p) => p.id === cleaned.id);
    const nextProfiles = exists
      ? config.modelProfiles.map((p) => (p.id === cleaned.id ? cleaned : p))
      : [...config.modelProfiles, cleaned];

    await onSaveConfig({
      ...config,
      modelProfiles: nextProfiles,
      activeModelId: ready ? cleaned.id : config.activeModelId,
    });
    setIsAddingModel(false);
    setEditingModelId(cleaned.id);

    if (ready) {
      setFeedback({ ok: true, text: `已保存「${cleaned.name}」并在主界面启用。` });
      onNotify?.(`已启用 API 模型「${cleaned.name}」`);
      if (!hadReadyApi) {
        onProviderAdded?.('api');
      }
    } else {
      setFeedback({
        ok: false,
        text: `已保存「${cleaned.name}」草稿，但尚未填写 API Key，主界面暂不显示该模型。`,
      });
    }
  };

  const handleDeleteProfile = async (id: string) => {
    const nextProfiles = config.modelProfiles.filter((p) => p.id !== id);
    const firstReady = nextProfiles.find(isModelProfileReady);
    const nextActive =
      config.activeModelId === id ? (firstReady?.id || '') : config.activeModelId;
    await onSaveConfig({
      ...config,
      modelProfiles: nextProfiles,
      activeModelId: nextActive,
    });
    if (editingModelId === id) {
      closeModelEditor();
    }
    onNotify?.('已移除该 API 模型配置');
  };

  const handleFetchModels = async () => {
    if (!draft.baseUrl.trim()) {
      setFeedback({ ok: false, text: '请先填写 Base URL 再拉取模型列表。' });
      return;
    }
    setFetching(true);
    setFeedback(null);
    try {
      const res = await window.workbenchAPI.fetchModels(draft);
      if (res.ok) {
        setFetchedModels(res.models);
        if (!draft.model && res.models[0]) {
          setDraft((prev) => ({ ...prev, model: res.models[0] }));
        }
        setFeedback({ ok: true, text: `成功拉取 ${res.models.length} 个可用模型，点击下方标签即可选用。` });
      } else {
        setFeedback({ ok: false, text: res.error || '拉取模型列表失败。' });
      }
    } finally {
      setFetching(false);
    }
  };

  const handleTestConnection = async () => {
    if (!draft.baseUrl.trim()) {
      setFeedback({ ok: false, text: '请先填写 Base URL 和模型名称。' });
      return;
    }
    setTesting(true);
    setFeedback(null);
    try {
      const res = await window.workbenchAPI.testModelConnection(draft);
      if (res.ok) {
        setFeedback({
          ok: true,
          text: `连接成功！耗时 ${res.latencyMs}ms，模型返回：「${res.reply}」`,
        });
      } else {
        setFeedback({ ok: false, text: res.error || '连接测试失败。' });
      }
    } finally {
      setTesting(false);
    }
  };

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
      const hadReadyWeb = config.webAiSites.some(isWebAiSiteReady);
      let nextSites: WebAiSite[];
      let targetId: string;

      if (existing) {
        targetId = existing.id;
        nextSites = config.webAiSites.map((s) =>
          s.id === existing.id
            ? { ...s, enabled: true, accountBound: true, presetKey: tpl.key, builtin: true }
            : s
        );
      } else {
        targetId = `builtin_${tpl.key}`;
        const newSite: WebAiSite = {
          id: targetId,
          name: tpl.name,
          url: tpl.url,
          partition: tpl.partition,
          enabled: true,
          builtin: true,
          presetKey: tpl.key,
          accountBound: true,
        };
        nextSites = [...config.webAiSites, newSite];
      }

      await onSaveConfig({
        ...config,
        webAiSites: nextSites,
        activeWebSiteId: targetId,
      });

      const msg = existing
        ? `已更新「${tpl.name}」登录状态`
        : `已登录并添加「${tpl.name}」，现在可在主界面直接使用`;
      setWebFeedback({ ok: true, text: msg });
      onNotify?.(msg);

      if (!hadReadyWeb && !existing) {
        onProviderAdded?.('web');
      }
    } finally {
      setLoggingInKey(null);
    }
  };

  const handleReloginCustomSite = async (site: WebAiSite) => {
    setLoggingInKey(site.id);
    try {
      await window.workbenchAPI.openWebAiLoginWindow({
        name: site.name,
        url: site.url,
        partition: site.partition,
      });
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
    setWebFeedback({
      ok: true,
      text: `已打开「${name}」登录窗口，完成登录后关闭窗口即可添加到主界面。`,
    });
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
      await onSaveConfig({
        ...config,
        webAiSites: [...config.webAiSites, newSite],
        activeWebSiteId: newSite.id,
      });
      setCustomSiteName('');
      setCustomSiteUrl('');
      setIsAddingCustomWeb(false);
      setWebFeedback({ ok: true, text: `已添加自定义网页反代「${name}」。` });
      onNotify?.(`已添加「${name}」`);
      if (!hadReadyWeb) {
        onProviderAdded?.('web');
      }
    } finally {
      setLoggingInKey(null);
    }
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

  const visibleFetched = fetchedModels.filter((m) =>
    modelFilter ? m.toLowerCase().includes(modelFilter.toLowerCase()) : true
  );

  return (
    <div className="settings-panel">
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
          软件已内置以下国内常用网页 AI 反代通道。仅当你点击「登录并添加」绑定账号后，对应入口才会出现在主界面；未添加的不会在主界面显示。
        </div>

        {webFeedback && (
          <div
            className="webai-status-msg"
            style={
              webFeedback.ok
                ? undefined
                : { background: 'var(--danger-soft)', borderColor: 'var(--danger-border)', color: 'var(--danger)' }
            }
          >
            {webFeedback.text}
          </div>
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
                  <span className={`proxy-status-pill ${isBound ? 'ready' : ''}`}>
                    {isBound ? '已添加' : '未添加'}
                  </span>
                </div>
                <div className="proxy-card-hint">{tpl.hint}</div>
                <div className="proxy-card-actions">
                  {isBound && boundSite ? (
                    <>
                      <button
                        type="button"
                        className="mini-btn"
                        disabled={Boolean(loggingInKey)}
                        onClick={() => void handleLoginAndBindPreset(tpl)}
                      >
                        <LogIn size={12} />
                        <span>{isBusy ? '登录中...' : '重新登录'}</span>
                      </button>
                      <button
                        type="button"
                        className="mini-btn danger-outline"
                        disabled={Boolean(loggingInKey)}
                        onClick={() => void handleRemoveWebSite(boundSite)}
                      >
                        <Trash2 size={12} />
                        <span>移除账号</span>
                      </button>
                    </>
                  ) : (
                    <button
                      type="button"
                      className="mini-btn primary"
                      disabled={Boolean(loggingInKey)}
                      onClick={() => void handleLoginAndBindPreset(tpl)}
                    >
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
            <div style={{ fontSize: '11.5px', fontWeight: 600, color: 'var(--text-secondary)' }}>
              已添加的自定义网页反代
            </div>
            {customWebSites.map((site) => (
              <div key={site.id} className="site-card-row">
                <div style={{ display: 'flex', alignItems: 'center', gap: '7px', minWidth: 0 }}>
                  <Globe size={13} color="var(--accent)" style={{ flexShrink: 0 }} />
                  <div style={{ minWidth: 0 }}>
                    <div style={{ fontWeight: 600, fontSize: '12px' }}>{site.name}</div>
                    <div
                      style={{
                        color: 'var(--text-muted)',
                        fontSize: '11px',
                        overflow: 'hidden',
                        textOverflow: 'ellipsis',
                        whiteSpace: 'nowrap',
                        maxWidth: '210px',
                      }}
                    >
                      {site.url}
                    </div>
                  </div>
                </div>
                <div style={{ display: 'flex', gap: '5px', flexShrink: 0 }}>
                  <button
                    type="button"
                    className="mini-btn"
                    disabled={Boolean(loggingInKey)}
                    onClick={() => void handleReloginCustomSite(site)}
                  >
                    <LogIn size={12} />
                    <span>重登</span>
                  </button>
                  <button
                    type="button"
                    className="mini-btn danger-outline"
                    disabled={Boolean(loggingInKey)}
                    onClick={() => void handleRemoveWebSite(site)}
                  >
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
                <input
                  type="text"
                  className="text-input"
                  placeholder="例如：公司内网 AI / 自定义网页反代"
                  value={customSiteName}
                  onChange={(e) => setCustomSiteName(e.target.value)}
                />
              </label>
              <label className="field-label">
                <span>网址（http:// 或 https://）</span>
                <input
                  type="text"
                  className="text-input"
                  placeholder="https://..."
                  value={customSiteUrl}
                  onChange={(e) => setCustomSiteUrl(e.target.value)}
                />
              </label>
            </div>

            <div style={{ display: 'flex', justifyContent: 'flex-end' }}>
              <button
                type="button"
                className="mini-btn primary"
                disabled={Boolean(loggingInKey)}
                onClick={() => void handleAddCustomWebSite()}
              >
                <LogIn size={12} />
                <span>{loggingInKey === 'custom' ? '等待登录完成...' : '打开登录并添加'}</span>
              </button>
            </div>
          </div>
        )}
      </section>

      <section className="settings-section">
        <h3>
          <span style={{ display: 'inline-flex', alignItems: 'center', gap: '5px' }}>
            <KeyRound size={14} color="var(--accent)" />
            <span>API 模型管理（原生流式直连）</span>
          </span>
          <button type="button" className="mini-btn primary" onClick={startAddingModel}>
            <Plus size={12} />
            <span>添加 API 模型</span>
          </button>
        </h3>

        {config.modelProfiles.length === 0 && !showModelEditor ? (
          <div className="empty-state-box">
            <div>本机暂未添加任何 API 模型</div>
            <div style={{ fontSize: '11px', color: 'var(--text-muted)' }}>
              添加并填写 API Key（或本地 Ollama 地址）后，主界面顶部会自动出现「AI 操控」入口
            </div>
          </div>
        ) : (
          config.modelProfiles.length > 0 && (
            <div className="profile-list">
              {config.modelProfiles.map((p) => {
                const ready = isModelProfileReady(p);
                return (
                  <button
                    key={p.id}
                    type="button"
                    className={`profile-chip ${editingModelId === p.id ? 'active' : ''} ${!ready ? 'incomplete' : ''}`}
                    onClick={() => selectProfileToEdit(p)}
                    title={ready ? '已就绪，主界面可用' : '未填写 API Key，主界面暂不显示'}
                  >
                    <span>{p.name}</span>
                    {!ready && <span className="chip-warn-tag">未填 Key</span>}
                    {ready && config.activeModelId === p.id && <Check size={12} />}
                  </button>
                );
              })}
            </div>
          )
        )}

        {showModelEditor && (
          <div className="editor-card">
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '6px' }}>
              <span style={{ fontSize: '12px', fontWeight: 600 }}>
                {isAddingModel ? '添加新 API 模型' : `编辑模型：${draft.name}`}
              </span>
              <div style={{ display: 'flex', alignItems: 'center', gap: '5px' }}>
                <select
                  className="mini-btn"
                  value=""
                  onChange={(e) => {
                    if (e.target.value) applyModelTemplate(e.target.value);
                  }}
                >
                  <option value="">从常用模板填充（可选）...</option>
                  {modelPresets.map((p) => (
                    <option key={p.key} value={p.key}>
                      {p.name}
                    </option>
                  ))}
                </select>
                <button type="button" className="icon-btn" onClick={closeModelEditor} title="收起编辑面板">
                  <X size={13} />
                </button>
              </div>
            </div>

            <div className="form-grid">
              <label className="field-label">
                <span>配置名称</span>
                <input
                  type="text"
                  className="text-input"
                  placeholder="例如：我的 DeepSeek / 本地 Ollama / 公司中转"
                  value={draft.name}
                  onChange={(e) => setDraft({ ...draft, name: e.target.value })}
                />
              </label>

              <label className="field-label">
                <span>接口协议</span>
                <select
                  className="text-input"
                  value={draft.provider}
                  onChange={(e) =>
                    setDraft({ ...draft, provider: e.target.value as ModelProfile['provider'] })
                  }
                >
                  <option value="openai">OpenAI 兼容接口（通用）</option>
                  <option value="anthropic">Anthropic Claude 原生接口</option>
                </select>
              </label>

              <label className="field-label">
                <span>Base URL</span>
                <input
                  type="text"
                  className="text-input"
                  placeholder="https://api.example.com/v1"
                  value={draft.baseUrl}
                  onChange={(e) => setDraft({ ...draft, baseUrl: e.target.value })}
                />
              </label>

              <label className="field-label">
                <span>
                  API Key（系统加密存储；{isLocalEndpoint(draft.baseUrl) ? '本地地址可留空' : '必填，未填则不在主界面显示'}）
                </span>
                <div style={{ display: 'flex', gap: '5px' }}>
                  <input
                    type={showKey ? 'text' : 'password'}
                    className="text-input"
                    placeholder="sk-..."
                    value={draft.apiKey}
                    onChange={(e) => setDraft({ ...draft, apiKey: e.target.value })}
                  />
                  <button
                    type="button"
                    className="mini-btn"
                    style={{ height: '31px' }}
                    onClick={() => setShowKey((v) => !v)}
                  >
                    {showKey ? <EyeOff size={13} /> : <Eye size={13} />}
                  </button>
                </div>
              </label>

              <label className="field-label">
                <span>模型名称（手动填写或点击右侧自动拉取）</span>
                <div style={{ display: 'flex', gap: '5px' }}>
                  <input
                    type="text"
                    className="text-input"
                    placeholder="例如：deepseek-chat / gpt-4o / qwen2.5:7b"
                    value={draft.model}
                    onChange={(e) => setDraft({ ...draft, model: e.target.value })}
                  />
                  <button
                    type="button"
                    className="mini-btn"
                    style={{ height: '31px', whiteSpace: 'nowrap' }}
                    disabled={fetching}
                    onClick={handleFetchModels}
                  >
                    <RefreshCw size={12} />
                    <span>{fetching ? '拉取中...' : '拉取列表'}</span>
                  </button>
                </div>
              </label>

              {fetchedModels.length > 0 && (
                <div style={{ display: 'flex', flexDirection: 'column', gap: '4px' }}>
                  <input
                    type="text"
                    className="text-input"
                    placeholder="筛选拉取到的模型..."
                    value={modelFilter}
                    onChange={(e) => setModelFilter(e.target.value)}
                  />
                  <div className="fetched-models-box">
                    {visibleFetched.map((m) => (
                      <button
                        key={m}
                        type="button"
                        className={`model-tag ${draft.model === m ? 'selected' : ''}`}
                        onClick={() => setDraft({ ...draft, model: m })}
                      >
                        {m}
                      </button>
                    ))}
                  </div>
                </div>
              )}
            </div>

            {feedback && (
              <div
                className="webai-status-msg"
                style={
                  feedback.ok
                    ? undefined
                    : { background: 'var(--danger-soft)', borderColor: 'var(--danger-border)', color: 'var(--danger)' }
                }
              >
                {feedback.text}
              </div>
            )}

            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '6px' }}>
              <div style={{ display: 'flex', gap: '6px' }}>
                <button
                  type="button"
                  className="mini-btn"
                  disabled={testing}
                  onClick={handleTestConnection}
                >
                  <Zap size={12} />
                  <span>{testing ? '测试中...' : '测试连接'}</span>
                </button>
                {config.modelProfiles.some((p) => p.id === draft.id) && (
                  <button
                    type="button"
                    className="mini-btn danger-outline"
                    onClick={() => void handleDeleteProfile(draft.id)}
                  >
                    <Trash2 size={12} />
                    <span>删除</span>
                  </button>
                )}
              </div>

              <button type="button" className="mini-btn primary" onClick={handleSaveProfile}>
                <Check size={12} />
                <span>保存并启用</span>
              </button>
            </div>
          </div>
        )}
      </section>

      <section className="settings-section">
        <h3>工作台与操控偏好</h3>

        <div className="check-row">
          <span>默认操控范围</span>
          <div className="safety-toggle">
            <button
              type="button"
              className={`safety-opt ${(config.preferences.defaultScope || 'document') === 'document' ? 'active' : ''}`}
              onClick={() =>
                void onSaveConfig({
                  ...config,
                  preferences: { ...config.preferences, defaultScope: 'document' },
                })
              }
            >
              整个文档主体
            </button>
            <button
              type="button"
              className={`safety-opt ${config.preferences.defaultScope === 'selection' ? 'active' : ''}`}
              onClick={() =>
                void onSaveConfig({
                  ...config,
                  preferences: { ...config.preferences, defaultScope: 'selection' },
                })
              }
            >
              仅当前选区
            </button>
          </div>
        </div>

        <label className="check-row">
          <span>默认在写入 Office 前展示变更预览清单并手动确认</span>
          <input
            type="checkbox"
            checked={config.preferences.confirmBeforeApply}
            onChange={(e) =>
              void onSaveConfig({
                ...config,
                preferences: { ...config.preferences, confirmBeforeApply: e.target.checked },
              })
            }
          />
        </label>

        <label className="check-row">
          <span>自动贴边吸附并跟随当前活跃的 Office 窗口</span>
          <input
            type="checkbox"
            checked={config.preferences.autoDock}
            onChange={(e) =>
              void onSaveConfig({
                ...config,
                preferences: { ...config.preferences, autoDock: e.target.checked },
              })
            }
          />
        </label>

        <label className="check-row">
          <span>工作台窗口始终置顶在 Office 旁</span>
          <input
            type="checkbox"
            checked={config.preferences.alwaysOnTop}
            onChange={(e) =>
              void onSaveConfig({
                ...config,
                preferences: { ...config.preferences, alwaysOnTop: e.target.checked },
              })
            }
          />
        </label>

        <div className="check-row">
          <span>界面主题</span>
          <div className="safety-toggle">
            {([
              { value: 'system', label: '跟随系统' },
              { value: 'light', label: '浅色' },
              { value: 'dark', label: '深色' },
            ] as Array<{ value: ThemeMode; label: string }>).map((opt) => (
              <button
                key={opt.value}
                type="button"
                className={`safety-opt ${(config.preferences.themeMode || 'system') === opt.value ? 'active' : ''}`}
                onClick={() =>
                  void onSaveConfig({
                    ...config,
                    preferences: { ...config.preferences, themeMode: opt.value },
                  })
                }
              >
                {opt.label}
              </button>
            ))}
          </div>
        </div>

        <div className="check-row">
          <span>停靠方向</span>
          <div className="safety-toggle">
            <button
              type="button"
              className={`safety-opt ${(config.preferences.dockSide || 'right') === 'right' ? 'active' : ''}`}
              onClick={() => {
                void window.workbenchAPI.setDockSide('right');
                void onSaveConfig({
                  ...config,
                  preferences: { ...config.preferences, dockSide: 'right' },
                });
              }}
            >
              右侧停靠
            </button>
            <button
              type="button"
              className={`safety-opt ${config.preferences.dockSide === 'left' ? 'active' : ''}`}
              onClick={() => {
                void window.workbenchAPI.setDockSide('left');
                void onSaveConfig({
                  ...config,
                  preferences: { ...config.preferences, dockSide: 'left' },
                });
              }}
            >
              左侧停靠
            </button>
          </div>
        </div>

        <div className="check-row">
          <span>全局唤起 / 隐藏快捷键</span>
          <select
            className="mini-btn"
            value={config.preferences.globalShortcut || 'Alt+Shift+O'}
            onChange={(e) =>
              void onSaveConfig({
                ...config,
                preferences: { ...config.preferences, globalShortcut: e.target.value },
              })
            }
          >
            <option value="Alt+Shift+O">Alt + Shift + O</option>
            <option value="Alt+Space">Alt + Space</option>
            <option value="Ctrl+Shift+O">Ctrl + Shift + O</option>
            <option value="Alt+Q">Alt + Q</option>
          </select>
        </div>

        <label className="check-row">
          <span>关闭窗口时收进系统托盘（快捷键 {config.preferences.globalShortcut || 'Alt+Shift+O'} 唤起/隐藏）</span>
          <input
            type="checkbox"
            checked={config.preferences.minimizeToTray}
            onChange={(e) =>
              void onSaveConfig({
                ...config,
                preferences: { ...config.preferences, minimizeToTray: e.target.checked },
              })
            }
          />
        </label>

        <label className="check-row">
          <span>切换到网页 AI 时自动展宽界面，切回对话时恢复窄栏</span>
          <input
            type="checkbox"
            checked={config.preferences.autoWideOnWebAi}
            onChange={(e) =>
              void onSaveConfig({
                ...config,
                preferences: { ...config.preferences, autoWideOnWebAi: e.target.checked },
              })
            }
          />
        </label>
      </section>

      <section className="settings-section">
        <h3>
          <span>关于与版本更新</span>
          <button
            type="button"
            className="mini-btn"
            disabled={checkingUpdate}
            onClick={() => void handleCheckUpdate()}
          >
            <RefreshCw size={12} />
            <span>{checkingUpdate ? '检查中...' : '检查更新'}</span>
          </button>
        </h3>

        <div className="check-row" style={{ cursor: 'default' }}>
          <span>当前版本</span>
          <span style={{ fontFamily: 'var(--font-mono)', fontSize: '12px', color: 'var(--text-secondary)' }}>
            {appVersion ? `v${appVersion}` : '读取中...'}
          </span>
        </div>

        <div className="check-row">
          <span>更新网络模式</span>
          <div className="safety-toggle">
            {([
              { value: 'auto', label: '智能自动' },
              { value: 'mirror', label: '国内公益加速' },
              { value: 'direct', label: '仅直连' },
            ] as Array<{ value: UpdateNetworkMode; label: string }>).map((opt) => (
              <button
                key={opt.value}
                type="button"
                className={`safety-opt ${(config.preferences.updateNetworkMode || 'auto') === opt.value ? 'active' : ''}`}
                onClick={() => {
                  void onSaveConfig({
                    ...config,
                    preferences: { ...config.preferences, updateNetworkMode: opt.value },
                  });
                }}
              >
                {opt.label}
              </button>
            ))}
          </div>
        </div>

        <div className="settings-subhint">
          「智能自动」会先感知系统代理并快速探测 GitHub 直连；若国内网络直连较慢或超时，自动测速切换至可用的国内公益加速镜像（仅用于公开安装包，不携带任何账号或令牌）。
        </div>

        {(config.preferences.updateNetworkMode || 'auto') !== 'direct' && (
          <label className="field-label">
            <span>自定义加速镜像前缀（可选，留空则自动优选内置公益节点）</span>
            <div style={{ display: 'flex', gap: '5px' }}>
              <input
                type="text"
                className="text-input"
                placeholder="例如：https://gh-proxy.org/"
                value={mirrorDraft}
                onChange={(e) => setMirrorDraft(e.target.value)}
              />
              <button
                type="button"
                className="mini-btn"
                style={{ height: '31px', whiteSpace: 'nowrap' }}
                onClick={() => {
                  void onSaveConfig({
                    ...config,
                    preferences: { ...config.preferences, customUpdateMirror: mirrorDraft.trim() },
                  });
                  onNotify?.('已保存自定义更新镜像设置');
                }}
              >
                保存
              </button>
            </div>
          </label>
        )}

        <label className="check-row">
          <span>启动时自动静默检查新版本</span>
          <input
            type="checkbox"
            checked={config.preferences.autoCheckUpdate !== false}
            onChange={(e) =>
              void onSaveConfig({
                ...config,
                preferences: { ...config.preferences, autoCheckUpdate: e.target.checked },
              })
            }
          />
        </label>

        {updateResult && (
          <div className={`update-banner ${!updateResult.ok ? 'error' : ''}`}>
            <div style={{ display: 'flex', flexDirection: 'column', gap: '2px', flex: 1, minWidth: '180px' }}>
              <span style={{ fontWeight: 600 }}>
                {!updateResult.ok
                  ? updateResult.error || '检查更新失败'
                  : updateResult.hasUpdate && updateResult.latestVersion
                    ? `发现新版本 v${updateResult.latestVersion}（当前 v${updateResult.currentVersion}）`
                    : `当前已是最新版本 v${updateResult.currentVersion}`}
              </span>
              {updateResult.networkSummary && (
                <span className="update-meta-line">网络线路：{updateResult.networkSummary}</span>
              )}
            </div>

            {updateResult.ok && updateResult.hasUpdate && (updateResult.downloadUrl || updateResult.releaseUrl) && (
              <button
                type="button"
                className="mini-btn primary"
                onClick={() =>
                  void window.workbenchAPI.openExternalUrl(
                    updateResult.downloadUrl || updateResult.releaseUrl || ''
                  )
                }
              >
                <Download size={12} />
                <span>
                  {updateResult.usedMirror ? `通过${updateResult.usedMirror}下载` : '下载新版安装包'}
                </span>
              </button>
            )}

            {updateResult.ok && updateResult.hasUpdate && updateResult.downloadCandidates && updateResult.downloadCandidates.length > 1 && (
              <div className="update-mirrors-row">
                <span className="update-meta-line">备用线路：</span>
                {updateResult.downloadCandidates.map((opt) => (
                  <button
                    key={opt.url}
                    type="button"
                    className="update-mirror-pill"
                    onClick={() => void window.workbenchAPI.openExternalUrl(opt.url)}
                    title={`使用 ${opt.label} 下载安装包`}
                  >
                    {opt.label}
                    {opt.latencyMs > 0 ? ` (${(opt.latencyMs / 1000).toFixed(1)}s)` : ''}
                  </button>
                ))}
              </div>
            )}
          </div>
        )}
      </section>
    </div>
  );
}
