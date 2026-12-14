import { useState } from 'react';
import { Check, Eye, EyeOff, Plus, RefreshCw, Trash2, Zap } from 'lucide-react';
import type { ModelPresetTemplate, ModelProfile, WebAiSite, WorkbenchConfig } from '../types';

interface SettingsPanelProps {
  config: WorkbenchConfig;
  presets: ModelPresetTemplate[];
  onSaveConfig: (next: WorkbenchConfig) => Promise<void>;
}

export function SettingsPanel({ config, presets, onSaveConfig }: SettingsPanelProps) {
  const [editingId, setEditingId] = useState<string>(config.activeModelId || config.modelProfiles[0]?.id || '');
  const currentProfile =
    config.modelProfiles.find((p) => p.id === editingId) || config.modelProfiles[0];

  const [draft, setDraft] = useState<ModelProfile>(
    currentProfile || {
      id: `m_${Date.now()}`,
      name: '新建模型',
      provider: 'openai',
      baseUrl: 'https://api.deepseek.com/v1',
      apiKey: '',
      model: 'deepseek-chat',
      temperature: 0.2,
    }
  );

  const [showKey, setShowKey] = useState(false);
  const [fetchedModels, setFetchedModels] = useState<string[]>([]);
  const [modelFilter, setModelFilter] = useState('');
  const [fetching, setFetching] = useState(false);
  const [testing, setTesting] = useState(false);
  const [feedback, setFeedback] = useState<{ ok: boolean; text: string } | null>(null);

  const [customSiteName, setCustomSiteName] = useState('');
  const [customSiteUrl, setCustomSiteUrl] = useState('');

  const selectProfileToEdit = (profile: ModelProfile) => {
    setEditingId(profile.id);
    setDraft({ ...profile });
    setFetchedModels([]);
    setFeedback(null);
  };

  const applyPreset = (presetKey: string) => {
    const tpl = presets.find((p) => p.key === presetKey);
    if (!tpl) return;
    const newId = `m_${Date.now()}`;
    const nextProfile: ModelProfile = {
      id: newId,
      name: tpl.name,
      provider: tpl.provider,
      baseUrl: tpl.baseUrl,
      apiKey: '',
      model: tpl.defaultModel,
      temperature: 0.2,
    };
    setEditingId(newId);
    setDraft(nextProfile);
    setFetchedModels([]);
    setFeedback({ ok: true, text: tpl.hint });
  };

  const handleSaveProfile = async () => {
    if (!draft.name.trim() || !draft.baseUrl.trim()) {
      setFeedback({ ok: false, text: '配置名称和 Base URL 不能为空。' });
      return;
    }
    const exists = config.modelProfiles.some((p) => p.id === draft.id);
    const nextProfiles = exists
      ? config.modelProfiles.map((p) => (p.id === draft.id ? draft : p))
      : [...config.modelProfiles, draft];

    await onSaveConfig({
      ...config,
      modelProfiles: nextProfiles,
      activeModelId: draft.id,
    });
    setFeedback({ ok: true, text: `已保存「${draft.name}」并设为当前默认模型。` });
  };

  const handleDeleteProfile = async (id: string) => {
    if (config.modelProfiles.length <= 1) {
      setFeedback({ ok: false, text: '至少保留一个模型配置。' });
      return;
    }
    const nextProfiles = config.modelProfiles.filter((p) => p.id !== id);
    const nextActive = config.activeModelId === id ? nextProfiles[0].id : config.activeModelId;
    await onSaveConfig({
      ...config,
      modelProfiles: nextProfiles,
      activeModelId: nextActive,
    });
    selectProfileToEdit(nextProfiles[0]);
  };

  const handleFetchModels = async () => {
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

  const handleToggleWebSite = async (siteId: string) => {
    const enabledCount = config.webAiSites.filter((s) => s.enabled).length;
    const target = config.webAiSites.find((s) => s.id === siteId);
    if (target?.enabled && enabledCount <= 1) {
      setFeedback({ ok: false, text: '至少保留一个启用的网页 AI 站点。' });
      return;
    }
    const nextSites = config.webAiSites.map((s) =>
      s.id === siteId ? { ...s, enabled: !s.enabled } : s
    );
    const activeStillEnabled = nextSites.some((s) => s.id === config.activeWebSiteId && s.enabled);
    const firstEnabled = nextSites.find((s) => s.enabled);
    await onSaveConfig({
      ...config,
      webAiSites: nextSites,
      activeWebSiteId: activeStillEnabled ? config.activeWebSiteId : (firstEnabled?.id || siteId),
    });
  };

  const handleAddCustomWebSite = async () => {
    const name = customSiteName.trim();
    const url = customSiteUrl.trim();
    if (!name || !/^https?:\/\//i.test(url)) {
      setFeedback({ ok: false, text: '请输入站点名称和以 http:// 或 https:// 开头的有效网址。' });
      return;
    }
    const newSite: WebAiSite = {
      id: `custom_web_${Date.now()}`,
      name,
      url,
      partition: `persist:webai-custom-${Date.now()}`,
      enabled: true,
      builtin: false,
    };
    await onSaveConfig({
      ...config,
      webAiSites: [...config.webAiSites, newSite],
      activeWebSiteId: newSite.id,
    });
    setCustomSiteName('');
    setCustomSiteUrl('');
  };

  const handleRemoveCustomSite = async (id: string) => {
    const nextSites = config.webAiSites.filter((s) => s.id !== id);
    const firstEnabled = nextSites.find((s) => s.enabled);
    await onSaveConfig({
      ...config,
      webAiSites: nextSites,
      activeWebSiteId: config.activeWebSiteId === id ? (firstEnabled?.id || '') : config.activeWebSiteId,
    });
  };

  const visibleFetched = fetchedModels.filter((m) =>
    modelFilter ? m.toLowerCase().includes(modelFilter.toLowerCase()) : true
  );

  return (
    <div className="settings-panel">
      <section className="settings-section">
        <h3>
          <span>自定义 API 模型接入</span>
          <select
            className="mini-btn"
            value=""
            onChange={(e) => {
              if (e.target.value) applyPreset(e.target.value);
            }}
          >
            <option value="">+ 从厂商预设添加...</option>
            {presets.map((p) => (
              <option key={p.key} value={p.key}>
                {p.name}
              </option>
            ))}
          </select>
        </h3>

        <div className="profile-list">
          {config.modelProfiles.map((p) => (
            <button
              key={p.id}
              type="button"
              className={`profile-chip ${draft.id === p.id ? 'active' : ''}`}
              onClick={() => selectProfileToEdit(p)}
            >
              <span>{p.name}</span>
              {config.activeModelId === p.id && <Check size={12} />}
            </button>
          ))}
        </div>

        <div className="form-grid">
          <label className="field-label">
            <span>配置名称</span>
            <input
              type="text"
              className="text-input"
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
              <option value="openai">OpenAI 兼容（DeepSeek / 通义 / 智谱 / 豆包 / Kimi / Ollama 等）</option>
              <option value="anthropic">Anthropic Claude 原生协议</option>
            </select>
          </label>

          <label className="field-label">
            <span>Base URL</span>
            <input
              type="text"
              className="text-input"
              placeholder="https://api.deepseek.com/v1"
              value={draft.baseUrl}
              onChange={(e) => setDraft({ ...draft, baseUrl: e.target.value })}
            />
          </label>

          <label className="field-label">
            <span>API Key（使用 Windows 系统加密保护存储，Ollama 本地可留空）</span>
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
                style={{ height: '29px' }}
                onClick={() => setShowKey((v) => !v)}
              >
                {showKey ? <EyeOff size={13} /> : <Eye size={13} />}
              </button>
            </div>
          </label>

          <label className="field-label">
            <span>模型名称（可手动填，或点右侧自动拉取列表选择）</span>
            <div style={{ display: 'flex', gap: '5px' }}>
              <input
                type="text"
                className="text-input"
                placeholder="例如 deepseek-chat / qwen-plus / gpt-4o"
                value={draft.model}
                onChange={(e) => setDraft({ ...draft, model: e.target.value })}
              />
              <button
                type="button"
                className="mini-btn"
                style={{ height: '29px', whiteSpace: 'nowrap' }}
                disabled={fetching}
                onClick={handleFetchModels}
              >
                <RefreshCw size={12} />
                <span>{fetching ? '拉取中...' : '拉取模型列表'}</span>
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
                : { background: 'var(--danger-soft)', borderColor: '#fecaca', color: 'var(--danger)' }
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
                className="mini-btn"
                onClick={() => void handleDeleteProfile(draft.id)}
              >
                <Trash2 size={12} />
                <span>删除</span>
              </button>
            )}
          </div>

          <button type="button" className="mini-btn primary" onClick={handleSaveProfile}>
            <Check size={12} />
            <span>保存并设为默认</span>
          </button>
        </div>
      </section>

      <section className="settings-section">
        <h3>国内免费网页 AI 站点管理</h3>
        <div style={{ fontSize: '11.5px', color: 'var(--text-secondary)' }}>
          勾选想要在「免费网页 AI」标签页显示的网站，首次使用请在页面内正常登录，登录态会本地持久化保存。
        </div>

        <div>
          {config.webAiSites.map((site) => (
            <div key={site.id} className="check-row">
              <label style={{ display: 'inline-flex', alignItems: 'center', gap: '7px', cursor: 'pointer' }}>
                <input
                  type="checkbox"
                  checked={site.enabled}
                  onChange={() => void handleToggleWebSite(site.id)}
                />
                <span style={{ fontWeight: 500 }}>{site.name}</span>
                <span style={{ color: 'var(--text-muted)', fontSize: '11px' }}>{site.url}</span>
              </label>
              {!site.builtin && (
                <button
                  type="button"
                  className="mini-btn"
                  onClick={() => void handleRemoveCustomSite(site.id)}
                >
                  移除
                </button>
              )}
            </div>
          ))}
        </div>

        <div style={{ display: 'flex', gap: '6px', marginTop: '4px' }}>
          <input
            type="text"
            className="text-input"
            style={{ maxWidth: '120px' }}
            placeholder="站点名称"
            value={customSiteName}
            onChange={(e) => setCustomSiteName(e.target.value)}
          />
          <input
            type="text"
            className="text-input"
            placeholder="https://..."
            value={customSiteUrl}
            onChange={(e) => setCustomSiteUrl(e.target.value)}
          />
          <button
            type="button"
            className="mini-btn"
            style={{ height: '29px' }}
            onClick={handleAddCustomWebSite}
          >
            <Plus size={12} />
            <span>添加</span>
          </button>
        </div>
      </section>

      <section className="settings-section">
        <h3>工作台安全与窗口偏好</h3>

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

        <label className="check-row">
          <span>关闭窗口时收进系统托盘（快捷键 Alt+Shift+O 一键唤起/隐藏）</span>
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
          <span>切换到免费网页 AI 时自动展宽界面，切回对话时恢复窄栏</span>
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
    </div>
  );
}
