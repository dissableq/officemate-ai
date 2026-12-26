import { useState } from 'react';
import { Check, Copy, Eye, EyeOff, KeyRound, Plus, RefreshCw, Trash2, X, Zap } from 'lucide-react';
import type { ModelPresetTemplate, ModelProfile, WorkbenchConfig } from '../../types';
import { isLocalEndpoint, isModelProfileReady } from '../../utils/providerReady';

interface ModelProfileSettingsProps {
  config: WorkbenchConfig;
  modelPresets: ModelPresetTemplate[];
  autoOpenEditor?: boolean;
  onSaveConfig: (next: WorkbenchConfig) => Promise<void>;
  onProviderAdded?: () => void;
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
    maxTokens: 4096,
  };
}

export function ModelProfileSettings({
  config,
  modelPresets,
  autoOpenEditor = false,
  onSaveConfig,
  onProviderAdded,
  onNotify,
}: ModelProfileSettingsProps) {
  const [editingModelId, setEditingModelId] = useState<string | null>(null);
  const [isAddingModel, setIsAddingModel] = useState(autoOpenEditor);
  const [draft, setDraft] = useState<ModelProfile>(createEmptyModelDraft);
  const [showKey, setShowKey] = useState(false);
  const [fetchedModels, setFetchedModels] = useState<string[]>([]);
  const [modelFilter, setModelFilter] = useState('');
  const [fetching, setFetching] = useState(false);
  const [testing, setTesting] = useState(false);
  const [feedback, setFeedback] = useState<{ ok: boolean; text: string } | null>(null);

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

  const handleDuplicateDraft = () => {
    setIsAddingModel(true);
    setEditingModelId(null);
    setDraft((prev) => ({ ...prev, id: `m_${Date.now()}`, name: `${prev.name || '模型'} 副本` }));
    setFeedback({ ok: true, text: '已复制当前配置为新草稿，修改后点击「保存并启用」。' });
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
      temperature: typeof draft.temperature === 'number' && Number.isFinite(draft.temperature)
        ? Math.max(0, Math.min(2, draft.temperature))
        : 0.2,
      maxTokens: typeof draft.maxTokens === 'number' && draft.maxTokens >= 64
        ? Math.round(draft.maxTokens)
        : undefined,
    };

    const ready = isModelProfileReady(cleaned);
    const hadReadyApi = config.modelProfiles.some(isModelProfileReady);
    const exists = config.modelProfiles.some((p) => p.id === cleaned.id);
    const nextProfiles = exists
      ? config.modelProfiles.map((p) => (p.id === cleaned.id ? cleaned : p))
      : [...config.modelProfiles, cleaned];

    await onSaveConfig({ ...config, modelProfiles: nextProfiles, activeModelId: ready ? cleaned.id : config.activeModelId });
    setIsAddingModel(false);
    setEditingModelId(cleaned.id);
    if (ready) {
      setFeedback({ ok: true, text: `已保存「${cleaned.name}」并在主界面启用。` });
      onNotify?.(`已启用 API 模型「${cleaned.name}」`);
      if (!hadReadyApi) onProviderAdded?.();
    } else {
      setFeedback({ ok: false, text: `已保存「${cleaned.name}」草稿，但尚未填写 API Key，主界面暂不显示该模型。` });
    }
  };

  const handleDeleteProfile = async (id: string) => {
    const nextProfiles = config.modelProfiles.filter((p) => p.id !== id);
    const firstReady = nextProfiles.find(isModelProfileReady);
    await onSaveConfig({
      ...config,
      modelProfiles: nextProfiles,
      activeModelId: config.activeModelId === id ? (firstReady?.id || '') : config.activeModelId,
    });
    if (editingModelId === id) closeModelEditor();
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
        if (!draft.model && res.models[0]) setDraft((prev) => ({ ...prev, model: res.models[0] }));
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
        setFeedback({ ok: true, text: `连接成功！耗时 ${res.latencyMs}ms，模型返回：「${res.reply}」` });
      } else {
        setFeedback({ ok: false, text: res.error || '连接测试失败。' });
      }
    } finally {
      setTesting(false);
    }
  };

  const visibleFetched = fetchedModels.filter((m) =>
    modelFilter ? m.toLowerCase().includes(modelFilter.toLowerCase()) : true
  );

  return (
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
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '6px', flexWrap: 'wrap' }}>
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
                <option value="">从常用模板填充...</option>
                {modelPresets.map((p) => (
                  <option key={p.key} value={p.key}>{p.name}</option>
                ))}
              </select>
              {!isAddingModel && (
                <button type="button" className="icon-btn" onClick={handleDuplicateDraft} title="复制为新配置">
                  <Copy size={13} />
                </button>
              )}
              <button type="button" className="icon-btn" onClick={closeModelEditor} title="收起编辑面板">
                <X size={13} />
              </button>
            </div>
          </div>

          <div className="form-grid">
            <label className="field-label">
              <span>配置名称</span>
              <input type="text" className="text-input" placeholder="例如：我的 DeepSeek / 本地 Ollama" value={draft.name} onChange={(e) => setDraft({ ...draft, name: e.target.value })} />
            </label>
            <label className="field-label">
              <span>接口协议</span>
              <select className="text-input" value={draft.provider} onChange={(e) => setDraft({ ...draft, provider: e.target.value as ModelProfile['provider'] })}>
                <option value="openai">OpenAI 兼容接口（通用）</option>
                <option value="anthropic">Anthropic Claude 原生接口</option>
              </select>
            </label>
            <label className="field-label">
              <span>Base URL</span>
              <input type="text" className="text-input" placeholder="https://api.example.com/v1" value={draft.baseUrl} onChange={(e) => setDraft({ ...draft, baseUrl: e.target.value })} />
            </label>
            <label className="field-label">
              <span>API Key（系统加密存储；{isLocalEndpoint(draft.baseUrl) ? '本地地址可留空' : '必填'}）</span>
              <div style={{ display: 'flex', gap: '5px' }}>
                <input type={showKey ? 'text' : 'password'} className="text-input" placeholder="sk-..." value={draft.apiKey} onChange={(e) => setDraft({ ...draft, apiKey: e.target.value })} />
                <button type="button" className="mini-btn" style={{ height: '31px' }} onClick={() => setShowKey((v) => !v)}>
                  {showKey ? <EyeOff size={13} /> : <Eye size={13} />}
                </button>
              </div>
            </label>
            <label className="field-label">
              <span>模型名称</span>
              <div style={{ display: 'flex', gap: '5px' }}>
                <input type="text" className="text-input" placeholder="例如：deepseek-chat / gpt-4o / qwen2.5:7b" value={draft.model} onChange={(e) => setDraft({ ...draft, model: e.target.value })} />
                <button type="button" className="mini-btn" style={{ height: '31px' }} disabled={fetching} onClick={handleFetchModels}>
                  <RefreshCw size={12} />
                  <span>{fetching ? '拉取中...' : '拉取列表'}</span>
                </button>
              </div>
            </label>

            <div className="form-grid-2">
              <label className="field-label">
                <span>温度 (Temperature: {draft.temperature ?? 0.2})</span>
                <input
                  type="number"
                  step="0.1"
                  min="0"
                  max="2"
                  className="text-input"
                  value={draft.temperature ?? 0.2}
                  onChange={(e) => setDraft({ ...draft, temperature: Number(e.target.value) })}
                />
              </label>
              <label className="field-label">
                <span>最大输出 Token（可选）</span>
                <input
                  type="number"
                  step="256"
                  min="256"
                  max="65536"
                  className="text-input"
                  placeholder="默认自动"
                  value={draft.maxTokens ?? ''}
                  onChange={(e) => setDraft({ ...draft, maxTokens: e.target.value ? Number(e.target.value) : undefined })}
                />
              </label>
            </div>

            {fetchedModels.length > 0 && (
              <div style={{ display: 'flex', flexDirection: 'column', gap: '4px' }}>
                <input type="text" className="text-input" placeholder="筛选拉取到的模型..." value={modelFilter} onChange={(e) => setModelFilter(e.target.value)} />
                <div className="fetched-models-box">
                  {visibleFetched.map((m) => (
                    <button key={m} type="button" className={`model-tag ${draft.model === m ? 'selected' : ''}`} onClick={() => setDraft({ ...draft, model: m })}>
                      {m}
                    </button>
                  ))}
                </div>
              </div>
            )}
          </div>

          {feedback && <div className={`webai-status-msg ${feedback.ok ? '' : 'error'}`}>{feedback.text}</div>}

          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '6px' }}>
            <div style={{ display: 'flex', gap: '6px' }}>
              <button type="button" className="mini-btn" disabled={testing} onClick={handleTestConnection}>
                <Zap size={12} />
                <span>{testing ? '测试中...' : '测试连接'}</span>
              </button>
              {config.modelProfiles.some((p) => p.id === draft.id) && (
                <button type="button" className="mini-btn danger-outline" onClick={() => void handleDeleteProfile(draft.id)}>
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
  );
}
