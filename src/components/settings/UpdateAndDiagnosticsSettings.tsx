import { useEffect, useState } from 'react';
import { Copy, Download, FolderOpen, RefreshCw, ShieldCheck, Upload, X } from 'lucide-react';
import type {
  DiagnosticsInfo,
  RegistrySnapshot,
  UpdateCheckResult,
  UpdateDownloadProgress,
  UpdateNetworkMode,
  WorkbenchConfig,
} from '../../types';

interface UpdateAndDiagnosticsSettingsProps {
  config: WorkbenchConfig;
  initialUpdateResult?: UpdateCheckResult | null;
  onUpdateChecked?: (res: UpdateCheckResult) => void;
  onSaveConfig: (next: WorkbenchConfig) => Promise<void>;
  onRegistryRefreshed?: (snap: RegistrySnapshot) => void;
  onNotify?: (msg: string) => void;
}

function formatBytes(bytes: number): string {
  if (!bytes || bytes <= 0) return '0 B';
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

export function UpdateAndDiagnosticsSettings({
  config,
  initialUpdateResult = null,
  onUpdateChecked,
  onSaveConfig,
  onRegistryRefreshed,
  onNotify,
}: UpdateAndDiagnosticsSettingsProps) {
  const [appVersion, setAppVersion] = useState('');
  const [checkingUpdate, setCheckingUpdate] = useState(false);
  const [updateResult, setUpdateResult] = useState<UpdateCheckResult | null>(initialUpdateResult);
  const [mirrorDraft, setMirrorDraft] = useState(config.preferences.customUpdateMirror || '');
  const [downloadProgress, setDownloadProgress] = useState<UpdateDownloadProgress | null>(null);
  const [downloadId, setDownloadId] = useState<string | null>(null);
  const [refreshingRegistry, setRefreshingRegistry] = useState(false);
  const [diagnostics, setDiagnostics] = useState<DiagnosticsInfo | null>(null);
  const [importText, setImportText] = useState('');
  const [showImportBox, setShowImportBox] = useState(false);

  const loadDiagnostics = () => {
    void window.workbenchAPI
      .getDiagnostics()
      .then((d) => setDiagnostics(d))
      .catch(() => {});
  };

  useEffect(() => {
    void window.workbenchAPI.getAppVersion().then(setAppVersion).catch(() => {});
    loadDiagnostics();
    const unsub = window.workbenchAPI.onUpdateDownloadProgress((prog) => {
      setDownloadProgress(prog);
      if (prog.status === 'ready' || prog.status === 'error' || prog.status === 'cancelled') {
        setDownloadId(null);
      }
    });
    return unsub;
  }, []);

  useEffect(() => {
    if (initialUpdateResult && !updateResult) setUpdateResult(initialUpdateResult);
  }, [initialUpdateResult, updateResult]);

  const handleCheckUpdate = async (overrideMode?: UpdateNetworkMode) => {
    setCheckingUpdate(true);
    try {
      const mode = overrideMode || config.preferences.updateNetworkMode || 'auto';
      const res = await window.workbenchAPI.checkForUpdates({ mode, customMirror: mirrorDraft.trim() });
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

  const handleStartInAppDownload = async () => {
    if (!updateResult?.ok || !updateResult.hasUpdate) return;
    const id = `dl_${Date.now()}`;
    setDownloadId(id);
    const res = await window.workbenchAPI.startUpdateDownload({
      downloadId: id,
      candidates: updateResult.downloadCandidates || [],
      fallbackUrl: updateResult.downloadUrl,
      fileName: updateResult.fileName,
      expectedSha256: updateResult.sha256,
      expectedSize: updateResult.fileSize,
    });
    if (!res.ok && res.error !== '已取消下载') {
      onNotify?.(`下载失败：${res.error}`);
    } else if (res.ok) {
      onNotify?.(res.sha256Verified ? '新版安装包下载并校验 SHA256 成功！' : '新版安装包下载完成，点击安装即可升级。');
    }
  };

  const handleRefreshRegistry = async () => {
    setRefreshingRegistry(true);
    try {
      const snap = await window.workbenchAPI.refreshRegistry({
        mode: config.preferences.updateNetworkMode || 'auto',
        customMirror: mirrorDraft.trim(),
      });
      onRegistryRefreshed?.(snap);
      loadDiagnostics();
      onNotify?.(
        snap.lastError
          ? `热配置更新失败：${snap.lastError}`
          : `已同步最新配置清单（更新于 ${snap.registry.updatedAt}，共 ${snap.registry.releaseMirrors.length} 个加速节点）`
      );
    } finally {
      setRefreshingRegistry(false);
    }
  };

  const handleExportConfig = async () => {
    const res = await window.workbenchAPI.exportConfigJson(false);
    if (!res.ok || !res.json) {
      onNotify?.(res.error || '导出配置失败');
      return;
    }
    await window.workbenchAPI.writeClipboardText(res.json);
    const blob = new Blob([res.json], { type: 'application/json;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `officemate-config-${new Date().toISOString().slice(0, 10)}.json`;
    a.click();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    onNotify?.('已导出脱敏配置 JSON（不含 API Key）并同步复制剪贴板');
  };

  const handleImportConfig = async () => {
    if (!importText.trim()) return;
    const res = await window.workbenchAPI.importConfigJson(importText);
    if (res.ok && res.config) {
      setShowImportBox(false);
      setImportText('');
      onNotify?.('配置导入成功！已有模型密钥已保留。');
      loadDiagnostics();
    } else {
      onNotify?.(res.error || '导入配置失败');
    }
  };

  return (
    <>
      <section className="settings-section">
        <h3>
          <span>应用更新与热配置</span>
          <div style={{ display: 'flex', gap: '5px' }}>
            <button type="button" className="mini-btn" disabled={refreshingRegistry} onClick={() => void handleRefreshRegistry()}>
              <RefreshCw size={12} />
              <span>{refreshingRegistry ? '同步中...' : '更新热配置'}</span>
            </button>
            <button type="button" className="mini-btn primary" disabled={checkingUpdate} onClick={() => void handleCheckUpdate()}>
              <RefreshCw size={12} />
              <span>{checkingUpdate ? '检查中...' : '检查更新'}</span>
            </button>
          </div>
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
                onClick={() => void onSaveConfig({ ...config, preferences: { ...config.preferences, updateNetworkMode: opt.value } })}
              >
                {opt.label}
              </button>
            ))}
          </div>
        </div>

        {(config.preferences.updateNetworkMode || 'auto') !== 'direct' && (
          <label className="field-label">
            <span>自定义加速镜像前缀（可选）</span>
            <div style={{ display: 'flex', gap: '5px' }}>
              <input type="text" className="text-input" placeholder="例如：https://gh-proxy.org/" value={mirrorDraft} onChange={(e) => setMirrorDraft(e.target.value)} />
              <button
                type="button"
                className="mini-btn"
                style={{ height: '31px' }}
                onClick={() => {
                  void onSaveConfig({ ...config, preferences: { ...config.preferences, customUpdateMirror: mirrorDraft.trim() } });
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
            onChange={(e) => void onSaveConfig({ ...config, preferences: { ...config.preferences, autoCheckUpdate: e.target.checked } })}
          />
        </label>

        {updateResult && (
          <div className={`update-banner ${!updateResult.ok ? 'error' : ''}`}>
            <div style={{ display: 'flex', flexDirection: 'column', gap: '2px', flex: 1, minWidth: '170px' }}>
              <span style={{ fontWeight: 600 }}>
                {!updateResult.ok
                  ? updateResult.error || '检查更新失败'
                  : updateResult.hasUpdate && updateResult.latestVersion
                    ? `发现新版本 v${updateResult.latestVersion}（当前 v${updateResult.currentVersion}）`
                    : `当前已是最新版本 v${updateResult.currentVersion}`}
              </span>
              {updateResult.networkSummary && <span className="update-meta-line">线路：{updateResult.networkSummary}</span>}
              {updateResult.sha256 && (
                <span className="update-meta-line" style={{ fontFamily: 'var(--font-mono)' }}>
                  SHA256: {updateResult.sha256.slice(0, 16)}…
                </span>
              )}
            </div>

            {updateResult.ok && updateResult.hasUpdate && !downloadId && downloadProgress?.status !== 'ready' && (
              <div style={{ display: 'flex', gap: '5px', flexWrap: 'wrap' }}>
                <button type="button" className="mini-btn primary" onClick={() => void handleStartInAppDownload()}>
                  <Download size={12} />
                  <span>应用内下载并校验</span>
                </button>
                <button
                  type="button"
                  className="mini-btn"
                  onClick={() => void window.workbenchAPI.openExternalUrl(updateResult.downloadUrl || updateResult.releaseUrl || '')}
                >
                  浏览器下载
                </button>
              </div>
            )}

            {updateResult.releaseNotes && updateResult.hasUpdate && (
              <div className="update-notes-box">{updateResult.releaseNotes}</div>
            )}

            {downloadProgress && downloadProgress.status !== 'cancelled' && (
              <div className="download-progress-wrap">
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', fontSize: '11px', color: 'var(--text-secondary)' }}>
                  <span>
                    {downloadProgress.status === 'ready' && (
                      <strong style={{ color: 'var(--success)', display: 'inline-flex', alignItems: 'center', gap: '4px' }}>
                        <ShieldCheck size={12} />
                        {downloadProgress.sha256Verified ? 'SHA256 校验通过，就绪安装' : '下载完成，就绪安装'}
                      </strong>
                    )}
                    {downloadProgress.status === 'verifying' && '正在校验安装包完整性...'}
                    {downloadProgress.status === 'downloading' &&
                      `${downloadProgress.activeMirror || '下载中'} · ${downloadProgress.percent}% (${formatBytes(downloadProgress.receivedBytes)}/${formatBytes(downloadProgress.totalBytes)}) · ${formatBytes(downloadProgress.bytesPerSec)}/s`}
                    {downloadProgress.status === 'starting' && `正在连接 ${downloadProgress.activeMirror || '镜像节点'}...`}
                    {downloadProgress.status === 'error' && `下载失败：${downloadProgress.error}`}
                  </span>
                  {downloadId && (
                    <button type="button" className="mini-btn" onClick={() => void window.workbenchAPI.cancelUpdateDownload(downloadId)}>
                      <X size={11} />
                      <span>取消</span>
                    </button>
                  )}
                  {downloadProgress.status === 'ready' && downloadProgress.filePath && (
                    <button
                      type="button"
                      className="mini-btn primary"
                      onClick={() => void window.workbenchAPI.installDownloadedUpdate(downloadProgress.filePath || '')}
                    >
                      立即安装并重启
                    </button>
                  )}
                </div>
                {(downloadProgress.status === 'downloading' || downloadProgress.status === 'verifying' || downloadProgress.status === 'ready') && (
                  <div className="download-progress-track">
                    <div className="download-progress-fill" style={{ width: `${downloadProgress.percent}%` }} />
                  </div>
                )}
              </div>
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

      <section className="settings-section">
        <h3>
          <span>配置备份与迁移</span>
          <div style={{ display: 'flex', gap: '5px' }}>
            <button type="button" className="mini-btn" onClick={() => void handleExportConfig()}>
              <Download size={12} />
              <span>导出脱敏配置</span>
            </button>
            <button type="button" className="mini-btn" onClick={() => setShowImportBox((v) => !v)}>
              <Upload size={12} />
              <span>导入配置</span>
            </button>
          </div>
        </h3>

        {showImportBox && (
          <div className="editor-card">
            <textarea
              className="composer-textarea"
              placeholder="在此粘贴之前导出的 officemate-config JSON 内容..."
              value={importText}
              onChange={(e) => setImportText(e.target.value)}
            />
            <div style={{ display: 'flex', justifyContent: 'flex-end', gap: '6px' }}>
              <button type="button" className="mini-btn" onClick={() => setShowImportBox(false)}>取消</button>
              <button type="button" className="mini-btn primary" onClick={() => void handleImportConfig()}>确认导入</button>
            </div>
          </div>
        )}
      </section>

      <section className="settings-section">
        <h3>
          <span>系统诊断与运行日志</span>
          <div style={{ display: 'flex', gap: '5px' }}>
            <button type="button" className="mini-btn" onClick={loadDiagnostics}>
              <RefreshCw size={12} />
              <span>刷新</span>
            </button>
            <button type="button" className="mini-btn" onClick={() => void window.workbenchAPI.openDataDir('logs')}>
              <FolderOpen size={12} />
              <span>日志目录</span>
            </button>
            {diagnostics && (
              <button
                type="button"
                className="mini-btn"
                onClick={() => {
                  void window.workbenchAPI.writeClipboardText(JSON.stringify(diagnostics, null, 2));
                  onNotify?.('已复制诊断报告到剪贴板');
                }}
              >
                <Copy size={12} />
                <span>复制诊断</span>
              </button>
            )}
          </div>
        </h3>

        {diagnostics && (
          <>
            <div className="diag-grid">
              <div className="diag-item">
                <span className="diag-label">Office 桥接引擎</span>
                <span className="diag-val" style={{ color: diagnostics.bridge.running ? 'var(--success)' : 'var(--danger)' }}>
                  {diagnostics.bridge.running ? `运行中 (:${diagnostics.bridge.port})` : '未启动'}
                </span>
              </div>
              <div className="diag-item">
                <span className="diag-label">全局快捷键</span>
                <span className="diag-val" style={{ color: diagnostics.hotkey.registered ? 'var(--success)' : 'var(--warn)' }}>
                  {diagnostics.hotkey.registered ? diagnostics.hotkey.shortcut : '未注册/冲突'}
                </span>
              </div>
              <div className="diag-item">
                <span className="diag-label">热配置清单</span>
                <span className="diag-val">
                  {diagnostics.registry.source} · {diagnostics.registry.updatedAt}
                </span>
              </div>
              <div className="diag-item">
                <span className="diag-label">运行环境</span>
                <span className="diag-val">
                  Electron {diagnostics.electronVersion} / {diagnostics.arch}
                </span>
              </div>
            </div>

            {diagnostics.recentLogs.length > 0 && (
              <pre className="diag-logs-pre">{diagnostics.recentLogs.slice(-25).join('\n')}</pre>
            )}
          </>
        )}
      </section>
    </>
  );
}
