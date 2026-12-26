import { useEffect, useState } from 'react';
import type { HotkeyStatus, ThemeMode, WorkbenchConfig } from '../../types';

interface PreferencesSettingsProps {
  config: WorkbenchConfig;
  onSaveConfig: (next: WorkbenchConfig) => Promise<void>;
}

export function PreferencesSettings({ config, onSaveConfig }: PreferencesSettingsProps) {
  const [hotkeyStatus, setHotkeyStatus] = useState<HotkeyStatus | null>(null);

  useEffect(() => {
    void window.workbenchAPI
      .getDiagnostics()
      .then((d) => setHotkeyStatus(d.hotkey))
      .catch(() => {});
  }, [config.preferences.globalShortcut]);

  return (
    <section className="settings-section">
      <h3>工作台与操控偏好</h3>

      <div className="check-row">
        <span>默认操控范围</span>
        <div className="safety-toggle">
          <button
            type="button"
            className={`safety-opt ${(config.preferences.defaultScope || 'document') === 'document' ? 'active' : ''}`}
            onClick={() => void onSaveConfig({ ...config, preferences: { ...config.preferences, defaultScope: 'document' } })}
          >
            整个文档主体
          </button>
          <button
            type="button"
            className={`safety-opt ${config.preferences.defaultScope === 'selection' ? 'active' : ''}`}
            onClick={() => void onSaveConfig({ ...config, preferences: { ...config.preferences, defaultScope: 'selection' } })}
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
          onChange={(e) => void onSaveConfig({ ...config, preferences: { ...config.preferences, confirmBeforeApply: e.target.checked } })}
        />
      </label>

      <label className="check-row">
        <span>自动贴边吸附并跟随当前活跃的 Office 窗口</span>
        <input
          type="checkbox"
          checked={config.preferences.autoDock}
          onChange={(e) => void onSaveConfig({ ...config, preferences: { ...config.preferences, autoDock: e.target.checked } })}
        />
      </label>

      <label className="check-row">
        <span>工作台窗口始终置顶在 Office 旁</span>
        <input
          type="checkbox"
          checked={config.preferences.alwaysOnTop}
          onChange={(e) => void onSaveConfig({ ...config, preferences: { ...config.preferences, alwaysOnTop: e.target.checked } })}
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
              onClick={() => void onSaveConfig({ ...config, preferences: { ...config.preferences, themeMode: opt.value } })}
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
            onClick={() => void window.workbenchAPI.setDockSide('right')}
          >
            右侧停靠
          </button>
          <button
            type="button"
            className={`safety-opt ${config.preferences.dockSide === 'left' ? 'active' : ''}`}
            onClick={() => void window.workbenchAPI.setDockSide('left')}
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
          onChange={(e) => void onSaveConfig({ ...config, preferences: { ...config.preferences, globalShortcut: e.target.value } })}
        >
          <option value="Alt+Shift+O">Alt + Shift + O</option>
          <option value="Alt+Space">Alt + Space</option>
          <option value="Ctrl+Shift+O">Ctrl + Shift + O</option>
          <option value="Alt+Q">Alt + Q</option>
        </select>
      </div>

      {hotkeyStatus && !hotkeyStatus.registered && hotkeyStatus.error && (
        <div className="webai-status-msg error">快捷键状态异常：{hotkeyStatus.error}</div>
      )}

      <label className="check-row">
        <span>关闭窗口时收进系统托盘</span>
        <input
          type="checkbox"
          checked={config.preferences.minimizeToTray}
          onChange={(e) => void onSaveConfig({ ...config, preferences: { ...config.preferences, minimizeToTray: e.target.checked } })}
        />
      </label>

      <label className="check-row">
        <span>切换到网页 AI 时自动展宽界面，切回对话时恢复窄栏</span>
        <input
          type="checkbox"
          checked={config.preferences.autoWideOnWebAi}
          onChange={(e) => void onSaveConfig({ ...config, preferences: { ...config.preferences, autoWideOnWebAi: e.target.checked } })}
        />
      </label>

      <label className="check-row">
        <span>紧凑显示文档栏（默认收起「免 AI 直出」条）</span>
        <input
          type="checkbox"
          checked={Boolean(config.preferences.compactContextBar)}
          onChange={(e) => void onSaveConfig({ ...config, preferences: { ...config.preferences, compactContextBar: e.target.checked } })}
        />
      </label>
    </section>
  );
}
