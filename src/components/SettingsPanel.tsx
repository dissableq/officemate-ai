import { useEffect, useState } from 'react';
import { Globe, KeyRound, RefreshCw, SlidersHorizontal } from 'lucide-react';
import type {
  ModelPresetTemplate,
  RegistrySnapshot,
  UpdateCheckResult,
  WebAiPresetTemplate,
  WorkbenchConfig,
} from '../types';
import { ModelProfileSettings } from './settings/ModelProfileSettings';
import { PreferencesSettings } from './settings/PreferencesSettings';
import { UpdateAndDiagnosticsSettings } from './settings/UpdateAndDiagnosticsSettings';
import { WebProxySettings } from './settings/WebProxySettings';

type SettingsSectionTab = 'web' | 'api' | 'prefs' | 'update';

interface SettingsPanelProps {
  config: WorkbenchConfig;
  modelPresets: ModelPresetTemplate[];
  webPresets: WebAiPresetTemplate[];
  initialFocus?: 'api' | 'web' | 'update' | null;
  initialUpdateResult?: UpdateCheckResult | null;
  onUpdateChecked?: (res: UpdateCheckResult) => void;
  onRegistryRefreshed?: (snap: RegistrySnapshot) => void;
  onConsumeFocus?: () => void;
  onSaveConfig: (next: WorkbenchConfig) => Promise<void>;
  onProviderAdded?: (kind: 'api' | 'web') => void;
  onNotify?: (msg: string) => void;
}

export function SettingsPanel({
  config,
  modelPresets,
  webPresets,
  initialFocus,
  initialUpdateResult = null,
  onUpdateChecked,
  onRegistryRefreshed,
  onConsumeFocus,
  onSaveConfig,
  onProviderAdded,
  onNotify,
}: SettingsPanelProps) {
  const [subTab, setSubTab] = useState<SettingsSectionTab>(initialFocus || 'web');
  const [autoOpenApiEditor, setAutoOpenApiEditor] = useState(initialFocus === 'api');
  const [webHint, setWebHint] = useState<{ ok: boolean; text: string } | null>(null);

  useEffect(() => {
    if (initialFocus === 'api') {
      setSubTab('api');
      setAutoOpenApiEditor(true);
      onConsumeFocus?.();
    } else if (initialFocus === 'web') {
      setSubTab('web');
      setWebHint({
        ok: true,
        text: '点击下方任意内置国内网页 AI 的「登录并添加」，完成扫码或账号登录后即可在主界面直接使用。',
      });
      onConsumeFocus?.();
    } else if (initialFocus === 'update') {
      setSubTab('update');
      onConsumeFocus?.();
    }
  }, [initialFocus, onConsumeFocus]);

  return (
    <div className="settings-panel">
      <div className="settings-subnav" role="tablist">
        <button type="button" className={`settings-subtab ${subTab === 'web' ? 'active' : ''}`} onClick={() => setSubTab('web')}>
          <Globe size={13} />
          <span>网页 AI</span>
        </button>
        <button type="button" className={`settings-subtab ${subTab === 'api' ? 'active' : ''}`} onClick={() => setSubTab('api')}>
          <KeyRound size={13} />
          <span>API 模型</span>
        </button>
        <button type="button" className={`settings-subtab ${subTab === 'prefs' ? 'active' : ''}`} onClick={() => setSubTab('prefs')}>
          <SlidersHorizontal size={13} />
          <span>工作台偏好</span>
        </button>
        <button type="button" className={`settings-subtab ${subTab === 'update' ? 'active' : ''}`} onClick={() => setSubTab('update')}>
          <RefreshCw size={13} />
          <span>更新与诊断</span>
        </button>
      </div>

      <div className="settings-scroll-body">
        {subTab === 'web' && (
          <WebProxySettings
            config={config}
            webPresets={webPresets}
            hintFeedback={webHint}
            onSaveConfig={onSaveConfig}
            onProviderAdded={() => onProviderAdded?.('web')}
            onNotify={onNotify}
          />
        )}

        {subTab === 'api' && (
          <ModelProfileSettings
            config={config}
            modelPresets={modelPresets}
            autoOpenEditor={autoOpenApiEditor}
            onSaveConfig={onSaveConfig}
            onProviderAdded={() => onProviderAdded?.('api')}
            onNotify={onNotify}
          />
        )}

        {subTab === 'prefs' && (
          <PreferencesSettings config={config} onSaveConfig={onSaveConfig} />
        )}

        {subTab === 'update' && (
          <UpdateAndDiagnosticsSettings
            config={config}
            initialUpdateResult={initialUpdateResult}
            onUpdateChecked={onUpdateChecked}
            onSaveConfig={onSaveConfig}
            onRegistryRefreshed={onRegistryRefreshed}
            onNotify={onNotify}
          />
        )}
      </div>
    </div>
  );
}
