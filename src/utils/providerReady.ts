import type { ModelProfile, WebAiSite } from '../types';

export function isLocalEndpoint(baseUrl: string): boolean {
  const lower = (baseUrl || '').toLowerCase();
  return (
    lower.includes('127.0.0.1') ||
    lower.includes('localhost') ||
    lower.includes('[::1]')
  );
}

/**
 * Only models with a non-empty API Key (or local endpoints like Ollama)
 * are considered ready and shown on the main workspace.
 */
export function isModelProfileReady(profile: ModelProfile): boolean {
  if (!profile || !profile.baseUrl?.trim()) return false;
  if (isLocalEndpoint(profile.baseUrl)) return true;
  return Boolean(profile.apiKey && profile.apiKey.trim().length > 0);
}

/**
 * Only web AI proxy sites explicitly added & bound with an account via Settings
 * are shown on the main workspace.
 */
export function isWebAiSiteReady(site: WebAiSite): boolean {
  if (!site || !site.url?.trim()) return false;
  return site.enabled !== false && site.accountBound !== false;
}
