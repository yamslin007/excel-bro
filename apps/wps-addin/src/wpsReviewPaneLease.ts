import capabilities from '../../../config/capabilities.json';
import type { WpsApplication } from './wpsHost';

export const TASK_PANE_STORAGE_KEY = 'excel_bro_taskpane_id';
export const TASK_PANE_OWNER_TOKEN_KEY = 'excel_bro_taskpane_owner_token';
export const TASK_PANE_SESSION_TOKEN_KEY = 'excel-bro:wps-taskpane-owner-token';
export const TASK_PANE_BOOT_PARAM = 'ebPane';
export const REVIEW_PANE_LEASE_KEY = 'excel_bro_review_pane_width_v1';

export function captureOfficialTaskPaneToken(): string | null {
  try {
    const url = new URL(window.location.href);
    const boot = url.searchParams.get(TASK_PANE_BOOT_PARAM);
    if (boot && /^[0-9a-f-]{16,64}$/i.test(boot)) {
      sessionStorage.setItem(TASK_PANE_SESSION_TOKEN_KEY, boot);
      url.searchParams.delete(TASK_PANE_BOOT_PARAM);
      try {
        window.history.replaceState(null, '', `${url.pathname}${url.search}${url.hash}`);
      } catch { /* Non-browser test URLs may omit history replacement. */ }
      return boot;
    }
    return sessionStorage.getItem(TASK_PANE_SESSION_TOKEN_KEY);
  } catch {
    return null;
  }
}
type Lease = { paneId: string; owner: string; expiresAt: number };
export function readReviewPaneLease(app: WpsApplication, includeExpired = false): Lease | undefined {
  try {
    const raw = app.PluginStorage.getItem(REVIEW_PANE_LEASE_KEY);
    const value = typeof raw === 'string' ? JSON.parse(raw) : raw;
    if (value && typeof value.paneId === 'string' && typeof value.owner === 'string' &&
        Number.isFinite(value.expiresAt) && (includeExpired || value.expiresAt > Date.now())) return value;
  } catch { /* A broken marker cannot grant pane ownership. */ }
  return undefined;
}
export function refreshReviewPaneLease(app: WpsApplication, paneId: string, owner: string): void {
  const live = readReviewPaneLease(app);
  if (live && live.owner !== owner) throw new Error('Pane belongs to another review');
  // Only geometry ownership; never workbook identity, plan, formulas or cell data.
  app.PluginStorage.setItem(REVIEW_PANE_LEASE_KEY, JSON.stringify({
    paneId, owner, expiresAt: Date.now() + capabilities.wpsReviewPane.leaseTtlMs
  }));
  if (readReviewPaneLease(app)?.owner !== owner) throw new Error('Pane marker could not be saved');
}
