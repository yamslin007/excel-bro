import {savedFormatFailure} from './excelSavedFormatFailure';
/** Opt-in diagnostic build only. Observations are not save, identity or recovery evidence. */
export const FORMAT_PHASE_STORAGE = 'excel-bro:format-phase-trace:v1';
type Observation = { sequence: number; utc: string; phase: string; isDirty: boolean | null;
  status: 'observed' | 'unknown' | 'marker' };
type Trace = { version: 1; purpose: 'diagnostic-only-not-authorization'; run: string; page: string;
  planId: string | null; failure: ReturnType<typeof savedFormatFailure> | null; scope: string; observations: Observation[]; truncated: boolean;
  preflight?: { run: string; observations: Observation[]; truncated: boolean } };
const enabled = import.meta.env.VITE_EXCEL_FORMAT_PHASE_TRACE === 'true';
const page = enabled ? crypto.randomUUID() : '';
let active: { identity: string; trace: Trace } | undefined;
const identity = () => typeof Office === 'undefined' ? '' : Office.context?.document?.url ?? '';
const normalized = (value: string) => { try { return decodeURIComponent(value).replace(/^file:\/\/\//i, '').replace(/\\/g, '/').toLowerCase(); } catch { return ''; } };
export const formatCheckpointAvailable = () => enabled && Boolean(identity()) &&
  (!import.meta.env.VITE_EXCEL_FORMAT_PHASE_BOOK || normalized(identity()) === normalized(import.meta.env.VITE_EXCEL_FORMAT_PHASE_BOOK));
let deliveries: Promise<void> = Promise.resolve();
function deliver(observation: Observation) {
  const endpoint = import.meta.env.VITE_EXCEL_FORMAT_PHASE_COLLECTOR;
  if (!endpoint || !import.meta.env.VITE_EXCEL_FORMAT_PHASE_BOOK || !formatCheckpointAvailable()) return;
  // A fixed local acceptance collector; never send workbook paths, cells or plan text.
  if (endpoint !== 'http://127.0.0.1:8913/checkpoint') return;
  const book = normalized(identity());
  deliveries = deliveries.then(async () => {
    const digest = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(book));
    const workbookHash = [...new Uint8Array(digest)].map(x => x.toString(16).padStart(2, '0')).join('');
    await fetch(endpoint, {method:'POST',headers:{'Content-Type':'application/json'},
      body:JSON.stringify({page,run:active?.trace.run ?? preflight?.run,workbookHash,...observation}),
      signal:AbortSignal.timeout(5000),redirect:'error'});
  }).catch(() => { /* Missing collector evidence must remain unobserved. */ });
}
let preflight: { identity: string; run: string; observations: Observation[]; truncated: boolean } | undefined;
let checkpointInFlight: Promise<string | undefined> | undefined;
function persist() {
  if (!active) return;
  try { localStorage.setItem(FORMAT_PHASE_STORAGE, JSON.stringify(active.trace)); } catch { /* diagnostics cannot block a task */ }
}
function append(owner: NonNullable<typeof active>, phase: string, isDirty: boolean | null, status: Observation['status']) {
  if (active !== owner) return;
  if (owner.trace.observations.length >= 120) { owner.trace.truncated = true; persist(); return; }
  const observation = { sequence: owner.trace.observations.length + 1,
    utc: new Date().toISOString(), phase, isDirty, status };
  owner.trace.observations.push(observation);
  deliver(observation);
  persist();
}
export function beginFormatPhaseTrace() {
  if (!formatCheckpointAvailable()) return;
  active = { identity: identity(), trace: { version: 1, purpose: 'diagnostic-only-not-authorization',
    run: crypto.randomUUID(), page, planId: null, failure: null,
    scope: 'Office.js isDirty at named batch boundaries; not native Saved, all getters/setters or cause proof',
    observations: [], truncated: false } };
  if (preflight?.identity && preflight.identity === active.identity) {
    active.trace.preflight = { run: preflight.run,
      observations: preflight.observations.map(item => ({...item})), truncated: preflight.truncated };
  }
  persist();
}

/** Explicit copy-button checkpoint, including before any task. Does not save or start a request. */
export function copyFormatCheckpointReport(): Promise<string | undefined> {
  if (!formatCheckpointAvailable()) return Promise.resolve(undefined);
  if (checkpointInFlight) return checkpointInFlight;
  checkpointInFlight = captureCheckpoint().finally(() => { checkpointInFlight = undefined; });
  return checkpointInFlight;
}
async function captureCheckpoint(): Promise<string> {
  const book = identity();
  if (!preflight || preflight.identity !== book) {
    preflight = {identity: book, run: crypto.randomUUID(), observations: [], truncated: false};
  }
  const owner = preflight;
  let value: boolean | null = null, status: Observation['status'] = 'unknown';
  let phase = 'manual-copy-checkpoint';
  try {
    if (!book) phase += ':identity-unverified';
    else if (!Office.context.requirements.isSetSupported('ExcelApi', '1.9')) phase += ':unsupported';
    else await Excel.run(async context => {
      context.workbook.load('isDirty');
      await context.sync();
      if (identity() !== book) { phase += ':identity-changed'; return; }
      const observed = context.workbook.isDirty;
      if (typeof observed === 'boolean') { value = observed; status = 'observed'; }
    });
  } catch { phase += ':read-failed'; }
  if (identity() !== book) { value = null; status = 'unknown'; }
  if (owner.observations.length < 120) {
    const observation = {sequence: owner.observations.length + 1, utc: new Date().toISOString(), phase, isDirty: value, status};
    owner.observations.push(observation); deliver(observation); await deliveries;
  }
  else owner.truncated = true;
  // Never read persisted traces from another workbook/page, or export a switched-away request.
  return JSON.stringify({version: 1, purpose: 'diagnostic-only-not-authorization', page,
    scope: 'Explicit Office.js isDirty checkpoints; not save confirmation, native Saved or cause proof',
    checkpoint: {run: owner.run, observations: owner.observations, truncated: owner.truncated},
    request: book && identity() === book && active?.identity === book ? active.trace : null});
}
// Dedicated diagnostic HTML reuses its existing copy button. Normal builds install nothing.
if (enabled && typeof window !== 'undefined') {
  (window as Window & {excelBroCopyFormatCheckpoint?: typeof copyFormatCheckpointReport})
    .excelBroCopyFormatCheckpoint = copyFormatCheckpointReport;
}
export function formatPhaseMarker(phase: string, planId?: string) {
  if (!formatCheckpointAvailable() || !active) return;
  if (planId) active.trace.planId = planId;
  append(active, phase, null, 'marker');
}
/** Add one property read to an existing read batch; never sync, save or assign a host property. */
export function queueFormatPhase(context: Excel.RequestContext, phase: string): () => void {
  if (!formatCheckpointAvailable() || !active) return () => {};
  const owner = active;
  if (!owner.identity || identity() !== owner.identity) {
    append(owner, phase + ':identity-unverified', null, 'unknown');
    return () => {};
  }
  try {
    if (!Office.context.requirements.isSetSupported('ExcelApi', '1.9')) {
      append(owner, phase + ':unsupported', null, 'unknown');
      return () => {};
    }
    context.workbook.load('isDirty');
  } catch {
    append(owner, phase + ':load-unavailable', null, 'unknown');
    return () => {};
  }
  return () => {
    try {
      if (identity() !== owner.identity) { append(owner, phase + ':identity-changed', null, 'unknown'); return; }
      const value = context.workbook.isDirty;
      append(owner, phase, typeof value === 'boolean' ? value : null,
        typeof value === 'boolean' ? 'observed' : 'unknown');
    } catch { append(owner, phase + ':unavailable', null, 'unknown'); }
  };
}
/** Separate context for initial/prepare boundary so diagnostics do not flush business commands. */
export async function sampleFormatPhase(phase: string) {
  if (!formatCheckpointAvailable() || !active) return;
  const owner = active;
  try {
    await Excel.run(async context => {
      const record = queueFormatPhase(context, phase);
      await context.sync(); record();
    });
  } catch { append(owner, phase + ':read-failed', null, 'unknown'); }
  await deliveries;
}

export function recordFormatPhaseFailure(failure: unknown) {
  if (!enabled || !active) return;
  active.trace.failure = savedFormatFailure({detail: failure});
  persist();
}
