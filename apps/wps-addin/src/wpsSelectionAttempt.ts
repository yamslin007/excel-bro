/** DEV only. Immutable event keys prevent stale panes overwriting another attempt.
 * Callback receipt is observation, never a persistent identity or authorization lease. */
import {WPS_SELECTION_PROBE_VERSION, probeWpsSelection, type WpsSelectionExpectation, type WpsSelectionReport} from "./wpsSelectionProbe";
import {WPS_EVENT_NAMES, type WpsProbeApiEvents} from "./wpsReadonlyEventProbe";
import {revokeWpsReadonlySelection} from './wpsReadonlySelection';
import type {WpsApplication} from "./wpsHost";

export const SELECTION_ATTEMPT_STORAGE = "excel-bro-dev-selection-attempt-v1:";
type Store = Pick<Storage, "getItem" | "setItem" | "key" | "length">;
type Kind = "started" | "listener-returned" | "listener-unavailable" | "inputbox-returned" | "before-value-read" |
  "getter-attempt" | "getter-success" | "invalidated" | "completed" | "page-open" | "listener-stop";
export type SelectionAttemptEvent = {
  version: 1; probeVersion: string; run: string; page: string; request: string; attempt: string; sequence: number; utc: string;
  kind: Kind; reason?: string; workbook?: string; sheet?: string; address?: string;
  expectedShape?: {rows: number; columns: number}; report?: WpsSelectionReport;
  valueAttempts?: number; valueSuccesses?: number;
};
const kinds = new Set<Kind>(["started", "listener-returned", "listener-unavailable", "inputbox-returned", "before-value-read",
  "getter-attempt", "getter-success", "invalidated", "completed", "page-open", "listener-stop"]);
let sequence = 0;
export function selectionDiagnosticId(): string {
  try { const id = globalThis.crypto?.randomUUID?.(); if (id) return id; } catch { /* old WebView */ }
  return `sel-${Date.now()}-${++sequence}-${Math.floor(Math.random()*0x100000000).toString(16)}`;
}
export function selectionAttemptEvents(storage?: Store): SelectionAttemptEvent[] {
  if (!storage) return [];
  const entries: SelectionAttemptEvent[] = [];
  // All pages append unique keys. No shared read/modify/write index or active-read state is restored.
  for (let i = 0; i < storage.length; i++) {
    const key = storage.key(i);
    if (!key?.startsWith(SELECTION_ATTEMPT_STORAGE)) continue;
    const raw = storage.getItem(key);
    if (!raw) continue;
    try {
      const e = JSON.parse(raw) as SelectionAttemptEvent;
      if (e.version === 1 && kinds.has(e.kind) && typeof e.attempt === "string" && typeof e.page === "string" &&
          typeof e.run === "string" && typeof e.request === "string" && Number.isInteger(e.sequence) && typeof e.utc === "string") entries.push(e);
    } catch { /* Corrupt evidence is omitted; without a complete chain assessment stays unknown. */ }
  }
  return entries.sort((a,b) => a.utc.localeCompare(b.utc) || a.attempt.localeCompare(b.attempt) || a.sequence-b.sequence);
}
export function assessSelectionAttempt(events: SelectionAttemptEvent[], attempt: string) {
  const own = events.filter(e => e.attempt === attempt).sort((a,b) => a.sequence-b.sequence);
  const start = own.find(e => e.kind === "started");
  const done = own.find(e => e.kind === "completed");
  const continuous = own.every((e,i) => e.sequence === i+1);
  const sameOrigin = own.every(e => e.run === start?.run && e.page === start?.page && e.request === start?.request);
  const attempts = own.filter(e => e.kind === "getter-attempt").length;
  const successes = own.filter(e => e.kind === "getter-success").length;
  if (!start || !done || !continuous || !sameOrigin || own.filter(e => e.kind === "started").length !== 1 ||
      own.filter(e => e.kind === "completed").length !== 1 || done.valueAttempts !== attempts || done.valueSuccesses !== successes ||
      attempts > 1 || successes > attempts || !done.report ||
      (done.report.range && (done.report.range.valueAttempts !== attempts || done.report.range.valueSuccesses !== successes)))
    return {conclusion: "unknown", detail: "未取得完整开始、计数及终态证据"};
  if (done.report?.rejectReason === "lifecycle-invalidated" && own.some(e => e.kind === "invalidated") &&
      done.valueAttempts === 0 && done.valueSuccesses === 0)
    return {conclusion: "invalidated-zero-read", detail: "已失效且本探针零次值读取"};
  return {conclusion: "terminal-observed", detail: done.report?.outcome ?? "unknown"};
}

export class WpsSelectionAttempt {
  readonly attempt = selectionDiagnosticId();
  readonly request = selectionDiagnosticId();
  private seq = 0;
  private invalid = false;
  private storageOk = true;
  private listening = false;
  private installed: string[] = [];
  private api?: WpsProbeApiEvents;
  private pending?: () => WpsSelectionReport;
  private ended = false;
  private attempts = 0;
  private successes = 0;
  private baseline = new Set<string>();
  report?: WpsSelectionReport;
  constructor(private options: {storage?: Store; page: string; run: string; changed?: () => void}) {}
  private emit(kind: Kind, extra: Partial<SelectionAttemptEvent> = {}) {
    const event: SelectionAttemptEvent = {version:1, probeVersion:WPS_SELECTION_PROBE_VERSION, run:this.options.run, page:this.options.page,
      request:this.request, attempt:this.attempt, sequence:++this.seq, utc:new Date().toISOString(), kind, ...extra};
    try {
      if (!this.options.storage) throw new Error("storage unavailable");
      this.options.storage.setItem(`${SELECTION_ATTEMPT_STORAGE}${this.attempt}:${String(this.seq).padStart(5,"0")}`, JSON.stringify(event));
    } catch { this.storageOk = false; }
    this.options.changed?.();
  }
  private externalInvalidation() {
    try { return selectionAttemptEvents(this.options.storage).some(e => e.attempt !== this.attempt &&
      ["invalidated","page-open","listener-stop"].includes(e.kind) && !this.baseline.has(`${e.attempt}:${e.sequence}`)); }
    catch { return true; }
  }
  private canRead = () => {
    if (this.externalInvalidation() && !this.invalid) this.invalidate("other-pane-or-page-change");
    return this.storageOk && this.listening && !this.invalid && !this.ended;
  };
  invalidate(reason: string) {
    if (this.ended || this.invalid) return;
    this.invalid = true;
    this.emit("invalidated", {reason});
    // Only live memory can provide a terminal zero-read fact. A restored started record cannot.
    if (this.pending) this.release();
  }
  begin(application: WpsApplication, expected: WpsSelectionExpectation) {
    if (this.seq || this.ended) return;
    revokeWpsReadonlySelection();
    try { this.baseline = new Set(selectionAttemptEvents(this.options.storage).map(e => `${e.attempt}:${e.sequence}`)); }
    catch { this.storageOk = false; }
    this.emit("started", {workbook:expected.workbookName,sheet:expected.sheetName,address:expected.address,
      expectedShape:{rows:expected.rows,columns:expected.columns},valueAttempts:0,valueSuccesses:0});
    if (!this.storageOk) return; // No durable started evidence: do not open the dialog.
    try {
      const api = (application as WpsApplication & {ApiEvent?: WpsProbeApiEvents}).ApiEvent;
      if (!api || typeof api.AddApiEventListener !== "function" || typeof api.RemoveApiEventListener !== "function") throw new Error("missing");
      this.api = api;
      for (const name of WPS_EVENT_NAMES) {
        this.installed.push(name);
        if (api.AddApiEventListener(name, () => this.invalidate(name)) === false) throw new Error("refused");
        this.emit("listener-returned", {reason:name});
      }
      this.listening = true; // Observed registration, NOT proof of continuous host delivery.
    } catch { this.emit("listener-unavailable"); this.invalidate("listener-unavailable"); }
    try {
      const report = probeWpsSelection(application, this.options.page, expected, {
        canRead:this.canRead,
        checkpoint:(read,ready) => {
          this.pending = read; this.report = ready;
          this.emit("inputbox-returned", {report:ready});
          this.emit("before-value-read", {valueAttempts:0,valueSuccesses:0});
        },
        phase:kind => {
          if (kind === "getter-attempt") this.attempts++;
          else this.successes++;
          this.emit(kind, {valueAttempts:this.attempts,valueSuccesses:this.successes});
        }
      });
      this.report = report;
      if (report.outcome !== "awaiting-read") this.complete(report);
      else if (this.invalid || !this.storageOk) this.release();
    } catch {
      this.invalidate("metadata-read-threw"); // No invented terminal report if probe never returned.
    }
    this.options.changed?.();
  }
  get evidenceAvailable() { return this.storageOk; }
  get awaitingRead() { return Boolean(this.pending) && !this.ended; }
  release() {
    const read = this.pending;
    this.pending = undefined; // Clear before invocation: repeated clicks cannot read twice.
    if (!read || this.ended) return;
    try { this.complete(read()); } catch { this.invalidate("read-terminal-missing"); }
  }
  private complete(report: WpsSelectionReport) {
    if (this.ended) return;
    this.report = report;
    this.emit("completed", {report,valueAttempts:this.attempts,valueSuccesses:this.successes});
    this.ended = true;
    this.stopListeners();
  }
  private stopListeners() {
    this.listening = false;
    if (this.installed.length) revokeWpsReadonlySelection();
    for (const name of this.installed.splice(0)) {
      try { this.api?.RemoveApiEventListener(name); } catch { /* cleanup remains observational */ }
    }
    this.emit("listener-stop");
  }
  dispose(reason = "page-disposed") {
    this.invalidate(reason);
    this.pending = undefined;
    this.stopListeners();
  }
}

/** Refresh can display old keys, but it never hydrates any Range or continuation closure. */
export function recordSelectionPageOpen(storage: Store | undefined, page: string, run: string) {
  const event: SelectionAttemptEvent = {version:1,probeVersion:WPS_SELECTION_PROBE_VERSION,run,page,request:"none",attempt:selectionDiagnosticId(),sequence:1,
    utc:new Date().toISOString(),kind:"page-open"};
  try {storage?.setItem(`${SELECTION_ATTEMPT_STORAGE}${event.attempt}:00001`,JSON.stringify(event));} catch { /* reported by live attempt */ }
}
