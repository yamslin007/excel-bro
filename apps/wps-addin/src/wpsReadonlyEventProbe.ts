import {revokeWpsReadonlySelection} from './wpsReadonlySelection';
/** DEV observation only. Registration success and absence of events never authorize a read. */
export const WPS_EVENT_PROBE_VERSION = "readonly-events-20261109-v1";
export const WPS_EVENT_NAMES = ["SheetBeforeDelete", "WorkbookBeforeClose", "WorkbookNewSheet", "WorkbookOpen"] as const;
export type WpsObservedEvent = typeof WPS_EVENT_NAMES[number];
export interface WpsProbeApiEvents {
  AddApiEventListener(name: string, callback: (...args: unknown[]) => void): unknown;
  RemoveApiEventListener(name: string): unknown;
}
type Entry = {sequence: number; page: string; utc: string; monotonicMs: number; kind: string;
  event?: WpsObservedEvent; argumentTypes?: string[]; result?: "returned" | "rejected" | "threw"};
export interface WpsReadonlyEventReport {
  version: 1; probeVersion: typeof WPS_EVENT_PROBE_VERSION; purpose: "observation-only-not-authorization";
  page: string; active: boolean; continuity: "unverified"; selectionInvalidated: boolean;
  storageAvailable: boolean; truncated: boolean; applicationVersion: string | null;
  callCountScope: "probe-only"; timestampSource: "callback-received-not-host-occurrence";
  actualReadUtc: null; sourceReadCalls: 0; hostSetterCalls: 0; events: Entry[];
}
export const WPS_EVENT_PROBE_STORAGE = "excel-bro-dev-readonly-event-probe-v1";
type Storage = Pick<globalThis.Storage, "getItem" | "setItem">;
type Options = {page: string; storage?: Storage; utc?: () => string; monotonic?: () => number;
  changed?: () => void};

export class WpsReadonlyEventProbe {
  private api?: WpsProbeApiEvents;
  private installed: WpsObservedEvent[] = [];
  private report: WpsReadonlyEventReport;
  private sequence = 0;
  private cleanupUncertain = false;
  constructor(private options: Options) {
    this.report = {version: 1, probeVersion: WPS_EVENT_PROBE_VERSION, purpose: "observation-only-not-authorization",
      page: options.page, active: false, continuity: "unverified", selectionInvalidated: true,
      storageAvailable: Boolean(options.storage), truncated: false, applicationVersion: null,
      callCountScope: "probe-only", timestampSource: "callback-received-not-host-occurrence",
      actualReadUtc: null, sourceReadCalls: 0, hostSetterCalls: 0, events: []};
    // Persist only our allowlisted scalar timeline, never host objects, names, paths or values.
    try {
      const old = JSON.parse(options.storage?.getItem(WPS_EVENT_PROBE_STORAGE) || "null");
      if (old?.probeVersion === WPS_EVENT_PROBE_VERSION && Array.isArray(old.events)) {
        const kinds = new Set(["page-open", "registration-start", "registration", "listeners-returned",
          "host-event", "confirmation-marker", "invalidation", "unregister", "stop"]);
        this.report.events = old.events.slice(-250).filter((e: Entry) =>
          Number.isInteger(e?.sequence) && typeof e.page === "string" && /^[a-zA-Z0-9-]{1,80}$/.test(e.page) &&
          typeof e.utc === "string" && /^\d{4}-\d\d-\d\dT[\d:.]+Z$/.test(e.utc) &&
          Number.isFinite(e.monotonicMs) && kinds.has(e.kind)).map((e: Entry) => ({
            sequence: e.sequence, page: e.page, utc: e.utc, monotonicMs: e.monotonicMs, kind: e.kind,
            ...(WPS_EVENT_NAMES.includes(e.event!) ? {event: e.event} : {}),
            ...(e.argumentTypes ? {argumentTypes: e.argumentTypes.filter(t => ["object", "undefined", "number", "string", "boolean", "null", "function", "symbol", "bigint"].includes(t)).slice(0,8)} : {}),
            ...(["returned", "rejected", "threw"].includes(e.result!) ? {result:e.result} : {})}));
        this.report.truncated = Boolean(old.truncated) || old.events.length > 250;
      }
    } catch { this.report.storageAvailable = false; }
    this.record("page-open");
  }
  private record(kind: string, extra: Partial<Entry> = {}) {
    this.report.events.push({sequence: ++this.sequence, page: this.options.page,
      utc: this.options.utc?.() ?? new Date().toISOString(),
      monotonicMs: this.options.monotonic?.() ?? performance.now(), kind, ...extra});
    if (this.report.events.length > 300) {this.report.events.shift(); this.report.truncated = true;}
    try {this.options.storage?.setItem(WPS_EVENT_PROBE_STORAGE, JSON.stringify(this.report));}
    catch {this.report.storageAvailable = false;}
    this.options.changed?.();
  }
  snapshot(): WpsReadonlyEventReport { return JSON.parse(JSON.stringify(this.report)); }
  start(application: {ApiEvent?: WpsProbeApiEvents; Version?: string}) {
    if (this.report.active || this.installed.length || this.cleanupUncertain) return;
    revokeWpsReadonlySelection();
    this.report.selectionInvalidated = true;
    this.record("registration-start");
    try {
      const api = application.ApiEvent;
      if (!api || typeof api.AddApiEventListener !== "function" || typeof api.RemoveApiEventListener !== "function") {
        this.record("registration", {result:"rejected"}); return;
      }
      this.api = api;
      const version = application.Version;
      this.report.applicationVersion = typeof version === "string" && /^[\d.]{1,40}$/.test(version) ? version : null;
      for (const event of WPS_EVENT_NAMES) {
        this.installed.push(event); // Add may register and then throw; still attempt cleanup.
        const returned = api.AddApiEventListener(event, (...args) => {
          // Do not inspect callback objects, compare wrappers, or touch Cancel/Cancel.Value.
          this.report.selectionInvalidated = true;
          this.record("host-event", {event, argumentTypes: args.slice(0,8).map(v => v === null ? "null" : typeof v)});
        });
        this.record("registration", {event, result: returned === false ? "rejected" : "returned"});
        if (returned === false) {this.stop(); return;}
      }
      this.report.active = true;
      this.record("listeners-returned"); // NOT a continuity or delivery guarantee.
    } catch {this.record("registration", {result:"threw"}); this.stop();}
  }
  markConfirmation() { this.record("confirmation-marker"); }
  invalidate() { this.report.selectionInvalidated = true; this.record("invalidation"); }
  stop() {
    if (this.installed.length) revokeWpsReadonlySelection();
    this.report.active = false;
    this.report.selectionInvalidated = true;
    for (const event of this.installed.splice(0)) {
      try {this.api?.RemoveApiEventListener(event); this.record("unregister", {event,result:"returned"});}
      catch {this.cleanupUncertain = true;this.record("unregister", {event,result:"threw"});}
    }
    this.record("stop");
  }
}
