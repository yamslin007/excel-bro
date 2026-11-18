export type ReviewMarkRecord = {
  identity: string;
  formula: string;
  executionId?: string;
};

const legacyCrossWorkbookNotice = '上次审阅留下的标记属于另一本工作簿，未做任何改动；请回到那本工作簿后再清理。';

/** Older panes persisted this exact unbound startup diagnostic as a system message. */
export function isLegacyReviewMarkNotice(message: {
  role: string;
  text?: string;
  taskOriginLabel?: unknown;
}): boolean {
  return message.role === 'system' && message.taskOriginLabel === null && message.text === legacyCrossWorkbookNotice;
}

export const isReviewMarkFormula = (formula: string): boolean =>
  /^=N\("EB_REVIEW_[a-f0-9]{32}"\)=0$/.test(formula);

/** Each nonce owns one storage key. Concurrent tasks never replace a shared list. */
export function createReviewMarkRecords<T extends ReviewMarkRecord>(
  host: "office" | "wps",
  parse: (value: unknown) => T | null,
  legacy: () => T[]
) {
  const prefix = `excel-bro.${host}.reviewMark.v3:`;
  const key = (record: ReviewMarkRecord) => prefix + JSON.stringify([record.identity, record.formula]);
  const serialize = (record: T) => JSON.stringify(record);
  function list(): T[] {
    const result = new Map<string, T>();
    for (const record of legacy()) result.set(key(record), record);
    try {
      const storage = globalThis.localStorage;
      for (let index = 0; index < storage.length; index += 1) {
        const name = storage.key(index);
        if (!name?.startsWith(prefix)) continue;
        try {
          const parsed = parse(JSON.parse(storage.getItem(name) ?? "null"));
          if (parsed && name === key(parsed)) result.set(name, parsed);
        } catch { /* Keep malformed entries in storage for inspection. */ }
      }
    } catch { /* Storage is optional. */ }
    return [...result.values()];
  }
  return {
    list,
    migrate(identity: string) {
      try {
        const storage = globalThis.localStorage;
        for (const record of legacy()) {
          if (record.identity === identity && storage.getItem(key(record)) === null)
            storage.setItem(key(record), serialize(record));
        }
      } catch { /* The legacy entry is still readable. */ }
    },
    owns(record: ReviewMarkRecord): boolean {
      return list().some(item => key(item) === key(record) && JSON.stringify(item) === JSON.stringify(record));
    },
    save(record: T) {
      try { globalThis.localStorage.setItem(key(record), serialize(record)); } catch { /* optional storage */ }
    },
    remove(record: ReviewMarkRecord) {
      try {
        globalThis.localStorage.removeItem(key(record));
      } catch { /* optional storage */ }
    }
  };
}

export type ReviewMarkExecution = {
  operationId: string;
  workbookIdentity: string;
  status: string;
  review?: {state: string | null} | null;
};

export function reviewWorkbookLocation(identity: string): string | null {
  if (typeof identity !== 'string') return null;
  const path = identity.replace(/^(?:url|wps-path):/, "");
  if (path === identity || /[\r\n\t]/.test(path)) return null;
  return /^(?:[a-z]:[\\/]|\\\\[^\\]+\\|https?:\/\/|file:\/\/|\/)/i.test(path) ? path : null;
}

export function reviewMarkDisposition(
  record: ReviewMarkRecord,
  execution: ReviewMarkExecution | null
): "pending" | "ended" | "unknown" {
  if (!record.executionId || !execution || execution.operationId !== record.executionId ||
      execution.workbookIdentity !== record.identity || execution.status !== "completed") return "unknown";
  const state = execution.review?.state;
  if (state === "pending" || state === "blocked") return "pending";
  return state === "confirmed" || state === "discarded" || state === "retained" || state === "undone" ? "ended" : "unknown";
}
