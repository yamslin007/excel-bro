import {useEffect, useRef, useState} from "react";
import capabilities from "../../../config/capabilities.json";

export type ExecutionLookup = {
  operationId: string | null;
  active: boolean;
  dismissed: boolean;
};

export function executionLookupDetail(error: unknown): string {
  if (!(error instanceof Error)) return "未收到执行状态。";
  const code = (error as Error & {code?: unknown}).code;
  return typeof code === "string" && code !== "SERVICE_ERROR" && /^[A-Z][A-Z0-9_]{1,80}$/.test(code)
    ? code
    : error.message.trim().slice(0, 200) || "未收到执行状态。";
}

export function useExecutionLookupNotices(host: "office" | "wps", workbookIdentity: string | null) {
  const [, render] = useState(0);
  const memory = useRef(new Map<string, ExecutionLookup[]>());
  const details = useRef(new Map<string, Map<string | null, string>>());
  const checking = useRef<{identity: string; operationId: string | null} | null>(null);
  const keyFor = (identity: string) => `excel-bro.execution-lookups.v1:${host}:${identity}`;
  const limit = capabilities.taskRecovery.pendingDiscoveryMaxCandidates;

  useEffect(() => {
    if (!workbookIdentity) return;
    const key = keyFor(workbookIdentity);
    const onFocus = () => render(current => current + 1);
    const onStorage = (event: StorageEvent) => {
      if (event.key === key || event.key === null) onFocus();
    };
    window.addEventListener("storage", onStorage);
    window.addEventListener("focus", onFocus);
    return () => {
      window.removeEventListener("storage", onStorage);
      window.removeEventListener("focus", onFocus);
    };
  }, [host, workbookIdentity]);

  function read(identity: string): ExecutionLookup[] {
    try {
      const value: unknown = JSON.parse(localStorage.getItem(keyFor(identity)) ?? "[]");
      const unsaved = memory.current.get(identity);
      if (unsaved) return unsaved;
      if (Array.isArray(value)) {
        return value.filter((entry): entry is ExecutionLookup =>
          entry && (entry.operationId === null || typeof entry.operationId === "string") &&
          typeof entry.active === "boolean" && typeof entry.dismissed === "boolean"
        ).slice(0, limit);
      }
    } catch { return memory.current.get(identity) ?? []; }
    return [];
  }

  function update(identity: string, operationId: string | null, change: (previous?: ExecutionLookup) => ExecutionLookup | undefined) {
    const entries = read(identity);
    const previous = entries.find(entry => entry.operationId === operationId);
    const next = change(previous);
    if (!next || next === previous) return;
    const updated = previous?.active
      ? entries.map(entry => entry === previous ? next : entry)
      : [next, ...entries.filter(entry => entry.operationId !== operationId)].slice(0, limit);
    try {
      localStorage.setItem(keyFor(identity), JSON.stringify(updated));
      memory.current.delete(identity);
    } catch {
      memory.current.set(identity, updated);
    }
    render(current => current + 1);
  }

  function failed(identity: string, operationId: string | null, detail: string) {
    const byOperation = details.current.get(identity) ?? new Map<string | null, string>();
    byOperation.set(operationId, detail);
    details.current.set(identity, byOperation);
    update(identity, operationId, previous => previous?.active ? previous : {
      operationId, active: true, dismissed: false
    });
    render(current => current + 1);
  }

  function resolved(identity: string, operationId: string | null) {
    details.current.get(identity)?.delete(operationId);
    update(identity, operationId, previous => previous?.active ? {...previous, active: false} : previous);
  }

  function dismiss(operationId: string | null) {
    if (workbookIdentity) update(workbookIdentity, operationId, previous =>
      previous?.active && !previous.dismissed ? {...previous, dismissed: true} : previous);
  }

  async function recheck(operationId: string | null, readOnly: () => Promise<void>) {
    if (!workbookIdentity || checking.current) return;
    checking.current = {identity: workbookIdentity, operationId};
    render(current => current + 1);
    try { await readOnly(); }
    finally {
      checking.current = null;
      render(current => current + 1);
    }
  }

  const history = workbookIdentity ? read(workbookIdentity) : [];
  return {
    failed, resolved, dismiss, recheck, history,
    notice: history.find(entry => entry.active && !entry.dismissed),
    checking: checking.current?.identity === workbookIdentity ? checking.current : null,
    detail: (operationId: string | null) => workbookIdentity ? details.current.get(workbookIdentity)?.get(operationId) : undefined
  };
}
