import { canonicalTargetSelection, targetScopeLabel, type AuthorizedTarget, type TargetNoticeReason } from "./authorizedTarget";
import type { ComposerPendingItem } from "./composerPending";

/** Local presentation facts only. Never an authorization token or a model payload. */
export type TargetScopeNoticeState = {
  bound: AuthorizedTarget;
  current: AuthorizedTarget | null;
  reason: TargetNoticeReason;
  round: number;
  taskKey?: string;
};

function targetKey(target: AuthorizedTarget | null): unknown {
  if (!target) return null;
  // Missing identity remains unknown. Fresh host wrappers must not count as new attention.
  // The visible name groups unknown UI observations only; it never proves workbook identity.
  return [target.fileKey, target.name, canonicalTargetSelection(target.selected).map(id =>
    [id, target.sheets.find(sheet => sheet.id === id)?.name ?? null])];
}

export function targetScopeNoticeView(notice: TargetScopeNoticeState) {
  const current = notice.current;
  const confirmation = notice.reason === "confirmation_required";
  const unknown = notice.reason === "unavailable";
  const names = [...new Set([...notice.bound.selected, ...(current?.selected ?? [])].flatMap(id => {
    const before = notice.bound.selected.includes(id) ? notice.bound.sheets.find(sheet => sheet.id === id)?.name : undefined;
    const after = current?.selected.includes(id) ? current.sheets.find(sheet => sheet.id === id)?.name : undefined;
    return before === after ? [] : [before, after].filter((name): name is string => Boolean(name));
  }))];
  const label = unknown ? "读取范围暂无法核实" : confirmation ? "读取范围待确认"
    : notice.reason === "file_changed" ? `文件已变化 · ${current?.name ?? "当前文件待核实"}`
      : `授权工作表已变化${names.length ? ` · ${names.join("、")}` : ""}`;
  const title = unknown ? "暂时无法核实当前目标" : confirmation ? "读取范围待确认"
    : notice.reason === "file_changed" ? "当前文件与已授权文件不同" : "工作表范围发生变化";
  const detail = unknown
    ? "已保留勾选范围，需求与回答仍保留。重新检查通过后沿用原授权；核实前保持暂停，尚未写入。"
    : confirmation
      ? `将读取：${targetScopeLabel(current ?? notice.bound)}。确认后按原授权继续这一次；同一会话内范围未变时不再重复询问。确认前保持暂停，需求与回答仍保留，尚未写入。`
      : notice.reason === "file_changed"
        ? `文件已从「${notice.bound.name}」切换为「${current?.name ?? "暂不可读取"}」。请在数据范围中检查并确认将读取哪里；确认前保持暂停，需求与回答仍保留，尚未写入。`
        : `${names.length ? `涉及工作表：${names.join("、")}。` : ""}请在数据范围中检查并确认将读取哪里；确认前保持暂停，需求与回答仍保留，尚未写入。`;
  return { label, title, detail };
}

/** Stable for repeated observations; changes only with the task or actual blocking facts. */
export function targetScopePendingItem(notice: TargetScopeNoticeState | null): ComposerPendingItem {
  return {
    id: "scope", kind: "status",
    label: notice ? targetScopeNoticeView(notice).label : "读取范围待确认",
    attentionKey: notice ? JSON.stringify(["target-scope", notice.taskKey ?? "scope-monitor", notice.reason,
      targetKey(notice.bound), targetKey(notice.current)]) : undefined
  };
}
