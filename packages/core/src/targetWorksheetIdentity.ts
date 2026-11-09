/** Historical write targets, never source receipts or comparison-copy identities. */
export interface TargetWorksheetEvidence {
  version: 1;
  host: "excel" | "wps";
  workbookIdentity: string;
  targets: { name: string; id: string }[];
}

export class TargetWorksheetIdentityError extends Error {
  constructor(public readonly code: "missing" | "unreadable" | "replaced" | "renamed" | "binding" | "authorization", detail: string) {
    super(detail); this.name = "TargetWorksheetIdentityError";
  }
}

export function targetWorksheetEvidenceShape(value: unknown): value is TargetWorksheetEvidence {
  if (!value || typeof value !== "object") return false;
  const v = value as TargetWorksheetEvidence;
  return Object.keys(v).every(k => ["version", "host", "workbookIdentity", "targets"].includes(k)) &&
    v.version === 1 && ["excel", "wps"].includes(v.host) && typeof v.workbookIdentity === "string" && !!v.workbookIdentity &&
    Array.isArray(v.targets) && v.targets.length > 0 && v.targets.length <= 500 &&
    v.targets.every(t => t && Object.keys(t).every(k => ["name", "id"].includes(k)) &&
      typeof t.name === "string" && !!t.name && t.name.length <= 31 && typeof t.id === "string" && !!t.id.trim() && t.id.length <= 256) &&
    new Set(v.targets.map(t => t.name)).size === v.targets.length && new Set(v.targets.map(t => t.id)).size === v.targets.length;
}

/** All targets are checked before callers read cells, advance receipts or mutate a sheet. */
export function assertTargetWorksheetIdentity(input: {
  evidence: TargetWorksheetEvidence | null | undefined;
  host: "excel" | "wps"; workbookIdentity: string;
  targetNames: readonly string[]; authorizedNames: readonly string[];
  current: readonly { name: string; id: string | null }[];
}): void {
  const {evidence: e} = input;
  if (!e) throw new TargetWorksheetIdentityError("missing", "旧任务缺少写前目标工作表身份证据，已保留现场；请重新规划，不能补记、续写、确认或自动恢复。");
  if (!targetWorksheetEvidenceShape(e) || e.host !== input.host || e.workbookIdentity !== input.workbookIdentity ||
      e.targets.length !== new Set(input.targetNames).size || e.targets.some(t => !input.targetNames.includes(t.name)))
    throw new TargetWorksheetIdentityError("binding", "目标工作表身份证据与本次执行或工作簿不一致，已停止操作。");
  for (const target of e.targets) {
    const named = input.current.find(s => s.name === target.name);
    const identified = input.current.filter(s => s.id === target.id);
    if (identified.length === 1 && identified[0].name !== target.name)
      throw new TargetWorksheetIdentityError("renamed", `原目标工作表「${target.name}」已改名；本任务仍按原名授权，不能继续。`);
    if (!input.authorizedNames.includes(target.name)) throw new TargetWorksheetIdentityError("authorization", `目标工作表「${target.name}」已不在当前授权范围，已停止操作。`);
    if (named && !named.id) throw new TargetWorksheetIdentityError("unreadable", `宿主无法读取目标工作表「${target.name}」的稳定标识，已保留现场。`);
    if (!named || named.id !== target.id || identified.length !== 1)
      throw new TargetWorksheetIdentityError("replaced", `目标工作表「${target.name}」已被替换或删除，当前同名表不能继承原任务授权；已保留现场和恢复材料。`);
  }
}
