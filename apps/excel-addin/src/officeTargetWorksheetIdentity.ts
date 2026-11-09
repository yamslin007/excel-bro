import {assertTargetWorksheetIdentity, TargetWorksheetIdentityError, type TargetWorksheetEvidence} from "@excel-bro/core/targetWorksheetIdentity";
import type {AnalysisPlan,OfficeExecutionState} from "./contracts";

/** Only already persisted prewrite IDs can supply a legacy binding; never reads a host. */
export function officeRecoveryTargetEvidence(state: Pick<OfficeExecutionState,"plan"|"workbookIdentity"|"operationId"|"checkpoint"|"beforeSnapshot">): TargetWorksheetEvidence | undefined {
  if(state.checkpoint && ((state.checkpoint.executionId && state.checkpoint.executionId!==state.operationId) || state.checkpoint.planId!==state.plan.id))
    throw new TargetWorksheetIdentityError("binding","恢复快照与本次执行或计划身份不一致，已停止操作。");
  const ranges=[...(state.checkpoint?.ranges ?? []),...(state.beforeSnapshot ? [state.beforeSnapshot] : [])];
  const planEvidence=state.plan.targetWorksheetEvidence, savedEvidence=state.checkpoint?.targetWorksheetEvidence;
  const candidate=planEvidence ?? savedEvidence;
  if(candidate) {
    if((planEvidence && savedEvidence && (planEvidence.workbookIdentity!==savedEvidence.workbookIdentity ||
        planEvidence.host!==savedEvidence.host || planEvidence.targets.length!==savedEvidence.targets.length ||
        planEvidence.targets.some(t=>!savedEvidence.targets.some(s=>s.name===t.name && s.id===t.id)))) ||
      ranges.some(r=>r.sheetId && candidate.targets.find(t=>t.name===r.sheet)?.id!==r.sheetId))
      throw new TargetWorksheetIdentityError("binding","计划与写前恢复快照的目标身份证据互相冲突，已保留现场。");
    return candidate;
  }
  if(!ranges.length || ranges.some(r=>!r.sheetId)) return undefined;
  const targets=new Map<string,string>();
  for(const r of ranges) {
    if(targets.has(r.sheet) && targets.get(r.sheet)!==r.sheetId) throw new TargetWorksheetIdentityError("binding","历史目标身份证据互相冲突，已保留现场。");
    targets.set(r.sheet,r.sheetId!);
  }
  const names=[...new Set(state.plan.actions.map(a=>a.sheet))];
  if(names.some(name=>!targets.has(name)) || targets.size!==names.length) return undefined;
  return {version:1,host:"excel",workbookIdentity:state.workbookIdentity,targets:[...targets].map(([name,id])=>({name,id}))};
}

export async function assertOfficeTargetWorksheets(context: Excel.RequestContext, evidence: TargetWorksheetEvidence | undefined,
  workbookIdentity: string, names: readonly string[], authorizedNames: readonly string[]): Promise<void> {
  // Microsoft documents ID reuse after delete on Mac. An ID match there cannot
  // prove that a same-name replacement is the authorized original worksheet.
  if (typeof Office !== "undefined" && Office.context.platform &&
      (String(Office.context.platform) === "Mac" || Office.context.platform === Office.PlatformType?.Mac))
    throw new TargetWorksheetIdentityError("unreadable", "Excel Mac 的工作表 ID 可能被删除后的新表复用，当前缺少足以证明原目标的持久身份；已停止相关恢复操作，请保留现场人工核对。");
  const sheets = context.workbook.worksheets;
  let current:{name:string;id:string|null}[];
  try {
    sheets.load("items/id,items/name"); await context.sync();
    current=sheets.items.map(s => ({name:s.name,id:typeof s.id === "string" && s.id.trim() ? s.id : null}));
  } catch { throw new TargetWorksheetIdentityError("unreadable", "Excel 无法读取目标工作表 ID，已保留现场。"); }
  assertTargetWorksheetIdentity({evidence, host:"excel", workbookIdentity, targetNames:names, authorizedNames,current});
}

/** Called locally before registration; model-supplied identities are overwritten. Never call to repair old records. */
export async function captureOfficeTargetWorksheets(plan: AnalysisPlan, workbookIdentity: string, authorizedNames: readonly string[]): Promise<AnalysisPlan> {
  return Excel.run(async context => {
    const sheets=context.workbook.worksheets; sheets.load("items/id,items/name"); await context.sync();
    const names=[...new Set(plan.actions.map(a=>a.sheet))];
    const targets=names.map(name=>({name,id:sheets.items.find(s=>s.name===name)?.id ?? ""}));
    const evidence:TargetWorksheetEvidence={version:1,host:"excel",workbookIdentity,targets};
    await assertOfficeTargetWorksheets(context,evidence,workbookIdentity,names,authorizedNames);
    return {...plan,targetWorksheetEvidence:evidence};
  });
}
