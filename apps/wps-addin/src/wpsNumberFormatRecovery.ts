import {assertWpsTargetWorksheets} from "./wpsTargetWorksheetIdentity";
import type { WpsExecutionState, AnalysisPlan } from "../../excel-addin/src/contracts";
import type { WpsApplication, WpsRange } from "./wpsHost";
import { isCompleteSourceMatrix } from "./wpsComputedPlan";
import type { WpsFormatSnapshot } from "./wpsFormatSnapshot";
import { formatEvidenceFingerprint, formatExpectedFingerprint, matrixFingerprintV2, prepareWpsPlan,
  assertWpsResumeSources, type WpsPreparedPlan, type WpsUndoRecord } from "./wpsPlanExecutor";
import { sameJsonEvidence } from "@excel-bro/core/jsonEvidence";
import { normalizeWpsMatrix } from "./wpsWorkbookReader";
import { wpsReadWorkbook } from "./wpsResultReviewTarget";

export function numberFormatResumeEligible(prepared: WpsPreparedPlan): boolean {
  // v3 carries target content and format evidence only. Dropping a known
  // source dependency here would silently skip its check after a restart.
  if (prepared.sources.length || prepared.plan.sourceDependencySheets?.length || prepared.plan.localResultRef) return false;
  const targets = new Set<string>();
  return Boolean(prepared.hostVersion && prepared.actions.length && prepared.actions.every(a => {
    const key = `${a.sheetName}:${a.rect.startRow}:${a.rect.startColumn}`;
    if (a.type !== "setNumberFormat" || a.cellCount !== 1 || !a.beforeValuesCaptured ||
      !a.formatSnapshot?.captured || typeof a.formatSnapshot.cells[0]?.[0]?.numberFormat !== "string" ||
      !a.formatSnapshot.cells[0][0].numberFormat || targets.has(key)) return false;
    targets.add(key); return true;
  }));
}

export function readNumberFormatContent(range: WpsRange) {
  const rawValues = range.Value2;
  const rawFormulas = range.Formula;
  if (!isCompleteSourceMatrix(rawValues, 1, 1) || !isCompleteSourceMatrix(rawFormulas, 1, 1)) return null;
  const values = normalizeWpsMatrix(rawValues, 1, 1);
  const formulas = normalizeWpsMatrix(rawFormulas, 1, 1);
  return { values, formulas, fingerprint: matrixFingerprintV2(values, formulas) };
}

export function numberFormatSnapshot(format: string): WpsFormatSnapshot {
  return {captured:true,rowHeights:[null],cells:[[{bold:null,italic:null,name:null,size:null,color:null,
    horizontalAlignment:null,wrapText:null,numberFormat:format}]]};
}

/** Called only after identity, authorization, context and lease/cursor gates. */
export function rebuildNumberFormatRecovery(application: WpsApplication, state: WpsExecutionState,
  record: WpsUndoRecord, indexes: readonly number[]) {
  assertWpsResumeSources(application,state,indexes);
  if(record.resume?.taskId!==state.taskId) throw new Error("数字格式恢复任务身份不一致。");
  const actions: AnalysisPlan["actions"] = record.actions.map((a,i) => {
    const d=state.descriptor.actions[i], f=a.numberFormatRecovery;
    if(!f || a.type!=="setNumberFormat" || d.type!==a.type || a.actionIndex!==i || d.actionIndex!==i ||
      !sameJsonEvidence(d.formatFields,["numberFormat"]) ||
      d.cellCount!==1 || a.sheetName!==d.sheet || a.range!==d.range || a.beforeFingerprint!==d.previewFingerprint ||
      matrixFingerprintV2(a.beforeValues,a.beforeFormulas)!==f.contentFingerprint || f.contentFingerprint!==d.contentFingerprint ||
      formatEvidenceFingerprint({type:"setNumberFormat",formatCode:f.formatCode},numberFormatSnapshot(f.beforeFormat))!==d.previewFingerprint ||
      formatExpectedFingerprint({type:"setNumberFormat",formatCode:f.formatCode},1,1)!==d.expectedFingerprint)
      throw new Error("数字格式恢复材料与登记证据不一致，未续跑。");
    return {type:"setNumberFormat",sheet:d.sheet,range:d.range,formatCode:f.formatCode};
  });
  const prepared=prepareWpsPlan(application,indexes,{id:record.planId,title:record.planTitle,summary:"继续数字格式剩余动作",
    assumptions:[],warnings:[],actions});
  if(!numberFormatResumeEligible(prepared) || !sameJsonEvidence(record.resume?.context,state.descriptor.resumeContext))
    throw new Error("数字格式恢复上下文无效。");
  const restored:WpsUndoRecord={...record,actions:prepared.actions.map((a,i)=>{
    const old=record.actions[i], d=state.descriptor.actions[i], f=old.numberFormatRecovery!;
    const observedFormat = formatEvidenceFingerprint(a.formatAction!, a.formatSnapshot!);
    if(a.previewFingerprint!==f.contentFingerprint ||
      observedFormat!==(i<state.nextActionIndex?d.expectedFingerprint:d.previewFingerprint))
      throw new Error("数字格式目标内容或格式已变化，保留现场，未续跑。");
    return {...a,beforeValues:old.beforeValues,beforeFormulas:old.beforeFormulas,numberFormatRecovery:f,
      beforeFormatSnapshot:numberFormatSnapshot(f.beforeFormat),beforeFingerprint:d.previewFingerprint,
      appliedRows:i<state.nextActionIndex?1:0,afterFingerprint:i<state.nextActionIndex?observedFormat:null,
      // A real read of the completed target, never a fabricated receipt.
      afterFormatSnapshot:i<state.nextActionIndex?a.formatSnapshot:undefined};
  })};
  assertNumberFormatContents(application, restored);
  return {prepared,record:restored};
}

export function assertNumberFormatContents(application:WpsApplication, record:WpsUndoRecord):void {
  if(record.resume?.context.version!==3) return;
  const book=wpsReadWorkbook(application);
  if(!book || String(book.FullName??"").trim().toLowerCase()!==record.workbookIdentity) throw new Error("数字格式恢复工作簿已变化。");
  const targets=assertWpsTargetWorksheets(application,record.targetWorksheetEvidence,`wps-path:${record.workbookIdentity}`,
    record.actions.map(a=>a.sheetName),record.authorizedSheetNames);
  for(const a of record.actions){
    const sheet = targets.find(s=>s.name===a.sheetName)!.sheet;
    const range = sheet.Name === a.sheetName ? sheet.Range?.(a.range) : undefined;
    if(!range || !a.numberFormatRecovery || readNumberFormatContent(range)?.fingerprint !== a.numberFormatRecovery.contentFingerprint)
      throw new Error("数字格式目标内容已变化或无法读取，未继续写入。");
  }
}
