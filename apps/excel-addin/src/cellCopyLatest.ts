import {compileLatestCellCopy,CopyAuthorizationMissing,type CopyTargetObservation} from "@excel-bro/core/cellCopyContinuation";
import {normalizeCellValue} from "@excel-bro/core/pythonPrepare";
import {calculatedInputFingerprint,recordQueryInputs} from "@excel-bro/core/calculatedResultEvidence";
import type {AnalysisPlan,OfficeExecutionState,ExecutionUndoSnapshot} from "./contracts";
import {assertOfficeTargetWorksheets,officeRecoveryTargetEvidence} from "./officeTargetWorksheetIdentity";
import {currentOfficeWorkbookIdentity,reconcileOfficeRangeAction,observeOfficeExecutionPostState,captureOfficeCalculatedTargets,captureWorkbookSourceFingerprint,assertOfficeCalculatedSources,assertOfficeCalculatedTargets} from "./excel";
import {executeRecoverableQuery} from "./queryRecoveryHost";
import {readOfficeWholeSheetInput} from "./wholeSheetInput";

export async function copyReadCall(sheet:string,range:string,count:number) {
 const operationId=`op_${crypto.randomUUID().replaceAll("-","")}`;
 const args={mode:"rows",readSemantics:"cells",sheets:[sheet],range,hasHeaders:false,limit:count};
 const bytes=await crypto.subtle.digest("SHA-256",new TextEncoder().encode(JSON.stringify(args)));
 return {operationId,requestFingerprint:Array.from(new Uint8Array(bytes),v=>v.toString(16).padStart(2,"0")).join(""),arguments:args};
}
export function assertCopyAuthorization(recorded:readonly string[],current:readonly string[]) {
 if(recorded.length!==current.length||recorded.some(n=>!current.includes(n)))
  throw new CopyAuthorizationMissing(recorded.filter(n=>!current.includes(n)).length?recorded.filter(n=>!current.includes(n)):recorded);
}
/** Full old-target preflight. Does not reconcile, claim, or change the ledger cursor. */
export async function inspectOfficeCellCopy(state:OfficeExecutionState,authorized:readonly string[],purpose:"latest"|"restore"="latest") {
 assertCopyAuthorization(state.authorizedSheetNames,authorized);
 if(currentOfficeWorkbookIdentity()!==state.workbookIdentity)throw new Error("原工作簿身份不匹配。");
 if(state.successorOperationId||state.disposition?.undoneAt||state.disposition?.abandonedAt)throw new Error("原执行已交接或已处置。");
 const evidence=officeRecoveryTargetEvidence(state);
 await Excel.run(context=>assertOfficeTargetWorksheets(context,evidence,state.workbookIdentity,state.plan.actions.map(a=>a.sheet),authorized));
 if(state.plan.actions.some(a=>a.type!=="writeValues"||a.values.length!==1||a.values[0].length!==1))throw new Error("此入口仅支持独立单格静态数值复制。");
 if(state.nextActionIndex && (!state.checkpoint || state.checkpoint.ranges.length<state.nextActionIndex))throw new Error("已写前缀缺少恢复材料。");
 const post=state.checkpoint ? await observeOfficeExecutionPostState(state.checkpoint):[];
 const changed=post.find(p=>p.actionIndex<state.nextActionIndex&&p.state!=="matched");
 if(changed){
  const action=state.plan.actions[changed.actionIndex] as {sheet:string;range:string};
  throw new Error(`已写目标 ${action.sheet}!${action.range} 发生人工修改或无法读取，保留现场。`);
 }
 let flight:Awaited<ReturnType<typeof reconcileOfficeRangeAction>>|null=null;
 if(state.inFlightActionIndex!=null){
  if(!state.beforeSnapshot)throw new Error("在途动作缺少写前材料。");
  flight=await reconcileOfficeRangeAction({plan:state.plan,operationId:state.operationId,workbookIdentity:state.workbookIdentity,actionIndex:state.inFlightActionIndex,
   before:state.beforeSnapshot,previous:state.checkpoint,authorizedSheetNames:[...authorized],purpose:"inspect-written"});
  if(flight.outcome==="unknown")throw new Error(`在途目标 ${state.plan.actions[state.inFlightActionIndex].sheet}!${state.beforeSnapshot.range} 无法区分写前/写后；未写入。`);
 }
 const observed=await Excel.run(async context=>{
  await assertOfficeTargetWorksheets(context,evidence,state.workbookIdentity,state.plan.actions.map(a=>a.sheet),authorized);
  const result:CopyTargetObservation[]=[];
  for(const [i,a] of state.plan.actions.entries()){
   if(a.type!=="writeValues")throw new Error("不支持的动作。");
   const id=evidence!.targets.find(t=>t.name===a.sheet)!.id,r=context.workbook.worksheets.getItem(id).getRange(a.range);
   r.load("values,formulas");await context.sync();
   const baseline=state.plan.calculatedResultEvidence?.targets?.[i];
   if(!baseline && purpose!=="restore")throw new Error("旧任务缺少待写目标证据，不能建立最新数据后继。");
   result.push({actionIndex:i,value:normalizeCellValue(r.values[0][0]),formula:normalizeCellValue(r.formulas[0][0]),
    matchesBefore:i===state.inFlightActionIndex?flight!.outcome==="not_applied":Boolean(baseline && calculatedInputFingerprint(r.formulas.map(row=>row.map(value=>normalizeCellValue(value))))===baseline.valueFingerprint),
    matchesAfter:i===state.inFlightActionIndex?flight!.outcome==="applied":post.some(p=>p.actionIndex===i&&p.state==="matched")});
  }return result;
 });
 const writtenCount=state.nextActionIndex+(flight?.outcome==="applied"?1:0);
 const snapshot:ExecutionUndoSnapshot|null=flight?.outcome==="applied"?flight.checkpoint??null:state.checkpoint??null;
 return {observed,writtenCount,snapshot};
}
export async function prepareOfficeLatestCopy(state:OfficeExecutionState,authorized:readonly string[]) {
 const intent=state.plan.calculatedResultEvidence?.cellCopy,source=state.plan.calculatedResultEvidence?.sources[0];
 if(!intent||!source||!state.taskId||intent.taskId!==state.taskId)throw new Error("旧任务缺少可信逐格映射，不能按最新数据继续；仍可独立查看已写部分。");
 if(new Set(intent.mappings.map(m=>m.targetSheet)).size!==1)throw new Error("当前最新数据接续仅支持一个目标工作表；原多目标任务现场保留。");
 const before=await inspectOfficeCellCopy(state,authorized);
 const call=await copyReadCall(intent.sourceSheet,source.range,intent.mappings.length);
 const query=await executeRecoverableQuery(call,authorized,intent.sourceSheet,(sheet,range)=>readOfficeWholeSheetInput(sheet,authorized,undefined,range));
 if(!query?.queryRecoveryEvidence)throw new Error("最新来源缺少可信读取收据。");
 recordQueryInputs(state.taskId,query.queryRecoveryEvidence);
 const compiled=compileLatestCellCopy({original:state.plan,nextPlanId:`plan-${crypto.randomUUID()}`,nextResultRef:`res_${crypto.randomUUID().replaceAll("-","")}`,
  nextSource:query.queryRecoveryEvidence.sources[0],sourceValues:query.rows,queryReceipt:query.queryRecoveryEvidence.queryReceipt,
  observed:before.observed,completed:state.nextActionIndex,inFlight:state.inFlightActionIndex??null});
 let plan:AnalysisPlan={...compiled.verificationPlan,sourceFingerprint:await captureWorkbookSourceFingerprint([...authorized]),sourceFingerprintSheets:[...authorized],
  sourceDependencySheets:[intent.sourceSheet],sourceDependencyFingerprint:await captureWorkbookSourceFingerprint([intent.sourceSheet])};
 plan=await captureOfficeCalculatedTargets(plan,authorized);
 return {plan,noWrite:compiled.plan===null,unchanged:compiled.unchanged};
}
