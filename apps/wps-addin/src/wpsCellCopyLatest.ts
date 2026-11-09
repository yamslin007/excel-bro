import {compileLatestCellCopy,type CopyTargetObservation} from "@excel-bro/core/cellCopyContinuation";
import {assertWpsCalculatedSources,assertWpsCopyTargets} from "./wpsCalculatedResultEvidence";
import {recordQueryInputs} from "@excel-bro/core/calculatedResultEvidence";
import {copyReadCall,assertCopyAuthorization} from "../../excel-addin/src/cellCopyLatest";
import {executeRecoverableQuery} from "../../excel-addin/src/queryRecoveryHost";
import type {AnalysisPlan,WpsExecutionState} from "../../excel-addin/src/contracts";
import type {WpsApplication} from "./wpsHost";
import {ensureWpsRecoveryMaterial} from "./wpsRecoveryPackage";
import {readWpsWholeSheetInput} from "./wpsWholeSheetInput";
import {createWpsBridgeLiveContext} from "./wpsSdkBridgeHost";
import {authorizeWpsSheets,assertWpsAuthorization,normalizeWpsMatrix} from "./wpsWorkbookReader";
import {inspectWpsRecoveryStateDetail} from "./wpsRecoveryInspection";
import {wpsUndoRecordFor,matrixFingerprintV2,prepareWpsPlan} from "./wpsPlanExecutor";
export async function inspectWpsCellCopy(application:WpsApplication,state:WpsExecutionState,indexes:readonly number[]) {
 const auth=authorizeWpsSheets(application,indexes);assertCopyAuthorization(state.authorizedSheetNames,auth.sheets.map(s=>s.name));
 if(state.successorOperationId||state.disposition?.undoneAt||state.disposition?.abandonedAt)throw new Error("原执行已交接或已处置。");
 const material=await ensureWpsRecoveryMaterial(application,state);
 if(material.kind==="none"||material.kind==="unavailable")throw new Error(material.kind==="unavailable"?material.detail:"缺少恢复材料。");
 const check=inspectWpsRecoveryStateDetail(application,state,indexes,"inspect-written");
 if(check.outcome==="unknown"||check.outcome==="conflict"){
  const a=state.descriptor.actions[check.actionIndex??state.nextActionIndex];
  throw new Error(`目标 ${a?`${a.sheet}!${a.range}`:"身份"} 无法安全核实（${check.code}）；未写入。`);
 }
 const record=wpsUndoRecordFor(application,state.operationId);
 if(!record)throw new Error("恢复材料未能读回。");
 const observed:CopyTargetObservation[]=record.actions.map((a,i)=>{
  const selected=auth.sheets.find(s=>s.name===a.sheetName);if(!selected)throw new Error("目标未授权。");
  const r=assertWpsAuthorization(application,auth,selected).Range!(a.range),values=normalizeWpsMatrix(r.Value2,1,1),formulas=normalizeWpsMatrix(r.Formula,1,1);
  const fp=matrixFingerprintV2(values,formulas),d=state.descriptor.actions[i];
  return {actionIndex:i,value:values[0][0],formula:formulas[0][0],matchesBefore:fp===d.previewFingerprint,matchesAfter:fp===d.expectedFingerprint};
 });
 return {record,observed,writtenCount:state.nextActionIndex+(state.inFlightActionIndex!=null&&check.outcome==="completed"?1:0)};
}
export async function prepareWpsLatestCopy(application:WpsApplication,state:WpsExecutionState,indexes:readonly number[]) {
 const evidence=state.descriptor.resumeContext?.calculatedResultEvidence,intent=evidence?.cellCopy,source=evidence?.sources[0];
 if(!intent||!source||intent.taskId!==state.taskId)throw new Error("旧任务缺少可信逐格映射，不能按最新数据继续；仍可独立查看已写部分。");
 if(new Set(intent.mappings.map(m=>m.targetSheet)).size!==1)throw new Error("当前最新数据接续仅支持一个目标工作表；原多目标任务现场保留。");
 const before=await inspectWpsCellCopy(application,state,indexes);
 const live=createWpsBridgeLiveContext(application,indexes);
 const call=await copyReadCall(intent.sourceSheet,source.range,intent.mappings.length);
 const query=await executeRecoverableQuery(call,live.authorizedSheetNames,live.activeWorksheet,(sheet,range)=>readWpsWholeSheetInput(application,indexes,sheet,range));
 if(!query?.queryRecoveryEvidence)throw new Error("最新来源缺少可信读取收据。");
 recordQueryInputs(state.taskId,query.queryRecoveryEvidence);
 const original:AnalysisPlan={id:before.record.planId,title:before.record.planTitle,summary:before.record.planTitle,assumptions:[],warnings:[],
  sourceDependencySheets:[intent.sourceSheet],targetWorksheetEvidence:state.descriptor.targetWorksheetEvidence,localResultRef:evidence.resultRef,calculatedResultEvidence:evidence,
  actions:before.record.actions.map(a=>({type:"writeValues",sheet:a.sheetName,range:a.range,values:a.values}))};
 const compiled=compileLatestCellCopy({original,nextPlanId:`plan-${crypto.randomUUID()}`,nextResultRef:`res_${crypto.randomUUID().replaceAll("-","")}`,
  nextSource:query.queryRecoveryEvidence.sources[0],sourceValues:query.rows,queryReceipt:query.queryRecoveryEvidence.queryReceipt,
  observed:before.observed,completed:state.nextActionIndex,inFlight:state.inFlightActionIndex??null});
 const plan:AnalysisPlan={...compiled.verificationPlan,sourceFingerprint:live.sourceFingerprint!,sourceFingerprintSheets:live.authorizedSheetNames,sourceDependencySheets:[intent.sourceSheet]};
 const prepared=prepareWpsPlan(application,[...indexes],plan);
 assertWpsCalculatedSources(application,prepared.plan,indexes);
 assertWpsCopyTargets(application,prepared.plan,indexes,0);
 return {prepared,noWrite:compiled.plan===null,unchanged:compiled.unchanged};
}
