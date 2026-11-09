import type {QueryReceipt} from "./queryRecovery";
import {calculatedEvidenceIssue,calculatedInputFingerprint,calculatedOutputFingerprint,cellCopyIntentShape,type CalculatedResultEvidence} from "./calculatedResultEvidence";
import type {CellValue} from "./contracts";
import {parsePythonPrepareRect} from "./pythonPrepare";

export class CopyAuthorizationMissing extends Error {
 constructor(public readonly sheets:readonly string[]){super(`请选回原任务工作表：${sheets.join("、")}；没有写入。`);this.name="CopyAuthorizationMissing";}
}
export class CopyContinuationConflict extends Error {
  constructor(public readonly cells: readonly string[]) { super(`目标存在冲突：${cells.join("、")}；未生成写入动作。`); }
}
export interface CopyPlan {
  id:string; title:string; summary:string; localResultRef?:string|null;
  sourceDependencySheets?:string[];
  calculatedResultEvidence?:CalculatedResultEvidence;
  actions:{type:string;sheet:string;range?:string;values?:unknown}[];
}
export interface CopyTargetObservation {
  actionIndex:number;
  /** The host has checked original stable ID and exact authorization first. */
  value:CellValue;
  formula:CellValue;
  /** Whole persisted pre/post evidence comparison, not value equality alone. */
  matchesBefore:boolean;
  matchesAfter:boolean;
}
/** Pure compiler. No reads, setters, model calls, receipt backfill or cursor mutation. */
export function compileLatestCellCopy<T extends CopyPlan>(input:{
  original:T; nextPlanId:string; nextResultRef:string; nextSource:CalculatedResultEvidence["sources"][number];
  sourceValues:CellValue[][]; queryReceipt:QueryReceipt; observed:readonly CopyTargetObservation[];
  completed:number; inFlight:number|null;
}):{plan:T|null; verificationPlan:T; unchanged:string[]; writtenIndexes:number[]; notWrittenIndexes:number[]} {
 const {original,observed}=input, intent=original.calculatedResultEvidence?.cellCopy;
 if(!intent || !cellCopyIntentShape(intent) || calculatedEvidenceIssue(original)) throw new Error("旧任务缺少可信逐格映射，不能按最新数据接续；已写部分须另行核对。");
 if(intent.mappings.length!==original.actions.length || observed.length!==intent.mappings.length || new Set(observed.map(o=>o.actionIndex)).size!==observed.length)
  throw new Error("未完整核对原任务全部目标，未生成后继。");
 if(input.completed<0 || input.completed>original.actions.length || input.inFlight!==null && input.inFlight!==input.completed)
  throw new Error("原执行进度不一致。");
 const proof=input.nextSource.readEvidence, rect=parsePythonPrepareRect(input.nextSource.range);
 if(!proof || !rect || proof.kind!=="fixed-range" || proof.workbookIdentity!==intent.workbookIdentity || proof.sheetIdentity!==intent.sourceSheetId || input.nextSource.sheetName!==intent.sourceSheet ||
    input.nextSource.valueFingerprint!==calculatedInputFingerprint(input.sourceValues) || input.sourceValues.length!==rect.r2-rect.r1+1 || input.sourceValues.some(r=>r.length!==rect.c2-rect.c1+1))
  throw new Error("最新来源的完整读取或身份无法核实。");
 const conflicts:string[]=[], allLatest:T["actions"]=[], actions:T["actions"]=[], unchanged:string[]=[], writtenIndexes:number[]=[],notWrittenIndexes:number[]=[];
 for(const mapping of intent.mappings){
  const a=original.actions[mapping.actionIndex], o=observed.find(v=>v.actionIndex===mapping.actionIndex)!;
  const address=`${mapping.targetSheet}!${mapping.target}`;
  if(a.type!=="writeValues"||a.sheet!==mapping.targetSheet||a.range!==mapping.target||!Array.isArray(a.values)||a.values.length!==1||!Array.isArray(a.values[0])||a.values[0].length!==1)
   throw new Error("原动作与可信映射不一致。");
  const source=parsePythonPrepareRect(mapping.source);
  if(!source || source.r1<rect.r1||source.r1>rect.r2||source.c1<rect.c1||source.c1>rect.c2)throw new Error("来源地址超出实际读取范围。");
  const flight=mapping.actionIndex===input.inFlight, completed=mapping.actionIndex<input.completed;
  if(flight ? o.matchesBefore===o.matchesAfter : completed ? !o.matchesAfter : !o.matchesBefore){conflicts.push(address);continue;}
  // This narrow branch never overwrites a later formula whose displayed value is equal.
  if(typeof o.formula==="string" && o.formula.startsWith("=")){conflicts.push(address);continue;}
  if(completed||flight&&o.matchesAfter)writtenIndexes.push(mapping.actionIndex);else notWrittenIndexes.push(mapping.actionIndex);
  const latest=input.sourceValues[source.r1-rect.r1][source.c1-rect.c1];
  if(typeof latest!=="number"||!Number.isFinite(latest))throw new Error("当前接续只支持有限数值的逐格静态复制。");
  allLatest.push({type:"writeValues",sheet:mapping.targetSheet,range:mapping.target,values:[[latest]]});
  if(Object.is(o.value,latest)||o.value===latest)unchanged.push(address);
  else actions.push({type:"writeValues",sheet:mapping.targetSheet,range:mapping.target,values:[[latest]]});
 }
 if(conflicts.length)throw new CopyContinuationConflict(conflicts);
 const noWrite=actions.length===0;
 if(noWrite)actions.push(...allLatest);
 // Latest reads are a fresh baseline; historical evidence is never overwritten.
 const copyTargets=intent.mappings.map(m=>({sheetName:m.targetSheet,range:m.target,valueFingerprint:calculatedInputFingerprint([[observed.find(o=>o.actionIndex===m.actionIndex)!.formula]])}));
 const plan={...original,id:input.nextPlanId,localResultRef:input.nextResultRef,actions,
   calculatedResultEvidence:{version:3 as const,queryReceipt:input.queryReceipt,resultRef:input.nextResultRef,resultFingerprint:calculatedOutputFingerprint({actions}),
     sources:[input.nextSource],cellCopy:intent,copyTargets}};
 // Derive independent readback checks for the NEW values; never carry old output criteria.
 Object.assign(plan,{acceptanceCriteria:actions.map(a=>({type:"rangeEquals",sheet:a.sheet,range:a.range,expected:a.values}))});
 return {plan:noWrite?null:plan as T,verificationPlan:plan as T,unchanged,writtenIndexes,notWrittenIndexes};
}

/** A reduced successor has no full-plan index mapping for a second replan. Ordinary resume remains available. */
export function canContinueCellCopy(plan:{actions:readonly unknown[];calculatedResultEvidence?:{cellCopy?:{mappings:readonly {targetSheet:string}[]}}}|null|undefined):boolean {
 const mappings=plan?.calculatedResultEvidence?.cellCopy?.mappings;
 return Boolean(mappings?.length && mappings.length===plan?.actions.length && new Set(mappings.map(m=>m.targetSheet)).size===1);
}
