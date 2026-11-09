import {captureOfficeTargetWorksheets} from "./officeTargetWorksheetIdentity";
import {afterEach,beforeEach,expect,it,vi} from "vitest";
import {calculatedOutputFingerprint,calculatedInputFingerprint,attestCalculatedResult,recordCalculatedInputs,resetCalculatedReads} from "@excel-bro/core/calculatedResultEvidence";
import {createOfficeTestHost,installOfficeTestHost} from "./officeTestHost";
import {executePreparePythonData} from "./dataTools";
import {assertOfficeCalculatedSources,assertOfficeCalculatedTargets,captureOfficeCalculatedTargets,executePlan,captureWorkbookSourceFingerprint,reconcileOfficeRangeAction,currentOfficeWorkbookIdentity,undoExecution,type PlanExecutionError} from "./excel";
import type {AnalysisPlan} from "./contracts";
beforeEach(resetCalculatedReads);
afterEach(()=>vi.unstubAllGlobals());
async function setup(sameSecond=false){
 const host=createOfficeTestHost({url:"https://example.com/calculated.xlsx",activeSheet:"Target",selectedRange:"A1",sheets:[{name:"Source",values:[[2],[3]]},{name:"Target",values:[["old1"],[sameSecond?10:"old2"],["old3"]]}]});
 installOfficeTestHost(host);
 const sources=[{sheet:"Source",range:"A1:A2"}];
 const blocks=await executePreparePythonData(sources,["Source","Target"]);
 recordCalculatedInputs("task",sources,blocks);
 // Fixture isolated-calculation output; the production bridge/read/execution paths are real.
 const sum=(blocks[0].values as number[][]).reduce((n,r)=>n+r[0],0);
 const base:AnalysisPlan={id:"calculated",title:"calculated",summary:"calculated",assumptions:[],warnings:[],localResultRef:`res_${"a".repeat(32)}`,sourceDependencySheets:["Source"],sourceFingerprint:await captureWorkbookSourceFingerprint(["Source","Target"]),sourceFingerprintSheets:["Source","Target"],
  actions:[1,2,3].map(i=>({type:"writeValues",sheet:"Target",range:`A${i}`,values:[[sum*i]]})),
  acceptanceCriteria:[1,2,3].map(i=>({type:"rangeEquals",sheet:"Target",range:`A${i}`,expected:[[sum*i]]}))};
  base.calculatedResultEvidence={version:1,resultRef:base.localResultRef!,resultFingerprint:calculatedOutputFingerprint(base),
    sources:[{sheetName:"Source",range:"A1:A2",valueFingerprint:calculatedInputFingerprint([[2],[3]])}]};
 const plan=await captureOfficeTargetWorksheets(await captureOfficeCalculatedTargets(attestCalculatedResult(base,"task"),["Source","Target"]),currentOfficeWorkbookIdentity()!,["Source","Target"]);
 return {host,plan};
}
async function interrupt(plan:AnalysisPlan){
 let failure:PlanExecutionError|null=null;
 try{await executePlan(plan,{authorizedSheetNames:["Source","Target"],operationId:"calc-operation",recovery:{startActionIndex:0,onBeforeAction:async()=>{},onActionCompleted:async({actionIndex})=>{if(actionIndex===1)throw new Error("receipt lost");}}});}catch(e){failure=e as PlanExecutionError;}
 expect(failure?.message).toContain("receipt lost");return failure!.undoSnapshot!;
}
it("calculated values: receipt lost, memory cleared, readonly backfill, only third write, then full discard",async()=>{
 const {host,plan}=await setup();const checkpoint=await interrupt(plan);
 expect(host.writes().filter(w=>w.kind==="values").map(w=>`${w.sheet}!${w.address}`)).toEqual(["Target!A1","Target!A2"]);
 const saved=JSON.stringify(plan);resetCalculatedReads();const reopened:AnalysisPlan=JSON.parse(saved);host.resetWrites();
 await assertOfficeCalculatedSources(reopened,["Source","Target"]);
 const read=await reconcileOfficeRangeAction({authorizedSheetNames:["Source","Target"],plan:reopened,operationId:"calc-operation",workbookIdentity:currentOfficeWorkbookIdentity()!,actionIndex:1,before:checkpoint.ranges.find(r=>r.actionIndex===1)!,previous:checkpoint});
 expect(read.outcome).toBe("applied");expect(host.writes()).toEqual([]);
 const result=await executePlan(reopened,{authorizedSheetNames:["Source","Target"],operationId:"calc-operation",recovery:{startActionIndex:2,undoSnapshot:read.checkpoint!,onBeforeAction:async()=>{},onActionCompleted:async()=>{}}});
 expect(host.writes().filter(w=>w.kind==="values").map(w=>`${w.sheet}!${w.address}`)).toEqual(["Target!A3"]);
 expect([1,2,3].map(i=>host.cell("Target",`A${i}`))).toEqual([5,10,15]);
 await undoExecution(result.undoSnapshot!);
 expect([1,2,3].map(i=>host.cell("Target",`A${i}`))).toEqual(["old1","old2","old3"]);
});
it.each(["source","completed","pending","missing","result","authorization"])("reopened %s conflict: no additional setter",async kind=>{
 const {host,plan}=await setup();const checkpoint=await interrupt(plan);resetCalculatedReads();const p:AnalysisPlan=JSON.parse(JSON.stringify(plan));
 if(kind==="source")host.setCell("Source","A2",9);
 if(kind==="completed")host.setCell("Target","A1","manual");
 if(kind==="pending")host.setCell("Target","A3","manual");
 if(kind==="missing")delete p.calculatedResultEvidence;
 if(kind==="result"&&p.actions[2].type==="writeValues")p.actions[2].values=[];
 host.resetWrites();
 await expect(executePlan(p,{authorizedSheetNames:kind==="authorization"?["Target"]:["Source","Target"],operationId:"calc-operation",recovery:{startActionIndex:2,undoSnapshot:checkpoint,onBeforeAction:async()=>{},onActionCompleted:async()=>{}}})).rejects.toThrow();
 expect(host.writes()).toEqual([]);
});
it("two acknowledged calculated steps survive memory reset; only the pending third is written",async()=>{
 const {host,plan}=await setup();let saved:import("./contracts").ExecutionUndoSnapshot|null=null;
 await expect(executePlan(plan,{authorizedSheetNames:["Source","Target"],operationId:"calc-operation",recovery:{startActionIndex:0,
  onBeforeAction:async({actionIndex})=>{if(actionIndex===2)throw new Error("closed before third");},
  onActionCompleted:async({checkpoint})=>{saved=JSON.parse(JSON.stringify(checkpoint));}}})).rejects.toThrow("closed before third");
 expect(host.writes().filter(w=>w.kind==="values").map(w=>`${w.sheet}!${w.address}`)).toEqual(["Target!A1","Target!A2"]);
 resetCalculatedReads();host.resetWrites();
 const result=await executePlan(JSON.parse(JSON.stringify(plan)),{authorizedSheetNames:["Source","Target"],operationId:"calc-operation",recovery:{startActionIndex:2,undoSnapshot:saved!,onBeforeAction:async()=>{},onActionCompleted:async()=>{}}});
 expect(host.writes().filter(w=>w.kind==="values").map(w=>`${w.sheet}!${w.address}`)).toEqual(["Target!A3"]);
 expect([1,2,3].map(i=>host.cell("Target",`A${i}`))).toEqual([5,10,15]);
 await undoExecution(result.undoSnapshot!);expect([1,2,3].map(i=>host.cell("Target",`A${i}`))).toEqual(["old1","old2","old3"]);
});
it("source changes after calculation and before first write: zero setters",async()=>{
 const {host,plan}=await setup();host.setCell("Source","A2",100);host.resetWrites();
 await expect(executePlan(plan,{authorizedSheetNames:["Source","Target"],operationId:"calc-operation"})).rejects.toThrow("来源");
 expect(host.writes()).toEqual([]);
});
it("identical before/after calculated target plus a lost receipt is unknown, with no backfill writes",async()=>{
 const {host,plan}=await setup(true);const checkpoint=await interrupt(plan);resetCalculatedReads();host.resetWrites();
 const result=await reconcileOfficeRangeAction({authorizedSheetNames:["Source","Target"],plan:JSON.parse(JSON.stringify(plan)),operationId:"calc-operation",workbookIdentity:currentOfficeWorkbookIdentity()!,actionIndex:1,before:checkpoint.ranges.find(r=>r.actionIndex===1)!,previous:checkpoint});
 expect(result.outcome).toBe("unknown");expect(result.detail).toContain("内容相同");expect(result.checkpoint).toBeUndefined();expect(host.writes()).toEqual([]);
});
