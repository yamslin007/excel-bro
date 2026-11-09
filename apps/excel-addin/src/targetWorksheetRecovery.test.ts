import {afterEach,expect,it,vi} from "vitest";
import {createOfficeTestHost,installOfficeTestHost} from "./officeTestHost";
import {captureOfficeTargetWorksheets} from "./officeTargetWorksheetIdentity";
import {executePlan,reconcileOfficeRangeAction,undoExecution,assertUndoPostState,currentOfficeWorkbookIdentity,type PlanExecutionError} from "./excel";
import type {AnalysisPlan,ExecutionUndoSnapshot} from "./contracts";
afterEach(()=>vi.unstubAllGlobals());
const auth=["Source","Target","Other"];
async function interrupted(multi=false) {
 const host=createOfficeTestHost({url:"https://example.test/targets.xlsx",activeSheet:"Target",sheets:[{name:"Source",values:[[99]]},{name:"Target",values:[["old1"],["old2"],["old3"]]},{name:"Other",values:[["other"]]}]});
 installOfficeTestHost(host);
 const base:AnalysisPlan={id:"identity-plan",title:"identity",summary:"identity",assumptions:[],warnings:[],sourceDependencySheets:[],
   actions:[1,2,3].map(i=>({type:"writeFormulas",sheet:multi&&i===3?"Other":"Target",range:`A${i}`,formulas:[[`=${i}*10`]]}))};
 const plan=await captureOfficeTargetWorksheets(base,currentOfficeWorkbookIdentity()!,auth);
 let snapshot:ExecutionUndoSnapshot|undefined;
 try {await executePlan(plan,{authorizedSheetNames:auth,operationId:"identity-execution",recovery:{startActionIndex:0,onBeforeAction:async()=>{},onActionCompleted:async({actionIndex})=>{if(actionIndex===1)throw new Error("lost receipt");}}});}
 catch(error){expect((error as Error).message).toContain("lost receipt");snapshot=(error as PlanExecutionError).undoSnapshot!;}
 const durable=JSON.parse(JSON.stringify({plan,snapshot})) as {plan:AnalysisPlan;snapshot:ExecutionUndoSnapshot};
 host.resetWrites();
 return {host,...durable};
}
function check(f:Awaited<ReturnType<typeof interrupted>>) {return reconcileOfficeRangeAction({plan:f.plan,operationId:"identity-execution",workbookIdentity:currentOfficeWorkbookIdentity()!,authorizedSheetNames:auth,actionIndex:1,before:f.snapshot.ranges.find(r=>r.actionIndex===1)!,previous:f.snapshot});}
function resume(f:Awaited<ReturnType<typeof interrupted>>,before?:()=>void) {return executePlan(f.plan,{authorizedSheetNames:auth,operationId:"identity-execution",recovery:{isResume:true,startActionIndex:2,undoSnapshot:f.snapshot,onBeforeAction:async()=>{before?.();},onActionCompleted:async()=>{}}});}
function replace(f:Awaited<ReturnType<typeof interrupted>>,name="Target") {
 const cells=[1,2,3].map(i=>f.host.cell(name,`A${i}`)); f.host.removeSheet(name);f.host.addSheet(name);
 cells.forEach((v,i)=>f.host.setCell(name,`A${i+1}`,v,{asFormula:typeof v==="string"&&v.startsWith("=")}));f.host.resetWrites();
}
it.each([false,true])("durable reopen: lost receipt is readonly; reorder=%s retains the original target; only A3 writes",async reorder=>{
 const f=await interrupted();
 if(reorder) f.host.reorderSheet("Target",0);
 f.host.resetWrites();const checked=await check(f);expect(checked.outcome).toBe("applied");expect(f.host.writes()).toEqual([]);
 f.snapshot=checked.checkpoint!;const result=await resume(f);
 expect(f.host.writes().filter(w=>w.kind==="formulas").map(w=>`${w.sheet}!${w.address}`)).toEqual(["Target!A3"]);
 expect([1,2,3].map(i=>f.host.cell("Target",`A${i}`))).toEqual(["=1*10","=2*10","=3*10"]);
 await undoExecution(result.undoSnapshot!);expect([1,2,3].map(i=>f.host.cell("Target",`A${i}`))).toEqual(["old1","old2","old3"]);
});
it("same-name same-content replacement rejects reconcile, suffix, confirm and discard without setters",async()=>{
 const f=await interrupted();replace(f);
 await expect(check(f)).rejects.toThrow("替换");await expect(resume(f)).rejects.toThrow("替换");
 await expect(Excel.run(context=>assertUndoPostState(context,f.snapshot))).rejects.toThrow("替换");
 await expect(undoExecution(f.snapshot)).rejects.toThrow("替换");expect(f.host.writes()).toEqual([]);
 expect(f.snapshot.completedActionCount).toBe(1);expect(f.snapshot.uncertainActionIndexes).toEqual([1]);
});
it("replacement during awaited action registration is stopped before the actual setter",async()=>{
 const f=await interrupted();await expect(resume(f,()=>replace(f))).rejects.toThrow("替换");expect(f.host.writes()).toEqual([]);
});
it("all targets are prechecked before suffix or discard; replacing only the final target changes none",async()=>{
 const f=await interrupted(true);replace(f,"Other");
 await expect(resume(f)).rejects.toThrow("替换");await expect(undoExecution(f.snapshot)).rejects.toThrow("替换");
 expect(f.host.writes()).toEqual([]);expect(f.host.cell("Target","A1")).toBe("=1*10");
});
it("legacy name-only material is readable but cannot manufacture historical target identity",async()=>{
 const f=await interrupted();delete f.plan.targetWorksheetEvidence;delete f.snapshot.targetWorksheetEvidence; f.snapshot.ranges.forEach(r=>delete r.sheetId);
 await expect(check(f)).rejects.toThrow("旧任务缺少");await expect(resume(f)).rejects.toThrow("旧任务缺少");
 await expect(undoExecution(f.snapshot)).rejects.toThrow("旧任务缺少");expect(f.host.writes()).toEqual([]);
});
it("trusted persisted prewrite range IDs can supply a legacy binding without reading new IDs",async()=>{
 const f=await interrupted();delete f.plan.targetWorksheetEvidence;delete f.snapshot.targetWorksheetEvidence;
 const checked=await check(f);expect(checked.outcome).toBe("applied");expect(f.host.writes()).toEqual([]);
 const result=await resume(f);expect(f.host.writes().filter(w=>w.kind==="formulas").map(w=>w.address)).toEqual(["A3"]);
 expect(result.undoSnapshot?.targetWorksheetEvidence?.targets[0].name).toBe("Target");
});
it("conflicting IDs in durable plan and before snapshots are not resolved by choosing either one",async()=>{
 const f=await interrupted();f.snapshot.ranges[0].sheetId="another-sheet";
 await expect(check(f)).rejects.toThrow("冲突");await expect(undoExecution(f.snapshot)).rejects.toThrow("冲突");expect(f.host.writes()).toEqual([]);
});
it("documented Mac ID reuse cannot be treated as persistent target identity",async()=>{
 const f=await interrupted();vi.stubGlobal("Office",{...Office,PlatformType:{Mac:"Mac"},context:{...Office.context,platform:"Mac"}});
 await expect(check(f)).rejects.toThrow("复用");await expect(resume(f)).rejects.toThrow("复用");expect(f.host.writes()).toEqual([]);
});
