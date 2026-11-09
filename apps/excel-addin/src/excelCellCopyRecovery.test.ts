import {afterEach,beforeEach,expect,it,vi} from "vitest";
import {officeQueryFixture,cellCopyRows} from "./queryRecovery.testHost";
import {resetCalculatedReads} from "@excel-bro/core/calculatedResultEvidence";
import {executePlan,reconcileOfficeRangeAction,currentOfficeWorkbookIdentity,undoExecution,type PlanExecutionError} from "./excel";
import type {ExecutionUndoSnapshot} from "./contracts";
beforeEach(resetCalculatedReads);afterEach(()=>vi.unstubAllGlobals());
async function interrupted() {
 const f=await officeQueryFixture(true,true);
 expect(f.result.rows).toEqual([[17.125],[-28.75],[309.5]]);
 expect(f.plan.actions).toEqual([2,3,4].map((r,i)=>({type:"writeValues",sheet:"Target",range:`B${r}`,values:[[cellCopyRows[i+1][1]]]})));
 let checkpoint:ExecutionUndoSnapshot|undefined;
 try {await executePlan(f.plan,{authorizedSheetNames:["Source","Target"],operationId:"cells-op",recovery:{startActionIndex:0,
   onBeforeAction:async()=>{},onActionCompleted:async({actionIndex})=>{if(actionIndex===1)throw new Error("lost cell receipt");}}});}
 catch(e){expect((e as Error).message).toContain("lost cell receipt");checkpoint=(e as PlanExecutionError).undoSnapshot??undefined;}
 expect(checkpoint).toBeDefined();
 expect(f.setters.map(s=>s.target)).toEqual(["B2","B3"]);
 resetCalculatedReads();f.host.resetWrites();
 return {...f,plan:JSON.parse(JSON.stringify(f.plan)),checkpoint:JSON.parse(JSON.stringify(checkpoint!)) as ExecutionUndoSnapshot};
}
async function check(f:Awaited<ReturnType<typeof interrupted>>) {
 return reconcileOfficeRangeAction({plan:f.plan,operationId:"cells-op",workbookIdentity:currentOfficeWorkbookIdentity()!,
 authorizedSheetNames:["Source","Target"],actionIndex:1,before:f.checkpoint.ranges.find(r=>r.actionIndex===1)!,previous:f.checkpoint});
}
it("address read keeps first value; persisted evidence backfills without setter, only suffix writes, whole undo",async()=>{
 const f=await interrupted();const verdict=await check(f);expect(verdict.outcome).toBe("applied");expect(f.host.writes()).toEqual([]);
 const end=await executePlan(f.plan,{authorizedSheetNames:["Source","Target"],operationId:"cells-op",recovery:{startActionIndex:2,undoSnapshot:verdict.checkpoint!,onBeforeAction:async()=>{},onActionCompleted:async()=>{}}});
 expect(f.setters).toEqual([2,3,4].map((r,i)=>({target:`B${r}`,value:[[cellCopyRows[i+1][1]]]})));
 expect(f.host.matrix("Source","A1:B4")).toEqual(cellCopyRows);
 expect(f.host.matrix("Target","A2:A4")).toEqual([["keep"],["keep"],["keep"]]);
 expect(f.host.writes().filter(w=>w.kind==="values").map(w=>w.address)).toEqual(["B4"]);
 await undoExecution(end.undoSnapshot!);
 expect(f.host.matrix("Target","B2:B4")).toEqual([[-101],[-202],[-303]]);
});
it.each(["source","written-target","pending-target"])("%s modification stops before any new setter",async fault=>{
 const f=await interrupted();
 f.host.setCell(fault==="source"?"Source":"Target",fault==="pending-target"?"B4":"B3",991.75);
 const before=f.setters.length;
 if(fault==="source")await expect(check(f)).rejects.toThrow();
 else if(fault==="written-target")expect((await check(f)).outcome).toBe("unknown");
 else {const v=await check(f);await expect(executePlan(f.plan,{authorizedSheetNames:["Source","Target"],operationId:"cells-op",recovery:{startActionIndex:2,undoSnapshot:v.checkpoint!,onBeforeAction:async()=>{},onActionCompleted:async()=>{}}})).rejects.toThrow();}
 expect(f.setters).toHaveLength(before);
});
it("source changes after actual query but before first write: zero setters",async()=>{
 const f=await officeQueryFixture(true,true);f.host.setCell("Source","B2",-917.125);
 await expect(executePlan(f.plan,{authorizedSheetNames:["Source","Target"]})).rejects.toThrow();
 expect(f.setters).toEqual([]);
});

it("disposal inspection is read-only and independent of changed sources",async()=>{
 const f=await interrupted();f.host.setCell("Source","B2",901.75);
 const check=()=>reconcileOfficeRangeAction({plan:f.plan,operationId:"cells-op",workbookIdentity:currentOfficeWorkbookIdentity()!,authorizedSheetNames:["Source","Target"],actionIndex:1,before:f.checkpoint.ranges.find(r=>r.actionIndex===1)!,previous:f.checkpoint,purpose:"inspect-written"});
 expect((await check()).outcome).toBe("applied");expect(f.setters).toHaveLength(2);
 f.host.setCell("Target","B3",-202);
 expect((await check()).outcome).toBe("not_applied");expect(f.setters).toHaveLength(2);
 f.host.setCell("Target","B3",888);
 expect((await check()).outcome).toBe("unknown");expect(f.setters).toHaveLength(2);
});

it("latest copy reads current source, updates B2/skips B3/fills B4 and undoes ONLY update",async()=>{
 const f=await interrupted();f.host.setCell("Source","B2",901.75);
 const {prepareOfficeLatestCopy}=await import("./cellCopyLatest");
 const state={operationId:"cells-op",taskId:"task-1",workbookIdentity:currentOfficeWorkbookIdentity()!,plan:f.plan,
  authorizedSheetNames:["Source","Target"],allowedExternalFiles:[],status:"needs_reconciliation" as const,revision:5,nextActionIndex:1,inFlightActionIndex:1,
  beforeSnapshot:f.checkpoint.ranges[1],checkpoint:{...f.checkpoint,ranges:[f.checkpoint.ranges[0]]},canResume:true,requiresReconciliation:true};
 const draft=await prepareOfficeLatestCopy(JSON.parse(JSON.stringify(state)),["Source","Target"]);
 expect(draft.noWrite).toBe(false);expect(draft.plan.actions.map(a=>"range"in a?a.range:"")).toEqual(["B2","B4"]);
 const done=await executePlan(draft.plan,{authorizedSheetNames:["Source","Target"],operationId:"latest-op",recovery:{startActionIndex:0,onBeforeAction:async()=>{},onActionCompleted:async()=>{}}});
 expect(f.setters.slice(2)).toEqual([{target:"B2",value:[[901.75]]},{target:"B4",value:[[309.5]]}]);
 expect(f.host.matrix("Target","B2:B4")).toEqual([[901.75],[-28.75],[309.5]]);
 await undoExecution(done.undoSnapshot!);
 expect(f.host.matrix("Target","B2:B4")).toEqual([[17.125],[-28.75],[-303]]);
 expect(f.host.matrix("Source","B2:B4")).toEqual([[901.75],[-28.75],[309.5]]);
});
it.each(["written","pending"])("latest copy refuses %s target conflict before first setter",async fault=>{
 const f=await interrupted();f.host.setCell("Source","B2",901.75);f.host.setCell("Target",fault==="written"?"B2":"B4",888);
 const {prepareOfficeLatestCopy}=await import("./cellCopyLatest");
 const state={operationId:"cells-op",taskId:"task-1",workbookIdentity:currentOfficeWorkbookIdentity()!,plan:f.plan,authorizedSheetNames:["Source","Target"],allowedExternalFiles:[],status:"needs_reconciliation" as const,revision:5,nextActionIndex:1,inFlightActionIndex:1,beforeSnapshot:f.checkpoint.ranges[1],checkpoint:{...f.checkpoint,ranges:[f.checkpoint.ranges[0]]},canResume:true,requiresReconciliation:true};
 await expect(prepareOfficeLatestCopy(state,["Source","Target"])).rejects.toThrow();expect(f.setters).toHaveLength(2);
});

it.each(["source-after-read","skipped-target-after-read","zero"])("latest %s has exact write boundary",async mode=>{
 const f=await interrupted();f.host.setCell("Source",mode==="zero"?"B4":"B2",mode==="zero"?-303:901.75);
 const {prepareOfficeLatestCopy}=await import("./cellCopyLatest");
 const state={operationId:"cells-op",taskId:"task-1",workbookIdentity:currentOfficeWorkbookIdentity()!,plan:f.plan,authorizedSheetNames:["Source","Target"],allowedExternalFiles:[],status:"failed" as const,revision:5,nextActionIndex:mode==="zero"?2:1,inFlightActionIndex:mode==="zero"?null:1,beforeSnapshot:mode==="zero"?null:f.checkpoint.ranges[1],checkpoint:mode==="zero"?f.checkpoint:{...f.checkpoint,ranges:[f.checkpoint.ranges[0]]},canResume:true,requiresReconciliation:mode!=="zero"};
 const draft=await prepareOfficeLatestCopy(state,["Source","Target"]);
 if(mode==="zero"){expect(draft.noWrite).toBe(true);expect(f.setters).toHaveLength(2);return;}
 f.host.setCell(mode==="source-after-read"?"Source":"Target","B3",888);
 await expect(executePlan(draft.plan,{authorizedSheetNames:["Source","Target"],operationId:"latest-op",recovery:{startActionIndex:0,onBeforeAction:async()=>{},onActionCompleted:async()=>{}}})).rejects.toThrow();
 expect(f.setters).toHaveLength(2);
});

it("legacy complete undo material works independently of missing latest-copy target baselines",async()=>{
 const f=await interrupted();
 const plan=JSON.parse(JSON.stringify(f.plan));delete plan.calculatedResultEvidence.targets;delete plan.calculatedResultEvidence.cellCopy;
 const state={operationId:"cells-op",taskId:"task-1",workbookIdentity:currentOfficeWorkbookIdentity()!,plan,authorizedSheetNames:["Source","Target"],allowedExternalFiles:[],status:"failed" as const,revision:5,nextActionIndex:1,inFlightActionIndex:1,beforeSnapshot:f.checkpoint.ranges[1],checkpoint:{...f.checkpoint,ranges:[f.checkpoint.ranges[0]]},canResume:true,requiresReconciliation:true};
 const {inspectOfficeCellCopy}=await import("./cellCopyLatest");
 const checked=await inspectOfficeCellCopy(state,["Source","Target"],"restore");
 expect(checked.writtenCount).toBe(2);expect(checked.snapshot?.ranges).toHaveLength(2);expect(f.setters).toHaveLength(2);
 await expect(inspectOfficeCellCopy(state,["Source","Target"])).rejects.toThrow("缺少待写目标证据");
});
