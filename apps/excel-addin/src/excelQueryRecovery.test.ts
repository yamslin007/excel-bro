import {executeQueryTableData} from "./dataTools";
import {queryRows} from "./queryRecovery.testHost";
import {afterEach,beforeEach,expect,it,vi} from "vitest";
import {officeQueryFixture} from "./queryRecovery.testHost";
import {resetCalculatedReads} from "@excel-bro/core/calculatedResultEvidence";
import {executePlan,reconcileOfficeRangeAction,currentOfficeWorkbookIdentity,undoExecution,type PlanExecutionError} from "./excel";
import type {ExecutionUndoSnapshot} from "./contracts";
beforeEach(resetCalculatedReads);afterEach(()=>vi.unstubAllGlobals());
async function interrupted(fixed=false) {
 const f=await officeQueryFixture(fixed);let checkpoint:ExecutionUndoSnapshot|null|undefined;
 expect(f.plan.calculatedResultEvidence?.version).toBe(3);expect(f.plan.actions).toHaveLength(3);
 try {await executePlan(f.plan,{authorizedSheetNames:["Source","Target"],operationId:"query-op",recovery:{startActionIndex:0,
   onBeforeAction:async()=>{},onActionCompleted:async({actionIndex})=>{if(actionIndex===1)throw new Error("lost query receipt");}}});}
 catch(error){expect((error as Error).message).toContain("lost query receipt");checkpoint=(error as PlanExecutionError).undoSnapshot;}
 expect(f.setters).toHaveLength(2);resetCalculatedReads();f.host.resetWrites();
 return {...f,plan:JSON.parse(JSON.stringify(f.plan)),checkpoint:checkpoint!};
}
async function check(f:Awaited<ReturnType<typeof interrupted>>) {
 return reconcileOfficeRangeAction({plan:f.plan,operationId:"query-op",workbookIdentity:currentOfficeWorkbookIdentity()!,
   authorizedSheetNames:["Source","Target"],actionIndex:1,before:f.checkpoint.ranges.find(r=>r.actionIndex===1)!,previous:f.checkpoint});
}
it.each([false,true])("real query → actual backend compiler → lost receipt → suffix and full undo, fixed=%s",async fixed=>{
 const f=await interrupted(fixed);const verified=await check(f);expect(verified.outcome).toBe("applied");expect(f.host.writes()).toEqual([]);
 const end=await executePlan(f.plan,{authorizedSheetNames:["Source","Target"],operationId:"query-op",recovery:{startActionIndex:2,undoSnapshot:verified.checkpoint!,onBeforeAction:async()=>{},onActionCompleted:async()=>{}}});
 expect(f.setters).toEqual(f.plan.actions.map((a:any)=>({target:a.range,value:a.values})));
 expect(f.host.writes().filter(w=>w.kind==="values").map(w=>w.address)).toEqual(["A3:B3"]);
 await undoExecution(end.undoSnapshot!);expect([1,2,3].map(i=>[f.host.cell("Target",`A${i}`),f.host.cell("Target",`B${i}`)])).toEqual([["old1","v1"],["old2","v2"],["old3","v3"]]);
});
it.each(["nonmatch","exit","amount","same-total","append","missing"])("candidate %s change stops before backfill or setter",async mode=>{
 const f=await interrupted();
 if(mode==="nonmatch"){f.host.setCell("Source","B5","已完成");expect(f.host.matrix("Source","A2:C4")).toEqual(queryRows.slice(1,4));}
 if(mode==="exit")f.host.setCell("Source","B2","待处理");
 if(mode==="amount")f.host.setCell("Source","C2",99);
 if(mode==="same-total"){f.host.setCell("Source","C2",6);f.host.setCell("Source","C6",-1);expect(executeQueryTableData({id:"oracle",tool:"query_table",arguments:f.args as never},[{name:"Source",values:f.host.matrix("Source","A1:C6"),origin:{row:1,column:1}}]).rows).toEqual(f.result.rows);}
 if(mode==="append"){f.host.setCell("Source","A7","丁");f.host.setCell("Source","B7","已完成");f.host.setCell("Source","C7",77);}
 if(mode==="missing")delete f.plan.calculatedResultEvidence.sources[0].readEvidence;
 await expect(check(f)).rejects.toThrow();expect(f.host.writes()).toEqual([]);expect(f.setters).toHaveLength(2);
});
it("fixed query ignores an appended matching row outside its candidate region",async()=>{
 const f=await interrupted(true);f.host.setCell("Source","B7","已完成");f.host.setCell("Source","C7",77);
 const result=await check(f);expect(result.outcome).toBe("applied");
 await executePlan(f.plan,{authorizedSheetNames:["Source","Target"],operationId:"query-op",recovery:{startActionIndex:2,undoSnapshot:result.checkpoint!,onBeforeAction:async()=>{},onActionCompleted:async()=>{}}});expect(f.setters).toHaveLength(3);
});
it("filter changes after query before the first write: zero setters",async()=>{
 const f=await officeQueryFixture();f.host.setCell("Source","B5","已完成");
 await expect(executePlan(f.plan,{authorizedSheetNames:["Source","Target"]})).rejects.toThrow();expect(f.setters).toEqual([]);
});
