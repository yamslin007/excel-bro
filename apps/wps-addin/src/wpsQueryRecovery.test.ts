import {executeQueryTableData} from "../../excel-addin/src/dataTools";
import {queryRows,queryArguments} from "../../excel-addin/src/queryRecovery.testHost";
import {beforeEach,expect,it,vi} from "vitest";
import {resetCalculatedReads} from "@excel-bro/core/calculatedResultEvidence";
import {queryFixture} from "./wpsQueryRecovery.testHost";
import {operationId,recoveryChannel} from "./wpsResume.testHost";
import {executeWpsPlan,prepareWpsResume,undoWpsExecution} from "./wpsPlanExecutor";
import {ensureWpsRecoveryMaterial} from "./wpsRecoveryPackage";
import {inspectWpsRecoveryStateDetail} from "./wpsRecoveryInspection";
import {resetBackendRecovery,backendRecovery} from "./wpsRecoveryStore.testHost";
import {loadExecutionRecoveryPackage} from "../../excel-addin/src/api";
vi.mock("../../excel-addin/src/api",async original=>{
 const actual=await original<typeof import("../../excel-addin/src/api")>();const store=await import("./wpsRecoveryStore.testHost");
 return {...actual,reportWpsHostWrites:vi.fn(async()=>({})),saveExecutionRecoveryPackage:vi.fn((id:string,text:string)=>store.backendSave(id,text)),loadExecutionRecoveryPackage:vi.fn((id:string)=>store.backendLoad(id)),deleteExecutionRecoveryPackage:vi.fn((id:string)=>store.backendRemove(id))};
});
beforeEach(()=>{vi.clearAllMocks();resetBackendRecovery();resetCalculatedReads();});
async function interrupted(fixed=false) {
 const f=await queryFixture(fixed);expect(f.prepared.plan.calculatedResultEvidence?.version).toBe(3);
 await expect(executeWpsPlan(f.application,f.prepared,undefined,undefined,async(phase,c)=>{
   if(phase==="after"&&c.actionIndex===1)throw new Error("lost query receipt");
 },operationId,{taskId:"task-1",...recoveryChannel})).rejects.toThrow("lost query receipt");
 expect(f.setters).toHaveLength(2);f.storage.clear();resetCalculatedReads();
 return {...f,state:{...f.state,nextActionIndex:1,inFlightActionIndex:1,requiresReconciliation:true}};
}
it.each([false,true])("real query and backend compiler resume/undo, fixed=%s",async fixed=>{
 const f=await interrupted(fixed);await ensureWpsRecoveryMaterial(f.application,f.state);
 expect(inspectWpsRecoveryStateDetail(f.application,f.state,[1,2]).outcome).toBe("completed");expect(f.setters).toHaveLength(2);
 const ready={...f.state,nextActionIndex:2,inFlightActionIndex:null,requiresReconciliation:false};await ensureWpsRecoveryMaterial(f.application,ready);
 const {record,prepared}=prepareWpsResume(f.application,ready,[1,2]);
 await executeWpsPlan(f.application,prepared,undefined,undefined,undefined,operationId,{resume:{record,startActionIndex:2,check:()=>{}}});
 expect(f.setters).toEqual(f.prepared.plan.actions.map((a:any,i)=>({target:`${i+1}:1`,value:a.values})));
 await undoWpsExecution(f.application,operationId);expect([1,2,3].map(i=>[f.cells.get(`Target!A${i}`),f.cells.get(`Target!B${i}`)])).toEqual([["old1","v1"],["old2","v2"],["old3","v3"]]);
});
it.each(["nonmatch","exit","amount","same-total","append","missing"])("candidate %s stops without supplement or setter",async mode=>{
 const f=await interrupted();
 if(mode==="nonmatch"){f.cells.set("Source!B5","已完成");expect(f.source.Range!("A2:C4").Value2).toEqual(queryRows.slice(1,4));}
 if(mode==="exit")f.cells.set("Source!B2","待处理");
 if(mode==="amount")f.cells.set("Source!C2",99);
 if(mode==="same-total"){f.cells.set("Source!C2",6);f.cells.set("Source!C6",-1);expect(executeQueryTableData({id:"oracle",tool:"query_table",arguments:queryArguments() as never},[{name:"Source",values:f.source.Range!("A1:C6").Value2 as never,origin:{row:1,column:1}}]).rows).toEqual(f.result.rows);}
 if(mode==="append"){f.cells.set("Source!A7","丁");f.cells.set("Source!B7","已完成");f.cells.set("Source!C7",77);}
 if(mode==="missing") {
   const stored=backendRecovery().load(operationId)!,body=JSON.parse(stored.packageJson);delete body.sourceEvidence.calculatedResultEvidence.sources[0].readEvidence;
   vi.mocked(loadExecutionRecoveryPackage).mockResolvedValueOnce({...stored,packageJson:JSON.stringify(body)});
 }
 const material=await ensureWpsRecoveryMaterial(f.application,f.state);
 if(mode==="missing") {expect(material.kind).toBe("unavailable");expect(f.setters).toHaveLength(2);return;}
 expect(inspectWpsRecoveryStateDetail(f.application,f.state,[1,2]).outcome).toBe("unknown");
 expect(()=>prepareWpsResume(f.application,f.state,[1,2])).toThrow();expect(f.setters).toHaveLength(2);
});
it("fixed query ignores appended matching row",async()=>{
 const f=await interrupted(true);f.cells.set("Source!B7","已完成");f.cells.set("Source!C7",77);
 await ensureWpsRecoveryMaterial(f.application,f.state);expect(inspectWpsRecoveryStateDetail(f.application,f.state,[1,2]).outcome).toBe("completed");
 const ready={...f.state,nextActionIndex:2,inFlightActionIndex:null,requiresReconciliation:false};await ensureWpsRecoveryMaterial(f.application,ready);
 const {record,prepared}=prepareWpsResume(f.application,ready,[1,2]);
 await executeWpsPlan(f.application,prepared,undefined,undefined,undefined,operationId,{resume:{record,startActionIndex:2,check:()=>{}}});expect(f.setters).toHaveLength(3);
});
it("filter edit before first setter stops all writes",async()=>{
 const f=await queryFixture();f.cells.set("Source!B5","已完成");
 await expect(executeWpsPlan(f.application,f.prepared,undefined,undefined,undefined,operationId,{taskId:"task-1",...recoveryChannel})).rejects.toThrow();expect(f.setters).toEqual([]);
});
