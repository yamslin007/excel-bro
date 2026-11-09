import {beforeEach,expect,it,vi} from "vitest";
import {resetCalculatedReads} from "@excel-bro/core/calculatedResultEvidence";
import {calculatedFixture} from "./wpsCalculatedResume.testHost";
import {operationId,recoveryChannel} from "./wpsResume.testHost";
import {executeWpsPlan,prepareWpsResume,undoWpsExecution,wpsResumeContextOutcome} from "./wpsPlanExecutor";
import {ensureWpsRecoveryMaterial} from "./wpsRecoveryPackage";
import {inspectWpsRecoveryStateDetail} from "./wpsRecoveryInspection";
import {resumeWpsExecution} from "./wpsExecutionResume";
import * as ledger from "./wpsExecutionLedger";
import {resetBackendRecovery,backendRecovery} from "./wpsRecoveryStore.testHost";
import type {WpsExecutionState} from "../../excel-addin/src/contracts";
vi.mock("../../excel-addin/src/api",async original=>{
 const actual=await original<typeof import("../../excel-addin/src/api")>();const store=await import("./wpsRecoveryStore.testHost");
 return {...actual,reportWpsHostWrites:vi.fn(async()=>({})),saveExecutionRecoveryPackage:vi.fn((id:string,text:string)=>store.backendSave(id,text)),loadExecutionRecoveryPackage:vi.fn((id:string)=>store.backendLoad(id)),deleteExecutionRecoveryPackage:vi.fn((id:string)=>store.backendRemove(id))};
});
vi.mock("./wpsExecutionLedger",async original=>({...await original<typeof import("./wpsExecutionLedger")>(),claimWpsExecutionResume:vi.fn(),startWpsAction:vi.fn(),completeWpsAction:vi.fn(),finishWpsExecution:vi.fn(),suspendWpsExecution:vi.fn()}));
beforeEach(()=>{vi.clearAllMocks();resetBackendRecovery();resetCalculatedReads();});
async function interrupted(mode:"lost"|"ack"="lost"){
 const f=calculatedFixture();expect(wpsResumeContextOutcome(f.prepared).context?.version).toBe(4);
 await expect(executeWpsPlan(f.application,f.prepared,undefined,undefined,async(phase,c)=>{if(mode==="lost" ? phase==="after"&&c.actionIndex===1 : phase==="before"&&c.actionIndex===2)throw new Error("fixture interruption");},operationId,{taskId:"task-1",...recoveryChannel})).rejects.toThrow("fixture interruption");
 f.storage.clear();resetCalculatedReads();return f;
}
it.each(["lost","ack"] as const)("calculated result %s receipts: immutable package, readonly inspection, suffix only, all three undo",async mode=>{
 const f=await interrupted(mode);expect(f.writes).toEqual(["Target!A1","Target!A2"]);
 const state={...f.state,nextActionIndex:mode==="lost"?1:2,inFlightActionIndex:mode==="lost"?1:null,requiresReconciliation:mode==="lost"};
 expect((await ensureWpsRecoveryMaterial({...f.application},state)).kind).toBe("package");
 expect(inspectWpsRecoveryStateDetail(f.application,state,[1,2]).outcome).toBe(mode==="lost"?"completed":"not_started");expect(f.writes).toHaveLength(2);
 const ready={...state,nextActionIndex:2,inFlightActionIndex:null,requiresReconciliation:false};
 await ensureWpsRecoveryMaterial(f.application,ready);
 let current:WpsExecutionState={...ready,ownerActive:true,ownerToken:"owner",revision:8};
 vi.mocked(ledger.claimWpsExecutionResume).mockImplementation(async()=>current);
 vi.mocked(ledger.startWpsAction).mockImplementation(async(_id,req)=>{current={...current,inFlightActionIndex:req.actionIndex,revision:current.revision+1};return current;});
 vi.mocked(ledger.completeWpsAction).mockImplementation(async(_id,req)=>{current={...current,inFlightActionIndex:null,nextActionIndex:req.actionIndex+1,revision:current.revision+1};return current;});
 vi.mocked(ledger.finishWpsExecution).mockImplementation(async()=>({...current,status:"completed"}));
 await resumeWpsExecution(f.application,ready,()=>[1,2]);
 expect(f.writes).toEqual(["Target!A1","Target!A2","Target!A3"]);
 expect([1,2,3].map(i=>f.cells.get(`Target!A${i}`))).toEqual([5,10,15]);
 await undoWpsExecution(f.application,operationId);
 expect([1,2,3].map(i=>f.cells.get(`Target!A${i}`))).toEqual(["old1","old2","old3"]);
});
it.each(["source","completed","pending","material","expired","authorization"])("reopened %s conflict refuses without new setters",async kind=>{
 const f=await interrupted();
 if(kind==="source")f.cells.set("Source!A2",9);
 if(kind==="completed")f.cells.set("Target!A1","manual");
 if(kind==="pending")f.cells.set("Target!A3","manual");
 if(kind==="material")backendRecovery().remove(operationId);
 if(kind==="expired")backendRecovery().forceExpire(operationId);
 const state={...f.state,nextActionIndex:2,inFlightActionIndex:null,requiresReconciliation:false};
 await ensureWpsRecoveryMaterial(f.application,state);
 expect(()=>prepareWpsResume(f.application,state,kind==="authorization"?[2]:[1,2])).toThrow();expect(f.writes).toHaveLength(2);
 if(kind==="source") expect(inspectWpsRecoveryStateDetail(f.application,state,[1,2]).code).toBe("calculated_source_changed");
});
it("calculation-time baseline also rejects a change before the first setter",async()=>{
 const f=calculatedFixture(); f.cells.set("Source!A1",50);
 await expect(executeWpsPlan(f.application,f.prepared,undefined,undefined,undefined,operationId,{taskId:"task-1",...recoveryChannel})).rejects.toThrow("来源");
 expect(f.writes).toEqual([]);
});
it("an old result reference without historical inputs cannot mint a resume context",()=>{
 const f=calculatedFixture();delete f.prepared.plan.calculatedResultEvidence;
 expect(wpsResumeContextOutcome(f.prepared)).toEqual({context:null,reason:expect.stringContaining("生成本次计算结果时")});
 expect(f.writes).toEqual([]);
});
it("identical before/after calculated target cannot prove a lost receipt",async()=>{
 const f=calculatedFixture(true);
 await expect(executeWpsPlan(f.application,f.prepared,undefined,undefined,async(phase,c)=>{if(phase==="after"&&c.actionIndex===1)throw new Error("lost");},operationId,{taskId:"task-1",...recoveryChannel})).rejects.toThrow("lost");
 f.storage.clear();resetCalculatedReads();
 const state={...f.state,nextActionIndex:1,inFlightActionIndex:1,requiresReconciliation:true};
 await ensureWpsRecoveryMaterial(f.application,state);
 const result=inspectWpsRecoveryStateDetail(f.application,state,[1,2]);
 expect(result.outcome).toBe("unknown");expect(result.code).toBe("calculated_target_indistinguishable");expect(f.writes).toEqual(["Target!A1","Target!A2"]);
});
