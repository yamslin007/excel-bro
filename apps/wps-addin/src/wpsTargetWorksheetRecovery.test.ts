import {beforeEach,expect,it,vi} from "vitest";
import {fixture,operationId,recoveryChannel} from "./wpsResume.testHost";
import {executeWpsPlan,prepareWpsPlan,prepareWpsResume,undoWpsExecution,inspectWpsConfirmedResult} from "./wpsPlanExecutor";
import {ensureWpsRecoveryMaterial} from "./wpsRecoveryPackage";
import {inspectWpsRecoveryStateDetail} from "./wpsRecoveryInspection";
import {resumeWpsExecution} from "./wpsExecutionResume";
import {resetBackendRecovery} from "./wpsRecoveryStore.testHost";
import * as ledger from "./wpsExecutionLedger";
vi.mock("../../excel-addin/src/api",async original=>{
 const actual=await original<typeof import("../../excel-addin/src/api")>(),store=await import("./wpsRecoveryStore.testHost");
 return {...actual,reportWpsHostWrites:vi.fn(async()=>({})),saveExecutionRecoveryPackage:vi.fn((id:string,text:string)=>store.backendSave(id,text)),
 loadExecutionRecoveryPackage:vi.fn((id:string)=>store.backendLoad(id)),deleteExecutionRecoveryPackage:vi.fn((id:string)=>store.backendRemove(id))};
});
vi.mock("./wpsExecutionLedger",async original=>({...await original<typeof import("./wpsExecutionLedger")>(),
 claimWpsExecutionResume:vi.fn(),startWpsAction:vi.fn(),completeWpsAction:vi.fn(),finishWpsExecution:vi.fn(),suspendWpsExecution:vi.fn()}));
beforeEach(()=>{vi.clearAllMocks();resetBackendRecovery();});
async function interrupted() {
 const f=fixture();await expect(executeWpsPlan(f.application,f.prepared,undefined,undefined,async(phase,c)=>{
   if(phase==="after"&&c.actionIndex===1)throw new Error("lost receipt");
 },operationId,{taskId:"task-1",...recoveryChannel})).rejects.toThrow("lost receipt");
 f.storage.clear();f.writes.length=0;
 const state=JSON.parse(JSON.stringify({...f.state,nextActionIndex:1,inFlightActionIndex:1,requiresReconciliation:true}));
 return {...f,state};
}
function replace(f:Awaited<ReturnType<typeof interrupted>>) {f.sheets[1]={...f.sheets[1],SId:999};}
function lease(f:Awaited<ReturnType<typeof interrupted>>,duringClaim?:()=>void) {
 let state={...f.state,nextActionIndex:2,inFlightActionIndex:null,requiresReconciliation:false};
 vi.mocked(ledger.claimWpsExecutionResume).mockImplementation(async()=>{duringClaim?.();state={...state,ownerToken:"owner",revision:9};return state;});
 vi.mocked(ledger.startWpsAction).mockImplementation(async(_id,r)=>{state={...state,inFlightActionIndex:r.actionIndex,revision:10};return state;});
 vi.mocked(ledger.completeWpsAction).mockImplementation(async(_id,r)=>{state={...state,nextActionIndex:r.actionIndex+1,inFlightActionIndex:null,revision:11};return state;});
 vi.mocked(ledger.finishWpsExecution).mockImplementation(async()=>({...state,status:"completed"}));return state;
}
it.each([false,true])("formal package reopening, lost receipt readonly, reorder=%s: suffix writes only A3; discard restores all three",async reorder=>{
 const f=await interrupted();if(reorder) f.sheets.reverse();
 expect((await ensureWpsRecoveryMaterial(f.application,f.state)).kind).toBe("package");
 expect(inspectWpsRecoveryStateDetail(f.application,f.state,[1,2]).outcome).toBe("completed");expect(f.writes).toEqual([]);
 const state=lease(f);await resumeWpsExecution(f.application,state,()=>[1,2]);
 expect(f.writes).toEqual(["Target!A3"]);expect([1,2,3].map(i=>f.cells.get(`Target!A${i}`))).toEqual([10,20,30]);
 await undoWpsExecution(f.application,operationId);expect(f.writes.slice(1)).toEqual(["Target!A3","Target!A2","Target!A1"]);
 expect([1,2,3].map(i=>f.cells.get(`Target!A${i}`))).toEqual(["old1","old2","old3"]);
});
it("same-name same-position same-content replacement cannot hydrate, reconcile, resume, confirm or discard",async()=>{
 const f=await interrupted();replace(f);
 expect(await ensureWpsRecoveryMaterial(f.application,f.state)).toMatchObject({kind:"unavailable",detail:expect.stringContaining("替换")});
 expect(inspectWpsRecoveryStateDetail(f.application,f.state,[1,2])).toMatchObject({outcome:"unknown",code:"target_identity_replaced"});
 expect(()=>prepareWpsResume(f.application,f.state,[1,2])).toThrow();expect(inspectWpsConfirmedResult(f.application,operationId).kind).toBe("unknown");
 await expect(undoWpsExecution(f.application,operationId)).rejects.toThrow();expect(f.writes).toEqual([]);
 expect(ledger.claimWpsExecutionResume).not.toHaveBeenCalled();expect(ledger.completeWpsAction).not.toHaveBeenCalled();
 expect(f.state.nextActionIndex).toBe(1);
});
it("replacement while claiming stops before action-start, setter or receipt",async()=>{
 const f=await interrupted();await ensureWpsRecoveryMaterial(f.application,f.state);
 await expect(resumeWpsExecution(f.application,lease(f,()=>replace(f)),()=>[1,2])).rejects.toThrow("替换");
 expect(f.writes).toEqual([]);expect(ledger.startWpsAction).not.toHaveBeenCalled();expect(ledger.completeWpsAction).not.toHaveBeenCalled();
});
it.each(["missing","sid","read"])("%s identity evidence stops with a specific cause and zero writes",async mode=>{
 const f=await interrupted();if(mode==="missing")delete f.state.descriptor.targetWorksheetEvidence;
 if(mode==="sid")delete f.sheets[1].SId;
 if(mode==="read")Object.defineProperty(f.sheets[1],"SId",{get(){throw new Error("host unavailable");}});
 expect(inspectWpsRecoveryStateDetail(f.application,f.state,[1,2]).code).toBe(`target_identity_${mode==="missing"?"missing":"unreadable"}`);
 expect(f.writes).toEqual([]);expect(f.state.nextActionIndex).toBe(1);
});
it("all targets, including the untouched third sheet, are checked before suffix or discard",async()=>{
 const f=fixture({sheetNames:["Source","One","Two","Three"]});
 const prepared=prepareWpsPlan(f.application,[1,2,3,4],{...f.prepared.plan,
   actions:["One","Two","Three"].map((sheet,i)=>({type:"writeValues",sheet,range:"A1",values:[[10*(i+1)]]}))},
   [{sheetName:"Source",range:"A1",values:[["private-source"]]}]);
 await expect(executeWpsPlan(f.application,prepared,undefined,undefined,async(phase,c)=>{
   if(phase==="after"&&c.actionIndex===1)throw new Error("lost receipt");
 },operationId,{taskId:"task-1",...recoveryChannel})).rejects.toThrow("lost receipt");
 f.storage.clear();f.writes.length=0;
 const state={...f.state,descriptor:ledger.wpsRecoveryDescriptor(prepared),nextActionIndex:2};
 expect((await ensureWpsRecoveryMaterial(f.application,state)).kind).toBe("package");
 f.sheets[3]={...f.sheets[3],SId:999};
 await expect(resumeWpsExecution(f.application,state,()=>[1,2,3,4])).rejects.toThrow("替换");
 await expect(undoWpsExecution(f.application,operationId)).rejects.toThrow("替换");
 expect(f.writes).toEqual([]);expect(f.cells.get("One!A1")).toBe(10);expect(ledger.claimWpsExecutionResume).not.toHaveBeenCalled();
});
it("the same SId under a renamed label does not open rename recovery",async()=>{
 const f=await interrupted();f.sheets[1].Name="Renamed";
 expect(inspectWpsRecoveryStateDetail(f.application,f.state,[1,2]).code).toBe("target_identity_renamed");expect(f.writes).toEqual([]);
});
