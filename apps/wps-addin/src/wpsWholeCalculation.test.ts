import {beforeEach,expect,it,vi} from "vitest";
import {resetCalculatedReads} from "@excel-bro/core/calculatedResultEvidence";
import {wholeCalculationFixture} from "./wpsWholeCalculation.testHost";
import {operationId,recoveryChannel} from "./wpsResume.testHost";
import {executeWpsPlan,prepareWpsResume,undoWpsExecution,wpsResumeContextOutcome} from "./wpsPlanExecutor";
import {ensureWpsRecoveryMaterial} from "./wpsRecoveryPackage";
import {inspectWpsRecoveryStateDetail} from "./wpsRecoveryInspection";
import {resumeWpsExecution} from "./wpsExecutionResume";
import * as ledger from "./wpsExecutionLedger";
import {resetBackendRecovery,backendRecovery} from "./wpsRecoveryStore.testHost";
import type {WpsExecutionState} from "../../excel-addin/src/contracts";
import {matrixFingerprintV2} from "./wpsPlanExecutor";
import {normalizeWpsMatrix} from "./wpsWorkbookReader";
import {readWpsWholeSheetInput} from "./wpsWholeSheetInput";
import {loadExecutionRecoveryPackage} from "../../excel-addin/src/api";
vi.mock("../../excel-addin/src/api",async original=>{
 const actual=await original<typeof import("../../excel-addin/src/api")>();const store=await import("./wpsRecoveryStore.testHost");
 return {...actual,reportWpsHostWrites:vi.fn(async()=>({})),saveExecutionRecoveryPackage:vi.fn((id:string,text:string)=>store.backendSave(id,text)),loadExecutionRecoveryPackage:vi.fn((id:string)=>store.backendLoad(id)),deleteExecutionRecoveryPackage:vi.fn((id:string)=>store.backendRemove(id))};
});
it.each(["append","delete","value","blank-tail","identity","no-id"])("whole input %s stops reconciliation and suffix with zero new setters",async kind=>{
 const f=await interrupted("ack");
 const range=f.source.Range!("A1:B20"),old=matrixFingerprintV2(normalizeWpsMatrix(range.Value2,20,2),normalizeWpsMatrix(range.Value2,20,2));
 if(kind==="append")f.cells.set("Source!A21",77);
 if(kind==="blank-tail")f.cells.set("Source!A21",null);
 if(kind==="delete"){f.cells.delete("Source!A20");f.cells.delete("Source!B20");}
 if(kind==="value")f.cells.set("Source!A2",99);
 if(kind==="identity")f.source.SId="new-sheet";
 if(kind==="no-id")f.source.SId=undefined;
 if(["append","delete","blank-tail"].includes(kind))expect(matrixFingerprintV2(normalizeWpsMatrix(range.Value2,20,2),normalizeWpsMatrix(range.Value2,20,2))).toBe(old);
 const state={...f.state,nextActionIndex:2,inFlightActionIndex:null,requiresReconciliation:false};
 await ensureWpsRecoveryMaterial(f.application,state);
 expect(inspectWpsRecoveryStateDetail(f.application,{...state,nextActionIndex:1,inFlightActionIndex:1,requiresReconciliation:true},[1,2]).outcome).toBe("unknown");
 expect(()=>prepareWpsResume(f.application,state,[1,2])).toThrow();expect(f.setters).toHaveLength(2);expect(ledger.claimWpsExecutionResume).not.toHaveBeenCalled();
});
it("explicit A2:B20 still resumes after row 21 is appended",async()=>{
 const f=await wholeCalculationFixture("A2:B20");
 await expect(executeWpsPlan(f.application,f.prepared,undefined,undefined,async(phase,c)=>{if(phase==="before"&&c.actionIndex===2)throw new Error("paused");},operationId,{taskId:"task-1",...recoveryChannel})).rejects.toThrow("paused");
 f.storage.clear();resetCalculatedReads();f.cells.set("Source!A21",77);
 const state={...f.state,nextActionIndex:2,inFlightActionIndex:null,requiresReconciliation:false};await ensureWpsRecoveryMaterial(f.application,state);
 const {prepared,record}=prepareWpsResume(f.application,state,[1,2]);
 await executeWpsPlan(f.application,prepared,undefined,undefined,undefined,operationId,{resume:{record,startActionIndex:2,check:()=>{}}});
 expect(f.setters).toEqual([1,2,3].map(i=>({target:`Target!A${i}`,value:5*i})));
});
it("whole data appended after computation but before first write stops",async()=>{
 const f=await wholeCalculationFixture();f.cells.set("Source!A21",77);
 await expect(executeWpsPlan(f.application,f.prepared,undefined,undefined,undefined,operationId,{taskId:"task-1",...recoveryChannel})).rejects.toThrow();expect(f.setters).toEqual([]);
});
it("legacy material missing historical whole boundary is not backfilled from current UsedRange",async()=>{
 const f=await interrupted();
 const material=backendRecovery().load(operationId)!;const body=JSON.parse(material.packageJson);
 delete body.sourceEvidence.calculatedResultEvidence.sources[0].readEvidence;
 vi.mocked(loadExecutionRecoveryPackage).mockResolvedValueOnce({...material,packageJson:JSON.stringify(body)});
 const state={...f.state,nextActionIndex:2,inFlightActionIndex:null,requiresReconciliation:false};
 expect((await ensureWpsRecoveryMaterial(f.application,state)).kind).toBe("unavailable");
 expect(()=>prepareWpsResume(f.application,state,[1,2])).toThrow();expect(f.setters).toHaveLength(2);
});
it("no stable SId, truncated matrix or over-limit data cannot produce a whole input receipt",async()=>{
 const f=await wholeCalculationFixture();f.source.SId=undefined;
 expect(()=>readWpsWholeSheetInput(f.application,[1,2],"Source")).toThrow("SId");
 f.source.SId="stable";f.cells.set("Source!A1048576",1);
 expect(()=>readWpsWholeSheetInput(f.application,[1,2],"Source")).toThrow("限额");f.cells.delete("Source!A1048576");
 const original=Object.getOwnPropertyDescriptor(f.source,"UsedRange")!.get!;
 const badSheet=new Proxy(f.source,{get(s,key){return key==="UsedRange"?new Proxy(original.call(s),{get(r,k){return k==="Value2"?[[2]]:Reflect.get(r,k);}}):Reflect.get(s,key);}});
 const book=f.application.ActiveWorkbook!,items=book.Worksheets;
 f.application.ActiveWorkbook={...book,Worksheets:{...items,Item:i=>Number(i)===1?badSheet:items.Item(i)}};
 expect(()=>readWpsWholeSheetInput(f.application,[1,2],"Source")).toThrow("完整");expect(f.setters).toEqual([]);
});
it("a row appended while reading Value2 invalidates the complete receipt",async()=>{
 const f=await wholeCalculationFixture(),book=f.application.ActiveWorkbook!,items=book.Worksheets;let changed=false;
 const source=new Proxy(f.source,{get(s,key){
  if(key!=="UsedRange")return Reflect.get(s,key);
  return new Proxy(s.UsedRange!,{get(r,k){const value=Reflect.get(r,k);if(k==="Value2"&&!changed){changed=true;f.cells.set("Source!A21",77);}return value;}});
 }});
 f.application.ActiveWorkbook={...book,Worksheets:{...items,Item:i=>Number(i)===1?source:items.Item(i)}};
 expect(()=>readWpsWholeSheetInput(f.application,[1,2],"Source")).toThrow("读取期间");expect(f.setters).toEqual([]);
});
vi.mock("./wpsExecutionLedger",async original=>({...await original<typeof import("./wpsExecutionLedger")>(),claimWpsExecutionResume:vi.fn(),startWpsAction:vi.fn(),completeWpsAction:vi.fn(),finishWpsExecution:vi.fn(),suspendWpsExecution:vi.fn()}));
beforeEach(()=>{vi.clearAllMocks();resetBackendRecovery();resetCalculatedReads();});
async function interrupted(mode:"lost"|"ack"="lost"){
 const f=await wholeCalculationFixture();expect(wpsResumeContextOutcome(f.prepared).context?.version).toBe(4);
 await expect(executeWpsPlan(f.application,f.prepared,undefined,undefined,async(phase,c)=>{if(mode==="lost" ? phase==="after"&&c.actionIndex===1 : phase==="before"&&c.actionIndex===2)throw new Error("fixture interruption");},operationId,{taskId:"task-1",...recoveryChannel})).rejects.toThrow("fixture interruption");
 f.storage.clear();resetCalculatedReads();return f;
}
it.each(["lost","ack"] as const)("whole-table result %s receipts: immutable package, readonly inspection, suffix only, all three undo",async mode=>{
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
 expect(f.setters).toEqual([1,2,3].map(i=>({target:`Target!A${i}`,value:5*i})));
 expect([1,2,3].map(i=>f.cells.get(`Target!A${i}`))).toEqual([5,10,15]);
 await undoWpsExecution(f.application,operationId);
 expect([1,2,3].map(i=>f.cells.get(`Target!A${i}`))).toEqual(["old1","old2","old3"]);
});
