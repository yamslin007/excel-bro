import {beforeEach,expect,it,vi} from "vitest";
import {resetCalculatedReads} from "@excel-bro/core/calculatedResultEvidence";
import {queryFixture} from "./wpsQueryRecovery.testHost";
import {cellCopyRows} from "../../excel-addin/src/queryRecovery.testHost";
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
async function interrupted() {
 const f=await queryFixture(true,true);
 expect(f.result.rows).toEqual([[17.125],[-28.75],[309.5]]);
 expect(f.prepared.plan.actions).toEqual([2,3,4].map((r,i)=>({type:"writeValues",sheet:"Target",range:`B${r}`,values:[[cellCopyRows[i+1][1]]]})));
 await expect(executeWpsPlan(f.application,f.prepared,undefined,undefined,async(phase,c)=>{
   if(phase==="after"&&c.actionIndex===1)throw new Error("lost cell receipt");
 },operationId,{taskId:"task-1",...recoveryChannel})).rejects.toThrow("lost cell receipt");
 expect(f.setters.map(s=>s.target)).toEqual(["2:2","3:2"]);
 resetCalculatedReads();
 return {...f,state:JSON.parse(JSON.stringify({...f.state,nextActionIndex:1,inFlightActionIndex:1,requiresReconciliation:true}))};
}
it("raw address first row is data; persistent reopen only checks, suffix writes once, discard restores all",async()=>{
 const f=await interrupted();await ensureWpsRecoveryMaterial(f.application,f.state);
 expect(inspectWpsRecoveryStateDetail(f.application,f.state,[1,2]).outcome).toBe("completed");expect(f.setters).toHaveLength(2);
 const ready={...f.state,nextActionIndex:2,inFlightActionIndex:null,requiresReconciliation:false};await ensureWpsRecoveryMaterial(f.application,ready);
 const {record,prepared}=prepareWpsResume(f.application,ready,[1,2]);
 await executeWpsPlan(f.application,prepared,undefined,undefined,undefined,operationId,{resume:{record,startActionIndex:2,check:()=>{}}});
 expect(f.setters).toEqual([2,3,4].map((r,i)=>({target:`${r}:2`,value:cellCopyRows[i+1][1]})));
 expect(f.source.Range!("A1:B4").Value2).toEqual(cellCopyRows);
 expect([2,3,4].map(r=>f.cells.get(`Target!A${r}`))).toEqual(["keep","keep","keep"]);
 await undoWpsExecution(f.application,operationId);
 expect([2,3,4].map(r=>f.cells.get(`Target!B${r}`))).toEqual([-101,-202,-303]);
});
it.each(["source","written-target","pending-target","missing"])("%s changes stop without new setter",async fault=>{
 const f=await interrupted();
 if(fault==="source")f.cells.set("Source!B3",991.75);
 if(fault==="written-target")f.cells.set("Target!B3",991.75);
 if(fault==="pending-target")f.cells.set("Target!B4",991.75);
 if(fault==="missing") {
  const stored=backendRecovery().load(operationId)!,body=JSON.parse(stored.packageJson);
  delete body.sourceEvidence.calculatedResultEvidence.sources[0].readEvidence;
  vi.mocked(loadExecutionRecoveryPackage).mockResolvedValueOnce({...stored,packageJson:JSON.stringify(body)});
 }
 const material=await ensureWpsRecoveryMaterial(f.application,f.state);
 if(fault==="missing")expect(material.kind).toBe("unavailable");
 else if(fault==="pending-target") {
  const ready={...f.state,nextActionIndex:2,inFlightActionIndex:null,requiresReconciliation:false};
  expect(()=>prepareWpsResume(f.application,ready,[1,2])).toThrow();
 } else expect(inspectWpsRecoveryStateDetail(f.application,f.state,[1,2]).outcome).toBe(fault==="written-target"?"conflict":"unknown");
 expect(f.setters).toHaveLength(2);
});
it("source changes after query before first write: zero setters",async()=>{
 const f=await queryFixture(true,true);f.cells.set("Source!B2",-917.125);
 await expect(executeWpsPlan(f.application,f.prepared)).rejects.toThrow();
 expect(f.setters).toEqual([]);
});

it("disposal inspection ignores source changes but preserves target protection",async()=>{
 const f=await interrupted();await ensureWpsRecoveryMaterial(f.application,f.state);f.cells.set("Source!B2",901.75);
 expect(inspectWpsRecoveryStateDetail(f.application,f.state,[1,2],"inspect-written").outcome).toBe("completed");
 f.cells.set("Target!B3",-202);
 expect(inspectWpsRecoveryStateDetail(f.application,f.state,[1,2],"inspect-written").outcome).toBe("not_started");
 f.cells.set("Target!B3",888);
 expect(inspectWpsRecoveryStateDetail(f.application,f.state,[1,2],"inspect-written").outcome).toBe("conflict");
 expect(f.setters).toHaveLength(2);
});

it("latest copy updates B2, skips B3, fills B4; update-only undo preserves old prefix",async()=>{
 const f=await interrupted();f.cells.set("Source!B2",901.75);
 const {prepareWpsLatestCopy}=await import("./wpsCellCopyLatest");
 const draft=await prepareWpsLatestCopy(f.application,JSON.parse(JSON.stringify(f.state)),[1,2]);
 expect(draft.noWrite).toBe(false);expect(draft.prepared.actions.map(a=>a.range)).toEqual(["B2","B4"]);
 await executeWpsPlan(f.application,draft.prepared,undefined,undefined,undefined,"wps-latest-op",{taskId:"task-1",...recoveryChannel});
 expect(f.setters.slice(2)).toEqual([{target:"2:2",value:901.75},{target:"4:2",value:309.5}]);
 await undoWpsExecution(f.application,"wps-latest-op");
 expect([2,3,4].map(r=>f.cells.get(`Target!B${r}`))).toEqual([17.125,-28.75,-303]);
 expect(f.cells.get("Source!B2")).toBe(901.75);
});

it.each(["source-after-read","skipped-target-after-read","zero"])("latest %s has exact write boundary",async mode=>{
 const f=await interrupted();f.cells.set(mode==="zero"?"Source!B4":"Source!B2",mode==="zero"?-303:901.75);
 const {prepareWpsLatestCopy}=await import("./wpsCellCopyLatest");
 const state=mode==="zero"?{...f.state,nextActionIndex:2,inFlightActionIndex:null,requiresReconciliation:false}:f.state;
 const draft=await prepareWpsLatestCopy(f.application,state,[1,2]);
 if(mode==="zero"){expect(draft.noWrite).toBe(true);expect(f.setters).toHaveLength(2);return;}
 f.cells.set(mode==="source-after-read"?"Source!B3":"Target!B3",888);
 await expect(executeWpsPlan(f.application,draft.prepared,undefined,undefined,undefined,"wps-latest-op",{taskId:"task-1",...recoveryChannel})).rejects.toThrow();
 expect(f.setters).toHaveLength(2);
});
