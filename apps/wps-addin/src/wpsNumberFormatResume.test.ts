import { beforeEach, expect, it, vi } from "vitest";
import { numberFormatFixture } from "./wpsNumberFormatResume.testHost";
import { operationId, recoveryChannel } from "./wpsResume.testHost";
import { executeWpsPlan, undoWpsExecution, prepareWpsCompletedReview, prepareWpsPlan, wpsResumeContextOutcome } from "./wpsPlanExecutor";
import { ensureWpsRecoveryMaterial } from "./wpsRecoveryPackage";
import { inspectWpsRecoveryStateDetail } from "./wpsRecoveryInspection";
import { resumeWpsExecution, canResumeWpsExecution } from "./wpsExecutionResume";
import * as ledger from "./wpsExecutionLedger";
import { resetBackendRecovery, backendRecovery } from "./wpsRecoveryStore.testHost";
import type {WpsExecutionState} from "../../excel-addin/src/contracts";

vi.mock("../../excel-addin/src/api",async original=>{
  const actual=await original<typeof import("../../excel-addin/src/api")>();
  const store=await import("./wpsRecoveryStore.testHost");
  return {...actual,reportWpsHostWrites:vi.fn(async()=>({})),
    saveExecutionRecoveryPackage:vi.fn((id:string,text:string)=>store.backendSave(id,text)),
    loadExecutionRecoveryPackage:vi.fn((id:string)=>store.backendLoad(id)),deleteExecutionRecoveryPackage:vi.fn((id:string)=>store.backendRemove(id))};
});
vi.mock("./wpsExecutionLedger",async original=>({...await original<typeof import("./wpsExecutionLedger")>(),
  claimWpsExecutionResume:vi.fn(),startWpsAction:vi.fn(),completeWpsAction:vi.fn(),finishWpsExecution:vi.fn(),suspendWpsExecution:vi.fn()}));
beforeEach(()=>{vi.clearAllMocks();resetBackendRecovery();});

it.each(["declared", "read"] as const)("does not drop %s source dependencies when registering a format plan", kind => {
  const f = numberFormatFixture();
  const plan = { ...f.prepared.plan, sourceDependencySheets: kind === "declared" ? ["Source"] : [] };
  const snapshots = kind === "read" ? [{ sheetName: "Source", range: "A1", values: [["private-source"]] }] : [];
  const prepared = prepareWpsPlan(f.application, [1, 2], plan, snapshots);
  expect(wpsResumeContextOutcome(prepared)).toEqual({ context: null, reason: expect.stringContaining("来源依赖") });
  expect(ledger.wpsRecoveryDescriptor(prepared).resumeContext).toBeUndefined();
  expect(f.formatWrites).toEqual([]);
});

it("binds receipt readback to the registered host and exact selection", () => {
  const f = numberFormatFixture();
  const pending = { ...f.state, nextActionIndex: 1, inFlightActionIndex: 1, requiresReconciliation: true };
  f.formats.set("Target!A1", "0.0");
  f.formats.set("Target!A2", "0.00");
  const read = (state: WpsExecutionState, app = f.application) =>
    inspectWpsRecoveryStateDetail(app, state, [1, 2]);
  expect(read(pending)).toMatchObject({ outcome: "completed",
    observedAfterFingerprint: pending.descriptor.actions[1].expectedFingerprint });
  expect(read(pending, { ...f.application, Version: "different" }).outcome).toBe("unknown");
  expect(read({ ...pending, authorizedSheetNames: ["Target"] }).outcome).toBe("unknown");
  expect(f.formatWrites).toEqual([]);
});

it("setter writes then throws before normal readback: immutable package has no fabricated actual receipt, reopening reads the real format",async()=>{
  let crash=true;
  const f=numberFormatFixture({afterSetter:target=>{if(crash&&target==="Target!A2"){crash=false;throw new Error("setter crashed after mutation");}}});
  await expect(executeWpsPlan(f.application,f.prepared,undefined,undefined,undefined,operationId,
    {taskId:"task-1",...recoveryChannel})).rejects.toThrow("setter crashed");
  const body=JSON.parse(backendRecovery().load(operationId)!.packageJson);
  expect(body.actions[1].expectedFingerprint).toMatch(/^f1:/);
  expect(body.actions[1].afterFingerprint).toBeUndefined();
  expect(body.actions[1].afterFormatSnapshot).toBeUndefined();
  f.storage.clear();
  const state={...f.state,nextActionIndex:1,inFlightActionIndex:1,requiresReconciliation:true};
  await ensureWpsRecoveryMaterial({...f.application},state);
  expect(inspectWpsRecoveryStateDetail(f.application,state,[1,2]).outcome).toBe("completed");
  expect(f.formatWrites).toEqual([{target:"Target!A1",format:"0.0"},{target:"Target!A2",format:"0.00"}]);
});

it("lost final receipt reconstructs three-action review from package without replay and permits full discard",async()=>{
  const f=numberFormatFixture();
  await executeWpsPlan(f.application,f.prepared,undefined,undefined,undefined,operationId,{taskId:"task-1",...recoveryChannel});
  f.storage.clear();
  const state={...f.state,nextActionIndex:3,inFlightActionIndex:null,requiresReconciliation:false};
  await ensureWpsRecoveryMaterial(f.application,state);
  const reviewed=prepareWpsCompletedReview(f.application,state,[1,2]);
  expect(reviewed.record.actions).toHaveLength(3);
  expect(f.formatWrites).toHaveLength(3);
  await undoWpsExecution(f.application,operationId);
  expect(f.formatWrites.slice(3).map(w=>w.target)).toEqual(["Target!A3","Target!A2","Target!A1"]);
  expect([1,2,3].map(i=>f.formats.get(`Target!A${i}`))).toEqual(["General","General","General"]);
});

it.each(["same","edited","missing","tampered"] as const)("reopened %s format evidence safely stops with zero restoration-phase setters",async kind=>{
  const f=numberFormatFixture(kind==="same"?{secondFormat:"General"}:{});
  await expect(executeWpsPlan(f.application,f.prepared,undefined,undefined,async(phase,c)=>{
    if(phase==="after"&&c.actionIndex===1) throw new Error("lost");
  },operationId,{taskId:"task-1",...recoveryChannel})).rejects.toThrow("lost");
  f.storage.clear();
  if(kind==="edited") f.cells.set("Target!A2","manual edit");
  if(kind==="missing") backendRecovery().remove(operationId);
  const state={...f.state,nextActionIndex:1,inFlightActionIndex:1,requiresReconciliation:true};
  if(kind==="tampered") state.descriptor={...state.descriptor,actions:state.descriptor.actions.map(a=>({...a,contentFingerprint:undefined}))};
  const writes=f.formatWrites.length;
  const material=await ensureWpsRecoveryMaterial({...f.application},state);
  if(kind==="missing") expect(material.kind).toBe("none");
  const inspected=inspectWpsRecoveryStateDetail(f.application,state,[1,2]);
  if(kind==="same"||kind==="tampered") expect(inspected.outcome).toBe("unknown");
  if(kind==="edited") expect(inspected.outcome).toBe("conflict");
  expect(canResumeWpsExecution(f.application,state,[1,2])).toBe(false);
  expect(f.formatWrites).toHaveLength(writes);
  expect(ledger.claimWpsExecutionResume).not.toHaveBeenCalled();
});

it.each(["after","before"] as const)("persistent number-format resume after interrupted second %s checkpoint writes each target once and discards whole execution",async phase=>{
  const f=numberFormatFixture();
  await expect(executeWpsPlan(f.application,f.prepared,undefined,undefined,async(p,c)=>{
    if(p===phase && c.actionIndex===1) throw new Error("receipt lost");
  },operationId,{taskId:"task-1",...recoveryChannel})).rejects.toThrow("receipt lost");
  f.storage.clear();
  const reopened={...f.application};
  const pending={...f.state,nextActionIndex:1,inFlightActionIndex:1,requiresReconciliation:true};
  expect((await ensureWpsRecoveryMaterial(reopened,pending)).kind).toBe("package");
  const count=f.formatWrites.length;
  expect(inspectWpsRecoveryStateDetail(reopened,pending,[1,2]).outcome).toBe(phase==="after"?"completed":"not_started");
  expect(f.formatWrites).toHaveLength(count);
  // Existing receipt reconciliation advances only when the read-only inspection proved after-state.
  const reconciled={...pending,nextActionIndex:phase==="after"?2:1,inFlightActionIndex:null,requiresReconciliation:false};
  await ensureWpsRecoveryMaterial(reopened,reconciled);
  let owned:WpsExecutionState={...reconciled,ownerActive:true,ownerToken:"owner",revision:8};
  vi.mocked(ledger.claimWpsExecutionResume).mockImplementation(async()=>owned);
  vi.mocked(ledger.startWpsAction).mockImplementation(async(_id,req)=>{
    expect(req.actionIndex).toBe(owned.nextActionIndex);
    owned={...owned,inFlightActionIndex:req.actionIndex,revision:owned.revision+1};return owned;
  });
  vi.mocked(ledger.completeWpsAction).mockImplementation(async(_id,req)=>{
    owned={...owned,inFlightActionIndex:null,nextActionIndex:req.actionIndex+1,revision:owned.revision+1};return owned;
  });
  vi.mocked(ledger.finishWpsExecution).mockResolvedValue({...owned,status:"completed"});
  expect(canResumeWpsExecution(reopened,reconciled,[1,2])).toBe(true);
  const result=await resumeWpsExecution(reopened,reconciled,()=>[1,2]);
  expect(result.state).toBe("verified");
  expect(f.formatWrites).toEqual([1,2,3].map(i=>({target:`Target!A${i}`,format:`0.${"0".repeat(i)}`})));
  expect([1,2,3].map(i=>f.formats.get(`Target!A${i}`))).toEqual(["0.0","0.00","0.000"]);
  await undoWpsExecution(reopened,operationId);
  expect([1,2,3].map(i=>f.formats.get(`Target!A${i}`))).toEqual(["General","General","General"]);
  expect([1,2,3].map(i=>f.cells.get(`Target!A${i}`))).toEqual(["old1","old2","old3"]);
});
