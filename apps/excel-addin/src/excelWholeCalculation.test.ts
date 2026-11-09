import {afterEach,beforeEach,expect,it,vi} from "vitest";
import {createOfficeTestHost,installOfficeTestHost} from "./officeTestHost";
import {createSdkBridgeHostPorts,createSdkBridgeBinding} from "./sdkBridgeHost";
import {executePlan,captureWorkbookSourceFingerprint,currentOfficeWorkbookIdentity,captureOfficeCalculatedTargets,reconcileOfficeRangeAction,undoExecution,type PlanExecutionError} from "./excel";
import {attestCalculatedResult,calculatedInputFingerprint,calculatedOutputFingerprint,resetCalculatedReads} from "@excel-bro/core/calculatedResultEvidence";
import {readOfficeWholeSheetInput} from "./wholeSheetInput";
import type {AnalysisPlan,SdkBridgeDatasetReceipt,ExecutionUndoSnapshot} from "./contracts";

beforeEach(resetCalculatedReads);afterEach(()=>vi.unstubAllGlobals());
async function setup(range="used") {
 const source=Array.from({length:20},(_,i)=>i===0||i===19?["",""]:[i===1?2:i===2?3:0,0]);
 const host=createOfficeTestHost({url:"https://example.com/whole.xlsx",sheets:[{name:"Source",values:source},{name:"Target",values:[["old1"],["old2"],["old3"]]}],activeSheet:"Source",selectedRange:"A1"});
 installOfficeTestHost(host);
 for(const address of ["A1","B1","A20","B20"]) {host.setCell("Source",address,1);host.setCellStyle("Source",address,{fontBold:false});host.setCell("Source",address,"");}
 const setters:{target:string;value:unknown}[]=[];
 host.transformWrites(()=>true,(matrix,e)=>{if(e.sheet==="Target"&&(e.kind==="values"||e.kind==="formulas"))setters.push({target:`${e.sheet}!${e.address}`,value:JSON.parse(JSON.stringify(matrix))});return matrix;});
 const live={workbookIdentity:currentOfficeWorkbookIdentity()!,sourceFingerprint:await captureWorkbookSourceFingerprint(["Source","Target"]),authorizedSheetNames:["Source","Target"],activeWorksheet:"Source"};
 const binding=createSdkBridgeBinding({taskId:"whole-task",hostId:"excel-office",workbookName:"whole.xlsx",...live});
 const ports=createSdkBridgeHostPorts({liveContext:()=>live},binding);
 const outcome=await ports.execute(binding,{operationId:`op_${"c".repeat(32)}`,tool:"prepare_python_data",arguments:{sources:[{sheet:"Source",range}]},requestFingerprint:"a".repeat(64),expiresAt:0});
 if(outcome.kind!=="result")throw new Error(JSON.stringify(outcome));
 const block=(outcome.result as {datasets:SdkBridgeDatasetReceipt[]}).datasets[0];
 const sum=block.values.flat().reduce<number>((n,v)=>n+(typeof v==="number"?v:0),0);
 const base:AnalysisPlan={id:"whole-plan",title:"whole",summary:"whole",assumptions:[],warnings:[],localResultRef:`res_${"c".repeat(32)}`,
   sourceFingerprint:live.sourceFingerprint,sourceFingerprintSheets:["Source","Target"],sourceDependencySheets:["Source"],
   actions:[1,2,3].map(i=>({type:"writeValues",sheet:"Target",range:`A${i}`,values:[[sum*i]]})),
   acceptanceCriteria:[1,2,3].map(i=>({type:"rangeEquals",sheet:"Target",range:`A${i}`,expected:[[sum*i]]}))};
 base.calculatedResultEvidence={version:range==="used"?2:1,resultRef:base.localResultRef!,resultFingerprint:calculatedOutputFingerprint(base),sources:[{
   sheetName:"Source",range:block.readEvidence?.range??range,valueFingerprint:calculatedInputFingerprint(block.values),...(block.readEvidence?{readKind:"worksheet-used-range",readEvidence:block.readEvidence}:{})}]};
 const plan=await captureOfficeCalculatedTargets(attestCalculatedResult(base,"whole-task"),["Source","Target"]);
 return {host,plan,setters,sourceValues:block.values};
}
async function interrupt(plan:AnalysisPlan,lost=true) {
 let saved:ExecutionUndoSnapshot|null=null,failure:PlanExecutionError|null=null;
 try {await executePlan(plan,{authorizedSheetNames:["Source","Target"],operationId:"whole-operation",recovery:{startActionIndex:0,
  onBeforeAction:async({actionIndex})=>{if(!lost&&actionIndex===2)throw new Error("paused");},
  onActionCompleted:async({actionIndex,checkpoint})=>{saved=checkpoint;if(lost&&actionIndex===1)throw new Error("paused");}}});}catch(e){failure=e as PlanExecutionError;}
 expect(failure?.message).toContain("paused");return {checkpoint:lost?failure!.undoSnapshot!:saved!};
}
async function suffix(plan:AnalysisPlan,checkpoint:ExecutionUndoSnapshot) {
 return executePlan(plan,{authorizedSheetNames:["Source","Target"],operationId:"whole-operation",recovery:{startActionIndex:2,undoSnapshot:checkpoint,onBeforeAction:async()=>{},onActionCompleted:async()=>{}}});
}
it.each([true,false])("whole input reopen, lost second receipt=%s: only third setter and full discard",async lost=>{
 const f=await setup();const {checkpoint}=await interrupt(f.plan,lost);const persisted=JSON.stringify(f.plan);resetCalculatedReads();f.host.resetWrites();
 let complete=checkpoint;
 if(lost) {
  const checked=await reconcileOfficeRangeAction({plan:JSON.parse(persisted),operationId:"whole-operation",workbookIdentity:currentOfficeWorkbookIdentity()!,authorizedSheetNames:["Source","Target"],actionIndex:1,before:checkpoint.ranges.find(r=>r.actionIndex===1)!,previous:checkpoint});
  expect(checked.outcome).toBe("applied");expect(f.host.writes()).toEqual([]);complete=checked.checkpoint!;
 }
 const result=await suffix(JSON.parse(persisted),complete);
 expect(f.setters).toEqual([1,2,3].map(i=>({target:`Target!A${i}`,value:[[5*i]]})));
 expect(f.host.writes().filter(w=>w.kind==="values").map(w=>w.address)).toEqual(["A3"]);
 await undoExecution(result.undoSnapshot!);expect([1,2,3].map(i=>f.host.cell("Target",`A${i}`))).toEqual(["old1","old2","old3"]);
});
it.each(["append","delete","value","blank-tail","missing","replaced"])("whole input %s: refuse suffix with zero additional setters",async kind=>{
 const f=await setup();const {checkpoint}=await interrupt(f.plan,false);resetCalculatedReads();const p=JSON.parse(JSON.stringify(f.plan));
 const old=calculatedInputFingerprint(f.host.matrix("Source","A1:B20"));
 if(kind==="append")f.host.setCell("Source","A21",77);
 if(kind==="blank-tail"){f.host.setCell("Source","A21",1);f.host.setCellStyle("Source","A21",{fontBold:false});f.host.setCell("Source","A21","");}
 if(kind==="delete")for(const col of ["A","B"])f.host.removeFixtureCell("Source",`${col}20`);
 if(kind==="value")f.host.setCell("Source","A2",99);
 if(kind==="missing")delete p.calculatedResultEvidence.sources[0].readEvidence;
 if(kind==="replaced")p.calculatedResultEvidence.sources[0].readEvidence.sheetIdentity="different-sheet";
 if(kind==="append"||kind==="blank-tail"||kind==="delete")expect(calculatedInputFingerprint(f.host.matrix("Source","A1:B20"))).toBe(old);
 f.host.resetWrites();await expect(suffix(p,checkpoint)).rejects.toThrow();expect(f.host.writes()).toEqual([]);expect(f.setters).toHaveLength(2);
});
it("explicit A2:B20 ignores row 21 without other dependencies",async()=>{
 const f=await setup("A2:B20");const {checkpoint}=await interrupt(f.plan,false);resetCalculatedReads();f.host.setCell("Source","A21",77);
 await suffix(JSON.parse(JSON.stringify(f.plan)),checkpoint);expect(f.setters).toEqual([1,2,3].map(i=>({target:`Target!A${i}`,value:[[5*i]]})));
});
it("append after calculation before first setter refuses",async()=>{
 const f=await setup();f.host.setCell("Source","A21",77);
 await expect(executePlan(f.plan,{authorizedSheetNames:["Source","Target"]})).rejects.toThrow();expect(f.setters).toEqual([]);
});
it("over limit cannot register a truncated whole matrix",async()=>{
 const f=await setup();f.host.setCell("Source","A1048576",1);
 await expect(readOfficeWholeSheetInput("Source",["Source","Target"])).rejects.toThrow("限额");expect(f.setters).toEqual([]);
});
it("data/boundary changes between asynchronous reads never publish a receipt",async()=>{
 const f=await setup();const run=Excel.run;let count=0;
 vi.stubGlobal("Excel",{...Excel,run:(callback:(c:Excel.RequestContext)=>Promise<unknown>)=>run(async c=>callback(new Proxy(c,{get(target,key){
  if(key!=="sync")return Reflect.get(target,key);
  return async()=>{await target.sync();if(++count===3)f.host.setCell("Source","A21",77);};
 }})))});
 await expect(readOfficeWholeSheetInput("Source",["Source","Target"])).rejects.toThrow("读取期间");expect(f.setters).toEqual([]);
});
