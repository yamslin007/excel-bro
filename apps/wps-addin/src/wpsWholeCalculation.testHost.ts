import {fixture} from "./wpsResume.testHost";
import {prepareWpsPlan} from "./wpsPlanExecutor";
import {wpsRecoveryDescriptor} from "./wpsExecutionLedger";
import {createWpsSdkBridgeHostPorts,createWpsBridgeLiveContext} from "./wpsSdkBridgeHost";
import {createSdkBridgeBinding} from "../../excel-addin/src/sdkBridgeHost";
import {attestCalculatedResult,calculatedInputFingerprint,calculatedOutputFingerprint} from "@excel-bro/core/calculatedResultEvidence";
import type {AnalysisPlan,SdkBridgeDatasetReceipt} from "../../excel-addin/src/contracts";
import type {WpsRange} from "./wpsHost";

export async function wholeCalculationFixture(range="used") {
  const f=fixture();
  for(const key of [...f.cells.keys()]) if(key.startsWith("Source!")) f.cells.delete(key);
  for(let row=1;row<=20;row++) for(const col of ["A","B"]) f.cells.set(`Source!${col}${row}`,row===1||row===20?null:0);
  f.cells.set("Source!A2",2);f.cells.set("Source!A3",3);
  const source=f.application.ActiveWorkbook!.Worksheets.Item(1);source.SId="source-stable";
  const setters:{target:string;value:unknown}[]=[];
  for(let index=1;index<=2;index++) {
    const sheet=f.application.ActiveWorkbook!.Worksheets.Item(index),original=sheet.Range!;
    sheet.Range=(first,last)=>{
      const r=original(first,last);
      return new Proxy(r,{set(target,key,value){
        if(key==="Value2"||key==="Formula") setters.push({target:`${sheet.Name}!${String.fromCharCode(64+Number(r.Column))}${r.Row}`,value:JSON.parse(JSON.stringify(value))});
        return Reflect.set(target,key,value);
      }}) as WpsRange;
    };
  }
  const live=createWpsBridgeLiveContext(f.application,[1,2]);
  const binding=createSdkBridgeBinding({taskId:"task-1",hostId:"wps-et",...live});
  const ports=createWpsSdkBridgeHostPorts({liveContext:()=>createWpsBridgeLiveContext(f.application,[1,2])},binding,{application:()=>f.application});
  const outcome=await ports.execute(binding,{operationId:`op_${"b".repeat(32)}`,tool:"prepare_python_data",arguments:{sources:[{sheet:"Source",range}]},requestFingerprint:"a".repeat(64),expiresAt:0});
  if(outcome.kind!=="result") throw new Error(`whole fixture read refused: ${JSON.stringify(outcome)}`);
  const blocks=(outcome.result as {datasets:SdkBridgeDatasetReceipt[]}).datasets;
  const block=blocks[0],sum=block.values.flat().reduce<number>((n,v)=>n+(typeof v==="number"?v:0),0);
  const base:AnalysisPlan={...f.prepared.plan,sourceFingerprint:live.sourceFingerprint,sourceFingerprintSheets:["Source","Target"],localResultRef:`res_${"b".repeat(32)}`,
    actions:[1,2,3].map(i=>({type:"writeValues",sheet:"Target",range:`A${i}`,values:[[sum*i]]})),
    acceptanceCriteria:[1,2,3].map(i=>({type:"rangeEquals",sheet:"Target",range:`A${i}`,expected:[[sum*i]]}))};
  base.calculatedResultEvidence={version:range==="used"?2:1,resultRef:base.localResultRef!,resultFingerprint:calculatedOutputFingerprint(base),sources:[{
    sheetName:"Source",range:block.readEvidence?.range??range,valueFingerprint:calculatedInputFingerprint(block.values),
    ...(block.readEvidence?{readKind:"worksheet-used-range",readEvidence:block.readEvidence}:{})}]};
  const plan=attestCalculatedResult(base,"task-1"),prepared=prepareWpsPlan(f.application,[1,2],plan);
  return {...f,prepared,setters,source,sourceValues:block.values,state:{...f.state,descriptor:wpsRecoveryDescriptor(prepared)}};
}
