import {fixture} from "./wpsResume.testHost";
import {createWpsBridgeLiveContext,createWpsSdkBridgeHostPorts} from "./wpsSdkBridgeHost";
import {createSdkBridgeBinding} from "../../excel-addin/src/sdkBridgeHost";
import {queryRows,queryArguments,queryCall,compileQueryResult,cellCopyRows,cellCopyArguments} from "../../excel-addin/src/queryRecovery.testHost";
import {attestCalculatedResult} from "@excel-bro/core/calculatedResultEvidence";
import {prepareWpsPlan} from "./wpsPlanExecutor";
import {wpsRecoveryDescriptor} from "./wpsExecutionLedger";
import type {DataToolResult} from "../../excel-addin/src/contracts";
import type {WpsRange} from "./wpsHost";
export async function queryFixture(fixed=false,cells=false) {
 const f=fixture();for(const key of [...f.cells.keys()])f.cells.delete(key);
 (cells?cellCopyRows:queryRows).forEach((row,r)=>row.forEach((v,c)=>f.cells.set(`Source!${String.fromCharCode(65+c)}${r+1}`,v)));
 if(cells) [2,3,4].forEach((row,i)=>{f.cells.set(`Target!A${row}`,"keep");f.cells.set(`Target!B${row}`,[-101,-202,-303][i]);});
 else [1,2,3].forEach(i=>{f.cells.set(`Target!A${i}`,`old${i}`);f.cells.set(`Target!B${i}`,`v${i}`);});
 const source=f.application.ActiveWorkbook!.Worksheets.Item(1);source.SId="stable-query";
 const target=f.application.ActiveWorkbook!.Worksheets.Item(2),original=target.Range!;
 const setters:{target:string;value:unknown}[]=[];
 target.Range=(first,last)=>{const range=original(first,last);return new Proxy(range,{set(r,key,value){
   if(key==="Value2"||key==="Formula")setters.push({target:`${r.Row}:${r.Column}`,value:JSON.parse(JSON.stringify(value))});return Reflect.set(r,key,value);
 }}) as WpsRange;};
 const live=createWpsBridgeLiveContext(f.application,[1,2]),binding=createSdkBridgeBinding({taskId:"task-1",hostId:"wps-et",...live});
 const ports=createWpsSdkBridgeHostPorts({liveContext:()=>createWpsBridgeLiveContext(f.application,[1,2])},binding,{application:()=>f.application});
 const args=cells?cellCopyArguments:queryArguments(fixed),outcome=await ports.execute(binding,queryCall(args));
 if(outcome.kind!=="result")throw new Error(JSON.stringify(outcome));
 const result=outcome.result as DataToolResult,compiled=compileQueryResult(args,result,"wps-et",live.workbookIdentity,live.sourceFingerprint,cells?{targetRange:"B2:B4",writeLayout:"cells"}:{});
 const plan=attestCalculatedResult({...compiled,sourceFingerprint:live.sourceFingerprint!,sourceFingerprintSheets:live.authorizedSheetNames},"task-1");
 const prepared=prepareWpsPlan(f.application,[1,2],plan);
 return {...f,source,setters,prepared,result,state:{...f.state,descriptor:wpsRecoveryDescriptor(prepared)}};
}
