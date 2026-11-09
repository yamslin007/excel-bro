import {execFileSync} from "node:child_process";
import {resolve} from "node:path";
import type {AnalysisPlan,DataToolResult} from "./contracts";
// Test fields only. Three matching groups and one nonmatching candidate.
export const queryRows=[["组","状态","金额"],["甲","已完成",5],["乙","已完成",10],["丙","已完成",15],["甲","待处理",99],["甲","已完成",0]];
export const cellCopyRows=[["label","value"],["first",17.125],["second",-28.75],["third",309.5]];
export const cellCopyArguments={mode:"rows",readSemantics:"cells",sheets:["Source"],range:"B2:B4",hasHeaders:false,limit:3};
export function queryArguments(fixed=false,sheet="Source") {
 return {mode:"aggregate",sheets:[sheet],hasHeaders:true,filters:[{field:"状态",operator:"equals",value:"已完成"}],
   groupBy:["组"],metrics:[{operation:"sum",field:"金额",outputName:"合计"}],limit:20,...(fixed?{range:"A1:C6"}:{})};
}
function backend(payload:unknown){
 const root=resolve(import.meta.dirname,"../../..");
 return JSON.parse(execFileSync(resolve(root,process.platform==="win32"?".venv/Scripts/python.exe":".venv/bin/python"),[resolve(root,"scripts/query_result_plan_fixture.py")],
   {cwd:root,input:JSON.stringify(payload),encoding:"utf8",timeout:15000}));
}
export function queryCall(args:unknown){return backend({mode:"call",arguments:args});}
export function compileQueryResult(args:unknown,result:DataToolResult,hostId:string,identity:string,sourceFingerprint:string|null,
  extra:Record<string,unknown>={}):AnalysisPlan {
 return backend({arguments:args,result,hostId,identity,sourceFingerprint,...extra});
}
export async function officeQueryFixture(fixed=false,cells=false) {
 const {createOfficeTestHost,installOfficeTestHost}=await import("./officeTestHost");
 const {captureWorkbookSourceFingerprint,currentOfficeWorkbookIdentity,captureOfficeCalculatedTargets}=await import("./excel");
 const {createSdkBridgeBinding,createSdkBridgeHostPorts}=await import("./sdkBridgeHost");
 const {attestCalculatedResult}=await import("@excel-bro/core/calculatedResultEvidence");
 const host=createOfficeTestHost({url:"https://example.com/query.xlsx",sheets:[{name:"Source",values:cells?cellCopyRows:queryRows},
   {name:"Target",values:cells?[["keep","header"],["keep",-101],["keep",-202],["keep",-303]]:[["old1","v1"],["old2","v2"],["old3","v3"]]}],activeSheet:"Source",selectedRange:"A1"});
 installOfficeTestHost(host);
 const setters:{target:string;value:unknown}[]=[];
 host.transformWrites(()=>true,(v,e)=>{if(e.sheet==="Target"&&(e.kind==="values"||e.kind==="formulas"))setters.push({target:e.address,value:JSON.parse(JSON.stringify(v))});return v;});
 const live={workbookIdentity:currentOfficeWorkbookIdentity()!,sourceFingerprint:await captureWorkbookSourceFingerprint(["Source","Target"]),authorizedSheetNames:["Source","Target"],activeWorksheet:"Source"};
 const binding=createSdkBridgeBinding({taskId:"task-1",hostId:"excel-office",workbookName:"query.xlsx",...live});
 const ports=createSdkBridgeHostPorts({liveContext:()=>live},binding),args=cells?cellCopyArguments:queryArguments(fixed),call=queryCall(args);
 const outcome=await ports.execute(binding,call);
 if(outcome.kind!=="result")throw new Error(JSON.stringify(outcome));
 const result=outcome.result as DataToolResult;
 const compiled=compileQueryResult(args,result,"excel-office",live.workbookIdentity,live.sourceFingerprint,cells?{targetRange:"B2:B4",writeLayout:"cells"}:{});
 const plan=await captureOfficeCalculatedTargets(attestCalculatedResult({...compiled,sourceFingerprint:live.sourceFingerprint,sourceFingerprintSheets:live.authorizedSheetNames},"task-1"),live.authorizedSheetNames);
 return {host,setters,plan,result,args};
}
