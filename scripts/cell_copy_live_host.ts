/** Read-only/local-setter host fixture for REAL model planning evaluation.
 * No model decisions are stubbed; this replaces only native Excel/WPS APIs.
 * JSON-lines IPC stays local. It never opens a user workbook or an HTTP service.
 */
import {createInterface} from "node:readline";
const storage=()=>{const m=new Map<string,string>();return {getItem:(k:string)=>m.get(k)??null,setItem:(k:string,v:string)=>m.set(k,String(v)),removeItem:(k:string)=>m.delete(k),clear:()=>m.clear()};};
Object.assign(globalThis,{window:globalThis,localStorage:storage(),sessionStorage:storage()});
const metadata:any={};
let current:any;let ports:any;let binding:any;let office:any;let wps:any;let operationHost:string;
let setters:any[]=[];let input:any;let initialSource:unknown;let initialOther:unknown;
const clean=(value:unknown)=>JSON.parse(JSON.stringify(value));
const letters=(n:number)=>{let s="";for(;n>0;n=Math.floor((n-1)/26))s=String.fromCharCode(65+(n-1)%26)+s;return s;};
async function initialize(p:any){
 input=p;setters=[];operationHost=p.host;
 const rows=[["label","amount"],["first",17.125],["second",-28.75],["third",309.5]];
 const targets=[["keep","target"],["keep",-101],["keep",-202],["keep",-303]];
 const {createSdkBridgeBinding,createSdkBridgeHostPorts}=await import("../apps/excel-addin/src/sdkBridgeHost");
 if(p.host==="excel-office") {
  const test=await import("../apps/excel-addin/src/officeTestHost");office=await import("../apps/excel-addin/src/excel");
  current=test.createOfficeTestHost({url:"https://example.com/cell-copy-evaluation.xlsx",sheets:[{name:p.source,values:rows},{name:p.target,values:targets}],activeSheet:p.source,selectedRange:"A1"});
  test.installOfficeTestHost(current);
  current.transformWrites(()=>true,(v:any,e:any)=>{if(e.kind==="values"||e.kind==="formulas"||e.kind==="numberFormat"||e.kind==="format")setters.push({sheet:e.sheet,target:e.address,kind:e.kind,value:clean(v)});return v;});
  const names=[p.source,p.target];
  const live={workbookIdentity:office.currentOfficeWorkbookIdentity()!,sourceFingerprint:await office.captureWorkbookSourceFingerprint(names),authorizedSheetNames:names,activeWorksheet:p.source};
  binding=createSdkBridgeBinding({taskId:p.taskId,hostId:p.host,workbookName:"copy.xlsx",...live});
  ports=createSdkBridgeHostPorts({liveContext:()=>live},binding);Object.assign(metadata,live);
  initialSource=clean(current.matrix(p.source,"A1:B4"));initialOther=clean(current.matrix(p.target,"A1:A4"));
 } else {
  const {fixture}=await import("../apps/wps-addin/src/wpsResume.testHost");
  wps=await import("../apps/wps-addin/src/wpsPlanExecutor");
  const bridge=await import("../apps/wps-addin/src/wpsSdkBridgeHost");
  current=fixture({sheetNames:[p.source,p.target]});current.cells.clear();
  rows.forEach((row,r)=>row.forEach((v,c)=>current.cells.set(`${p.source}!${letters(c+1)}${r+1}`,v)));
  targets.forEach((row,r)=>row.forEach((v,c)=>current.cells.set(`${p.target}!${letters(c+1)}${r+1}`,v)));
  [1,2].forEach((i)=>{const sheet=current.application.ActiveWorkbook.Worksheets.Item(i);sheet.SId=`copy-stable-${i}`;const original=sheet.Range;
   sheet.Range=(first:any,last:any)=>new Proxy(original(first,last),{set(range:any,key,value){if(["Value2","Formula","NumberFormat"].includes(String(key)))setters.push({sheet:sheet.Name,target:`${letters(range.Column)}${range.Row}`,kind:String(key),value:clean(value)});return Reflect.set(range,key,value);}});
  });
  const live=bridge.createWpsBridgeLiveContext(current.application,[1,2]);
  binding=createSdkBridgeBinding({taskId:p.taskId,hostId:p.host,...live});
  ports=bridge.createWpsSdkBridgeHostPorts({liveContext:()=>bridge.createWpsBridgeLiveContext(current.application,[1,2])},binding,{application:()=>current.application});Object.assign(metadata,live);
  initialSource=clean(current.application.ActiveWorkbook.Worksheets.Item(1).Range("A1:B4").Value2);
  initialOther=clean(current.application.ActiveWorkbook.Worksheets.Item(2).Range("A1:A4").Value2);
 }
 return {host:p.host,workbookName:binding.workbookName,workbookIdentity:metadata.workbookIdentity,sourceFingerprint:metadata.sourceFingerprint,source:p.source,target:p.target,setters:[]};
}
async function execute(plan:any){
 const {attestCalculatedResult}=await import("../packages/core/src/calculatedResultEvidence");
 const candidate=attestCalculatedResult({...plan,sourceFingerprint:metadata.sourceFingerprint,sourceFingerprintSheets:[input.source,input.target]},input.taskId);
 if(!candidate.calculatedResultEvidence)throw new Error("Missing actual-query attestation");
 if(operationHost==="excel-office") {
  const prepared=await office.captureOfficeCalculatedTargets(candidate,[input.source,input.target]);
  await office.executePlan(prepared,{authorizedSheetNames:[input.source,input.target]});
  return {setters,sourceUnchanged:JSON.stringify(current.matrix(input.source,"A1:B4"))===JSON.stringify(initialSource),otherUnchanged:JSON.stringify(current.matrix(input.target,"A1:A4"))===JSON.stringify(initialOther),values:current.matrix(input.target,"B2:B4")};
 }
 const prepared=wps.prepareWpsPlan(current.application,[1,2],candidate);
 await wps.executeWpsPlan(current.application,prepared);
 const source=current.application.ActiveWorkbook.Worksheets.Item(1),target=current.application.ActiveWorkbook.Worksheets.Item(2);
 return {setters,sourceUnchanged:JSON.stringify(source.Range("A1:B4").Value2)===JSON.stringify(initialSource),otherUnchanged:JSON.stringify(target.Range("A1:A4").Value2)===JSON.stringify(initialOther),values:target.Range("B2:B4").Value2};
}
for await(const line of createInterface({input:process.stdin,crlfDelay:Infinity})) {
 try {const p=JSON.parse(line);const result=p.command==="init"?await initialize(p):p.command==="query"?await ports.execute(binding,p.call):p.command==="execute"?await execute(p.plan):{setters};
  process.stdout.write("@cell-copy@"+JSON.stringify({ok:true,result})+"\n");
 } catch(error){process.stdout.write("@cell-copy@"+JSON.stringify({ok:false,error:error instanceof Error?error.message:String(error)})+"\n");}
}
