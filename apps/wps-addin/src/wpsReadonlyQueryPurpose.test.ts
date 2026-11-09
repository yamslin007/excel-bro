import {expect,it} from "vitest";
import {fixture} from "./wpsResume.testHost";
import {createWpsBridgeLiveContext,createWpsSdkBridgeBinding,createWpsSdkBridgeHostPorts} from "./wpsSdkBridgeHost";
import {applyBridgePollResponse,createSdkBridgeState} from "@excel-bro/core/sdkToolBridge";
import capabilities from "../../../config/capabilities.json";

const args={mode:"rows" as const,scope:"selected" as const,sheets:["Source"],range:"B2:B4",hasHeaders:false,readSemantics:"cells" as const,limit:3};
function setup(){
  const f=fixture();delete f.application.ActiveWorkbook!.Worksheets.Item(1).SId;
  [17.125,-28.75,309.5].forEach((v,i)=>f.cells.set(`Source!B${i+2}`,v));
  const live=()=>createWpsBridgeLiveContext(f.application,[1,2]);
  const initial=createWpsSdkBridgeBinding({taskId:"id7",...live()});
  const call={operationId:"op_"+"e".repeat(32),requestFingerprint:"a".repeat(64),tool:"query_table" as const,arguments:args,expiresAt:0,planningGoal:"read_only" as const};
  const state=applyBridgePollResponse(createSdkBridgeState(initial),{generation:1,calls:[call]});
  return {f,call,binding:state.binding!,ports:createWpsSdkBridgeHostPorts({liveContext:live},initial,{application:()=>f.application})};
}
it("ID-7 exact address values keep B2 as first datum; zero Value2/Formula setters",async()=>{
  const {f,call,binding,ports}=setup();
  const result=await ports.execute(binding,call);
  expect(result).toMatchObject({kind:"result",result:{rows:[[17.125],[-28.75],[309.5]],complete:true}});
  if(result.kind==="result")expect(result.result).not.toHaveProperty("queryRecoveryEvidence");
  expect(f.writes).toEqual([]);
});
it.each(["missing","mismatch","spoof"])("purpose %s never enables an unbound read-only bypass",async kind=>{
  const {f,call,binding,ports}=setup();
  const actualCall={...call,planningGoal:kind==="missing"?undefined:kind==="mismatch"?"write_preview" as const:call.planningGoal,
    arguments:kind==="spoof"?{...args,planningGoal:"read_only"}:args};
  expect((await ports.execute(binding,actualCall)).kind).toBe("error");expect(f.writes).toEqual([]);
});
it("legacy missing-purpose call stays on the strict recovery reader",async()=>{
  const {f,call,binding,ports}=setup();
  expect(await ports.execute({...binding,planningGoal:undefined},{...call,planningGoal:undefined})).toEqual({kind:"error",errorCode:"identity_unavailable"});
  expect(f.writes).toEqual([]);
});
it("unauthorized sheet is refused without writing",async()=>{
  const {f,call,binding,ports}=setup();
  expect((await ports.execute(binding,{...call,arguments:{...args,sheets:["Unselected"]}})).kind).toBe("error");expect(f.writes).toEqual([]);
});
it("oversized explicit region is refused before a value read",async()=>{
  const {f,call,binding,ports}=setup();
  expect(await ports.execute(binding,{...call,arguments:{...args,range:`B1:B${capabilities.queryTable.maxRows+1}`}})).toEqual({kind:"error",errorCode:"result_too_large"});
  expect(f.writes).toEqual([]);
});
it("workbook switch is refused even if names and contents agree",async()=>{
  const {f,call,binding,ports}=setup();
  f.application.ActiveWorkbook!.FullName="C:\\different.xlsx";
  expect((await ports.execute(binding,call)).kind).toBe("error");expect(f.writes).toEqual([]);
});
