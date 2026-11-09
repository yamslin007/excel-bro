// @vitest-environment jsdom
import {expect,it} from "vitest";
import {createOfficeTestHost,installOfficeTestHost} from "./officeTestHost";
import {createSdkBridgeHostPorts,createSdkBridgeBinding} from "./sdkBridgeHost";
import {currentOfficeWorkbookIdentity,captureWorkbookSourceFingerprint} from "./excel";
import {executeReadonlyQuery} from "./readonlyQuery";
const args={mode:"rows" as const,scope:"selected" as const,sheets:["Source"],range:"B2:B4",hasHeaders:false,readSemantics:"cells" as const,limit:3};
it("Excel uses the same trusted read-only address path and never issues a recovery receipt or setter",async()=>{
  const host=createOfficeTestHost({url:"https://example.com/id7.xlsx",sheets:[{name:"Source",values:[["label","value"],["a",17.125],["b",-28.75],["c",309.5]]}],activeSheet:"Source"});
  installOfficeTestHost(host);
  const writes:unknown[]=[];host.transformWrites(()=>true,(v,e)=>{writes.push(e);return v;});
  const live={workbookIdentity:currentOfficeWorkbookIdentity()!,authorizedSheetNames:["Source"],activeWorksheet:"Source",sourceFingerprint:await captureWorkbookSourceFingerprint(["Source"])};
  const binding={...createSdkBridgeBinding({taskId:"id7",hostId:"excel-office",workbookName:"id7.xlsx",...live}),planningGoal:"read_only" as const};
  const call={operationId:"op_"+"e".repeat(32),requestFingerprint:"f".repeat(64),tool:"query_table" as const,arguments:args,expiresAt:0,planningGoal:"read_only" as const};
  const ports=createSdkBridgeHostPorts({liveContext:()=>live},binding);
  expect(await ports.execute(binding,call)).toMatchObject({kind:"result",result:{rows:[[17.125],[-28.75],[309.5]]}});
  expect(writes).toEqual([]);
  expect((await ports.execute(binding,{...call,planningGoal:undefined})).kind).toBe("error");
});
it("shared aggregation keeps filters and raw input locally without recovery evidence",async()=>{
  const result=await executeReadonlyQuery({operationId:"op_"+"e".repeat(32),requestFingerprint:"f".repeat(64),tool:"query_table",expiresAt:0,
    arguments:{mode:"aggregate",sheets:["Source"],range:"A1:B3",hasHeaders:true,filters:[{field:"status",operator:"equals",value:"done"}],metrics:[{operation:"sum",field:"amount",outputName:"total"}]}},
    ["Source"],"Source",()=>({range:"A1:B3",values:[["status","amount"],["done",17.125],["pending",55]]}));
  expect(result.rows.flat()).toContain(17.125);expect(result).not.toHaveProperty("queryRecoveryEvidence");
});
