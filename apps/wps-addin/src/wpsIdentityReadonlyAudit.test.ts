import {expect,it} from "vitest";
import {fixture} from "./wpsResume.testHost";
import {createWpsBridgeLiveContext,createWpsSdkBridgeBinding,createWpsSdkBridgeHostPorts} from "./wpsSdkBridgeHost";
import {authorizeWpsSheets,readAuthorizedWpsSheets} from "./wpsWorkbookReader";
import {executeQueryTableData} from "../../excel-addin/src/dataTools";

// Regression for native ID-7; writable queries still require durable identity.
it.each(["cells","aggregate"])("reads %s without SId only for a server-bound read_only task",async kind=>{
  const f=fixture(),source=f.application.ActiveWorkbook!.Worksheets.Item(1);delete source.SId;
  [["A1","状态"],["B1","金额"],["A2","已完成"],["B2",17.125],["A3","未完成"],["B3",-28.75]].forEach(([a,v])=>f.cells.set(`Source!${a}`,v));
  const args=kind==="cells"?{mode:"rows" as const,scope:"selected" as const,sheets:["Source"],range:"B2:B3",hasHeaders:false,readSemantics:"cells" as const,limit:3}
    :{mode:"aggregate" as const,scope:"selected" as const,sheets:["Source"],range:"A1:B3",hasHeaders:true,
      filters:[{field:"状态",operator:"equals" as const,value:"已完成"}],metrics:[{operation:"sum" as const,field:"金额",outputName:"合计"}]};
  const live=()=>createWpsBridgeLiveContext(f.application,[1,2]);
  const binding={...createWpsSdkBridgeBinding({taskId:"identity-readonly-audit",...live()}),planningGoal:"read_only" as const};
  const ports=createWpsSdkBridgeHostPorts({liveContext:live},binding,{application:()=>f.application});
  const call={operationId:"op_"+"a".repeat(32),requestFingerprint:"b".repeat(64),tool:"query_table" as const,arguments:args,expiresAt:0,planningGoal:"read_only" as const};
  const outcome=await ports.execute(binding,call);
  expect(outcome.kind).toBe("result");
  if(outcome.kind==="result") {
    expect(outcome.result).not.toHaveProperty("queryRecoveryEvidence");
    expect((outcome.result as {rows:unknown[][]}).rows.flat()).toContain(17.125);
    if(kind==="cells")expect((outcome.result as {rows:unknown[][]}).rows).toEqual([[17.125],[-28.75]]);
  }
  const writable={...binding,planningGoal:"write_preview" as const};
  expect(await ports.execute(writable,{...call,planningGoal:"write_preview"})).toEqual({kind:"error",errorCode:"identity_unavailable"});
  // The independent, existing read-only reader/computation can read the same selected input.
  const reads=await readAuthorizedWpsSheets(f.application,authorizeWpsSheets(f.application,[1]));
  expect(reads[0].values[1][1]).toBe(17.125);
  const q=executeQueryTableData({id:"audit",tool:"query_table",arguments:{mode:"aggregate",scope:"selected",sheets:["Source"],hasHeaders:true,
    filters:[{field:"状态",operator:"equals",value:"已完成"}],metrics:[{operation:"sum",field:"金额",outputName:"合计"}]}},
    [{name:"Source",values:reads[0].values,origin:{row:1,column:1}}]);
  expect(q.rows.flat()).toContain(17.125);expect(f.writes).toEqual([]);
});
