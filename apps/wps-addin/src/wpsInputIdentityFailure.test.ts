import {expect,it} from "vitest";
import {WholeInputIdentityUnavailable} from "@excel-bro/core/wholeSheetInput";
import {fixture} from "./wpsResume.testHost";
import {readWpsWholeSheetInput} from "./wpsWholeSheetInput";
import {createWpsBridgeLiveContext,createWpsSdkBridgeBinding,createWpsSdkBridgeHostPorts} from "./wpsSdkBridgeHost";
import {copyReadCall} from "../../excel-addin/src/cellCopyLatest";

it.each([undefined,"",0])("normal bridge reports missing SId %s, despite readable values and CodeName, with zero writes",async id=>{
 const f=fixture(),source=f.application.ActiveWorkbook!.Worksheets.Item(1);source.SId=id;source.CodeName="same-code-name";
 f.cells.set("Source!B2",17.125);f.cells.set("Source!B3",-28.75);f.cells.set("Source!B4",309.5);
 expect(source.Range!("B2:B4").Value2).toEqual([[17.125],[-28.75],[309.5]]);
 expect(()=>readWpsWholeSheetInput(f.application,[1,2],"Source","B2:B4")).toThrow(WholeInputIdentityUnavailable);
 const live=createWpsBridgeLiveContext(f.application,[1,2]);
 const binding=createWpsSdkBridgeBinding({taskId:"identity-probe",...live});
 const ports=createWpsSdkBridgeHostPorts({liveContext:()=>live},binding,{application:()=>f.application});
 const outcome=await ports.execute(binding,{...await copyReadCall("Source","B2:B4",3),tool:"query_table",expiresAt:0});
 expect(outcome).toEqual({kind:"error",errorCode:"identity_unavailable"});expect(f.writes).toEqual([]);
});

it("complete fixed-range input still signs the same receipt when the real SId is available",()=>{
 const f=fixture(),source=f.application.ActiveWorkbook!.Worksheets.Item(1);source.SId=123;
 [2,3,4].forEach((row,i)=>f.cells.set(`Source!B${row}`,[17.125,-28.75,309.5][i]));
 const block=readWpsWholeSheetInput(f.application,[1,2],"Source","B2:B4");
 expect(block.readEvidence).toMatchObject({kind:"fixed-range",sheetIdentity:"SId:123",range:"B2:B4"});
 expect(block.values).toEqual([[17.125],[-28.75],[309.5]]);expect(f.writes).toEqual([]);
});
