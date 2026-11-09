import { afterEach, expect, it, vi } from "vitest";
import { createOfficeTestHost, installOfficeTestHost } from "./officeTestHost";
import { executePlan, reconcileOfficeRangeAction, currentOfficeWorkbookIdentity, type PlanExecutionError } from "./excel";
import type { AnalysisPlan } from "./contracts";

afterEach(() => vi.unstubAllGlobals());

it("three format steps: receipt lost after step 2 with identical before/after stops without touching step 3", async () => {
  const host = createOfficeTestHost({url:"https://example.com/recovery.xlsx", activeSheet:"Target", selectedRange:"A1",
    sheets:[{name:"Source",values:[[5]]},{name:"Target",values:[[11],[22],[33]]}]});
  installOfficeTestHost(host);
  [1,2,3].forEach(i=>host.setCellDisplay("Target",`A${i}`,{format:"General"}));
  const formatWrites: string[] = [];
  const originalRun = Excel.run;
  vi.stubGlobal("Excel", {...Excel, run: (callback:(context:Excel.RequestContext)=>Promise<unknown>) => originalRun(async context=>{
    const sheets = new Proxy(context.workbook.worksheets,{get(target,key){
      if(key!=="getItem" && key!=="getItemOrNullObject") return Reflect.get(target,key);
      return (name:string)=>new Proxy(target[key](name),{get(sheet,property){
        if(property!=="getRange") return Reflect.get(sheet,property);
        return (address:string)=>new Proxy(sheet.getRange(address),{set(range,field,value){
          if(field==="numberFormat") formatWrites.push(`${sheet.name}!${address}`);
          return Reflect.set(range,field,value);
        }});
      }});
    }});
    const workbook = new Proxy(context.workbook,{get(target,key){return key==="worksheets"?sheets:Reflect.get(target,key);}});
    return callback(new Proxy(context,{get(target,key){return key==="workbook"?workbook:Reflect.get(target,key);}}));
  })});
  const plan: AnalysisPlan = {id:"format-recovery",title:"format",summary:"format",assumptions:[],warnings:[],
    sourceDependencySheets:["Source"],actions:["0.0","General","0.000"].map((formatCode,i)=>({type:"setNumberFormat",sheet:"Target",range:`A${i+1}`,formatCode}))};
  let failure: PlanExecutionError | null = null;
  try {
    await executePlan(plan,{authorizedSheetNames:["Source","Target"],operationId:"format-operation",
      recovery:{startActionIndex:0,onBeforeAction:async()=>{},onActionCompleted:async({actionIndex})=>{
        if(actionIndex===1) throw new Error("lost step 2 receipt");
      }}});
  } catch(error) { failure=error as PlanExecutionError; }
  expect(failure).not.toBeNull();
  const before = failure!.undoSnapshot!.ranges.find(range=>range.actionIndex===1)!;
  expect(before).toBeDefined();
  expect(formatWrites).toEqual(["Target!A1","Target!A2"]);
  expect(host.cellNumberFormat("Target","A1")).toBe("0.0");
  expect(host.cellNumberFormat("Target","A2")).toBe("General");
  expect(host.cellNumberFormat("Target","A3")).toBe("General");
  host.resetWrites();
  const result=await reconcileOfficeRangeAction({plan,operationId:"format-operation",workbookIdentity:currentOfficeWorkbookIdentity()!,authorizedSheetNames:["Source","Target"],actionIndex:1,before});
  expect(result.outcome).toBe("unknown");
  expect(result.detail).toContain("写前与预期写后的格式相同");
  expect(result.checkpoint).toBeUndefined();
  expect(host.writes()).toEqual([]);
  expect(formatWrites).toEqual(["Target!A1","Target!A2"]);
  expect([1,2,3].map(i=>host.cell("Target",`A${i}`))).toEqual([11,22,33]);
  expect(host.cellNumberFormat("Target","A3")).toBe("General");
});
