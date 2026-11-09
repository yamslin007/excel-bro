import { fixture } from "./wpsResume.testHost";
import { prepareWpsPlan } from "./wpsPlanExecutor";
import { wpsRecoveryDescriptor } from "./wpsExecutionLedger";

export function numberFormatFixture(options:{secondFormat?:string;afterSetter?:(target:string,format:string)=>void}={}) {
  const f=fixture(), formats=new Map<string,string>(), formatWrites:Array<{target:string;format:string}>=[];
  for(let i=1;i<=f.application.ActiveWorkbook!.Worksheets.Count;i++){
    const sheet=f.application.ActiveWorkbook!.Worksheets.Item(i), original=sheet.Range!.bind(sheet);
    sheet.Range=((address:string)=>{
      const range=original(address), key=`${sheet.Name}!${address.split(":")[0].replace(/\$/g,"")}`;
      Object.assign(range,{Font:{Bold:false,Italic:false,Name:"Arial",Size:11,Color:0},
        Interior:{Color:16777215,Pattern:-4142,PatternColor:0},HorizontalAlignment:1,VerticalAlignment:1,WrapText:false,RowHeight:20});
      Object.defineProperty(range,"NumberFormat",{get:()=>formats.get(key)??"General",set:(format:string)=>{
        formats.set(key,format);formatWrites.push({target:key,format});
        options.afterSetter?.(key,format);
      }});
      range.Item=()=>range;
      return range;
    }) as typeof sheet.Range;
  }
  const plan={...f.prepared.plan,sourceDependencySheets:[],actions:[1,2,3].map(i=>({type:"setNumberFormat" as const,sheet:"Target",range:`A${i}`,formatCode:i===2 && options.secondFormat?options.secondFormat:`0.${"0".repeat(i)}`}))};
  const prepared=prepareWpsPlan(f.application,[1,2],plan);
  const state={...f.state,descriptor:wpsRecoveryDescriptor(prepared),nextActionIndex:0};
  return {...f,prepared,state,formats,formatWrites};
}
