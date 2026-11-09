import {WholeInputIdentityUnavailable,WholeInputUnverifiable,completeInputMatrix,inputRange,stableWholeSheetInput,type WholeSheetReadEvidence} from "@excel-bro/core/wholeSheetInput";
import {normalizeCellValue} from "@excel-bro/core/pythonPrepare";
import type {SdkBridgeDatasetReceipt} from "../../excel-addin/src/contracts";
import {authorizeWpsSheets,assertWpsAuthorization,normalizeWpsMatrix,normalizeWpsStringMatrix} from "./wpsWorkbookReader";
import {isCompleteSourceMatrix} from "./wpsComputedPlan";
import type {WpsApplication} from "./wpsHost";
import capabilities from "../../../config/capabilities.json";
import {wpsStableSheetId} from "./wpsTargetWorksheetIdentity";

/** No pagination/truncation. Missing stable SId is a concrete unsupported host shape. */
export function readWpsWholeSheetInput(application:WpsApplication,indexes:readonly number[],name:string,fixedRange?:string):Omit<SdkBridgeDatasetReceipt,"sourceIndex"> {
  try {return readCompleteWpsInput(application,indexes,name,fixedRange);} catch(error) {
    if(error instanceof WholeInputUnverifiable)throw error;
    throw new WholeInputUnverifiable();
  }
}
function readCompleteWpsInput(application:WpsApplication,indexes:readonly number[],name:string,fixedRange?:string):Omit<SdkBridgeDatasetReceipt,"sourceIndex"> {
  const auth=authorizeWpsSheets(application,indexes),selected=auth.sheets.find(s=>s.name===name);
  if(!selected||!auth.workbookFullName) throw new WholeInputUnverifiable("整表输入授权或已保存工作簿身份无法核实。");
  const snapshot=(body:boolean)=>{
    const sheet=assertWpsAuthorization(application,auth,selected),range=fixedRange?sheet.Range?.(fixedRange):sheet.UsedRange;
    if(!range) throw new WholeInputUnverifiable("宿主无法提供完整读取区域，来源输入不能安全恢复。");
    const sheetIdentity=wpsStableSheetId(sheet.SId);
    if(!sheetIdentity) throw new WholeInputIdentityUnavailable("WPS 未提供来源工作表的稳定 SId，无法建立可恢复的来源证据。");
    const rows=Number(range.Rows?.Count),columns=Number(range.Columns?.Count);
    const address=inputRange(Number(range.Row),Number(range.Column),rows,columns);
    if(rows>capabilities.wpsRead.maxRows||columns>capabilities.wpsRead.maxColumns||rows*columns>Math.min(capabilities.wpsRead.maxCells,capabilities.taskRecovery.wpsResumeMaxSourceCells))
      throw new WholeInputUnverifiable("整表输入超过完整读取限额，不能截断后计算或续写。");
    const readEvidence:WholeSheetReadEvidence={kind:fixedRange?"fixed-range":"worksheet-used-range",complete:true,workbookIdentity:`wps-path:${auth.workbookFullName!.trim().toLowerCase()}`,
      sheetIdentity,range:address};
    if(!body) return {values:[],readEvidence};
    const raw=range.Value2;
    if(!isCompleteSourceMatrix(raw,rows,columns)) throw new WholeInputUnverifiable("宿主没有交出完整整表矩阵，未登记或续写。");
    const values=normalizeWpsMatrix(raw,rows,columns),texts=normalizeWpsStringMatrix(range.Text,rows,columns),formats=normalizeWpsStringMatrix(range.NumberFormat,rows,columns,"General");
    if(!completeInputMatrix(values,rows,columns)) throw new WholeInputUnverifiable("整表输入矩阵不完整。");
    return {readEvidence,values:values.map((row,r)=>row.map((v,c)=>normalizeCellValue(v,texts[r][c],formats[r][c])))};
  };
  const first=snapshot(true),second=snapshot(true),last=snapshot(false);
  stableWholeSheetInput(first,second,last.readEvidence);return second;
}
