import {WholeInputIdentityUnavailable,WholeInputUnverifiable,completeInputMatrix,inputRange,stableWholeSheetInput,type WholeSheetReadEvidence} from "@excel-bro/core/wholeSheetInput";
import {normalizeCellValue} from "@excel-bro/core/pythonPrepare";
import {officeIdentityFromUrl} from "@excel-bro/core/locator";
import type {SdkBridgeDatasetReceipt} from "./contracts";
import capabilities from "../../../config/capabilities.json";

export async function readOfficeWholeSheetInput(name:string,authorized:readonly string[],signal?:AbortSignal,fixedRange?:string):Promise<Omit<SdkBridgeDatasetReceipt,"sourceIndex">> {
  try {return await readCompleteOfficeInput(name,authorized,signal,fixedRange);} catch(error) {
    if(error instanceof WholeInputUnverifiable || error instanceof DOMException && error.name==="AbortError")throw error;
    throw new WholeInputUnverifiable();
  }
}
async function readCompleteOfficeInput(name:string,authorized:readonly string[],signal?:AbortSignal,fixedRange?:string):Promise<Omit<SdkBridgeDatasetReceipt,"sourceIndex">> {
  if(!authorized.includes(name)) throw new WholeInputUnverifiable("整表输入不在已授权工作表中。");
  const expectedIdentity=officeIdentityFromUrl(Office.context.document.url);
  return Excel.run(async context=>{
    const snapshot=async(body:boolean)=>{
      if(signal?.aborted) throw new DOMException("整表输入读取已取消。","AbortError");
      const sheet=context.workbook.worksheets.getItem(name),used=fixedRange?sheet.getRange(fixedRange):sheet.getUsedRange();
      sheet.load("id,name");used.load("rowIndex,columnIndex,rowCount,columnCount");
      await context.sync();
      const rows=used.rowCount,columns=used.columnCount;
      if(rows*columns>capabilities.taskRecovery.wpsResumeMaxSourceCells) throw new WholeInputUnverifiable("整表输入超过完整恢复读取限额。");
      const workbookIdentity=officeIdentityFromUrl(Office.context.document.url);
      if(!workbookIdentity || workbookIdentity!==expectedIdentity || sheet.name!==name) throw new WholeInputUnverifiable("整表输入工作簿或工作表绑定无法核实。");
      if(typeof sheet.id!=="string" || !sheet.id.trim()) throw new WholeInputIdentityUnavailable();
      const readEvidence:WholeSheetReadEvidence={kind:fixedRange?"fixed-range":"worksheet-used-range",complete:true,workbookIdentity,sheetIdentity:sheet.id,
        range:inputRange(used.rowIndex+1,used.columnIndex+1,rows,columns)};
      if(!body) return {values:[],readEvidence};
      const data=sheet.getRange(readEvidence.range);data.load("values,text,numberFormat");await context.sync();
      if(officeIdentityFromUrl(Office.context.document.url)!==expectedIdentity) throw new WholeInputUnverifiable("整表读取期间工作簿身份变化。");
      if(!completeInputMatrix(data.values,rows,columns)) throw new WholeInputUnverifiable("整表输入没有完整读取，未登记或续写。");
      return {readEvidence,values:data.values.map((row,r)=>row.map((v,c)=>normalizeCellValue(v,data.text[r]?.[c]??"",data.numberFormat[r]?.[c]??"General")))};
    };
    const first=await snapshot(true),second=await snapshot(true),last=await snapshot(false);
    stableWholeSheetInput(first,second,last.readEvidence);
    return second;
  });
}
