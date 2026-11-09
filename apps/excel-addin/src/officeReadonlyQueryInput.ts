import {officeIdentityFromUrl} from "@excel-bro/core/locator";
import {readonlyQueryRange,type QueryReadBudget,type ReadonlyQueryInput} from "./readonlyQuery";
import {DataToolExecutionError} from "./dataTools";
import {completeInputMatrix} from "@excel-bro/core/wholeSheetInput";

export async function readOfficeReadonlyQueryInput(name:string,authorized:readonly string[],address:string|undefined,
  budget:QueryReadBudget,signal?:AbortSignal):Promise<ReadonlyQueryInput> {
  if(!authorized.includes(name))throw new DataToolExecutionError("SCOPE_VIOLATION","查询工作表未授权",false);
  const identity=officeIdentityFromUrl(Office.context.document.url);
  return Excel.run(async context=>{
    const check=()=>{
      if(signal?.aborted)throw new DOMException("查询已取消","AbortError");
      if(!identity||officeIdentityFromUrl(Office.context.document.url)!==identity)
        throw new DataToolExecutionError("SCOPE_VIOLATION","读取期间工作簿发生变化",false);
    };
    check();
    const sheet=context.workbook.worksheets.getItem(name),range=address?sheet.getRange(address):sheet.getUsedRange();
    sheet.load("name");range.load("rowIndex,columnIndex,rowCount,columnCount");await context.sync();check();
    const actual=readonlyQueryRange(range.rowIndex+1,range.columnIndex+1,range.rowCount,range.columnCount,budget);
    if(sheet.name!==name||address&&actual!==address)throw new DataToolExecutionError("SCOPE_VIOLATION","查询目标发生变化",false);
    range.load("values");await context.sync();check();
    if(!completeInputMatrix(range.values,range.rowCount,range.columnCount))throw new DataToolExecutionError("HOST_UNAVAILABLE","宿主查询矩阵不完整",false);
    return {range:actual,values:range.values};
  });
}
