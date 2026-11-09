import {resolveQueryTarget} from "@excel-bro/core/queryTarget";
import {parseQueryRange,queryRangeIssue} from "@excel-bro/core/queryRange";
import {isFixedCellQuery} from "@excel-bro/core/queryRecovery";
import {inputRange,completeInputMatrix} from "@excel-bro/core/wholeSheetInput";
import type {SdkBridgeBinding,PendingBridgeCall} from "@excel-bro/core/sdkToolBridge";
import type {CellValue,DataToolResult,QueryTableArguments} from "./contracts";
import {DataToolExecutionError,executeQueryTableData,type SheetValues} from "./dataTools";
import capabilities from "../../../config/capabilities.json";

export interface ReadonlyQueryInput { values:CellValue[][]; range:string }
export interface QueryReadBudget { rows:number; cells:number }

/** Only a server-bound task purpose can select the non-recovery reader. */
export function isTrustedReadonlyQuery(binding:SdkBridgeBinding,call:PendingBridgeCall):boolean {
  if((binding.planningGoal??null)!==(call.planningGoal??null))
    throw new DataToolExecutionError("UNSUPPORTED_TOOL","查询用途与正式任务绑定不一致",false);
  if(call.arguments && typeof call.arguments==="object" && "planningGoal" in call.arguments)
    throw new DataToolExecutionError("UNSUPPORTED_TOOL","工具参数不能声明任务用途",false);
  return binding.planningGoal==="read_only";
}

/** Check metadata BEFORE reading a value matrix. Never silently truncate. */
export function readonlyQueryRange(row:number,column:number,rows:number,columns:number,budget:QueryReadBudget):string {
  const address=inputRange(row,column,rows,columns);
  if(rows>budget.rows || columns>capabilities.queryTable.maxColumns || rows*columns>budget.cells)
    throw new DataToolExecutionError("TOOL_LIMIT_EXCEEDED","查询区域超过读取限额",false);
  return address;
}

/** Local display result only: deliberately has no recovery source receipt or persistent sheet ID. */
export async function executeReadonlyQuery(call:PendingBridgeCall,authorized:readonly string[],active:string,
  read:(sheet:string,range:string|undefined,budget:QueryReadBudget)=>Promise<ReadonlyQueryInput>|ReadonlyQueryInput):Promise<DataToolResult> {
  const args=call.arguments as QueryTableArguments;
  const rect=args.range?parseQueryRange(args.range):null;
  if(args.range&&!rect)throw new DataToolExecutionError("UNSUPPORTED_TOOL",queryRangeIssue(args.range)??"无效区域",false);
  const target=resolveQueryTarget({sheets:args.sheets,scope:args.scope,rangeSheet:rect?.sheet,
    candidates:authorized,activeWorksheet:active});
  if(target.issue)throw new DataToolExecutionError(target.issueKind==="unbound"?"UNSUPPORTED_TOOL":"SCOPE_VIOLATION",target.issue,false);
  const fixed=args.readSemantics==="cells";
  if(fixed&&!isFixedCellQuery(args))throw new DataToolExecutionError("UNSUPPORTED_TOOL","按地址读取不支持改变地址映射的查询参数",false);
  let rows=0,cells=0;
  const sheets:SheetValues[]=[];
  for(const name of target.sheets) {
    const budget={rows:capabilities.queryTable.maxRows-rows,cells:capabilities.queryTable.maxCells-cells};
    const range=rect?readonlyQueryRange(rect.startRow,rect.startColumn,rect.rowCount,rect.columnCount,budget):undefined;
    const input=await read(name,range,budget),actual=parseQueryRange(input.range);
    if(!actual || range&&input.range!==range)throw new DataToolExecutionError("HOST_UNAVAILABLE","宿主读取区域与请求不一致",false);
    readonlyQueryRange(actual.startRow,actual.startColumn,actual.rowCount,actual.columnCount,budget);
    if(!completeInputMatrix(input.values,actual.rowCount,actual.columnCount))throw new DataToolExecutionError("HOST_UNAVAILABLE","宿主未提供完整查询矩阵",false);
    rows+=actual.rowCount;cells+=actual.rowCount*actual.columnCount;
    sheets.push({name,values:input.values,origin:{row:actual.startRow,column:actual.startColumn}});
  }
  if(fixed) {
    if(sheets.length!==1||rows>(args.limit??20))throw new DataToolExecutionError("TOOL_LIMIT_EXCEEDED","按地址读取须完整覆盖请求区域",false);
    return {requestId:call.operationId,tool:"query_table",title:"按地址读取原值",
      headers:sheets[0].values[0].map((_,i)=>`列${i+1}`),rows:sheets[0].values,
      sourceSheets:target.sheets,scannedRows:rows,complete:true,truncated:false,
      calculation:"保留区域全部单元格及地址顺序，不推断表头。",warnings:[]};
  }
  return executeQueryTableData({id:call.operationId,tool:"query_table",arguments:args},sheets);
}
