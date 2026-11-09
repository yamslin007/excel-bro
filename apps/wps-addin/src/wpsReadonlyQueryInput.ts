import {authorizeWpsSheets,assertWpsAuthorization,normalizeWpsMatrix} from "./wpsWorkbookReader";
import {isCompleteSourceMatrix} from "./wpsComputedPlan";
import {readonlyQueryRange,type QueryReadBudget,type ReadonlyQueryInput} from "../../excel-addin/src/readonlyQuery";
import {DataToolExecutionError} from "../../excel-addin/src/dataTools";
import type {WpsApplication} from "./wpsHost";
import capabilities from "../../../config/capabilities.json";

/** Session authorization only. This reader cannot produce evidence for a recoverable write. */
export function readWpsReadonlyQueryInput(app:WpsApplication,indexes:readonly number[],name:string,
  address:string|undefined,budget:QueryReadBudget):ReadonlyQueryInput {
  const auth=authorizeWpsSheets(app,indexes),selected=auth.sheets.find(s=>s.name===name);
  if(!selected)throw new DataToolExecutionError("SCOPE_VIOLATION","查询工作表未授权",false);
  const sheet=assertWpsAuthorization(app,auth,selected),range=address?sheet.Range?.(address):sheet.UsedRange;
  if(!range)throw new DataToolExecutionError("HOST_UNAVAILABLE","宿主无法读取查询区域",false);
  const rows=Number(range.Rows?.Count),columns=Number(range.Columns?.Count);
  const actual=readonlyQueryRange(Number(range.Row),Number(range.Column),rows,columns,
    {rows:Math.min(budget.rows,capabilities.wpsRead.maxRows),cells:Math.min(budget.cells,capabilities.wpsRead.maxCells)});
  if(columns>capabilities.wpsRead.maxColumns || address&&actual!==address)
    throw new DataToolExecutionError("TOOL_LIMIT_EXCEEDED","查询区域无法完整读取",false);
  const raw=range.Value2;
  if(!isCompleteSourceMatrix(raw,rows,columns))throw new DataToolExecutionError("HOST_UNAVAILABLE","宿主查询矩阵不完整",false);
  // Recheck the workbook and selected sheet in this read session, without inventing a durable ID.
  assertWpsAuthorization(app,auth,selected);
  return {range:actual,values:normalizeWpsMatrix(raw,rows,columns)};
}
