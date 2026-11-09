import {queryRecoveryTarget,queryResultFingerprint,isFixedCellQuery} from "@excel-bro/core/queryRecovery";
import {calculatedInputFingerprint} from "@excel-bro/core/calculatedResultEvidence";
import {parsePythonPrepareRect} from "@excel-bro/core/pythonPrepare";
import {executeQueryTableData,DataToolExecutionError} from "./dataTools";
import type {DataToolResult,QueryTableArguments,SdkBridgeDatasetReceipt} from "./contracts";
import capabilities from "../../../config/capabilities.json";
import {WholeInputIdentityUnavailable} from "@excel-bro/core/wholeSheetInput";

/** Queries the same complete candidate matrix that signs the receipt, including nonmatches. */
export async function executeRecoverableQuery(call:{operationId:string;requestFingerprint:string;arguments:unknown},
  authorized:readonly string[],active:string,
  read:(sheet:string,range?:string)=>Promise<Omit<SdkBridgeDatasetReceipt,"sourceIndex">>|Omit<SdkBridgeDatasetReceipt,"sourceIndex">):Promise<DataToolResult|null> {
  const target=queryRecoveryTarget(call.arguments,authorized,active);
  if(!target) {
    if((call.arguments as QueryTableArguments)?.readSemantics==="cells")
      throw new DataToolExecutionError(isFixedCellQuery(call.arguments)?"SCOPE_VIOLATION":"UNSUPPORTED_TOOL","按地址取值的来源未授权、绑定不明或参数改变了地址映射",false);
    return null;
  }
  let input:Omit<SdkBridgeDatasetReceipt,"sourceIndex">;
  try {input=await read(target.sheet,target.range);}
  catch(error) {
    if(error instanceof WholeInputIdentityUnavailable)throw error;
    if(!isFixedCellQuery(call.arguments))throw error;
    throw new DataToolExecutionError("HOST_UNAVAILABLE","宿主未能完成已授权来源区域的读取或身份证据核实；已停止，不要求用户抄值",false);
  }
  const proof=input.readEvidence;
  if(!proof)throw new Error("查询缺少完整候选输入证据");
  const rect=parsePythonPrepareRect(proof.range)!;
  if(rect.r2-rect.r1+1>capabilities.queryTable.maxRows||rect.c2-rect.c1+1>capabilities.queryTable.maxColumns||input.values.flat().length>capabilities.queryTable.maxCells)
    throw new DataToolExecutionError("TOOL_LIMIT_EXCEEDED","查询候选输入超过完整读取限额",false);
  const args=call.arguments as QueryTableArguments;
  if(isFixedCellQuery(args)&&input.values.length>(args.limit??20))
    throw new DataToolExecutionError("TOOL_LIMIT_EXCEEDED","按地址取值必须完整读取，请提高limit覆盖整个来源区域",false);
  const result:DataToolResult=isFixedCellQuery(args)?{
    requestId:call.operationId,tool:"query_table",title:"按地址读取原值",
    headers:Array.from({length:rect.c2-rect.c1+1},(_,i)=>`列${i+1}`),rows:input.values.map(row=>[...row]),
    sourceSheets:[target.sheet],scannedRows:input.values.length,complete:true,truncated:false,
    calculation:"保留矩形内全部单元格及地址顺序，不推断表头，不附加工作表列。",warnings:[]
  }:executeQueryTableData({id:call.operationId,tool:"query_table",arguments:args},
    [{name:target.sheet,values:input.values,origin:{row:rect.r1+1,column:rect.c1+1}}]);
  if(result.complete&&!result.truncated)result.queryRecoveryEvidence={version:1,
    queryReceipt:{version:1,operationId:call.operationId,requestFingerprint:call.requestFingerprint,resultFingerprint:queryResultFingerprint(result)},
    sources:[{sheetName:target.sheet,range:proof.range,valueFingerprint:calculatedInputFingerprint(input.values),
      readKind:target.range?"range":"worksheet-used-range",readEvidence:proof}]};
  return result;
}
