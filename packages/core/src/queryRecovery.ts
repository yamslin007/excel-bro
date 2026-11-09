import {parseQueryRange} from "./queryRange";
import {resolveQueryTarget} from "./queryTarget";
import {calculatedInputFingerprint,type CalculatedSource} from "./calculatedResultEvidence";
import {wholeSheetEvidenceShape} from "./wholeSheetInput";

export interface QueryReceipt {version:1;operationId:string;requestFingerprint:string;resultFingerprint:string}
export interface QueryRecoveryEvidence {version:1;queryReceipt:QueryReceipt;sources:CalculatedSource[]}
/** Address-preserving values, not a table whose first row may be a header. */
export function isFixedCellQuery(args:any):boolean {
  return Boolean(args&&args.readSemantics==="cells"&&args.mode==="rows"&&args.hasHeaders===false&&args.range&&parseQueryRange(args.range)&&
    !args.combine&&!args.profileField&&!args.sortBy&&
    [args.fields,args.filters,args.groupBy,args.metrics].every(items=>!items?.length));
}
/** Deliberately narrow. Other query modes retain their existing read-only/result behavior. */
export function queryRecoveryTarget(args:any,authorized:readonly string[],active:string):{sheet:string;range?:string}|null {
  if(!isFixedCellQuery(args)&&(args.mode!=="aggregate"||args.hasHeaders!==true||args.combine||args.profileField||
    args.filters?.length!==1||args.filters[0].operator!=="equals"||args.metrics?.length!==1||
    args.metrics[0].operation!=="sum"||!args.metrics[0].field||args.metrics[0].ratioOutputName||
    (args.groupBy?.length??0)>1||(args.fields?.length??0)>0))return null;
  const rect=args.range?parseQueryRange(args.range):null;
  if(args.range&&!rect)return null;
  const target=resolveQueryTarget({sheets:args.sheets,rangeSheet:rect?.sheet,scope:args.scope,candidates:authorized,activeWorksheet:active});
  if(target.issue||target.sheets.length!==1)return null;
  const letters=(n:number)=>{let s="";for(;n>0;n=Math.floor((n-1)/26))s=String.fromCharCode(65+(n-1)%26)+s;return s;};
  return {sheet:target.sheets[0],...(rect?{range:`${letters(rect.startColumn)}${rect.startRow}:${letters(rect.startColumn+rect.columnCount-1)}${rect.startRow+rect.rowCount-1}`}:{})};
}
export function queryResultFingerprint(result:{headers:any[];rows:any[][]}):string {
  return calculatedInputFingerprint([result.headers,...result.rows]);
}
export function queryReceiptShape(v:any):v is QueryReceipt {
  return Boolean(v&&Object.keys(v).every(k=>["version","operationId","requestFingerprint","resultFingerprint"].includes(k))&&v.version===1&&
    /^op_[a-f0-9]{32}$/.test(v.operationId)&&/^[a-f0-9]{64}$/.test(v.requestFingerprint)&&/^calc:v1:[a-f0-9]{8}$/.test(v.resultFingerprint));
}
export function querySourceShape(s:CalculatedSource):boolean {
  return Boolean(wholeSheetEvidenceShape(s.readEvidence)&&s.readEvidence.range===s.range&&
    (s.readKind==="range"?s.readEvidence.kind==="fixed-range":s.readKind==="worksheet-used-range"&&s.readEvidence.kind==="worksheet-used-range"));
}
