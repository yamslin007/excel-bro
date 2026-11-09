import type {CellValue} from "./contracts";
import {calculatedInputFingerprint} from "./calculatedResultEvidence";
import {parsePythonPrepareRect} from "./pythonPrepare";
import {sameJsonEvidence} from "./jsonEvidence";

/** Host receipt, never a model argument. The entire UsedRange matrix is input. */
export interface WholeSheetReadEvidence {
  kind: "worksheet-used-range" | "fixed-range";
  complete: true;
  workbookIdentity: string;
  sheetIdentity: string;
  range: string;
}
export const WHOLE_INPUT_UNVERIFIABLE="整表输入的完整边界或稳定身份无法核实，已保留现场，不补记或续写。";
export class WholeInputUnverifiable extends Error {
  constructor(message=WHOLE_INPUT_UNVERIFIABLE){super(message);this.name="WholeInputUnverifiable";}
}
/** A missing historical sheet identity is a capability failure, not a transient read failure. */
export class WholeInputIdentityUnavailable extends WholeInputUnverifiable {
  constructor(message="宿主未提供来源工作表的稳定身份，无法建立可恢复的来源证据。") {
    super(message);this.name="WholeInputIdentityUnavailable";
  }
}
export function wholeSheetEvidenceShape(value: unknown): value is WholeSheetReadEvidence {
  const v=value as WholeSheetReadEvidence;
  return Boolean(v && Object.keys(v).every(k=>["kind","complete","workbookIdentity","sheetIdentity","range"].includes(k)) &&
    ["worksheet-used-range","fixed-range"].includes(v.kind) && v.complete===true && typeof v.workbookIdentity==="string" &&
    /^(url:|wps-path:).+/.test(v.workbookIdentity) && v.workbookIdentity.length<=4000 &&
    typeof v.sheetIdentity==="string" && v.sheetIdentity.length>0 && v.sheetIdentity.length<=160 &&
    typeof v.range==="string" && parsePythonPrepareRect(v.range)!==null);
}
export function inputRange(row:number,column:number,rows:number,columns:number): string {
  if (![row,column,rows,columns].every(n=>Number.isInteger(n)&&n>0) || row+rows-1>1048576 || column+columns-1>16384)
    throw new WholeInputUnverifiable("整表输入边界无法核实，未登记或续写。");
  const letters=(n:number)=>{let s="";for(;n>0;n=Math.floor((n-1)/26))s=String.fromCharCode(65+(n-1)%26)+s;return s;};
  return `${letters(column)}${row}:${letters(column+columns-1)}${row+rows-1}`;
}
export function completeInputMatrix(raw:unknown,rows:number,columns:number): raw is CellValue[][] {
  return Array.isArray(raw) && raw.length===rows && raw.every(r=>Array.isArray(r)&&r.length===columns&&
    r.every(v=>v===null||typeof v==="string"||typeof v==="boolean"||(typeof v==="number"&&Number.isFinite(v))));
}
/** Two full reads and a final boundary/identity read; never combine a partial page with a full boundary. */
export function stableWholeSheetInput(first:{values:CellValue[][];readEvidence:WholeSheetReadEvidence},
  second:{values:CellValue[][];readEvidence:WholeSheetReadEvidence},last:WholeSheetReadEvidence):void {
  const complete=(item:typeof first)=>{
    const rect=parsePythonPrepareRect(item.readEvidence.range);
    return rect && completeInputMatrix(item.values,rect.r2-rect.r1+1,rect.c2-rect.c1+1);
  };
  if (!wholeSheetEvidenceShape(first.readEvidence)||!wholeSheetEvidenceShape(second.readEvidence)||!wholeSheetEvidenceShape(last)||
      !complete(first)||!complete(second)||
      !sameJsonEvidence(first.readEvidence,second.readEvidence)||!sameJsonEvidence(second.readEvidence,last)||
      calculatedInputFingerprint(first.values)!==calculatedInputFingerprint(second.values))
    throw new WholeInputUnverifiable("整表输入在读取期间发生变化或完整性无法核实，未登记或续写。");
}
