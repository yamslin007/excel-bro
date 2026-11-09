import {WholeInputUnverifiable} from "@excel-bro/core/wholeSheetInput";
import {parsePythonPrepareRect} from "@excel-bro/core/pythonPrepare";
import capabilities from "../../../config/capabilities.json";
import type {WpsApplication} from "./wpsHost";
import {authorizeWpsSheets,assertWpsAuthorization} from "./wpsWorkbookReader";
import {isCompleteSourceMatrix} from "./wpsComputedPlan";
import {wpsStableSheetId} from "./wpsTargetWorksheetIdentity";
import {readWpsWholeSheetInput} from "./wpsWholeSheetInput";

/** Fixed scalar report only. No values, names, paths, IDs, fingerprints or exception messages. */
export interface WpsInputReadReport {
  version:1;
  phase:"authorize"|"range"|"identity"|"boundary"|"values"|"presentation"|"production-reader";
  outcome:"ok"|"refused"|"host-threw";
  workbookSaved:boolean;
  stableIdType:"unread"|"undefined"|"string"|"number"|"other";
  stableIdAccepted:boolean;
  stableIdIsZero:boolean;
  rangePresent:boolean;
  rows:number|null;
  columns:number|null;
  boundsMatch:boolean;
  valuesShape:"unread"|"matrix"|"vector"|"scalar"|"other";
  valuesComplete:boolean;
  textType:"unread"|"undefined"|"null"|"string"|"number"|"array"|"other";
  numberFormatType:WpsInputReadReport["textType"];
  productionReaderPassed:boolean;
}
function scalarType(v:unknown):WpsInputReadReport["textType"] {
  return v===null?"null":Array.isArray(v)?"array":typeof v==="string"?"string":typeof v==="number"?"number":v===undefined?"undefined":"other";
}
/** Explicit fixed region of an already-selected sheet. Calls the actual reader; never a setter or ledger API. */
export function probeWpsInputRead(application:WpsApplication,indexes:readonly number[],sheetName:string,address:string):WpsInputReadReport {
 const r:WpsInputReadReport={version:1,phase:"authorize",outcome:"refused",workbookSaved:false,stableIdType:"unread",stableIdAccepted:false,stableIdIsZero:false,rangePresent:false,
  rows:null,columns:null,boundsMatch:false,valuesShape:"unread",valuesComplete:false,textType:"unread",numberFormatType:"unread",productionReaderPassed:false};
 try {
  const auth=authorizeWpsSheets(application,indexes),selected=auth.sheets.find(s=>s.name===sheetName);
  if(!selected)return r;
  r.workbookSaved=Boolean(auth.workbookFullName);
  r.phase="range";
  const rect=parsePythonPrepareRect(address);
  if(!rect||(rect.r2-rect.r1+1)*(rect.c2-rect.c1+1)>Math.min(capabilities.wpsRead.maxCells,capabilities.taskRecovery.wpsResumeMaxSourceCells))return r;
  const sheet=assertWpsAuthorization(application,auth,selected);
  r.phase="identity";
  const id=sheet.SId;
  r.stableIdType=id===undefined?"undefined":typeof id==="string"?"string":typeof id==="number"?"number":"other";
  r.stableIdAccepted=wpsStableSheetId(id)!==null;r.stableIdIsZero=id===0;
  r.phase="range";
  const region=sheet.Range?.(address);r.rangePresent=Boolean(region);if(!region)return r;
  r.phase="boundary";
  const rows=Number(region.Rows?.Count),columns=Number(region.Columns?.Count);
  r.rows=Number.isSafeInteger(rows)&&rows>0&&rows<=1048576?rows:null;
  r.columns=Number.isSafeInteger(columns)&&columns>0&&columns<=16384?columns:null;
  r.boundsMatch=r.rows===rect.r2-rect.r1+1&&r.columns===rect.c2-rect.c1+1&&Number(region.Row)===rect.r1+1&&Number(region.Column)===rect.c1+1;
  // Do not expand an invalid/oversized host range to discover contents.
  if(!r.boundsMatch||rows>capabilities.wpsRead.maxRows||columns>capabilities.wpsRead.maxColumns)return r;
  r.phase="values";
  const raw=region.Value2;
  r.valuesShape=Array.isArray(raw)?raw.some(Array.isArray)?"matrix":"vector":raw===null||["number","string","boolean"].includes(typeof raw)?"scalar":"other";
  r.valuesComplete=isCompleteSourceMatrix(raw,rows,columns);
  r.phase="presentation";r.textType=scalarType(region.Text);r.numberFormatType=scalarType(region.NumberFormat);
  r.phase="production-reader";
  readWpsWholeSheetInput(application,indexes,sheetName,address);
  r.productionReaderPassed=true;r.outcome="ok";
 } catch (error) {r.outcome=error instanceof WholeInputUnverifiable?"refused":"host-threw";}
 return r;
}
