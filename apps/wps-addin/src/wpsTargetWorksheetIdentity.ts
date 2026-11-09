import {assertTargetWorksheetIdentity, TargetWorksheetIdentityError, type TargetWorksheetEvidence} from "@excel-bro/core/targetWorksheetIdentity";
import type {WpsApplication} from "./wpsHost";
import {wpsReadWorkbook} from "./wpsResultReviewTarget";

export function wpsStableSheetId(value:unknown):string|null {
  return (typeof value === "string" && !!value.trim()) || (typeof value === "number" && Number.isSafeInteger(value) && value>0) ? `SId:${value}` : null;
}
function inventory(application:WpsApplication) {
  try {
    const book=wpsReadWorkbook(application);
    if(!book || !Number.isInteger(book.Worksheets.Count)) throw new Error();
    return {identity:`wps-path:${String(book.FullName??"").trim().toLowerCase()}`,sheets:Array.from({length:book.Worksheets.Count},(_,i)=> {
      const sheet=book.Worksheets.Item(i+1);
      return {name:String(sheet.Name),id:wpsStableSheetId(sheet.SId),index:i+1,sheet};
    })};
  } catch {throw new TargetWorksheetIdentityError("unreadable","WPS 无法读取目标工作表稳定 SId，已保留现场。");}
}
export function assertWpsTargetWorksheets(application:WpsApplication,evidence:TargetWorksheetEvidence|undefined,
  workbookIdentity:string,names:readonly string[],authorizedNames:readonly string[]) {
  const current=inventory(application);
  if(current.identity!==workbookIdentity) throw new TargetWorksheetIdentityError("binding","当前工作簿身份不一致：工作簿身份发生变化，与目标证据不符，已停止操作。");
  assertTargetWorksheetIdentity({evidence,host:"wps",workbookIdentity,targetNames:names,authorizedNames,current:current.sheets});
  return current.sheets;
}
export function captureWpsTargetWorksheets(application:WpsApplication,names:readonly string[],authorizedNames:readonly string[]):TargetWorksheetEvidence {
  const current=inventory(application);
  const targets=[...new Set(names)].map(name=>({name,id:current.sheets.find(s=>s.name===name)?.id ?? ""}));
  if(targets.some(t=>!t.id)) throw new TargetWorksheetIdentityError("unreadable","WPS 未提供目标工作表稳定 SId，不能创建可恢复执行；原表未修改。");
  const evidence:TargetWorksheetEvidence={version:1,host:"wps",workbookIdentity:current.identity,targets};
  assertWpsTargetWorksheets(application,evidence,current.identity,names,authorizedNames);return evidence;
}
