import type {WpsApplication, WpsWorksheet} from "./wpsHost";
import {assertWpsAuthorization, authorizeWpsSheets} from "./wpsWorkbookReader";
import {probeWpsInputRead} from "./wpsInputReadDiagnostics";
import {captureWpsObjectIdentity, verifyWpsObjectIdentity, type WpsIdentityCheck} from "./wpsObjectIdentity";

export const WPS_IDENTITY_PROBE_VERSION = "desktop-identity-20261108-v1";
export const WPS_SESSION_PROBE_VERSION = "session-reference-20261109-v1";
type Observation = {state:"readable"|"unavailable"|"threw"; type:string; value:string|number|null};
type Fields = {SId:Observation; CodeName:Observation};
export interface WpsDesktopIdentityReport {
  version:1;
  probeVersion:typeof WPS_IDENTITY_PROBE_VERSION;
  purpose:"observation-only-not-recovery-evidence";
  capturedUtc:string;
  applicationVersion:string|null;
  workbookName:string|null;
  fileFormat:string|null;
  workbookSaved:boolean;
  outcome:"observed"|"authorization-refused"|"host-unavailable"|"context-changed";
  sheets:{name:string; index:number; byIndex:Fields; byName:Fields|null;
    pathAgreement:{SId:boolean|null;CodeName:boolean|null}; rangeRead:ReturnType<typeof probeWpsInputRead>}[];
}

function observe(read:()=>unknown):Observation {
  try {
    const v=read(),type=v===null?"null":typeof v;
    // Do not serialize host objects or exception messages. Values here are identity metadata,
    // never cell contents. These observations confer no authorization or recovery capability.
    return (typeof v==="string"&&v.length>0&&v.length<=256)||(typeof v==="number"&&Number.isFinite(v))
      ? {state:"readable",type,value:v as string|number} : {state:"unavailable",type,value:null};
  } catch {return {state:"threw",type:"unread",value:null};}
}
function fields(sheet:WpsWorksheet):Fields {
  return {SId:observe(()=>sheet.SId),CodeName:observe(()=>sheet.CodeName)};
}
function agreement(a:Observation,b:Observation):boolean|null {
  return a.state==="readable"&&b.state==="readable" ? a.type===b.type&&a.value===b.value : null;
}

/** DEV metadata experiment only: no Range/Value2/Text read, consent, or identity fallback. */
export function probeWpsSessionReferences(application:WpsApplication,indexes:readonly number[]) {
  const r:{version:1;probeVersion:typeof WPS_SESSION_PROBE_VERSION;purpose:"observation-only-not-authorization";
    outcome:"observed"|"authorization-refused"|"host-unavailable"|"context-changed";
    workbookReferenceRepeated:boolean|null;workbookMetadataConsistent:boolean|null;
    immediateIdentity:WpsIdentityCheck|null;sheets:{index:number;referenceRepeated:boolean;
      metadataConsistent:boolean;stableIdAvailable:boolean;codeNameAvailable:boolean}[]}={
    version:1,probeVersion:WPS_SESSION_PROBE_VERSION,purpose:"observation-only-not-authorization",
    outcome:"authorization-refused",workbookReferenceRepeated:null,workbookMetadataConsistent:null,
    immediateIdentity:null,sheets:[]};
  try {
    if(!indexes.length)return r;
    const auth=authorizeWpsSheets(application,indexes);
    const identity=captureWpsObjectIdentity(application,indexes);
    const repeated=application.ActiveWorkbook;
    if(!repeated){r.outcome="context-changed";return r;}
    r.workbookReferenceRepeated=repeated===identity.workbookRef;
    const after=authorizeWpsSheets(application,indexes);
    r.workbookMetadataConsistent=auth.workbookName===after.workbookName&&auth.workbookFullName===after.workbookFullName&&
      auth.workbookPath===after.workbookPath&&JSON.stringify(auth.sheets)===JSON.stringify(after.sheets);
    if(!r.workbookMetadataConsistent){r.outcome="context-changed";return r;}
    for(const selected of auth.sheets){
      const a=identity.workbookRef.Worksheets.Item(selected.index),b=repeated.Worksheets.Item(selected.index);
      const f=fields(a);
      r.sheets.push({index:selected.index,referenceRepeated:a===b,
        metadataConsistent:String(a.Name)===selected.name&&String(b.Name)===selected.name,
        stableIdAvailable:f.SId.state==="readable",codeNameAvailable:f.CodeName.state==="readable"});
    }
    r.immediateIdentity=verifyWpsObjectIdentity(application,identity);
    r.outcome=r.immediateIdentity!=="different"&&r.sheets.every(s=>s.metadataConsistent)?"observed":"context-changed";
  }catch{r.outcome="host-unavailable";}
  return r;
}

/** Explicit DEV caller, two selected sheets only. No setter, storage, ledger, model or network call.
 * Item(index) is the production reader/target inventory path. Item(name) is an independent
 * documented desktop lookup, not a fallback identity. CodeName is observation only.
 */
export function probeWpsDesktopIdentity(application:WpsApplication,indexes:readonly number[],
  names:readonly string[],address:string):WpsDesktopIdentityReport {
  const r:WpsDesktopIdentityReport={version:1,probeVersion:WPS_IDENTITY_PROBE_VERSION,
    purpose:"observation-only-not-recovery-evidence",capturedUtc:new Date().toISOString(),applicationVersion:null,
    workbookName:null,fileFormat:null,workbookSaved:false,outcome:"authorization-refused",sheets:[]};
  try {
    if(names.length!==2||new Set(names).size!==2)return r;
    const auth=authorizeWpsSheets(application,indexes);
    if(names.some(name=>!auth.sheets.some(s=>s.name===name)))return r;
    const version=observe(()=>application.Version);
    r.applicationVersion=version.state==="readable"?String(version.value):null;
    r.workbookName=auth.workbookName;
    r.fileFormat=/\.([A-Za-z0-9]+)$/.exec(auth.workbookName)?.[1].toLowerCase()??null;
    r.workbookSaved=Boolean(auth.workbookFullName);
    for(const name of names) {
      const selected=auth.sheets.find(s=>s.name===name)!;
      const sheet=assertWpsAuthorization(application,auth,selected),byIndex=fields(sheet);
      let byName:Fields|null=null;
      try {
        const named=auth.workbookRef.Worksheets.Item(selected.name);
        if(named?.Name===selected.name)byName=fields(named);
      } catch { /* Unavailable documented path is an observation, never an identity fallback. */ }
      r.sheets.push({name:selected.name,index:selected.index,byIndex,byName,
        pathAgreement:{SId:byName?agreement(byIndex.SId,byName.SId):null,CodeName:byName?agreement(byIndex.CodeName,byName.CodeName):null},
        rangeRead:probeWpsInputRead(application,indexes,selected.name,address)});
    }
    // Refuse a mixed capture if the workbook/authorization changes during any getter.
    for(const selected of auth.sheets)assertWpsAuthorization(application,auth,selected);
    const after=authorizeWpsSheets(application,indexes);
    if(after.workbookFullName!==auth.workbookFullName||after.workbookName!==auth.workbookName) {
      r.sheets=[];r.outcome="context-changed";return r;
    }
    r.outcome="observed";
  } catch {
    r.sheets=[];r.outcome="host-unavailable";
  }
  return r;
}
