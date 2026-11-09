import {wpsAuthorizedSourceFingerprint} from "./wpsWorkbookReader";
import {calculatedOutputFingerprint,calculatedInputFingerprint,attestCalculatedResult,recordCalculatedInputs} from "@excel-bro/core/calculatedResultEvidence";
import {fixture} from "./wpsResume.testHost";
import {prepareWpsPlan} from "./wpsPlanExecutor";
import {wpsRecoveryDescriptor} from "./wpsExecutionLedger";
import type {AnalysisPlan} from "../../excel-addin/src/contracts";
export function calculatedFixture(sameSecond=false){
  const f=fixture();
  if(sameSecond) f.cells.set("Target!A2",10);
  f.cells.set("Source!A1",2); f.cells.set("Source!A2",3);
  // Exact prepare_python_data receipt used by the isolated calculation fixture.
  recordCalculatedInputs("task-1",[{sheet:"Source",range:"A1:A2"}],[{sourceIndex:0,values:[[2],[3]]}]);
  const base:AnalysisPlan={...f.prepared.plan,localResultRef:`res_${"a".repeat(32)}`,sourceFingerprint:wpsAuthorizedSourceFingerprint(f.application,[1,2]),sourceFingerprintSheets:["Source","Target"],
    actions:[1,2,3].map(i=>({type:"writeValues",sheet:"Target",range:`A${i}`,values:[[5*i]]})),
    acceptanceCriteria:[1,2,3].map(i=>({type:"rangeEquals",sheet:"Target",range:`A${i}`,expected:[[5*i]]}))};
  base.calculatedResultEvidence={version:1,resultRef:base.localResultRef!,resultFingerprint:calculatedOutputFingerprint(base),
    sources:[{sheetName:"Source",range:"A1:A2",valueFingerprint:calculatedInputFingerprint([[2],[3]])}]};
  const plan=attestCalculatedResult(base,"task-1");
  const prepared=prepareWpsPlan(f.application,[1,2],plan);
  return {...f,prepared,state:{...f.state,descriptor:wpsRecoveryDescriptor(prepared)}};
}
