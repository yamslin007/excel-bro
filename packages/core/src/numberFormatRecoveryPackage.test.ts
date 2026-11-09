import {expect,it} from "vitest";
import cases from "../../../config/execution_recovery_package_cases.json";
import {assertExecutionRecoveryPackage,executionRecoveryPlanFingerprint} from "./executionRecoveryPackage";

it.each(["valid","missing","mixed","broad","unknown"])("number format persistent package: %s",kind=>{
  const base=JSON.parse(JSON.stringify(cases.valid[0]));
  const action=JSON.parse(JSON.stringify(cases.numberFormatAction));
  base.sourceEvidence={version:3,hostVersion:base.hostVersion,sources:[]};
  if(kind==="missing") delete action.numberFormatRecovery;
  if(kind==="mixed") base.sourceEvidence.version=2;
  if(kind==="broad") {action.columnCount=2;action.cellCount=2;}
  if(kind==="unknown") action.numberFormatRecovery.script="no";
  base.actions=[action];base.planFingerprint=executionRecoveryPlanFingerprint(base.actions);
  if(kind==="valid") expect(()=>assertExecutionRecoveryPackage(base)).not.toThrow();
  else expect(()=>assertExecutionRecoveryPackage(base)).toThrow();
});
