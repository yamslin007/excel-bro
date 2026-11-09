import {beforeEach,expect,it} from "vitest";
import {queryRecoveryTarget,queryReceiptShape,isFixedCellQuery} from "./queryRecovery";
it("address-preserving subset is explicit and never broadens authorization",()=>{
 const args={mode:"rows",readSemantics:"cells",range:"B2:B4",sheets:["Raw Input"],hasHeaders:false,limit:3};
 expect(isFixedCellQuery(args)).toBe(true);
 expect(queryRecoveryTarget(args,["Raw Input","Output"],"Output")).toEqual({sheet:"Raw Input",range:"B2:B4"});
 expect(queryRecoveryTarget(args,["Output"],"Output")).toBeNull();
 for(const update of [{readSemantics:"table"},{hasHeaders:true},{range:undefined},{sortBy:"列1"},{fields:["列1"]}])
  expect(isFixedCellQuery({...args,...update})).toBe(false);
});
import {attestCalculatedResult,calculatedEvidenceShape,calculatedOutputFingerprint,recordQueryInputs,resetCalculatedReads} from "./calculatedResultEvidence";
const args={mode:"aggregate",sheets:["Source"],hasHeaders:true,filters:[{field:"状态",operator:"equals",value:"已完成"}],metrics:[{operation:"sum",field:"金额",outputName:"sum"}]};
beforeEach(resetCalculatedReads);
it("only supported, explicitly bound complete candidate shapes are opted in",()=>{
 expect(queryRecoveryTarget(args,["Source","Target"],"Target")).toEqual({sheet:"Source"});
 expect(queryRecoveryTarget({...args,range:"'Source'!B2:D20"},["Source","Target"],"Target")).toEqual({sheet:"Source",range:"B2:D20"});
 for(const change of [{mode:"rows"},{hasHeaders:null},{sheets:["Source","Target"]},{sheets:["Other"]},{filters:[]},{combine:{mode:"union"}},{metrics:[{operation:"countRows"}]}])expect(queryRecoveryTarget({...args,...change},["Source","Target"],"Target")).toBeNull();
});
it("a query plan needs its witnessed receipt; missing candidates or forged query identity cannot attest",()=>{
 const queryReceipt={version:1 as const,operationId:`op_${"c".repeat(32)}`,requestFingerprint:"d".repeat(64),resultFingerprint:"calc:v1:12345678"};
 const source={sheetName:"Source",range:"A1:C5",valueFingerprint:"calc:v1:12345678",readKind:"range" as const,
   readEvidence:{kind:"fixed-range" as const,complete:true as const,workbookIdentity:"url:test",sheetIdentity:"stable",range:"A1:C5"}};
 const actions=[{type:"writeValues",sheet:"Target",range:"A1",values:[[5]]}];
 const plan={actions,sourceDependencySheets:["Source"],localResultRef:"result",calculatedResultEvidence:{version:3 as const,queryReceipt,sources:[source],resultRef:"result",resultFingerprint:calculatedOutputFingerprint({actions})}};
 expect(queryReceiptShape(queryReceipt)).toBe(true);expect(calculatedEvidenceShape(plan.calculatedResultEvidence)).toBe(true);
 expect(attestCalculatedResult(plan,"task").calculatedResultEvidence).toBeUndefined();
 recordQueryInputs("task",{version:1,queryReceipt,sources:[source]});
 expect(attestCalculatedResult(plan,"task").calculatedResultEvidence).toEqual(plan.calculatedResultEvidence);
 for(const change of [{queryReceipt:{...queryReceipt,requestFingerprint:"e".repeat(64)}},{sources:[{...source,readEvidence:undefined}]}])expect(attestCalculatedResult({...plan,calculatedResultEvidence:{...plan.calculatedResultEvidence,...change}},"task").calculatedResultEvidence).toBeUndefined();
});
