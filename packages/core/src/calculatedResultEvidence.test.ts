import {beforeEach,expect,it} from "vitest";
import cases from "../../../config/calculated_result_evidence_cases.json";
import {calculatedOutputFingerprint,calculatedInputFingerprint,attestCalculatedResult,calculatedEvidenceIssue,recordCalculatedInputs,resetCalculatedReads,invalidateCalculatedReads,verifyCalculatedSources} from "./calculatedResultEvidence";
const base={localResultRef:`res_${"a".repeat(32)}`,sourceDependencySheets:["来源"],actions:[1,2,3].map(i=>({type:"writeValues",sheet:"目标",range:`A${i}`,values:[[i*5]]}))};
const plan={...base,calculatedResultEvidence:{version:1 as const,resultRef:base.localResultRef,
 resultFingerprint:calculatedOutputFingerprint(base),sources:[{sheetName:"来源",range:"A1:A2",valueFingerprint:calculatedInputFingerprint([[2],[3]])}]}};
beforeEach(resetCalculatedReads);
it("Python and JS use identical input and compiled-output receipts, including IEEE numbers and Unicode",()=>{
 expect(calculatedInputFingerprint(cases.values)).toBe(cases.inputFingerprint);
 expect(calculatedOutputFingerprint({actions:cases.actions})).toBe(cases.outputFingerprint);
});
it("only locally read explicit inputs attest results, and serialized evidence survives clearing memory",async()=>{
  recordCalculatedInputs("task",[{sheet:"来源",range:"A1:A2"}],[{sourceIndex:0,values:[[2],[3]]}]);
  const p=JSON.parse(JSON.stringify(attestCalculatedResult(plan,"task")));
  resetCalculatedReads();
  expect(calculatedEvidenceIssue(p,["来源","目标"])).toBeNull();
  await expect(verifyCalculatedSources(p,["来源","目标"],async()=>[{sourceIndex:0,values:[[2],[3]]}])).resolves.toBeUndefined();
  await expect(verifyCalculatedSources(p,["来源","目标"],async()=>[{sourceIndex:0,values:[[2],[4]]}])).rejects.toThrow("来源数据已改变");
  p.actions[2].values=[[999]];
  expect(calculatedEvidenceIssue(p)).toContain("结果材料");
});
it("never accepts remote evidence, missing dependencies, query_table inputs or mixed input versions",()=>{
  expect(attestCalculatedResult({...plan,calculatedResultEvidence:{} as never},"task").calculatedResultEvidence).toBeUndefined();
  recordCalculatedInputs("task",[{sheet:"来源",range:"A1"}],[{sourceIndex:0,values:[[2]]}]);
  expect(attestCalculatedResult(plan,"task").calculatedResultEvidence).toBeUndefined(); // table names alone do not prove the actual input rectangles
  invalidateCalculatedReads("task");
  expect(attestCalculatedResult(plan,"task").calculatedResultEvidence).toBeUndefined();
  resetCalculatedReads();
  for(const value of [2,3]) recordCalculatedInputs("task",[{sheet:"来源",range:"A1"}],[{sourceIndex:0,values:[[value]]}]);
  expect(attestCalculatedResult(plan,"task").calculatedResultEvidence).toBeUndefined();
});
