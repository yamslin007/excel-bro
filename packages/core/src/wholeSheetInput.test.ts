import {beforeEach,expect,it,vi} from "vitest";
import {inputRange,stableWholeSheetInput,type WholeSheetReadEvidence} from "./wholeSheetInput";
import {attestCalculatedResult,calculatedInputFingerprint,calculatedOutputFingerprint,calculatedEvidenceShape,recordCalculatedInputs,resetCalculatedReads,verifyCalculatedSources} from "./calculatedResultEvidence";
const proof:WholeSheetReadEvidence={kind:"worksheet-used-range",complete:true,workbookIdentity:"url:https://example.com/whole.xlsx",sheetIdentity:"source-id",range:"A2:B20"};
beforeEach(resetCalculatedReads);
it("absolute boundaries include origin; incomplete or changing snapshots are not complete evidence",()=>{
 expect(inputRange(2,2,19,2)).toBe("B2:C20");expect(()=>inputRange(0,1,2,1)).toThrow();
 const a={values:Array.from({length:19},()=>[2,3]),readEvidence:proof};
 expect(()=>stableWholeSheetInput(a,a,proof)).not.toThrow();
 expect(()=>stableWholeSheetInput(a,a,{...proof,range:"A2:B21"})).toThrow("读取期间");
 expect(()=>stableWholeSheetInput(a,{...a,values:[[2,4]]},proof)).toThrow("读取期间");
});
it("whole calculation receipts persist exact read semantics; same old values with a larger boundary still fail",async()=>{
 const values=Array.from({length:19},()=>[2,3]);
 const base={localResultRef:`res_${"c".repeat(32)}`,sourceDependencySheets:["Source"],actions:[{type:"writeValues",sheet:"Target",range:"A1",values:[[95]]}]};
 const plan={...base,calculatedResultEvidence:{version:2 as const,resultRef:base.localResultRef,resultFingerprint:calculatedOutputFingerprint(base),sources:[{sheetName:"Source",range:proof.range,readKind:"worksheet-used-range" as const,readEvidence:proof,valueFingerprint:calculatedInputFingerprint(values)}]}};
 recordCalculatedInputs("task",[{sheet:"Source",range:"used"}],[{sourceIndex:0,values,readEvidence:proof}]);
 const saved=JSON.parse(JSON.stringify(attestCalculatedResult(plan,"task")));resetCalculatedReads();
 expect(calculatedEvidenceShape(saved.calculatedResultEvidence)).toBe(true);
 const read=vi.fn(async()=>[{sourceIndex:0,values,readEvidence:{...proof,range:"A2:B21"}}]);
 await expect(verifyCalculatedSources(saved,["Source","Target"],read)).rejects.toThrow("来源");
 expect(read).toHaveBeenCalledWith([{sheet:"Source",range:"used"}]);
 delete saved.calculatedResultEvidence.sources[0].readEvidence;read.mockClear();
 await expect(verifyCalculatedSources(saved,["Source","Target"],read)).rejects.toThrow("缺少");expect(read).not.toHaveBeenCalled();
});
