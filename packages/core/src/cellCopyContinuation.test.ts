import {it,expect} from "vitest";
import {canContinueCellCopy,compileLatestCellCopy} from "./cellCopyContinuation";
import {calculatedInputFingerprint as fp,calculatedOutputFingerprint} from "./calculatedResultEvidence";
function fixture(){
 const receipt={version:1 as const,operationId:`op_${"a".repeat(32)}`,requestFingerprint:"a".repeat(64),resultFingerprint:"calc:v1:00000000"};
 const source={sheetName:"Source",range:"B2:B4",readKind:"range" as const,valueFingerprint:fp([[7],[7],[7]]),readEvidence:{kind:"fixed-range" as const,complete:true as const,workbookIdentity:"url:test.xlsx",sheetIdentity:"source-id",range:"B2:B4"}};
 const intent={version:1 as const,taskId:"task-1",workbookIdentity:"url:test.xlsx",sourceSheet:"Source",sourceSheetId:"source-id",mappings:[2,3,4].map((r,i)=>({actionIndex:i,source:`B${r}`,targetSheet:"Target",target:`B${r}`}))};
 const actions=[2,3,4].map(r=>({type:"writeValues",sheet:"Target",range:`B${r}`,values:[[7]]}));
 const original={id:"old",title:"copy",summary:"copy",sourceDependencySheets:["Source"],actions,calculatedResultEvidence:{version:3 as const,queryReceipt:receipt,resultRef:"old-result",resultFingerprint:calculatedOutputFingerprint({actions}),sources:[source],cellCopy:intent}};
 return {original,nextPlanId:"next",nextResultRef:"next-result",nextSource:{...source,readEvidence:{...source.readEvidence},valueFingerprint:fp([[901],[7],[7]])},queryReceipt:receipt,sourceValues:[[901],[7],[7]],completed:1,inFlight:1,observed:[{actionIndex:0,value:7,formula:7,matchesBefore:false,matchesAfter:true},{actionIndex:1,value:7,formula:7,matchesBefore:false,matchesAfter:true},{actionIndex:2,value:-303,formula:-303,matchesBefore:true,matchesAfter:false}]};
}
it("identical old values preserve mappings: update B2, skip B3, fill B4",()=>{
 const f=fixture(),before=JSON.stringify(f.original),r=compileLatestCellCopy(f);
 expect(r.plan?.actions.map(a=>[a.range,a.values])).toEqual([["B2",[[901]]],["B4",[[7]]]]);
 expect(r.unchanged).toEqual(["Target!B3"]);expect(r.writtenIndexes).toEqual([0,1]);expect(JSON.stringify(f.original)).toBe(before);
});
it("a later conflict blocks the entire plan",()=>{const f=fixture();f.observed[2].matchesBefore=false;expect(()=>compileLatestCellCopy(f)).toThrow("Target!B4");});
it("in-flight ambiguity stops",()=>{const f=fixture();f.observed[1].matchesBefore=true;expect(()=>compileLatestCellCopy(f)).toThrow("Target!B3");});
it("not-written in-flight stays outside undo range",()=>{const f=fixture();f.observed[1]={...f.observed[1],value:-202,formula:-202,matchesBefore:true,matchesAfter:false};expect(compileLatestCellCopy(f).writtenIndexes).toEqual([0]);});
it("all correct produces no executable plan",()=>{const f=fixture();f.observed[0].value=f.observed[0].formula=901;f.observed[2].value=f.observed[2].formula=7;expect(compileLatestCellCopy(f).plan).toBeNull();});
it("same-name source replacement is refused",()=>{const f=fixture();f.nextSource.readEvidence.sheetIdentity="replacement";expect(()=>compileLatestCellCopy(f)).toThrow("身份");});

it("a reduced successor cannot offer an unsupported second latest-data replan",()=>{const f=fixture();expect(canContinueCellCopy(f.original)).toBe(true);expect(canContinueCellCopy(compileLatestCellCopy(f).plan)).toBe(false);expect(canContinueCellCopy(null)).toBe(false);});
