import {expect,it} from "vitest";
import {assertTargetWorksheetIdentity,targetWorksheetEvidenceShape,type TargetWorksheetEvidence} from "./targetWorksheetIdentity";
const evidence:TargetWorksheetEvidence={version:1,host:"excel",workbookIdentity:"url:book",targets:[{name:"A",id:"original-A"},{name:"B",id:"original-B"}]};
const current=[{name:"B",id:"original-B"},{name:"A",id:"original-A"}];
const run=(overrides:Partial<Parameters<typeof assertTargetWorksheetIdentity>[0]>={})=>assertTargetWorksheetIdentity({evidence,host:"excel",workbookIdentity:"url:book",targetNames:["A","B"],authorizedNames:["A","B"],current,...overrides});
it("stable identity relocates reordered sheets",()=>expect(()=>run()).not.toThrow());
it.each(["missing","replaced","renamed","unreadable","authorization","binding"])("distinct typed stop: %s",code=>{
 const change=code==="missing"?{evidence:undefined}:code==="replaced"?{current:[current[0],{name:"A",id:"replacement"}]}:
 code==="renamed"?{current:[current[0],{name:"Renamed",id:"original-A"}]}:code==="unreadable"?{current:[current[0],{name:"A",id:null}]}:
 code==="authorization"?{authorizedNames:["B"]}:{workbookIdentity:"url:other"};
 try{run(change);throw new Error("unexpected allow");}catch(error){expect(error).toHaveProperty("code",code);}
});
it("malformed duplicate IDs or unknown material are rejected",()=>{
 expect(targetWorksheetEvidenceShape({...evidence,targets:[evidence.targets[0],{name:"B",id:"original-A"}]})).toBe(false);
 expect(targetWorksheetEvidenceShape({...evidence,sourceReceipt:"not-a-target"})).toBe(false);
});
