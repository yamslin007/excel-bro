import {expect,it,vi} from "vitest";
import {fixture} from "./wpsResume.testHost";
import {probeWpsDesktopIdentity,probeWpsSessionReferences} from "./wpsDesktopIdentityProbe";

function sample() {
  const f=fixture(),book=f.application.ActiveWorkbook!;
  const sheets=[book.Worksheets.Item(1),book.Worksheets.Item(2)];
  book.Worksheets.Item=(key)=>typeof key==="number"?sheets[key-1]:sheets.find(s=>s.Name===key)!;
  sheets.forEach((s,i)=>{delete s.SId;s.CodeName=`Sheet${i+1}`;});
  f.application.Version="12.1.0.29158";
  [17.125,-28.75,309.5].forEach((v,i)=>f.cells.set(`Source!B${i+2}`,v));
  [-101,-202,-303].forEach((v,i)=>f.cells.set(`Target!B${i+2}`,v));
  return {...f,sheets,book};
}
it("observes both desktop paths and both sheets, but does not promote readable CodeName to recovery identity",()=>{
  const f=sample(),before=[...f.cells];
  const r=probeWpsDesktopIdentity(f.application,[1,2],["Source","Target"],"B2:B4");
  expect(r).toMatchObject({outcome:"observed",purpose:"observation-only-not-recovery-evidence",applicationVersion:"12.1.0.29158"});
  expect(r.sheets).toHaveLength(2);
  for(const [i,s] of r.sheets.entries()) {
    expect(s.byIndex).toMatchObject({SId:{state:"unavailable",type:"undefined"},CodeName:{state:"readable",value:`Sheet${i+1}`}});
    expect(s.byName).toEqual(s.byIndex);expect(s.pathAgreement).toEqual({SId:null,CodeName:true});
    expect(s.rangeRead).toMatchObject({valuesComplete:true,boundsMatch:true,productionReaderPassed:false});
  }
  expect(JSON.stringify(r)).not.toContain("17.125");expect(JSON.stringify(r)).not.toContain("private-source");
  expect([...f.cells]).toEqual(before);expect(f.writes).toEqual([]);
});
it("does not access an unselected target or widen authorization",()=>{
  const f=sample(),range=vi.spyOn(f.sheets[0],"Range");
  const r=probeWpsDesktopIdentity(f.application,[1],["Source","Target"],"B2:B4");
  expect(r).toMatchObject({outcome:"authorization-refused",sheets:[]});expect(range).not.toHaveBeenCalled();expect(f.writes).toEqual([]);
});
it("reports getter errors and missing name lookup without leaking exception text or accepting a fallback",()=>{
  const f=sample();Object.defineProperty(f.sheets[1],"SId",{get(){throw new Error("private-path");}});
  const original=f.book.Worksheets.Item;f.book.Worksheets.Item=key=>{if(typeof key==="string")throw new Error("private-path");return original(key);};
  const r=probeWpsDesktopIdentity(f.application,[1,2],["Source","Target"],"B2:B4");
  expect(r.sheets[1].byIndex.SId.state).toBe("threw");expect(r.sheets.every(s=>s.byName===null)).toBe(true);
  expect(JSON.stringify(r)).not.toContain("private-path");expect(f.writes).toEqual([]);
});
it("retains zero as an observation, while the production stable ID validator still rejects it",()=>{
  const f=sample();f.sheets[1].SId=0;
  const r=probeWpsDesktopIdentity(f.application,[1,2],["Source","Target"],"B2:B4");
  expect(r.sheets[1].byIndex.SId.value).toBe(0);expect(r.sheets[1].rangeRead.stableIdAccepted).toBe(false);expect(f.writes).toEqual([]);
});
it("discards mixed results if the host switches workbook during a property read",()=>{
  const f=sample();Object.defineProperty(f.sheets[1],"CodeName",{get(){f.application.ActiveWorkbook={...f.book,Name:"Another.xlsx",FullName:"C:/Another.xlsx"};return "Sheet2";}});
  const r=probeWpsDesktopIdentity(f.application,[1,2],["Source","Target"],"B2:B4");
  expect(r.sheets).toEqual([]);expect(r.outcome).not.toBe("observed");expect(f.writes).toEqual([]);
});

it("compares session references without reading Range, Value2, Text or exposing identity values",()=>{
  const f=sample();
  for(const [index,sheet] of f.sheets.entries()){
    sheet.Range=vi.fn(()=>{throw new Error('No cell reads permitted');});
    const used=sheet.UsedRange;
    const wrapper=Object.create(sheet);
    Object.defineProperty(wrapper,'UsedRange',{get:()=>new Proxy(used!,{get(target,key){
      if(['Value2','Text','Formula','NumberFormat'].includes(String(key)))throw new Error('No cell reads permitted');
      return Reflect.get(target,key);
    }})});
    f.sheets[index]=wrapper;
  }
  const r=probeWpsSessionReferences(f.application,[1,2]);
  expect(r).toMatchObject({outcome:'observed',workbookReferenceRepeated:true,workbookMetadataConsistent:true,immediateIdentity:'same'});
  expect(r.sheets.every(s=>s.referenceRepeated)).toBe(true);
  expect(f.sheets[0].Range).not.toHaveBeenCalled();expect(f.sheets[1].Range).not.toHaveBeenCalled();
  for(const secret of ['Source','Target','Sheet1','private-source','17.125'])expect(JSON.stringify(r)).not.toContain(secret);
  expect(f.writes).toEqual([]);
});
it("observes fresh wrappers as unknown, without calling them a replacement or authorizing them",()=>{
  const f=sample();for(const s of f.sheets){delete s.SId;s.CodeName='';}
  f.book.Worksheets.Item=key=>Object.create(typeof key==='number'?f.sheets[key-1]:f.sheets.find(s=>s.Name===key)!);
  Object.defineProperty(f.application,'ActiveWorkbook',{get:()=>({...f.book})});
  const r=probeWpsSessionReferences(f.application,[1,2]);
  expect(r).toMatchObject({outcome:'observed',workbookReferenceRepeated:false,workbookMetadataConsistent:true,immediateIdentity:'unknown'});
  expect(r.sheets).toHaveLength(2);expect(r.sheets.every(s=>!s.referenceRepeated&&!s.stableIdAvailable&&!s.codeNameAvailable)).toBe(true);
  expect(f.writes).toEqual([]);
});
it("limits metadata observation to submitted authorization and refuses an empty scope",()=>{
  const f=sample(),item=vi.spyOn(f.book.Worksheets,'Item');
  expect(probeWpsSessionReferences(f.application,[]).outcome).toBe('authorization-refused');expect(item).not.toHaveBeenCalled();
  const r=probeWpsSessionReferences(f.application,[2]);
  expect(r.sheets.map(s=>s.index)).toEqual([2]);expect(item.mock.calls.every(([index])=>index===2)).toBe(true);
  expect(f.writes).toEqual([]);
});
