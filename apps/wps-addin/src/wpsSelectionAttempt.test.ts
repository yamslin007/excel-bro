import {describe,expect,it} from "vitest";
import {WpsSelectionAttempt,assessSelectionAttempt,selectionAttemptEvents,recordSelectionPageOpen,SELECTION_ATTEMPT_STORAGE} from "./wpsSelectionAttempt";
import type {WpsApplication} from "./wpsHost";
import type {WpsSelectionExpectation} from "./wpsSelectionProbe";
const expected: WpsSelectionExpectation = {workbookName:"isolated.xlsx",sheetName:"Source",address:"$B$2:$B$4",rows:3,columns:1,
  expectedValues:[["PRIVATE_VALUE"],[22],[33]]};
function memory() {
  const values = new Map<string,string>();
  return {values, get length(){return values.size;},key:(i:number)=>[...values.keys()][i]??null,
    getItem:(key:string)=>values.get(key)??null,setItem:(key:string,value:string)=>{values.set(key,value);}};
}
function host() {
  let reads=0,calls=0;
  const callbacks = new Map<string,()=>void>();
  const range = {Address:"$B$2:$B$4",Rows:{Count:3},Columns:{Count:1},Parent:{Name:"Source",Parent:{Name:"isolated.xlsx"}},
    get Value2(){reads++;return expected.expectedValues;}};
  const app = {Version:"12.0",ApiEvent:{AddApiEventListener:(name:string,cb:()=>void)=>{callbacks.set(name,cb);},RemoveApiEventListener:(name:string)=>{callbacks.delete(name);}},
    InputBox:function(this:unknown){expect(this).toBe(app);calls++;return range;}} as unknown as WpsApplication;
  return {app,range,callbacks,reads:()=>reads,calls:()=>calls};
}
function setup() {const storage=memory(), h=host();const attempt=new WpsSelectionAttempt({storage,page:"page-A",run:"run-A"});return {storage,h,attempt};}
function done(storage:ReturnType<typeof memory>,attempt:WpsSelectionAttempt) {return selectionAttemptEvents(storage).find(e=>e.attempt===attempt.attempt&&e.kind==="completed")!;}

describe("DEV selection lifecycle evidence, never production authorization",()=>{
 it("durably registers run/page/request and started counters before InputBox; pauses before getter",()=>{
  const {storage,h,attempt}=setup();const input=h.app.InputBox!;
  h.app.InputBox=function(...args){const started=selectionAttemptEvents(storage).find(e=>e.kind==="started")!;
   expect(started).toMatchObject({run:"run-A",page:"page-A",request:attempt.request,attempt:attempt.attempt,valueAttempts:0,valueSuccesses:0,
    workbook:"isolated.xlsx",sheet:"Source",address:"$B$2:$B$4",expectedShape:{rows:3,columns:1}});
   return input.apply(h.app,args);};
  attempt.begin(h.app,expected);
  expect(attempt.awaitingRead).toBe(true);expect(h.reads()).toBe(0);expect(h.calls()).toBe(1);
  expect(selectionAttemptEvents(storage).at(-1)?.kind).toBe("before-value-read");
  expect(assessSelectionAttempt(selectionAttemptEvents(storage),attempt.attempt).conclusion).toBe("unknown");
  attempt.release();attempt.release();
  expect(h.reads()).toBe(1);expect(done(storage,attempt)).toMatchObject({valueAttempts:1,valueSuccesses:1,report:{outcome:"returned-range",range:{matchResult:"match"}}});
  const kinds=selectionAttemptEvents(storage).map(e=>e.kind);
  expect(kinds.indexOf("before-value-read")).toBeLessThan(kinds.indexOf("getter-attempt"));
  expect(kinds.indexOf("getter-attempt")).toBeLessThan(kinds.indexOf("getter-success"));
  expect(JSON.stringify(selectionAttemptEvents(storage))).not.toContain("PRIVATE_VALUE");
 });
 it.each(["SheetBeforeDelete","WorkbookNewSheet","WorkbookBeforeClose","WorkbookOpen"])("%s invalidates the checkpoint and proves zero reads",event=>{
  const {storage,h,attempt}=setup();attempt.begin(h.app,expected);h.callbacks.get(event)!();attempt.release();
  expect(h.reads()).toBe(0);expect(done(storage,attempt)).toMatchObject({valueAttempts:0,valueSuccesses:0,report:{outcome:"rejected",rejectReason:"lifecycle-invalidated"}});
  expect(assessSelectionAttempt(selectionAttemptEvents(storage),attempt.attempt).conclusion).toBe("invalidated-zero-read");
 });
 it("observed replacement while the native dialog is open stops Value2 after return",()=>{
  const {storage,h,attempt}=setup();h.app.InputBox=()=>{h.callbacks.get("SheetBeforeDelete")!();return h.range;};
  attempt.begin(h.app,expected);expect(h.reads()).toBe(0);expect(attempt.awaitingRead).toBe(false);
  expect(assessSelectionAttempt(selectionAttemptEvents(storage),attempt.attempt).conclusion).toBe("invalidated-zero-read");
 });
 it("explicit cancel has its own terminal with zero attempt/success even without a Range",()=>{
  const {storage,h,attempt}=setup();h.app.InputBox=()=>false;attempt.begin(h.app,expected);
  expect(done(storage,attempt)).toMatchObject({valueAttempts:0,valueSuccesses:0,report:{outcome:"canceled",range:null,canceled:true}});expect(h.reads()).toBe(0);
 });
 it("unknown terminal is not promoted to zero reads merely because invalidation was logged",()=>{
  const {storage,h,attempt}=setup();attempt.begin(h.app,expected);
  const entries=selectionAttemptEvents(storage).filter(e=>e.attempt===attempt.attempt);
  entries.push({...entries.at(-1)!,sequence:entries.length+1,kind:"invalidated",reason:"lost-page"});
  expect(assessSelectionAttempt(entries,attempt.attempt).conclusion).toBe("unknown");expect(h.reads()).toBe(0);
 });
 it("refresh exposes the old attempt but cannot hydrate or reactivate its pending closure",()=>{
  const {storage,h,attempt}=setup();attempt.begin(h.app,expected);recordSelectionPageOpen(storage,"page-B","run-B");
  const refreshed=new WpsSelectionAttempt({storage,page:"page-B",run:"run-B"});refreshed.release();expect(h.reads()).toBe(0);
  expect(assessSelectionAttempt(selectionAttemptEvents(storage),attempt.attempt).conclusion).toBe("unknown");
  attempt.release();expect(h.reads()).toBe(0);expect(done(storage,attempt).report?.rejectReason).toBe("lifecycle-invalidated");
 });
 it("page disposal invalidates and never repeats a getter on reopening",()=>{
  const {storage,h,attempt}=setup();attempt.begin(h.app,expected);attempt.dispose();attempt.release();
  expect(h.reads()).toBe(0);expect(assessSelectionAttempt(selectionAttemptEvents(storage),attempt.attempt).conclusion).toBe("invalidated-zero-read");
 });
 it("interleaving panes cannot overwrite records or keep reading after the other listener stopped",()=>{
  const {storage,h,attempt}=setup();attempt.begin(h.app,expected);const before=storage.values.size;
  const second=new WpsSelectionAttempt({storage,page:"page-B",run:"run-B"});const b=host();b.app.InputBox=()=>false;second.begin(b.app,expected);
  expect(storage.values.size).toBeGreaterThan(before);attempt.release();expect(h.reads()).toBe(0);
  expect(selectionAttemptEvents(storage).filter(e=>e.kind==="started")).toHaveLength(2);
  expect(done(storage,second).report?.outcome).toBe("canceled");expect(done(storage,attempt).report?.rejectReason).toBe("lifecycle-invalidated");
 });
 it("storage failure before start does not even open InputBox",()=>{
  const storage=memory(),h=host();storage.setItem=()=>{throw Error("quota");};
  new WpsSelectionAttempt({storage,page:"p",run:"r"}).begin(h.app,expected);expect(h.calls()).toBe(0);expect(h.reads()).toBe(0);
 });
 it("unavailable listener interface cannot permit a getter",()=>{
  const {storage,h,attempt}=setup();delete (h.app as unknown as {ApiEvent?:unknown}).ApiEvent;attempt.begin(h.app,expected);
  expect(h.reads()).toBe(0);expect(done(storage,attempt).report?.rejectReason).toBe("lifecycle-invalidated");
 });
 it("getter throws: attempt 1/success 0 with error classification, no false zero-read conclusion",()=>{
  const {storage,h,attempt}=setup();Object.defineProperty(h.range,"Value2",{get(){throw new TypeError("private");}});attempt.begin(h.app,expected);attempt.release();
  expect(done(storage,attempt)).toMatchObject({valueAttempts:1,valueSuccesses:0,report:{failure:{kind:"value-read-threw"}}});
  expect(assessSelectionAttempt(selectionAttemptEvents(storage),attempt.attempt).conclusion).toBe("terminal-observed");
 });
 it("invalidation during a getter cannot be misreported as invalidated with zero reads",()=>{
  const {storage,h,attempt}=setup();Object.defineProperty(h.range,"Value2",{get(){h.callbacks.get("SheetBeforeDelete")!();return expected.expectedValues;}});
  attempt.begin(h.app,expected);attempt.release();expect(done(storage,attempt)).toMatchObject({valueAttempts:1,valueSuccesses:1,report:{rejectReason:"lifecycle-invalidated"}});
  expect(assessSelectionAttempt(selectionAttemptEvents(storage),attempt.attempt).conclusion).not.toBe("invalidated-zero-read");
 });
 it("missing start, a gap or missing counters remains unknown even with a terminal",()=>{
  const {storage,h,attempt}=setup();attempt.begin(h.app,expected);attempt.release();const all=selectionAttemptEvents(storage);
  expect(assessSelectionAttempt(all.filter(e=>e.kind!=="started"),attempt.attempt).conclusion).toBe("unknown");
  expect(assessSelectionAttempt(all.filter(e=>e.kind!=="getter-attempt"),attempt.attempt).conclusion).toBe("unknown");
  expect(assessSelectionAttempt(all.map(e=>e.kind==="completed"?{...e,valueAttempts:undefined}:e),attempt.attempt).conclusion).toBe("unknown");
  expect([...storage.values.keys()].every(key=>key.startsWith(SELECTION_ATTEMPT_STORAGE))).toBe(true);
 });
});
