import {expect,it,vi} from "vitest";
import {WpsReadonlyEventProbe, WPS_EVENT_NAMES, WPS_EVENT_PROBE_STORAGE, type WpsProbeApiEvents} from "./wpsReadonlyEventProbe";

function fixture() {
  const callbacks=new Map<string,(...args:unknown[])=>void>();
  const api:WpsProbeApiEvents={AddApiEventListener:vi.fn((name,cb)=>{callbacks.set(name,cb);}),
    RemoveApiEventListener:vi.fn(name=>{callbacks.delete(name);})};
  let time=0;
  const storage=new Map<string,string>();
  const options={page:"page-one",utc:()=>new Date(1794200000000+time).toISOString(),monotonic:()=>++time,
    storage:{getItem:(k:string)=>storage.get(k)??null,setItem:(k:string,v:string)=>{storage.set(k,v);}}};
  return {api,callbacks,storage,options,application:{ApiEvent:api,Version:"12.0"},probe:new WpsReadonlyEventProbe(options)};
}
it("registers only after start; confirmation is only a marker, never proof of continuity or permission",()=>{
  const f=fixture();expect(f.api.AddApiEventListener).not.toHaveBeenCalled();
  f.probe.start(f.application);f.probe.start(f.application);f.probe.markConfirmation();
  expect(f.api.AddApiEventListener).toHaveBeenCalledTimes(4);
  expect(f.probe.snapshot()).toMatchObject({active:true,continuity:"unverified",selectionInvalidated:true,
    actualReadUtc:null,sourceReadCalls:0,hostSetterCalls:0,callCountScope:"probe-only"});
  expect(f.probe.snapshot().events.map(e=>e.kind)).toContain("confirmation-marker");
});
it.each(WPS_EVENT_NAMES)("records %s in receive order without inspecting callback objects or using reference equality",event=>{
  const f=fixture();f.probe.start(f.application);f.probe.markConfirmation();
  const opaque=new Proxy({}, {get(){throw new Error("DO NOT READ PATH, ID OR CANCEL");},set(){throw new Error("DO NOT CHANGE CANCEL");}});
  f.callbacks.get(event)!(opaque,opaque);
  const report=f.probe.snapshot(),entry=report.events.at(-1)!;
  expect(entry).toMatchObject({kind:"host-event",event,argumentTypes:["object","object"]});
  expect(entry.sequence).toBeGreaterThan(report.events.find(e=>e.kind==="confirmation-marker")!.sequence);
  expect(report).toMatchObject({selectionInvalidated:true,continuity:"unverified",sourceReadCalls:0});
  expect(JSON.stringify(report)).not.toMatch(/PATH|CANCEL|17\.125|"Source"|"Target"/);
});
it("invalidates on before-close even if user later cancels; no reauthorization or automatic read",()=>{
  const f=fixture();f.probe.start(f.application);f.callbacks.get("WorkbookBeforeClose")!({},{});
  f.probe.markConfirmation();expect(f.probe.snapshot().selectionInvalidated).toBe(true);
  expect(f.probe.snapshot().actualReadUtc).toBeNull();
});
it("retains an allowlisted timeline after refresh but never restores a listener or a pending read",()=>{
  const f=fixture();f.probe.start(f.application);f.callbacks.get("SheetBeforeDelete")!({});f.probe.invalidate();f.probe.stop();
  const next=new WpsReadonlyEventProbe({...f.options,page:"page-two"});
  expect(next.snapshot()).toMatchObject({active:false,selectionInvalidated:true,continuity:"unverified",sourceReadCalls:0});
  expect(next.snapshot().events.some(e=>e.event==="SheetBeforeDelete")).toBe(true);
  expect(next.snapshot().events.at(-1)).toMatchObject({page:"page-two",kind:"page-open"});
  expect(f.api.AddApiEventListener).toHaveBeenCalledTimes(4);
});
it("fails closed on missing API, rejected registration and partial throw; cleans this page's attempted registrations",()=>{
  const f=fixture();f.probe.start({});expect(f.probe.snapshot().active).toBe(false);
  vi.mocked(f.api.AddApiEventListener).mockImplementation((name,cb)=>{
    f.callbacks.set(name,cb);if(name==="WorkbookBeforeClose")throw new Error("private-path");
  });
  f.probe.start(f.application);expect(f.probe.snapshot().active).toBe(false);expect(f.callbacks.size).toBe(0);
  expect(f.api.RemoveApiEventListener).toHaveBeenCalledWith("WorkbookBeforeClose");
  expect(JSON.stringify(f.probe.snapshot())).not.toContain("private-path");
  const g=fixture();vi.mocked(g.api.AddApiEventListener).mockReturnValue(false);g.probe.start(g.application);
  expect(g.probe.snapshot().active).toBe(false);expect(g.api.RemoveApiEventListener).toHaveBeenCalledTimes(1);
});
it("does not reregister if listener removal failed; no duplicated unknown observers",()=>{
  const f=fixture();f.probe.start(f.application);vi.mocked(f.api.RemoveApiEventListener).mockImplementation(()=>{throw new Error("fail");});
  f.probe.stop();f.probe.start(f.application);expect(f.api.AddApiEventListener).toHaveBeenCalledTimes(4);
  expect(f.probe.snapshot().active).toBe(false);
});
it("exposes failed persistence and bounds logs; never stores payload objects, arbitrary old fields or errors",()=>{
  const f=fixture();f.storage.set(WPS_EVENT_PROBE_STORAGE,JSON.stringify({probeVersion:"readonly-events-20261109-v1",secret:"private",events:[
    {sequence:1,page:"old",utc:"2026-11-09T00:00:00.000Z",monotonicMs:1,kind:"host-event",event:"SheetBeforeDelete",payload:"secret-value"}]}));
  const p=new WpsReadonlyEventProbe(f.options);p.start(f.application);
  for(let i=0;i<320;i++)f.callbacks.get("WorkbookNewSheet")!({secret:"raw-value"});
  const report=p.snapshot();expect(report.events.length).toBe(300);expect(report.truncated).toBe(true);
  expect(JSON.stringify(report)).not.toMatch(/secret|raw-value|private/);
  const broken=new WpsReadonlyEventProbe({...f.options,storage:{getItem(){throw new Error("private");},setItem(){throw new Error("private");}}});
  expect(broken.snapshot().storageAvailable).toBe(false);
});
