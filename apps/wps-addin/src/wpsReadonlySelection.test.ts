// @vitest-environment jsdom
import { beforeEach, expect, it, vi } from 'vitest';
import { WpsReadonlySelection } from './wpsReadonlySelection';
import { loadWpsReadonlySelectionAudit } from './wpsReadonlySelectionAudit';
import type { SourceAuthorizationTask } from '../../excel-addin/src/hooks/useSourceAuthorizationTask';
import type { WpsApplication } from './wpsHost';
import { createWpsSdkBridgeBinding, createWpsSdkBridgeHostPorts, createWpsBridgeLiveContext } from './wpsSdkBridgeHost';

const args = {mode:'rows' as const,scope:'selected' as const,sheets:['Source'],range:'B2:B4',hasHeaders:false,readSemantics:'cells' as const,limit:3};
const task: SourceAuthorizationTask = {id:'original-task',conversationId:'original-chat',originalPrompt:'original question',required:['Source'],status:'waiting',freshSelectionBook:'C:\\independent.xlsx',
  intent:{kind:'tool_request',provider:'model',turnId:'original-task',planningGoal:'read_only',summary:'read',confirmedPrompt:'original question',request:{id:'query',tool:'query_table',arguments:args}}};
beforeEach(()=>localStorage.clear());
function fixture() {
  const events = new Map<string,()=>void>(), reads=vi.fn(()=>[[17.125],[-28.75],[309.5]]), writes=vi.fn();
  const book = {Name:'independent.xlsx',FullName:'C:\\independent.xlsx',Worksheets:{Count:2,Item:(i:number|string)=>({Name:i===1?'Source':'Target',Index:i,Range:()=>{throw Error('must not reacquire by name');}})},ActiveSheet:{Name:'Target'}};
  const range = {Parent:{Name:'Source',Parent:book},Address:'$B$2:$B$4',Row:2,Column:2,Rows:{Count:3},Columns:{Count:1},Areas:{Count:1},get Value2(){return reads();},set Value2(v:unknown){writes(v);}};
  const app={ActiveWorkbook:book,ActiveSheet:{Name:'Target'},InputBox:vi.fn(function(this:unknown,...parameters:unknown[]){expect(this).toBe(app);expect(parameters).toHaveLength(8);expect(parameters[7]).toBe(8);return range;}),ApiEvent:{AddApiEventListener:vi.fn((name:string,fn:()=>void)=>{events.set(name,fn);}),RemoveApiEventListener:vi.fn((name:string)=>{events.delete(name);})}} as unknown as WpsApplication;
  const held = new Set<string>();
  const locks={request:vi.fn(async(name:string,_options:unknown,callback:(lock:object|null)=>unknown)=>{
    if(held.has(name))return callback(null);held.add(name);try{return await callback({});}finally{held.delete(name);}
  })} as unknown as Pick<LockManager,'request'>;
  const env={locks,storage:localStorage,lifecycle:window};
  const native=new WpsReadonlySelection(()=>app,env);
  const target={fileKey:book.FullName,fileRef:{},name:book.Name,sheets:[{id:'1',name:'Source'},{id:'2',name:'Target'}],selected:['1','2']};
  return {native,app,book,range,reads,writes,events,target,env,held};
}
it('fresh native consent reads the same returned Range once, no SId/wrapper equality, only local data',async()=>{
  const f=fixture();f.native.open(task);expect(f.reads).not.toHaveBeenCalled();
  expect(await f.native.capture(task,f.target)).toBeNull();expect(f.reads).toHaveBeenCalledTimes(1);expect(f.writes).not.toHaveBeenCalled();
  expect(f.native.read(task.id,'op','Source','B2:B4',{rows:3,cells:3})).toEqual({range:'B2:B4',values:[[17.125],[-28.75],[309.5]]});
  f.native.read(task.id,'op','Source','B2:B4',{rows:3,cells:3});expect(f.reads).toHaveBeenCalledTimes(1);
  expect(()=>f.native.read(task.id,'other-op','Source','B2:B4',{rows:3,cells:3})).toThrow();
  expect(localStorage.getItem(`excel-bro-readonly-selection-attempt-v1:${task.id}`)).not.toContain('17.125');f.native.dispose();
  expect(loadWpsReadonlySelectionAudit(localStorage).selections[0]).toMatchObject({valueAttempts:1,valueSuccesses:1,conclusion:'settled-getters-returned'});
  expect(JSON.stringify(loadWpsReadonlySelectionAudit(localStorage))).not.toContain('17.125');
});
it.each(['SheetBeforeDelete','WorkbookNewSheet','WorkbookBeforeClose','WorkbookOpen'])('draft invalidated by %s never reads replacement even with identical name/content',async event=>{
  const f=fixture();f.native.open(task);f.events.get(event)!();expect(await f.native.capture(task,f.target)).toContain('已变化');expect(f.reads).not.toHaveBeenCalled();expect(f.app.InputBox).not.toHaveBeenCalled();f.native.dispose();
  expect(loadWpsReadonlySelectionAudit(localStorage).selections[0]).toMatchObject({valueAttempts:0,valueSuccesses:0,conclusion:'settled-zero-instrumented-getters'});
});
it('closing draft and fresh selection allow a NEW explicit consent after a conservative close-cancel invalidation',async()=>{
  const f=fixture();f.native.open(task);f.events.get('WorkbookBeforeClose')!();f.native.dispose();f.native.open(task);
  expect(await f.native.capture(task,f.target)).toBeNull();expect(f.reads).toHaveBeenCalledTimes(1);f.native.dispose();
});
it('cancel and omission do not read or consume the task',async()=>{
  const f=fixture();f.native.open(task);
  expect(await f.native.capture(task,{...f.target,selected:['2']})).toContain('尚未选择');expect(f.app.InputBox).not.toHaveBeenCalled();
  vi.mocked(f.app.InputBox!).mockReturnValueOnce(false);expect(await f.native.capture(task,f.target)).toContain('已取消');expect(f.reads).not.toHaveBeenCalled();
  expect(await f.native.capture(task,f.target)).toBeNull();f.native.dispose();
});
it.each(['book','sheet','address','areas','shape','oversized','purpose'])('%s mismatch stops before getter',async kind=>{
  const f=fixture();const t=structuredClone(task);
  if(kind==='book')f.target.fileKey='C:\\other.xlsx';
  if(kind==='sheet')f.range.Parent.Name='Target';
  if(kind==='address')f.range.Address='$B$2:$B$5';
  if(kind==='areas')f.range.Areas.Count=2;
  if(kind==='shape')f.range.Rows.Count=4;
  if(kind==='oversized')t.intent.request.arguments.range='B1:B1048576';
  if(kind==='purpose')t.intent.planningGoal='write_preview';
  f.native.open(t);expect(await f.native.capture(t,f.target)).not.toBeNull();expect(f.reads).not.toHaveBeenCalled();f.native.dispose();
});
it('events inside native dialog and after capture revoke old read, without deferred host access',async()=>{
  const f=fixture();f.native.open(task);vi.mocked(f.app.InputBox!).mockImplementationOnce(()=>{f.events.get('SheetBeforeDelete')!();return f.range;});
  expect(await f.native.capture(task,f.target)).toContain('已变化');expect(f.reads).not.toHaveBeenCalled();
  f.native.open(task);expect(await f.native.capture(task,f.target)).toBeNull();f.events.get('WorkbookBeforeClose')!();
  expect(()=>f.native.read(task.id,'op','Source','B2:B4',{rows:3,cells:3})).toThrow();expect(f.reads).toHaveBeenCalledTimes(1);f.native.dispose();
});
it('refresh cannot rehydrate a captured input or repeat getter after response loss',async()=>{
  const f=fixture();f.native.open(task);expect(await f.native.capture(task,f.target)).toBeNull();window.dispatchEvent(new Event('pagehide'));
  const reopened=new WpsReadonlySelection(()=>f.app,f.env);reopened.open(task);
  expect(()=>reopened.read(task.id,'op','Source','B2:B4',{rows:3,cells:3})).toThrow();
  expect(await reopened.capture(task,f.target)).toContain('不会重复读取');expect(f.reads).toHaveBeenCalledTimes(1);reopened.dispose();f.native.dispose();
});
it('atomic cross-pane task claim and durable attempt suppress competing confirmation',async()=>{
  const f=fixture();f.native.open(task);f.held.add(`excel-bro-readonly-selection:${task.id}`);
  expect(await f.native.capture(task,f.target)).toContain('另一窗格');expect(f.reads).not.toHaveBeenCalled();f.held.clear();
  const other=new WpsReadonlySelection(()=>f.app,f.env);other.open(task);
  await Promise.all([f.native.capture(task,f.target),other.capture(task,f.target)]);
  // A stale pane may briefly hold the lock and make both clicks stop. The
  // current owner can explicitly retry after that lock has been released.
  if(f.reads.mock.calls.length===0)expect(await other.capture(task,f.target)).toBeNull();
  expect(f.reads).toHaveBeenCalledTimes(1);other.dispose();f.native.dispose();
});
it('missing locks/storage failure fail closed; no fallback based on absence of events',async()=>{
  const f=fixture();expect(()=>new WpsReadonlySelection(()=>f.app,{...f.env,locks:undefined}).open(task)).toThrow('跨窗格');
  const native=new WpsReadonlySelection(()=>f.app,{...f.env,storage:{getItem:()=>null,setItem:()=>{throw Error('storage unavailable');}}});
  expect(()=>native.open(task)).toThrow('授权记录不可用');expect(f.reads).not.toHaveBeenCalled();native.dispose();
});
it('a stale pane cannot remove a newer picker listener; ownership alone never grants data',async()=>{
  const f=fixture();f.native.open(task);const newer=new WpsReadonlySelection(()=>f.app,f.env);newer.open(task);
  f.native.dispose();expect(f.events.has('SheetBeforeDelete')).toBe(true);expect(f.reads).not.toHaveBeenCalled();
  f.events.get('SheetBeforeDelete')!();expect(await newer.capture(task,f.target)).toContain('已变化');expect(f.reads).not.toHaveBeenCalled();newer.dispose();
});
it('a throwing getter leaves an attempt, does not claim successful read or silently try again',async()=>{
  const f=fixture();f.reads.mockImplementation(()=>{throw Error('native getter failed');});f.native.open(task);
  expect(await f.native.capture(task,f.target)).toContain('授权记录不可用');expect(f.native.has(task.id)).toBe(false);
  expect(JSON.parse(localStorage.getItem(`excel-bro-readonly-selection-attempt-v1:${task.id}`)!)).toMatchObject({state:'getter-attempt',valueAttempts:1,valueSuccesses:0});
  expect(await f.native.capture(task,f.target)).toContain('不会重复读取');expect(f.reads).toHaveBeenCalledTimes(1);f.native.dispose();
});
it('formal read_only bridge consumes snapshot and preserves B2; other purposes/targets cannot use it',async()=>{
  const f=fixture();f.native.open(task);expect(await f.native.capture(task,f.target)).toBeNull();
  const live=()=>createWpsBridgeLiveContext(f.app,[1,2],false),base=createWpsSdkBridgeBinding({taskId:task.id,...live()}),binding={...base,planningGoal:'read_only' as const};
  const call={operationId:'op_'+'a'.repeat(32),tool:'query_table' as const,arguments:args,requestFingerprint:'a'.repeat(64),expiresAt:0,planningGoal:'read_only' as const};
  const ports=createWpsSdkBridgeHostPorts({liveContext:live,queryFence:()=>args,confirmedReadonlyTask:id=>f.native.has(id),confirmedReadonlyInput:(...a)=>f.native.read(...a)},binding,{application:()=>f.app});
  expect(await ports.execute(binding,call)).toMatchObject({kind:'result',result:{rows:[[17.125],[-28.75],[309.5]],complete:true}});
  expect(await ports.execute({...binding,planningGoal:'write_preview'},{...call,planningGoal:'write_preview'})).toMatchObject({kind:'error'});
  expect(await ports.execute(binding,{...call,arguments:{...args,sheets:['Target']}})).toMatchObject({kind:'error'});
  expect(f.reads).toHaveBeenCalledTimes(1);expect(f.writes).not.toHaveBeenCalled();f.native.dispose();
});
