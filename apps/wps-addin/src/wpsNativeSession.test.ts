import {afterEach,describe,expect,it,vi} from 'vitest';
import {WpsNativeSessionClient,prepareNativeSessionPlan,nativeBeforeResult,commitNativePlan,discardNativePlan,
  showNativeComparison,activateNativeComparison,suspendNativeComparison,consumeNativeMountReady,markNativePlan,clearNativePlanMarks,
  recoverNativeReview,finishNativeRecoveryReview} from './wpsNativeSession';
import {stampLiteralPlanOrigin} from '@excel-bro/core/literalPlanOrigin';
import type {AnalysisPlan} from '../../excel-addin/src/contracts';

class Socket {
  static OPEN=1; static instances:Socket[]=[];
  readyState=0;onopen:(()=>void)|null=null;onerror:(()=>void)|null=null;onclose:(()=>void)|null=null;
  onmessage:((event:{data:string})=>void)|null=null;
  sent:string[]=[];
  constructor(readonly url:string){Socket.instances.push(this);}
  open(){this.readyState=1;this.onopen?.();}
  send(text:string){this.sent.push(text);}
  close(){this.readyState=3;this.onclose?.();}
  reply(result:object){const {requestId}=JSON.parse(this.sent.at(-1)!);this.onmessage?.({data:JSON.stringify({requestId,ok:true,result})});}
}
afterEach(()=>{vi.unstubAllGlobals();vi.restoreAllMocks();Socket.instances=[];sessionStorage.clear();localStorage.clear();});

it('open readiness is copy-bound, single-use, short-lived and invalidated by disconnect or suspension',async()=>{
  const plan=stampLiteralPlanOrigin<AnalysisPlan>({id:'one',title:'one',summary:'one',assumptions:[],warnings:[],
    actions:[{type:'writeValues',sheet:'Sheet1',range:'C1',values:[[1]]}]},'literal_range_edit');
  const original={Name:'new.xlsx',FullName:'C:/new.xlsx'},copy={Name:'before',FullName:'before',Path:''};
  const call=vi.fn(async(operation:string)=>operation==='prepare'?{state:'prepared',beforeValue:null,beforeFormula:'',snapshotFingerprint:'before'}:
    operation==='readPanelComparison'?{state:'suspended',copyName:'before',genuineBeforeCopy:true}:{state:'ready'});
  const context={client:{active:true,call},authorization:{workbookRef:original,workbookFullName:'C:/new.xlsx',sheets:[{name:'Sheet1',index:1}]}} as unknown as Parameters<typeof prepareNativeSessionPlan>[0];
  const prepared=await prepareNativeSessionPlan(context,plan),before=await nativeBeforeResult(prepared);
  const staged=await showNativeComparison({Workbooks:{Item:()=>copy}} as unknown as Parameters<typeof showNativeComparison>[0],before);
  const now=vi.spyOn(Date,'now').mockReturnValue(1000);
  await activateNativeComparison(staged);
  expect(consumeNativeMountReady({...staged})).toBe(false);
  expect(consumeNativeMountReady(staged)).toBe(true);expect(consumeNativeMountReady(staged)).toBe(false);
  await activateNativeComparison(staged);now.mockReturnValue(2000);
  expect(consumeNativeMountReady(staged)).toBe(false);
  await activateNativeComparison(staged);Object.assign(context.client,{active:false});
  expect(consumeNativeMountReady(staged)).toBe(false);
  Object.assign(context.client,{active:true});await activateNativeComparison(staged);await suspendNativeComparison(staged);
  expect(consumeNativeMountReady(staged)).toBe(false);
  expect(call.mock.calls.some(([op])=>['commit','discard'].includes(op))).toBe(false);
});
describe('connection-owned WPS native session',()=>{
  it('hydrates the original task in a fresh pane with its session grant, without replaying prepare or commit',async()=>{
    vi.stubGlobal('WebSocket',Socket);
    vi.stubGlobal('opener',null);
    vi.stubGlobal('crypto',{subtle:{digest:async()=>new Uint8Array(32).buffer},randomUUID:()=> 'driver-request'});
    const executionId='d9e84144-c671-4605-9369-29c04966c3af',workbookPathHash='0'.repeat(64),key='a'.repeat(48);
    const app={ActiveWorkbook:{Name:'Recovery.xlsx',FullName:'C:/Recovery.xlsx',Path:'C:/',Worksheets:{Count:3,
      Item:(index:number)=>({Name:`结果${index}`})}}} as unknown as Parameters<typeof recoverNativeReview>[0];
    const pathId={executionId,workbookPathHash};
    localStorage.setItem('excel-bro:wps-native-recovery-lookup',JSON.stringify({...pathId,writtenAt:Date.now()}));
    expect(await recoverNativeReview(app,()=>true)).toBeNull();
    expect(Socket.instances).toHaveLength(0);
    sessionStorage.setItem('excel-bro:wps-native-review-session',JSON.stringify({...pathId,key,messageId:'original-message',
      sheetIndexes:[1,2,3],expires:Date.now()+5000}));
    const recovering=recoverNativeReview(app,()=>true);
    await vi.waitFor(()=>expect(Socket.instances).toHaveLength(1));
    const socket=Socket.instances[0];socket.open();
    await vi.waitFor(()=>expect(socket.sent).toHaveLength(1));
    expect(JSON.parse(socket.sent[0])).toMatchObject({operation:'recoveryStatus',recovery:pathId});
    expect(socket.sent[0]).not.toContain(key);
    socket.reply({state:'pending',executionId});
    await vi.waitFor(()=>expect(socket.sent).toHaveLength(2));
    expect(JSON.parse(socket.sent[1])).toMatchObject({operation:'attachReview',reviewKey:key,recovery:pathId,
      scope:{workbookPathHash,sheets:[{name:'结果1',index:1},{name:'结果2',index:2},{name:'结果3',index:3}]}});
    const actions=[24,135,99].map((value,index)=>({type:'writeValues',sheet:`结果${index+1}`,range:'C1',values:[[value]]}));
    const targets=[20,130,90].map((beforeValue,index)=>({sheet:`结果${index+1}`,range:'C1',beforeValue,snapshotFingerprint:`before-${index}`}));
    socket.reply({state:'verified',writeCalls:3,writeProgress:{totalActions:3,verifiedActions:3,inFlightActionIndex:null},
      recoveredPlan:{id:'original-plan',title:'原计划',summary:'原计划',actions},recoveredBefore:{snapshotFingerprint:'the-original-copy',targets}});
    const restored=(await recovering)!;
    expect(restored.messageId).toBe('original-message');
    expect(restored.prepared.actions.map(action=>action.beforeValues)).toEqual([[[20]],[[130]],[[90]]]);
    const review=await commitNativePlan(restored.prepared,restored.messageId);
    expect(review.executionId).toBe(executionId);
    expect(review.planId).toBe('original-plan');
    expect(sessionStorage.getItem('excel-bro:wps-native-review-session')).toBeNull();

    const discard=discardNativePlan(restored.prepared);
    await vi.waitFor(()=>expect(socket.sent).toHaveLength(3));
    socket.reply({state:'restored',restoreCalls:3});await discard;
    const finish=finishNativeRecoveryReview(executionId,'discarded');
    await vi.waitFor(()=>expect(socket.sent).toHaveLength(4));
    socket.reply({state:'discarded'});await finish;
    expect(socket.sent.map(value=>JSON.parse(value).operation)).toEqual(['recoveryStatus','attachReview','discard','finishRecoveryReview']);
  });
  it('reports background/window blockers without replaying or suggesting a blind resend',async()=>{
    vi.stubGlobal('WebSocket',Socket);
    const client=new WpsNativeSessionClient('ws://127.0.0.1/session'),socket=Socket.instances[0];socket.open();
    const request=client.call('prepare');await Promise.resolve();
    const {requestId}=JSON.parse(socket.sent[0]);
    socket.onmessage?.({data:JSON.stringify({requestId,ok:false,code:'SESSION_COMPARISON_OTHER_BOOKS'})});
    await expect(request).rejects.toThrow('写入前停止');
    expect(socket.sent.map(text=>JSON.parse(text).operation)).toEqual(['prepare']);
  });
  it('creates and clears marks only over its existing connection, retaining cleanup after partial failure',async()=>{
    const plan=stampLiteralPlanOrigin<AnalysisPlan>({id:'mark',title:'mark',summary:'mark',assumptions:[],warnings:[],
      actions:[{type:'writeValues',sheet:'Sheet1',range:'C1',values:[[1]]}]},'literal_range_edit');
    const call=vi.fn(async(operation:string)=>operation==='prepare'?{state:'prepared',beforeValue:null,beforeFormula:'',snapshotFingerprint:'before'}:
      operation==='mark'?{state:'marked',markerCount:1}:{state:'marks_cleared',markerCount:0});
    const context={client:{call},authorization:{workbookRef:{},workbookFullName:'C:/new.xlsx',sheets:[{name:'Sheet1',index:1}]}} as unknown as Parameters<typeof prepareNativeSessionPlan>[0];
    const prepared=await prepareNativeSessionPlan(context,plan);
    await markNativePlan(prepared);await clearNativePlanMarks(prepared);
    call.mockRejectedValueOnce(new Error('partial'));
    const failure=await markNativePlan(prepared).catch(error=>error);
    expect(failure.marker).toBeDefined();expect(failure.message).toBe('partial');
    await clearNativePlanMarks(prepared);
    expect(call.mock.calls.map(([op])=>op)).toEqual(['prepare','mark','clearMarks','mark','clearMarks']);
    expect(call.mock.calls.slice(1).every(args=>args.length===1)).toBe(true);
  });
  it('prepares three snapshots in one transaction and restores through the same connection',async()=>{
    const names=['结果1','结果2','结果3'],addresses=['B2','E7','H12'],before=[20,130,90],after=[24,135,99];
    const plan=stampLiteralPlanOrigin<AnalysisPlan>({id:'multi',title:'multi',summary:'multi',assumptions:[],warnings:[],actions:names.map((sheet,i)=>({type:'writeValues',sheet,range:addresses[i],values:[[after[i]]]}))},'literal_range_edit');
    const targets=names.map((sheet,i)=>({sheet,range:addresses[i],beforeValue:before[i],beforeFormula:before[i],snapshotFingerprint:'before-'+i}));
    const call=vi.fn(async(operation:string)=>operation==='prepare'?{state:'prepared',snapshotFingerprint:'all',targets}:operation==='discard'?{state:'restored',restoreCalls:3}:
      {state:'verified',writeCalls:3,writeProgress:{totalActions:3,verifiedActions:3,inFlightActionIndex:null}});
    const context={client:{call},authorization:{sheets:names.map((name,i)=>({name,index:i+1})),workbookFullName:'C:/new.xlsx'}} as unknown as Parameters<typeof prepareNativeSessionPlan>[0];
    const prepared=await prepareNativeSessionPlan(context,plan);
    expect(prepared.actions.map(a=>a.beforeValues)).toEqual(before.map(v=>[[v]]));
    expect((await nativeBeforeResult(prepared)).values.map(v=>v.values)).toEqual(before.map(v=>[[v]]));
    await commitNativePlan(prepared);await commitNativePlan(prepared);await discardNativePlan(prepared);
    expect(call.mock.calls.filter(([op])=>op==='prepare')).toHaveLength(1);
    expect(call.mock.calls.filter(([op])=>op==='commit')).toHaveLength(1);
    expect(call.mock.calls.filter(([op])=>op==='discard')).toHaveLength(1);
  });
  it('does not create a verified review from an incomplete native checkpoint', async()=>{
    const plan=stampLiteralPlanOrigin<AnalysisPlan>({id:'multi',title:'multi',summary:'multi',assumptions:[],warnings:[],
      actions:['a','b','c'].map(sheet=>({type:'writeValues',sheet,range:'C1',values:[[1]]}))},'literal_range_edit');
    const targets=plan.actions.map(action=>({...action,beforeValue:0,snapshotFingerprint:'before-'+action.sheet}));
    const call=vi.fn(async(operation:string)=>operation==='prepare'?{state:'prepared',snapshotFingerprint:'all',targets}:
      {state:'verified',writeCalls:3,writeProgress:{totalActions:3,verifiedActions:2,inFlightActionIndex:2}});
    const context={client:{call},authorization:{sheets:['a','b','c'].map((name,i)=>({name,index:i+1})),
      workbookFullName:'C:/new.xlsx'}} as unknown as Parameters<typeof prepareNativeSessionPlan>[0];
    const prepared=await prepareNativeSessionPlan(context,plan);

    await expect(commitNativePlan(prepared)).rejects.toThrow('没有核实');
    expect(context.record).toBeUndefined();
    expect(call.mock.calls.map(([operation])=>operation)).toEqual(['prepare','commit']);
  });
  it('rejects incomplete or reordered per-sheet snapshot receipts',async()=>{
    const plan=stampLiteralPlanOrigin<AnalysisPlan>({id:'multi',title:'multi',summary:'multi',assumptions:[],warnings:[],actions:['a','b'].map(sheet=>({type:'writeValues',sheet,range:'C1',values:[[1]]}))},'literal_range_edit');
    const context={client:{call:async()=>({state:'prepared',snapshotFingerprint:'all',targets:[{sheet:'b',range:'C1',snapshotFingerprint:'wrong'}]})},authorization:{sheets:[{name:'a',index:1},{name:'b',index:2}]}} as unknown as Parameters<typeof prepareNativeSessionPlan>[0];
    await expect(prepareNativeSessionPlan(context,plan)).rejects.toThrow('每张目标表');
  });
  it('disconnect rejects in-flight and later calls without reconnecting or replaying',async()=>{
    vi.stubGlobal('WebSocket',Socket);
    const client=new WpsNativeSessionClient('ws://127.0.0.1/session'),socket=Socket.instances[0];socket.open();
    const authorized=client.call('authorize',{scope:{}});await Promise.resolve();socket.reply({state:'authorized'});await authorized;
    const write=client.call('commit');await Promise.resolve();
    const failed=expect(write).rejects.toThrow('已失效');socket.close();await failed;
    await expect(client.call('commit')).rejects.toThrow('已失效');
    expect(Socket.instances).toHaveLength(1);
    expect(socket.sent.map(s=>JSON.parse(s).operation)).toEqual(['authorize','commit']);
  });
  it('pagehide closes the native connection and does not persist authorization',async()=>{
    vi.stubGlobal('WebSocket',Socket);
    const client=new WpsNativeSessionClient('ws://127.0.0.1/session'),socket=Socket.instances[0];socket.open();
    await client.ready;window.dispatchEvent(new Event('pagehide'));
    expect(client.active).toBe(false);
    await expect(client.call('discard')).rejects.toThrow('已失效');
    expect(socket.sent).toHaveLength(0);
  });
  it('unknown response correlation invalidates the connection',async()=>{
    vi.stubGlobal('WebSocket',Socket);
    const client=new WpsNativeSessionClient('ws://127.0.0.1/session'),socket=Socket.instances[0];socket.open();
    const request=client.call('inspect');await Promise.resolve();
    const failed=expect(request).rejects.toThrow('已失效');
    socket.onmessage?.({data:JSON.stringify({requestId:'other',ok:true,result:{state:'verified'}})});await failed;
    expect(client.active).toBe(false);
  });
});
