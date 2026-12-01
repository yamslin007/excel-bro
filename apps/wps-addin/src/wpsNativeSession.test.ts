import {afterEach,describe,expect,it,vi} from 'vitest';
import {WpsNativeSessionClient,prepareNativeSessionPlan,nativeBeforeResult,commitNativePlan,discardNativePlan,
  showNativeComparison,activateNativeComparison,suspendNativeComparison,consumeNativeMountReady,markNativePlan,clearNativePlanMarks,
  recoverNativeReview,finishNativeRecoveryReview,acknowledgeNativeReviewReceipt,reconcileNativeRecoveryScope,pendingNativeRecovery,readNativeRecoveryLookup} from './wpsNativeSession';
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

async function receiptFixture(path='C:/receipt.xlsx', workbookPathHash='c'.repeat(64)) {
  vi.stubGlobal('opener',null);
  const executionId=crypto.randomUUID(),reviewKey='b'.repeat(48);
  const plan=stampLiteralPlanOrigin<AnalysisPlan>({id:'receipt-'+executionId,title:'receipt',summary:'receipt',assumptions:[],warnings:[],
    actions:['a','b'].map((sheet,i)=>({type:'writeValues',sheet,range:'C1',values:[[i+1]]}))},'literal_range_edit');
  const targets=plan.actions.map(action=>({sheet:action.sheet,range:'C1',beforeValue:0,snapshotFingerprint:'before-'+action.sheet}));
  const result={state:'verified',writeCalls:2,writeProgress:{totalActions:2,verifiedActions:2,inFlightActionIndex:null as number|null}};
  const call=vi.fn(async(operation:string,fields:Record<string,unknown>={})=>{
    if(operation==='prepare')return {state:'prepared',snapshotFingerprint:'all',targets,executionId,reviewKey,withdrawalKey:'d'.repeat(64)};
    if(operation==='clearMarks')return {state:'marks_cleared',markerCount:0};
    if(operation==='discard')return {state:'restored',restoreCalls:2};
    if(operation==='inspect' && fields.reviewReceipt)return {...result,reviewReceipt:fields.reviewReceipt};
    return result;
  });
  const context={client:{call,active:true},workbookPathHash,
    authorization:{sheets:[{name:'a',index:1},{name:'b',index:2}],workbookFullName:path}} as unknown as Parameters<typeof prepareNativeSessionPlan>[0];
  const prepared=await prepareNativeSessionPlan(context,plan);
  return {context,prepared,executionId,call,result};
}

describe('usable-review receipt keeps lost-response recovery separate from send success',()=>{
  it('keeps two same-named books independently discoverable and only clears the finished book', async () => {
    const aPath = 'C:/Synthetic/A/receipt.xlsx';
    const bPath = 'C:/Synthetic/B/receipt.xlsx';
    const hash = async (path: string) => Array.from(new Uint8Array(
      await crypto.subtle.digest('SHA-256', new TextEncoder().encode(path.toLowerCase()))
    ), byte => byte.toString(16).padStart(2, '0')).join('');
    const a = await receiptFixture(aPath, await hash(aPath));
    const b = await receiptFixture(bPath, await hash(bPath));
    await commitNativePlan(a.prepared, 'message-a');
    await commitNativePlan(b.prepared, 'message-b');
    expect(await readNativeRecoveryLookup(aPath)).toEqual({
      executionId: a.executionId, workbookPathHash: a.context.workbookPathHash
    });
    expect(await readNativeRecoveryLookup(bPath)).toEqual({
      executionId: b.executionId, workbookPathHash: b.context.workbookPathHash
    });
    const publicLookups = Object.entries(localStorage)
      .filter(([key]) => key.startsWith('excel-bro:wps-native-recovery-lookup'))
      .map(([, value]) => JSON.parse(value));
    expect(publicLookups).toHaveLength(2);
    expect(publicLookups).toEqual(expect.arrayContaining([a, b].map(f => ({
      executionId:f.executionId, workbookPathHash:f.context.workbookPathHash, writtenAt:expect.any(Number)
    }))));
    await finishNativeRecoveryReview(b.executionId, 'confirmed');
    expect(await readNativeRecoveryLookup(bPath)).toBeNull();
    expect(await readNativeRecoveryLookup(aPath)).toMatchObject({ executionId:a.executionId });
    expect(Object.values(sessionStorage)).toEqual([expect.stringContaining('message-a')]);
    expect(a.call.mock.calls.map(([op]) => op)).toEqual(['prepare','commit']);
    expect(b.call.mock.calls.map(([op]) => op)).toEqual(['prepare','commit']);
  });

  it('does not return A’s attached review when the native receipt arrives after switching to same-named B', async () => {
    vi.stubGlobal('WebSocket',Socket);
    const cryptoId='a9e84144-c671-4605-9369-29c04966c3af';
    vi.stubGlobal('crypto',{subtle:{digest:async()=>new Uint8Array(32).buffer},randomUUID:()=>cryptoId});
    const f=await receiptFixture('C:/A/receipt.xlsx', '0'.repeat(64));
    await commitNativePlan(f.prepared,'original-message');
    const a={Name:'receipt.xlsx',FullName:'C:/A/receipt.xlsx',Path:'C:/A/',Worksheets:{Count:2,
      Item:(i:number)=>({Name:['a','b'][i-1]})}};
    const b={...a, FullName:'C:/B/receipt.xlsx',Path:'C:/B/'};
    const app={ActiveWorkbook:a};
    const outcome=recoverNativeReview(app as never,()=>true).then(value=>({value}),error=>({error}));
    await vi.waitFor(()=>expect(Socket.instances).toHaveLength(1));
    const socket=Socket.instances[0];socket.open();
    await vi.waitFor(()=>expect(socket.sent).toHaveLength(1));
    socket.reply({state:'pending',executionId:f.executionId});
    await vi.waitFor(()=>expect(socket.sent).toHaveLength(2));
    app.ActiveWorkbook=b;
    socket.reply({...f.result,recoveredPlan:f.prepared.plan,recoveredBefore:{snapshotFingerprint:'all',
      targets:['a','b'].map(sheet=>({sheet,range:'C1',beforeValue:0,snapshotFingerprint:'before-'+sheet}))}});
    expect(await outcome).toEqual({error:expect.any(Error)});
    expect(socket.readyState).toBe(3);
    expect(socket.sent.map(payload=>JSON.parse(payload).operation)).toEqual(['recoveryStatus','attachReview']);
    expect(f.call.mock.calls.map(([op])=>op)).toEqual(['prepare','commit']);
  });

  it('sends only the matching task withdrawal and proposed selection, retaining the handle until the owner acknowledges',async()=>{
    vi.stubGlobal('WebSocket',Socket);
    vi.stubGlobal('crypto',{subtle:{digest:async()=>new Uint8Array(32).buffer},randomUUID:()=> 'a9e84144-c671-4605-9369-29c04966c3af'});
    const f=await receiptFixture();
    const workbookPathHash='0'.repeat(64);
    f.context.workbookPathHash=workbookPathHash;
    // Lose the commit response after preparation, as before a page reload at 2/3.
    f.call.mockRejectedValueOnce(new Error('disconnected'));
    await expect(commitNativePlan(f.prepared,'original-message')).rejects.toThrow('disconnected');
    const storageKey='excel-bro:wps-native-withdrawal:'+workbookPathHash;
    expect(JSON.parse(localStorage.getItem(storageKey)!)).toEqual({executionId:f.executionId,withdrawalKey:'d'.repeat(64),indexes:[1,2]});
    for (const state of ['unexpected','scope_withdrawn']) {
      const update=reconcileNativeRecoveryScope('C:/receipt.xlsx',[{index:1,name:'a'},{index:3,name:'unrelated'}]);
      const socketIndex=state==='unexpected'?0:1;
      await vi.waitFor(()=>expect(Socket.instances).toHaveLength(socketIndex+1));
      const socket=Socket.instances[socketIndex];socket.open();
      await vi.waitFor(()=>expect(socket.sent).toHaveLength(1));
      expect(JSON.parse(socket.sent[0])).toEqual({requestId:expect.any(String),operation:'withdrawRecovery',
        recovery:{executionId:f.executionId,workbookPathHash},withdrawalKey:'d'.repeat(64),remainingSheets:[{index:1,name:'a'}]});
      socket.reply({state,executionId:f.executionId,resumeEntryAvailable:false});
      if(state==='unexpected') {
        await expect(update).rejects.toThrow('范围尚未变更');
        expect(localStorage.getItem(storageKey)).not.toBeNull();
      } else {
        await update;
        expect(localStorage.getItem(storageKey)).toBeNull();
        expect(await pendingNativeRecovery({ActiveWorkbook:{FullName:'C:/receipt.xlsx'}} as never)).toBeNull();
        expect(await readNativeRecoveryLookup('C:/receipt.xlsx')).toEqual({executionId:f.executionId,workbookPathHash});
        expect(sessionStorage.getItem('excel-bro:wps-native-review-session:' + f.context.workbookPathHash)).toBeNull();
      }
    }
  });
  it('keeps the original tab grant after the read-only render receipt',async()=>{
    const f=await receiptFixture();
    const record=await commitNativePlan(f.prepared,'original-message');
    expect(record.executionId).toBe(f.executionId);
    const originalGrant=sessionStorage.getItem('excel-bro:wps-native-review-session:' + f.context.workbookPathHash);
    expect(originalGrant).toContain('original-message');
    expect(localStorage.getItem('excel-bro:wps-native-recovery-lookup:' + f.context.workbookPathHash)).toContain(f.executionId);
    expect(f.call.mock.calls.map(([op])=>op)).toEqual(['prepare','commit']);
    // The panel invokes this only after its review controller renders reviewing.
    await Promise.all([acknowledgeNativeReviewReceipt(f.executionId),acknowledgeNativeReviewReceipt(f.executionId)]);
    expect(f.call.mock.calls.map(([op])=>op)).toEqual(['prepare','commit','inspect']);
    expect(f.call.mock.calls.at(-1)).toEqual(['inspect',{reviewReceipt:f.executionId}]);
    expect(sessionStorage.getItem('excel-bro:wps-native-review-session:' + f.context.workbookPathHash)).toBe(originalGrant);
    expect(localStorage.getItem('excel-bro:wps-native-recovery-lookup:' + f.context.workbookPathHash)).toBeNull();
    await acknowledgeNativeReviewReceipt(f.executionId);
    expect(f.call.mock.calls.filter(([op])=>op==='inspect')).toHaveLength(1);
  });
  it.each(['confirmed','discarded'] as const)('rehydrates the received review after reload then %s without replay',async(decision)=>{
    vi.stubGlobal('WebSocket',Socket);
    vi.stubGlobal('crypto',{subtle:{digest:async()=>new Uint8Array(32).buffer},randomUUID:()=> 'a9e84144-c671-4605-9369-29c04966c3af'});
    const f=await receiptFixture();
    f.context.workbookPathHash='0'.repeat(64);
    const original=await commitNativePlan(f.prepared,'original-message');
    await acknowledgeNativeReviewReceipt(f.executionId);
    const grant=JSON.parse(sessionStorage.getItem('excel-bro:wps-native-review-session:' + f.context.workbookPathHash)!);
    expect(grant.executionId).toBe(original.executionId);
    const app={ActiveWorkbook:{Name:'receipt.xlsx',FullName:'C:/receipt.xlsx',Path:'C:/',Worksheets:{Count:2,
      Item:(i:number)=>({Name:['a','b'][i-1]})}}} as unknown as Parameters<typeof recoverNativeReview>[0];
    // A fresh module has no original prepared/record WeakMap: only the original tab's grant survives.
    vi.resetModules();
    const fresh=await import('./wpsNativeSession');
    const recovering=fresh.recoverNativeReview(app,()=>true);
    await vi.waitFor(()=>expect(Socket.instances).toHaveLength(1));
    const socket=Socket.instances[0];socket.open();
    await vi.waitFor(()=>expect(socket.sent).toHaveLength(1));
    socket.reply({state:'pending',executionId:f.executionId});
    await vi.waitFor(()=>expect(socket.sent).toHaveLength(2));
    expect(JSON.parse(socket.sent[1])).toMatchObject({operation:'attachReview',reviewKey:grant.key,
      recovery:{executionId:f.executionId,workbookPathHash:grant.workbookPathHash}});
    expect(JSON.parse(sessionStorage.getItem('excel-bro:wps-native-review-session:' + f.context.workbookPathHash)!).expires).toBe(grant.expires);
    socket.reply({...f.result,recoveredPlan:f.prepared.plan,recoveredBefore:{snapshotFingerprint:'all',
      targets:['a','b'].map(sheet=>({sheet,range:'C1',beforeValue:0,snapshotFingerprint:'before-'+sheet}))}});
    const restored=(await recovering)!;
    const record=await fresh.commitNativePlan(restored.prepared,restored.messageId);
    expect(record.executionId).toBe(original.executionId);
    expect(record.planId).toBe(original.planId);
    expect(restored.messageId).toBe('original-message');
    expect(restored.prepared.actions.map(action=>action.beforeValues)).toEqual([[[0]],[[0]]]);
    if(decision==='discarded'){
      const discard=fresh.discardNativePlan(restored.prepared);
      await vi.waitFor(()=>expect(socket.sent).toHaveLength(3));
      socket.reply({state:'restored',restoreCalls:2});await discard;
    }
    const index=socket.sent.length;
    const finish=fresh.finishNativeRecoveryReview(f.executionId,decision);
    await vi.waitFor(()=>expect(socket.sent).toHaveLength(index+1));
    socket.reply({state:decision});await finish;
    expect(socket.sent.map(text=>JSON.parse(text).operation)).toEqual(
      ['recoveryStatus','attachReview',...(decision==='discarded'?['discard']:[]),'finishRecoveryReview']);
    expect(f.call.mock.calls.filter(([op])=>op==='commit')).toHaveLength(1);
    expect(sessionStorage.getItem('excel-bro:wps-native-review-session:' + f.context.workbookPathHash)).toBeNull();
  });
  it.each(['wrong-book','expired','superseded'] as const)('does not attach a received review with %s context',async(change)=>{
    vi.stubGlobal('WebSocket',Socket);
    vi.stubGlobal('crypto',{subtle:{digest:async()=>new Uint8Array(32).buffer},randomUUID:()=> 'a9e84144-c671-4605-9369-29c04966c3af'});
    const f=await receiptFixture();f.context.workbookPathHash='f'.repeat(64);
    await commitNativePlan(f.prepared,'original-message');await acknowledgeNativeReviewReceipt(f.executionId);
    const key='excel-bro:wps-native-review-session:' + f.context.workbookPathHash;
    const grant=JSON.parse(sessionStorage.getItem(key)!);
    if(change==='expired')grant.expires=Date.now()-1;
    if(change==='superseded')grant.workbookPathHash='0'.repeat(64);
    sessionStorage.setItem(key,JSON.stringify(grant));
    const app={ActiveWorkbook:{Name:'receipt.xlsx',FullName:'C:/receipt.xlsx',Path:'C:/',Worksheets:{Count:2,
      Item:(i:number)=>({Name:['a','b'][i-1]})}}} as unknown as Parameters<typeof recoverNativeReview>[0];
    expect(await recoverNativeReview(app,()=>change!=='superseded')).toBeNull();
    expect(Socket.instances).toHaveLength(0);
    expect(f.call.mock.calls.filter(([op])=>op==='commit')).toHaveLength(1);
  });
  it.each(['partial','state','count'])('preserves lookup and grant if %s makes the commit receipt unusable',async(kind)=>{
    const f=await receiptFixture();
    if(kind==='partial')f.result.writeProgress.verifiedActions=1;
    if(kind==='state')f.result.state='applying';
    if(kind==='count')f.result.writeCalls=3;
    await expect(commitNativePlan(f.prepared,'original-message')).rejects.toThrow('没有核实');
    expect(f.context.record).toBeUndefined();
    expect(sessionStorage.getItem('excel-bro:wps-native-review-session:' + f.context.workbookPathHash)).toContain(f.executionId);
    expect(localStorage.getItem('excel-bro:wps-native-recovery-lookup:' + f.context.workbookPathHash)).toContain(f.executionId);
    await acknowledgeNativeReviewReceipt(f.executionId);
    expect(f.call.mock.calls.map(([op])=>op)).toEqual(['prepare','commit']);
  });
  it.each(['transport','mismatch'])('retains recovery if the automatic receipt has a %s failure',async(kind)=>{
    const f=await receiptFixture();await commitNativePlan(f.prepared,'original-message');
    if(kind==='transport')f.call.mockRejectedValueOnce(new Error('closed'));
    else f.call.mockResolvedValueOnce({...f.result,reviewReceipt:crypto.randomUUID()});
    await expect(acknowledgeNativeReviewReceipt(f.executionId)).rejects.toThrow();
    expect(sessionStorage.getItem('excel-bro:wps-native-review-session:' + f.context.workbookPathHash)).toContain(f.executionId);
    expect(localStorage.getItem('excel-bro:wps-native-recovery-lookup:' + f.context.workbookPathHash)).toContain(f.executionId);
    expect(f.call.mock.calls.filter(([op])=>op==='commit')).toHaveLength(1);
  });
  it.each(['confirmed','discarded'] as const)('clears original-page recovery metadata after normal %s settlement',async(decision)=>{
    const f=await receiptFixture();await commitNativePlan(f.prepared,'original-message');
    if(decision==='discarded')await discardNativePlan(f.prepared);
    await clearNativePlanMarks(f.prepared);
    await finishNativeRecoveryReview(f.executionId,decision);
    expect(sessionStorage.getItem('excel-bro:wps-native-review-session:' + f.context.workbookPathHash)).toBeNull();
    expect(localStorage.getItem('excel-bro:wps-native-recovery-lookup:' + f.context.workbookPathHash)).toBeNull();
    expect(f.call.mock.calls.filter(([op])=>op==='commit')).toHaveLength(1);
    expect(f.call.mock.calls.some(([op])=>op==='finishRecoveryReview')).toBe(false);
  });
  it.each([
    {decision:'confirmed' as const, single:false},
    {decision:'discarded' as const, single:false},
    {decision:'confirmed' as const, single:true},
    {decision:'discarded' as const, single:true}
  ])('recovers pending review in a new TaskPane after closing with × and reopening from Ribbon ($decision, single=$single)',async({decision,single})=>{
    vi.stubGlobal('WebSocket',Socket);
    vi.stubGlobal('opener',null);
    vi.stubGlobal('crypto',{subtle:{digest:async()=>new Uint8Array(32).buffer},randomUUID:()=> 'a9e84144-c671-4605-9369-29c04966c3af'});
    const pluginStore=new Map<string,unknown>();
    // Simulate real WPS PluginStorage without removeItem support to verify fallback clearing.
    const PluginStorage={getItem:(k:string)=>pluginStore.get(k),setItem:(k:string,v:unknown)=>{pluginStore.set(k,v);}};
    const workbookPathHash='0'.repeat(64);
    const executionId='b9e84144-c671-4605-9369-29c04966c3af',reviewKey='c'.repeat(48);
    const sheetDefs=single?[{name:'Sheet1',index:1,range:'B2',before:1,after:8}]
      :[{name:'结果1',index:1,range:'B2',before:20,after:24},{name:'结果2',index:2,range:'E7',before:130,after:135},{name:'结果3',index:3,range:'H12',before:90,after:99}];
    const plan=stampLiteralPlanOrigin<AnalysisPlan>({id:'close-reopen-'+executionId,title:'close-reopen',summary:'close-reopen',assumptions:[],warnings:[],
      actions:sheetDefs.map(s=>({type:'writeValues',sheet:s.name,range:s.range,values:[[s.after]]}))},'literal_range_edit');
    const targets=sheetDefs.map(s=>({sheet:s.name,range:s.range,beforeValue:s.before,beforeFormula:s.before,snapshotFingerprint:'before-'+s.name}));
    const preparedReply=single
      ? {state:'prepared',beforeValue:1,beforeFormula:1,snapshotFingerprint:'before-Sheet1',executionId,reviewKey,withdrawalKey:'d'.repeat(64)}
      : {state:'prepared',snapshotFingerprint:'all',targets,executionId,reviewKey,withdrawalKey:'d'.repeat(64)};
    const commitReply={state:'verified',writeCalls:sheetDefs.length,writeProgress:{totalActions:sheetDefs.length,verifiedActions:sheetDefs.length,inFlightActionIndex:null}};
    const call=vi.fn(async(operation:string,fields:Record<string,unknown>={})=>{
      if(operation==='prepare')return preparedReply;
      if(operation==='inspect' && fields.reviewReceipt)return {...commitReply,reviewReceipt:fields.reviewReceipt};
      return commitReply;
    });
    const context={client:{call,active:true},workbookPathHash,pluginStorage:PluginStorage,
      authorization:{sheets:sheetDefs.map(({name,index})=>({name,index})),workbookFullName:'C:/CloseReopen.xlsx'}} as unknown as Parameters<typeof prepareNativeSessionPlan>[0];
    const prepared=await prepareNativeSessionPlan(context,plan);
    const originalRecord=await commitNativePlan(prepared,'msg-close-reopen');
    await acknowledgeNativeReviewReceipt(executionId);

    const storageKey='excel-bro:wps-native-review-session:' + workbookPathHash;
    const savedGrant=JSON.parse(String(PluginStorage.getItem(storageKey)));
    expect(savedGrant).toMatchObject({executionId,messageId:'msg-close-reopen',sheetIndexes:sheetDefs.map(s=>s.index)});

    // Simulate clicking × on the TaskPane: original WebView is destroyed -> fresh sessionStorage, stale paneId.
    sessionStorage.clear();
    let createdPaneCount=0;
    let createdPane:{ID:number;Visible:boolean}|undefined;
    let openedUrl='';
    const app={
      PluginStorage,
      GetTaskPane:(id:string|number)=>createdPane && String(createdPane.ID)===String(id)?createdPane:undefined,
      CreateTaskPane:(url:string)=>{
        createdPaneCount++;
        openedUrl=url;
        createdPane={ID:99,Visible:false};
        return createdPane;
      },
      ActiveWorkbook:{Name:'CloseReopen.xlsx',FullName:'C:/CloseReopen.xlsx',Path:'C:/',Worksheets:{Count:sheetDefs.length+1,
        Item:(i:number)=>({Name:i<=sheetDefs.length?sheetDefs[i-1].name:'未授权'})}}
    };
    vi.stubGlobal('Application',app);
    const {ribbon}=await import('./ribbon');
    expect(ribbon.OnAction({Id:'excelBroShowTaskPane'})).toBe(true);
    expect(createdPaneCount).toBe(1);
    expect(createdPane?.Visible).toBe(true);
    expect(PluginStorage.getItem('excel_bro_taskpane_id')).toBe(99);
    expect(openedUrl).toContain('ebPane=');
    const parsedUrl=new URL(openedUrl);
    window.history.replaceState(null,'',`${parsedUrl.pathname}${parsedUrl.search}${parsedUrl.hash}`);

    vi.resetModules();
    const fresh=await import('./wpsNativeSession');
    const recovering=fresh.recoverNativeReview(app as never,()=>true);
    await vi.waitFor(()=>expect(Socket.instances).toHaveLength(1));
    expect(window.location.search).not.toContain('ebPane=');
    const socket=Socket.instances[0];socket.open();
    await vi.waitFor(()=>expect(socket.sent).toHaveLength(1));
    socket.reply({state:'pending',executionId});
    await vi.waitFor(()=>expect(socket.sent).toHaveLength(2));
    expect(JSON.parse(socket.sent[1])).toMatchObject({operation:'attachReview',reviewKey,
      recovery:{executionId,workbookPathHash}});
    // Deadline in grant is never extended on reopen.
    expect(JSON.parse(String(PluginStorage.getItem(storageKey))).expires).toBe(savedGrant.expires);
    const recoveredBefore=single
      ? {beforeValue:1,beforeFormula:1,snapshotFingerprint:'before-Sheet1'}
      : {snapshotFingerprint:'all',targets};
    socket.reply({...commitReply,recoveredPlan:plan,recoveredBefore});
    const restored=(await recovering)!;
    const reopenedRecord=await fresh.commitNativePlan(restored.prepared,restored.messageId);
    expect(reopenedRecord.executionId).toBe(originalRecord.executionId);
    expect(reopenedRecord.planId).toBe(originalRecord.planId);
    expect(restored.messageId).toBe('msg-close-reopen');
    expect(restored.prepared.actions.map(a=>a.beforeValues)).toEqual(sheetDefs.map(s=>[[s.before]]));

    if(decision==='discarded'){
      const discard=fresh.discardNativePlan(restored.prepared);
      await vi.waitFor(()=>expect(socket.sent).toHaveLength(3));
      socket.reply({state:'restored',restoreCalls:sheetDefs.length});
      await discard;
    }
    const prevCount=socket.sent.length;
    const finish=fresh.finishNativeRecoveryReview(executionId,decision);
    await vi.waitFor(()=>expect(socket.sent).toHaveLength(prevCount+1));
    socket.reply({state:decision});
    await finish;
    expect(call.mock.calls.filter(([op])=>op==='commit')).toHaveLength(1);
    expect(socket.sent.map(text=>JSON.parse(text).operation)).toEqual(
      ['recoveryStatus','attachReview',...(decision==='discarded'?['discard']:[]),'finishRecoveryReview']
    );
    expect(sessionStorage.getItem(storageKey)).toBeNull();
    expect(['null',undefined]).toContain(PluginStorage.getItem(storageKey));
    expect(await fresh.recoverNativeReview(app as never,()=>true)).toBeNull();
    window.history.replaceState(null,'','/');
  });
  it.each([
    {surface:'ribbon-background', url:'/index.html', visible:true, tokenMode:'none'},
    {surface:'focus-dialog', url:'/focus.html?session=s1#/taskpane', visible:true, tokenMode:'official'},
    {surface:'poc-dialog', url:'/poc-dialog.html#/taskpane', visible:true, tokenMode:'official'},
    {surface:'dev-wide-view-route', url:'/index.html#/wide-view-poc', visible:true, tokenMode:'official'},
    {surface:'dev-format-probe-route', url:'/index.html#/dev-format-probe', visible:true, tokenMode:'official'},
    {surface:'hidden-taskpane', url:'/index.html#/taskpane', visible:false, tokenMode:'official'},
    {surface:'other-unapproved-taskpane', url:'/index.html#/taskpane', visible:true, tokenMode:'wrong'}
  ] as const)('denies $surface in the same add-in from reading or consuming the PluginStorage review grant',async({url,visible,tokenMode})=>{
    vi.stubGlobal('WebSocket',Socket);
    vi.stubGlobal('opener',null);
    let seq=0;
    vi.stubGlobal('crypto',{
      subtle:{digest:async()=>new Uint8Array(32).buffer},
      randomUUID:()=>`00000000-0000-4000-8000-${String(++seq).padStart(12,'0')}`
    });
    const pluginStore=new Map<string,unknown>();
    const PluginStorage={getItem:(k:string)=>pluginStore.get(k),setItem:(k:string,v:unknown)=>{pluginStore.set(k,v);}};
    const workbookPathHash='0'.repeat(64),executionId='c9e84144-c671-4605-9369-29c04966c3af',reviewKey='e'.repeat(48);
    const plan=stampLiteralPlanOrigin<AnalysisPlan>({id:'guard-'+executionId,title:'guard',summary:'guard',assumptions:[],warnings:[],
      actions:[{type:'writeValues',sheet:'Sheet1',range:'B2',values:[[8]]}]},'literal_range_edit');
    const call=vi.fn(async(op:string,fields:Record<string,unknown>={})=>
      op==='prepare'?{state:'prepared',beforeValue:1,beforeFormula:1,snapshotFingerprint:'fp-1',executionId,reviewKey,withdrawalKey:'d'.repeat(64)}
      :op==='inspect'&&fields.reviewReceipt?{state:'verified',writeCalls:1,reviewReceipt:fields.reviewReceipt}
      :{state:'verified',writeCalls:1});
    const context={client:{call,active:true},workbookPathHash,pluginStorage:PluginStorage,
      authorization:{sheets:[{name:'Sheet1',index:1}],workbookFullName:'C:/Guard.xlsx'}} as unknown as Parameters<typeof prepareNativeSessionPlan>[0];
    const prepared=await prepareNativeSessionPlan(context,plan);
    await commitNativePlan(prepared,'msg-guard');
    await acknowledgeNativeReviewReceipt(executionId);

    const storageKey='excel-bro:wps-native-review-session:' + workbookPathHash;
    const savedRaw=String(PluginStorage.getItem(storageKey));
    expect(savedRaw).toContain(executionId);

    let createdPane:{ID:number;Visible:boolean}|undefined;
    let ribbonTaskPaneUrl='';
    const app={
      PluginStorage,
      GetTaskPane:(id:string|number)=>createdPane && String(createdPane.ID)===String(id)?createdPane:undefined,
      CreateTaskPane:(targetUrl:string)=>{ribbonTaskPaneUrl=targetUrl;createdPane={ID:77,Visible:false};return createdPane;},
      ActiveWorkbook:{Name:'Guard.xlsx',FullName:'C:/Guard.xlsx',Path:'C:/',Worksheets:{Count:1,Item:()=>({Name:'Sheet1'})}}
    };
    vi.stubGlobal('Application',app);
    const {ribbon}=await import('./ribbon');
    expect(ribbon.OnAction({Id:'excelBroShowTaskPane'})).toBe(true);
    const officialToken=new URL(ribbonTaskPaneUrl).searchParams.get('ebPane')!;
    expect(officialToken.length).toBeGreaterThanOrEqual(16);

    // Simulate another page in the same add-in attempting recoverNativeReview().
    sessionStorage.clear();
    createdPane!.Visible=visible;
    const candidateUrl=new URL(url,'http://127.0.0.1:3889');
    if(tokenMode==='official')candidateUrl.searchParams.set('ebPane',officialToken);
    if(tokenMode==='wrong')candidateUrl.searchParams.set('ebPane','ffffffff-ffff-4fff-8fff-ffffffffffff');
    window.history.replaceState(null,'',`${candidateUrl.pathname}${candidateUrl.search}${candidateUrl.hash}`);

    expect(await recoverNativeReview(app as never,()=>true)).toBeNull();
    expect(Socket.instances).toHaveLength(0);
    // Grant in PluginStorage must remain untouched so the real TaskPane can still adopt it!
    expect(PluginStorage.getItem(storageKey)).toBe(savedRaw);

    // Now verify the genuine Ribbon-opened TaskPane still recovers the review right afterward.
    sessionStorage.clear();
    createdPane!.Visible=true;
    const realUrl=new URL(ribbonTaskPaneUrl);
    window.history.replaceState(null,'',`${realUrl.pathname}${realUrl.search}${realUrl.hash}`);
    const recovering=recoverNativeReview(app as never,()=>true);
    await vi.waitFor(()=>expect(Socket.instances).toHaveLength(1));
    const socket=Socket.instances[0];socket.open();
    await vi.waitFor(()=>expect(socket.sent).toHaveLength(1));
    socket.reply({state:'pending',executionId});
    await vi.waitFor(()=>expect(socket.sent).toHaveLength(2));
    socket.reply({state:'verified',writeCalls:1,recoveredPlan:plan,recoveredBefore:{beforeValue:1,beforeFormula:1,snapshotFingerprint:'fp-1'}});
    const restored=await recovering;
    expect(restored?.messageId).toBe('msg-guard');
    window.history.replaceState(null,'','/');
  });
});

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
