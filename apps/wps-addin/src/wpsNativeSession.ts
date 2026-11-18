import {API_BASE_URL} from '../../excel-addin/src/api';
import type {AnalysisPlan, CellValue, WpsNativeSessionOperation, WpsNativeSessionReply} from '../../excel-addin/src/contracts';
import {isTrustedLiteralPlan} from '@excel-bro/core/literalPlanOrigin';
import {parseExplicitA1Rect} from '../../excel-addin/src/planCore';
import type {WpsApplication} from './wpsHost';
import {authorizeWpsSheets} from './wpsWorkbookReader';
import {wpsWriteVersionStatus} from './wpsWriteVersionGate';
import type {WpsPreparedPlan, WpsUndoRecord} from './wpsPlanExecutor';
import type {WpsBeforeResult, WpsNativeComparison} from './wpsNativeComparison';
import capabilities from '../../../config/capabilities.json';
import {PartialReviewMarkerError} from '@excel-bro/core/resultReview';
import type {WpsResultMarks} from './wpsResultReviewMarkers';

type Result = NonNullable<WpsNativeSessionReply['result']>;
function sessionFailure(code?:string):Error {
  if(code==='SESSION_COMPARISON_OTHER_BOOKS')return new Error('同一 WPS 实例还有其他可见工作簿、额外窗口，或隐藏工作簿超过限额；已在写入前停止。请保留现场，不要重发请求。');
  if(code==='SESSION_BACKGROUND_BOOKS_CHANGED')return new Error('背景工作簿或窗口状态已变化，当前原生授权已停止；未按名称重新定位，请保留现场核对。');
  return new Error(`原生会话已停止：${code??'SESSION_PROTOCOL'}`);
}
export class WpsNativeSessionClient {
  private pending = new Map<string, {resolve:(value:Result)=>void;reject:(reason:Error)=>void}>();
  private socket: WebSocket;
  private live = true;
  readonly ready: Promise<void>;
  constructor(url: string) {
    this.socket = new WebSocket(url);
    this.ready = new Promise((resolve,reject) => {
      this.socket.onopen=()=>resolve();
      this.socket.onerror=()=>{reject(new Error('原生会话连接不可用。'));this.fail();};
    });
    this.socket.onclose=()=>this.fail();
    this.socket.onmessage=event=>{
      let reply:WpsNativeSessionReply;
      try {reply=JSON.parse(event.data);} catch {this.close();return;}
      const waiter=this.pending.get(reply.requestId);
      if (!waiter) {this.close();return;}
      this.pending.delete(reply.requestId);
      if (!reply.ok || !reply.result) waiter.reject(sessionFailure(reply.code));
      else waiter.resolve(reply.result);
    };
    window.addEventListener('pagehide',()=>this.close(),{once:true});
  }
  get active() {return this.live && this.socket.readyState===WebSocket.OPEN;}
  private fail() {
    this.live=false;
    for (const waiter of this.pending.values()) waiter.reject(new Error('原生会话已失效，旧授权不能恢复。'));
    this.pending.clear();
  }
  close() {this.fail();this.socket.close();}
  async call(operation:WpsNativeSessionOperation, fields:Record<string,unknown>={}):Promise<Result> {
    await this.ready;
    if (!this.active) throw new Error('原生会话已失效，未操作工作簿。');
    const requestId=crypto.randomUUID();
    return new Promise((resolve,reject)=>{
      this.pending.set(requestId,{resolve,reject});
      try {this.socket.send(JSON.stringify({requestId,operation,...fields}));}
      catch {this.pending.delete(requestId);reject(new Error('原生会话发送失败，不自动重试。'));this.close();}
    });
  }
}

type Context={client:WpsNativeSessionClient;authorization:ReturnType<typeof authorizeWpsSheets>;before?:Result;record?:WpsUndoRecord;
  onComparisonSheet?:(sheet:string)=>void;mountReady?:{copy:WpsNativeComparison;at:number}};
const preparedContexts=new WeakMap<WpsPreparedPlan,Context>();
const comparisons=new WeakMap<WpsNativeComparison,Context>();
const records=new Map<string,WpsPreparedPlan>();
export function nativeRecordPrepared(id:string) {return records.get(id);}
export function nativeComparisonContext(copy:WpsNativeComparison) {return comparisons.get(copy);}
/** Single-use presentation receipt from the immediately preceding open. Never authorizes data operations. */
export function consumeNativeMountReady(copy:WpsNativeComparison):boolean {
  const context=comparisons.get(copy),receipt=context?.mountReady;
  if(context)context.mountReady=undefined;
  const age=receipt?Date.now()-receipt.at:Infinity;
  return !!receipt&&receipt.copy===copy&&context?.client.active===true&&
    age>=0&&age<=capabilities.nativeReviewStrip.pollIntervalMs;
}
export function nativeSessionContext(prepared:WpsPreparedPlan):Context|undefined {return preparedContexts.get(prepared);}

export async function authorizeNativeSession(application:WpsApplication,indexes:readonly number[]):Promise<Context> {
  if(wpsWriteVersionStatus(String(application.Version??''))==='blocked') throw new Error('当前宿主版本未开放原生会话写入。');
  if (!Number.isSafeInteger(application.Hwnd) || !application.Hwnd || application.Hwnd<1)
    throw new Error('当前宿主未提供原生桌面会话入口。');
  const authorization=authorizeWpsSheets(application,indexes);
  const path=authorization.workbookFullName;
  if (!path || !/^[A-Za-z]:[\\/].+\.xlsx$/i.test(path)) throw new Error('原生会话需要已保存的 xlsx 工作簿。');
  const canonical=path.replace(/\\/g,'/').toLowerCase();
  const hash=Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256',new TextEncoder().encode(canonical))))
    .map(x=>x.toString(16).padStart(2,'0')).join('');
  const url=import.meta.env.VITE_WPS_NATIVE_SESSION_URL
    ? new URL(import.meta.env.VITE_WPS_NATIVE_SESSION_URL)
    : new URL('/api/wps/native-session',API_BASE_URL);
  if(url.protocol==='http:'||url.protocol==='https:') url.protocol=url.protocol==='https:'?'wss:':'ws:';
  if(!['127.0.0.1','localhost','[::1]'].includes(url.hostname)||!['ws:','wss:'].includes(url.protocol))
    throw new Error('原生会话只允许本机连接。');
  const client=new WpsNativeSessionClient(url.toString());
  try {await client.call('authorize',{scope:{workbookPathHash:hash,sheets:authorization.sheets.map(({index,name})=>({index,name}))}});}
  catch(error) {client.close();throw error;}
  // Panel comparison uses retained native Window references. It must not probe
  // or connect the optional strip add-in (including changing its LoadBehavior).
  return {client,authorization};
}

export async function prepareNativeSessionPlan(context:Context,plan:AnalysisPlan):Promise<WpsPreparedPlan> {
  if (!isTrustedLiteralPlan(plan) || !plan.actions.length || plan.actions.length>Math.min(capabilities.wpsNativeSession.maxCells,capabilities.wpsNativeSession.maxTargetSheets))
    throw new Error('当前原生会话只支持限额内经过可信字面值编译的目标。');
  const names=new Set<string>();
  for(const action of plan.actions){
    if(action.type!=='writeValues')throw new Error('当前原生会话只支持白名单字面值写入。');
    const rect=parseExplicitA1Rect(action.range),sheet=context.authorization.sheets.find(s=>s.name===action.sheet);
    if(!sheet||!rect||rect.startRow!==rect.endRow||rect.startColumn!==rect.endColumn||action.values.length!==1||action.values[0]?.length!==1||names.has(action.sheet))
      throw new Error('当前原生会话每张授权目标表只开放一个变更格。');
    names.add(action.sheet);
  }
  const before=await context.client.call('prepare',{plan,trustedLiteral:true});context.before=before;
  const rows=beforeRows(before,plan);
  const prepared:WpsPreparedPlan={plan,sourceSnapshots:[],authorization:context.authorization,
    workbookIdentity:context.authorization.workbookFullName!,hostVersion:null,sources:[],totalCells:plan.actions.length,
    sourceAnchorRequired:false,previewRevision:crypto.randomUUID(),confirmationSnapshot:before.snapshotFingerprint!,
    actions:plan.actions.map((action,actionIndex)=>{
      if(action.type!=='writeValues')throw new Error('非白名单写入。');
      const rect=parseExplicitA1Rect(action.range)!,sheet=context.authorization.sheets.find(s=>s.name===action.sheet)!;
      const values:CellValue[][]=[[rows[actionIndex].beforeValue??null]];
      return {actionIndex,type:'writeValues',sheetIndex:sheet.index,sheetName:sheet.name,range:action.range,
      rowCount:1,columnCount:1,cellCount:1,values:action.values,preview:action.values,beforeValues:values,
      beforeValuesCaptured:true,previewFingerprint:rows[actionIndex].snapshotFingerprint,
      rect:{startRow:rect.startRow,startColumn:rect.startColumn,endRow:rect.startRow,endColumn:rect.startColumn}};
    })};
  preparedContexts.set(prepared,context);return prepared;
}

function beforeRows(before:Result,plan:AnalysisPlan):NonNullable<Result['targets']>{
  const actions=plan.actions.map(action=>{if(action.type!=='writeValues')throw new Error('非字面值快照目标。');return action;});
  const rows=before.targets??(actions.length===1?[{sheet:actions[0].sheet,range:actions[0].range,
    beforeValue:before.beforeValue,beforeFormula:before.beforeFormula,snapshotFingerprint:before.snapshotFingerprint!}]:[]);
  if(rows.length!==actions.length||rows.some((row,i)=>row.sheet!==actions[i].sheet||row.range!==actions[i].range||!row.snapshotFingerprint))
    throw new Error('未核实每张目标表对应的执行前快照。');
  return rows;
}

export async function nativeBeforeResult(prepared:WpsPreparedPlan):Promise<WpsBeforeResult> {
  const context=preparedContexts.get(prepared);if (!context?.before) throw new Error('原生会话快照已失效。');
  await context.client.call('inspect');
  return {prepared,values:beforeRows(context.before,prepared.plan).map(row=>({values:[[row.beforeValue??null]],formulas:[[row.beforeFormula??null]],valuesCaptured:true})),
    formats:prepared.actions.map(()=>undefined),workbookFullName:prepared.authorization.workbookFullName!};
}
export async function commitNativePlan(prepared:WpsPreparedPlan):Promise<WpsUndoRecord> {
  const context=preparedContexts.get(prepared);if (!context?.before) throw new Error('原生会话快照已失效。');
  if(context.record) {
    const current=await context.client.call('inspect');
    if(current.state!=='verified') throw new Error('本次原生执行已经结束，不能重复执行。');
    return context.record;
  }
  const result=await context.client.call('commit');
  if (result.state!=='verified' || result.writeCalls!==prepared.actions.length) throw new Error('原生会话没有核实各目标格只写入一次。');
  const rows=beforeRows(context.before,prepared.plan);
  const record:WpsUndoRecord={version:2,executionId:crypto.randomUUID(),planId:prepared.plan.id,planTitle:prepared.plan.title,
    createdAt:new Date().toISOString(),workbookIdentity:prepared.workbookIdentity,
    authorizedSheetNames:prepared.authorization.sheets.map(s=>s.name),state:'verified',error:null,
    actions:prepared.actions.map((a,i)=>({...a,beforeFormulas:[[rows[i].beforeFormula ?? null]],beforeFingerprint:a.previewFingerprint,
      afterFingerprint:'session-readback',appliedRows:1}))};
  context.record=record;records.set(record.executionId,prepared);return record;
}
export async function discardNativePlan(prepared:WpsPreparedPlan):Promise<void> {
  const context=preparedContexts.get(prepared);if (!context) throw new Error('原生会话已失效。');
  const result=await context.client.call('discard');
  if (result.state!=='restored' || result.restoreCalls!==prepared.actions.length) throw new Error('未核实全部目标格的原生恢复。');
  if(context.record) context.record.state='restored';
}

// Cleanup stays on the same native connection even if Add/style failed halfway.
// This object is UI bookkeeping only; no formulas/ranges/handles cross the wire.
export async function markNativePlan(prepared:WpsPreparedPlan):Promise<WpsResultMarks> {
  const context=preparedContexts.get(prepared);
  if (!context) throw new Error('原生会话已失效，未建立审阅标记。');
  const marks:WpsResultMarks={workbook:context.authorization.workbookRef,
    workbookFullName:context.authorization.workbookFullName!,formula:'',rules:[]};
  try {
    const result=await context.client.call('mark');
    if(result.state!=='marked'||result.markerCount!==prepared.actions.length)
      throw new Error('未核实每处变更的黄色审阅标记。');
    return marks;
  } catch(error) {
    throw new PartialReviewMarkerError(error instanceof Error?error.message:'审阅标记未完整建立。',marks);
  }
}
export async function clearNativePlanMarks(prepared:WpsPreparedPlan):Promise<void> {
  const context=preparedContexts.get(prepared);
  if(!context) throw new Error('原生会话已失效，未按表名清除标记。');
  const result=await context.client.call('clearMarks');
  if(result.state!=='marks_cleared'||result.markerCount!==0)throw new Error('本次审阅标记仍未核实清除。');
}

export async function showNativeComparison(application:WpsApplication,before:WpsBeforeResult):Promise<WpsNativeComparison> {
  const context=preparedContexts.get(before.prepared);if (!context) throw new Error('原生会话已失效。');
  const result=await context.client.call('readPanelComparison');
  if (!['ready','suspended'].includes(result.state) || !result.copyName || !result.genuineBeforeCopy) throw new Error('真实执行前副本未就绪。');
  // These host wrappers identify UI roles only. All cell operations stay behind
  // the connection-owned native references, never through these wrappers.
  const copy=application.Workbooks?.Item(result.copyName);
  if (!copy || copy.Name!==result.copyName) throw new Error('无法核对副本界面归属。');
  const staged:WpsNativeComparison={original:context.authorization.workbookRef,copy,
    copyIdentity:{name:copy.Name,fullName:String(copy.FullName??''),path:String(copy.Path??'')||null},
    writeSheet:context.authorization.sheets.find(s=>s.name===before.prepared.actions[0].sheetName)!,
    plan:before.prepared,reviews:[],changedCells:before.prepared.actions.map(a=>a.range),originalBefore:before.values,
    copyFingerprints:beforeRows(context.before!,before.prepared.plan).map(row=>row.snapshotFingerprint),copyAfter:before.values,
    copyFormatFinal:before.prepared.actions.map(()=>undefined),originalFormatBefore:before.prepared.actions.map(()=>undefined),
    snapshotScope:'整次审阅共用真实执行前副本；仅含本次目标子表，身份仅在当前原生会话有效。'};
  comparisons.set(staged,context);return staged;
}
export async function suspendNativeComparison(copy:WpsNativeComparison):Promise<void> {
  const context=comparisons.get(copy);if (!context) throw new Error('原生会话已失效。');
  context.mountReady=undefined;
  await context.client.call('hideComparison');
}
export function reportNativeComparisonSheet(copy:WpsNativeComparison,sheet:string){
  const context=comparisons.get(copy);
  if(!context||!copy.plan.actions.some(a=>a.sheetName===sheet))throw new Error('返回的对比表不属于本次待审阅任务。');
  const target=context.authorization.sheets.find(s=>s.name===sheet);
  if(!target)throw new Error('对比表不在原授权范围。');
  if(copy.writeSheet.name!==sheet){copy.writeSheet=target;context.onComparisonSheet?.(sheet);}
}
export async function activateNativeComparison(copy:WpsNativeComparison,sheet?:string):Promise<void> {
  const context=comparisons.get(copy);if (!context) throw new Error('原生会话已失效。');
  context.mountReady=undefined;
  const result=await context.client.call('showComparison',sheet?{sheet}:{});
  if(result.state!=='ready') throw new Error('宿主未核实本次并排对比。');
  if(result.comparisonSheet)reportNativeComparisonSheet(copy,result.comparisonSheet);
  // Only the direct compact-pane continuation may reuse this just-verified UI
  // readiness. Post-hide configure/read still proves live identity and viewport.
  context.mountReady={copy,at:Date.now()};
}
