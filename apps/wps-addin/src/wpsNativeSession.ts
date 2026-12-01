import {API_BASE_URL} from '../../excel-addin/src/api';
import type {AnalysisPlan, CellValue, WpsNativeRecoveryLookup, WpsNativeSessionOperation, WpsNativeSessionReply} from '../../excel-addin/src/contracts';
import {isTrustedLiteralPlan} from '@excel-bro/core/literalPlanOrigin';
import {parseExplicitA1Rect} from '../../excel-addin/src/planCore';
import type {WpsApplication} from './wpsHost';
import {authorizeWpsSheets} from './wpsWorkbookReader';
import {wpsReadWorkbook} from './wpsResultReviewTarget';
import {wpsApplicationWriteVersionStatus} from './wpsWriteVersionGate';
import type {WpsPreparedPlan, WpsUndoRecord} from './wpsPlanExecutor';
import type {WpsBeforeResult, WpsNativeComparison} from './wpsNativeComparison';
import capabilities from '../../../config/capabilities.json';
import {PartialReviewMarkerError} from '@excel-bro/core/resultReview';
import type {WpsResultMarks} from './wpsResultReviewMarkers';
import {
  captureOfficialTaskPaneToken,
  TASK_PANE_OWNER_TOKEN_KEY,
  TASK_PANE_STORAGE_KEY
} from './wpsReviewPaneLease';

type Result = NonNullable<WpsNativeSessionReply['result']>;
export type WpsNativeRecoveryResult = Result;
const RECOVERY_LOOKUP = 'excel-bro:wps-native-recovery-lookup';
const RECOVERY_REVIEW = 'excel-bro:wps-native-review-session';
const WITHDRAWAL_PREFIX = 'excel-bro:wps-native-withdrawal:';
type Withdrawal = {executionId:string; withdrawalKey:string; indexes:number[]};
type RecoveryLookupRecord = WpsNativeRecoveryLookup & {writtenAt:number; scopeWithdrawn?:boolean};
type ReviewGrant = WpsNativeRecoveryLookup & {key:string;messageId:string;sheetIndexes:number[];expires:number};
const RECOVERY_CARD_MS=capabilities.wpsNativeSession.recoveryCardMaxWaitSeconds*1000;
const RECOVERY_SUMMARY_MS=capabilities.wpsNativeSession.recoverySummarySeconds*1000;
export const RECOVERY_REVIEW_MS=RECOVERY_CARD_MS+capabilities.wpsNativeSession.recoveryReviewSeconds*1000;

function nativePathKey(path: string) {
  return path.replace(/\\/g,'/').toLowerCase();
}

async function nativePathHash(path: string) {
  const canonical=nativePathKey(path);
  return Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256',new TextEncoder().encode(canonical))))
    .map(x=>x.toString(16).padStart(2,'0')).join('');
}

function nativeSessionUrl() {
  const url=import.meta.env.VITE_WPS_NATIVE_SESSION_URL
    ? new URL(import.meta.env.VITE_WPS_NATIVE_SESSION_URL)
    : new URL('/api/wps/native-session',API_BASE_URL);
  if(url.protocol==='http:'||url.protocol==='https:') url.protocol=url.protocol==='https:'?'wss:':'ws:';
  if(!['127.0.0.1','localhost','[::1]'].includes(url.hostname)||!['ws:','wss:'].includes(url.protocol))
    throw new Error('原生会话只允许本机连接。');
  return url.toString();
}

function recoveryStorageKey(prefix: string, workbookPathHash: string) {
  return `${prefix}:${workbookPathHash}`;
}

function readRecoveryStorage<T extends WpsNativeRecoveryLookup>(
  storage: 'localStorage' | 'sessionStorage', prefix: string, workbookPathHash: string
): {key:string; value:T} | null {
  // A legacy single entry can be read only for the same workbook.
  for (const key of [recoveryStorageKey(prefix,workbookPathHash),prefix]) {
    try {
      const value = JSON.parse(globalThis[storage].getItem(key) ?? 'null') as T | null;
      if (value?.workbookPathHash === workbookPathHash) return {key,value};
    } catch { /* Invalid storage has no recovery authority. */ }
  }
  return null;
}

function removeRecoveryStorage(storage: 'localStorage' | 'sessionStorage', prefix: string, workbookPathHash: string, executionId: string) {
  for (const key of [recoveryStorageKey(prefix,workbookPathHash),prefix]) {
    try {
      const value = JSON.parse(globalThis[storage].getItem(key) ?? 'null');
      if (value?.workbookPathHash === workbookPathHash && value.executionId === executionId) globalThis[storage].removeItem(key);
    } catch { /* No usable entry to remove. */ }
  }
}

function storeRecovery<T extends WpsNativeRecoveryLookup>(storage: Storage, prefix: string, value: T) {
  storage.setItem(recoveryStorageKey(prefix,value.workbookPathHash),JSON.stringify(value));
  try {
    const legacy = JSON.parse(storage.getItem(prefix) ?? 'null');
    if (legacy?.workbookPathHash === value.workbookPathHash) storage.removeItem(prefix);
  } catch { /* A malformed legacy entry cannot be adopted. */ }
}

// The stored execution ID only selects a limited read receipt. It cannot continue,
// confirm, discard or attach a write-capable session to the original STA.
export async function readNativeRecoveryLookup(path: string, pendingOnly = false): Promise<WpsNativeRecoveryLookup | null> {
  const workbookPathHash = await nativePathHash(path);
  const lookup = readRecoveryStorage<RecoveryLookupRecord>('localStorage', RECOVERY_LOOKUP, workbookPathHash)?.value;
  if (!lookup || (pendingOnly && lookup.scopeWithdrawn === true) || !/^[0-9a-f-]{36}$/.test(lookup.executionId) ||
      !Number.isFinite(lookup.writtenAt) || Date.now()-lookup.writtenAt>RECOVERY_SUMMARY_MS) return null;
  return {executionId:lookup.executionId,workbookPathHash:lookup.workbookPathHash};
}

export function openNativeRecoveryReader(lookup: WpsNativeRecoveryLookup) {
  const client = new WpsNativeSessionClient(nativeSessionUrl());
  return {read:()=>client.call('recoveryStatus',{recovery:lookup}),close:()=>client.close()};
}

function saveNativeRecoveryLookup(lookup: WpsNativeRecoveryLookup) {
  try {
    const now = Date.now();
    for (const key of Object.keys(localStorage).filter(key => key.startsWith(RECOVERY_LOOKUP + ':'))) {
      const stored = readRecoveryStorage<RecoveryLookupRecord>('localStorage', RECOVERY_LOOKUP, key.slice(RECOVERY_LOOKUP.length + 1));
      if (stored?.key === key && now-stored.value.writtenAt > RECOVERY_SUMMARY_MS) localStorage.removeItem(key);
    }
    storeRecovery(localStorage,RECOVERY_LOOKUP,{...lookup,writtenAt:now});
  } catch {/* recovery card remains native */}
}

// Shared only to stop the original worker. Review authority stays in the original tab.
function saveScopeWithdrawal(context: Context, executionId: string) {
  const withdrawalKey = context.before?.withdrawalKey;
  if (!withdrawalKey || !/^[0-9a-f]{64}$/.test(withdrawalKey)) {
    throw new Error('无法核实工作表撤权入口，任务已在写入前停止。');
  }
  const record: Withdrawal = {executionId, withdrawalKey, indexes: context.authorization.sheets.map(s => s.index)};
  localStorage.setItem(WITHDRAWAL_PREFIX + context.workbookPathHash, JSON.stringify(record));
}

function removeScopeWithdrawal(workbookPathHash: string, executionId: string) {
  const key = WITHDRAWAL_PREFIX + workbookPathHash;
  try {
    if (JSON.parse(localStorage.getItem(key) ?? 'null')?.executionId === executionId) localStorage.removeItem(key);
  } catch { /* The owner has already stopped accepting writes. */ }
}

export async function reconcileNativeRecoveryScope(path: string | null, sheets: readonly {index:number; name:string}[]) {
  if (!path) return;
  // Ordinary query-only panes need neither a native connection nor a digest.
  if (!Object.keys(localStorage).some(key => key.startsWith(WITHDRAWAL_PREFIX) || key === RECOVERY_LOOKUP ||
      key.startsWith(RECOVERY_LOOKUP + ':'))) return;
  const workbookPathHash = await nativePathHash(path);
  const storageKey = WITHDRAWAL_PREFIX + workbookPathHash;
  const stored = localStorage.getItem(storageKey);
  if (!stored) {
    const lookup = await readNativeRecoveryLookup(path, true);
    if (!lookup) return;
    // An older pane may have left a read-only reference without withdrawal authority.
    const reader = openNativeRecoveryReader(lookup);
    try {
      const result = await reader.read();
      if (result.executionId === lookup.executionId &&
          ['scope_withdrawn','unavailable','confirmed','discarded','pending','reviewing'].includes(result.state)) return;
      throw new Error('原任务的续写入口尚未核实关闭，工作表范围尚未变更。');
    } finally { reader.close(); }
  }
  const {executionId, withdrawalKey, indexes}: Withdrawal = JSON.parse(stored);
  const remainingSheets = sheets.filter(sheet => indexes.includes(sheet.index)).map(({index,name}) => ({index,name}));
  const client = new WpsNativeSessionClient(nativeSessionUrl());
  try {
    const result = await client.call('withdrawRecovery', {recovery:{executionId,workbookPathHash}, withdrawalKey, remainingSheets});
    const current = localStorage.getItem(storageKey);
    if (current && current !== stored) throw new Error('原任务已切换，请重新核对工作表范围。');
    if (result.executionId === executionId && result.state === 'scope_retained') return;
    if (result.state !== 'inactive' &&
        !(result.executionId === executionId && result.state === 'scope_withdrawn' && result.resumeEntryAvailable === false)) {
      throw new Error('原任务的续写入口尚未核实关闭，工作表范围尚未变更。');
    }
    if (result.state === 'scope_withdrawn') {
      const lookup = readRecoveryStorage<RecoveryLookupRecord>('localStorage', RECOVERY_LOOKUP, workbookPathHash);
      if (lookup?.value.executionId === executionId) {
        localStorage.setItem(lookup.key, JSON.stringify({...lookup.value,scopeWithdrawn:true}));
      }
      removeReviewGrant(workbookPathHash,executionId);
    }
    removeScopeWithdrawal(workbookPathHash, executionId);
  } finally { client.close(); }
}

function removeNativeRecoveryLookup(workbookPathHash: string, executionId: string) {
  removeRecoveryStorage('localStorage', RECOVERY_LOOKUP, workbookPathHash, executionId);
}

function resolvePluginStorage(explicit?: WpsApplication['PluginStorage']): WpsApplication['PluginStorage'] | undefined {
  if (explicit) return explicit;
  try { return window.Application?.PluginStorage; } catch { return undefined; }
}

function hasRawSessionReviewGrant(workbookPathHash: string): boolean {
  for (const key of [recoveryStorageKey(RECOVERY_REVIEW, workbookPathHash), RECOVERY_REVIEW]) {
    try {
      if (sessionStorage.getItem(key) !== null) return true;
    } catch { /* Unavailable sessionStorage falls back to host PluginStorage. */ }
  }
  return false;
}

function readPluginReviewGrant(pluginStorage: WpsApplication['PluginStorage'] | undefined, workbookPathHash: string): ReviewGrant | null {
  if (!pluginStorage) return null;
  for (const key of [recoveryStorageKey(RECOVERY_REVIEW, workbookPathHash), RECOVERY_REVIEW]) {
    try {
      const raw = pluginStorage.getItem(key);
      if (typeof raw !== 'string' || !raw || raw === 'null') continue;
      const value = JSON.parse(raw) as ReviewGrant | null;
      if (value?.workbookPathHash === workbookPathHash) return value;
    } catch { /* Invalid host storage has no recovery authority. */ }
  }
  return null;
}

function removePluginReviewGrant(pluginStorage: WpsApplication['PluginStorage'] | undefined, workbookPathHash: string, executionId: string) {
  if (!pluginStorage) return;
  for (const key of [recoveryStorageKey(RECOVERY_REVIEW, workbookPathHash), RECOVERY_REVIEW]) {
    try {
      const raw = pluginStorage.getItem(key);
      if (typeof raw !== 'string' || !raw || raw === 'null') continue;
      const value = JSON.parse(raw);
      if (value?.workbookPathHash === workbookPathHash && value.executionId === executionId) {
        pluginStorage.removeItem?.(key);
        const remaining = pluginStorage.getItem(key);
        if (remaining != null && remaining !== '' && remaining !== 'null') pluginStorage.setItem(key, 'null');
      }
    } catch { /* No usable entry to remove. */ }
  }
}

function saveReviewGrant(context: Context, executionId: string, messageId: string) {
  const key=context.before?.reviewKey;
  if(!key || !messageId || window.top!==window || window.opener!==null) return;
  const grant:ReviewGrant={key,messageId,executionId,workbookPathHash:context.workbookPathHash,
    sheetIndexes:context.authorization.sheets.map(sheet=>sheet.index),expires:Date.now()+RECOVERY_REVIEW_MS};
  try {
    storeRecovery(sessionStorage,RECOVERY_REVIEW,grant);
  } catch {/* only the still-open runtime retains review authority */}
  try {
    resolvePluginStorage(context.pluginStorage)?.setItem(
      recoveryStorageKey(RECOVERY_REVIEW,grant.workbookPathHash),
      JSON.stringify(grant)
    );
  } catch {/* volatile host PluginStorage is optional outside WPS */}
}

function removeReviewGrant(workbookPathHash: string, executionId: string, pluginStorage?: WpsApplication['PluginStorage']) {
  removeRecoveryStorage('sessionStorage', RECOVERY_REVIEW, workbookPathHash, executionId);
  removePluginReviewGrant(resolvePluginStorage(pluginStorage), workbookPathHash, executionId);
}
function sessionFailure(code?:string):Error {
  if(code==='SESSION_COMPARISON_OTHER_BOOKS')return new Error('同一 WPS 实例还有其他可见工作簿、额外窗口，或隐藏工作簿超过限额；已在写入前停止。请保留现场，不要重发请求。');
  if(code==='SESSION_BACKGROUND_BOOKS_CHANGED')return new Error('背景工作簿或窗口状态已变化，当前原生授权已停止；未按名称重新定位，请保留现场核对。');
  return new Error(`原生会话已停止：${code??'SESSION_PROTOCOL'}`);
}
export class WpsNativeSessionClient {
  private pending = new Map<string, {resolve:(value:Result)=>void;reject:(reason:Error)=>void}>();
  private socket: WebSocket;
  private live = true;
  leavingPage = false;
  private onPageHide = () => {this.leavingPage=true;this.close();};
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
    window.addEventListener('pagehide',this.onPageHide,{once:true});
  }
  get active() {return this.live && this.socket.readyState===WebSocket.OPEN;}
  private fail() {
    this.live=false;
    for (const waiter of this.pending.values()) waiter.reject(new Error('原生会话已失效，旧授权不能恢复。'));
    this.pending.clear();
  }
  close() {window.removeEventListener('pagehide',this.onPageHide);this.fail();this.socket.close();}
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
  workbookPathHash:string;pluginStorage?:WpsApplication['PluginStorage'];reviewAttached?:boolean;resumedResult?:Result;
  receiptAcknowledged?:boolean;receiptAcknowledgement?:Promise<void>;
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

/** 同一本簿已经有冻结任务在等审阅时，**不要再为它建第二条会话**。
 *
 * 一条原生会话只能有一条（服务端对同一 `workbookPathHash` 的第二次 `authorize`
 * 会直接把旧 worker `revoke()`），而这条持有任务的会话正是另一个窗格正在用的那一条。
 * 第二个窗格要做的是显示同一任务的「继续」，不是再授权一次。
 *
 * 判据只读本地那份恢复指针（与写入它的是同一套 path hash、同一个期限），
 * 不读页面自报，也不去猜服务端状态。
 */
export async function pendingNativeRecovery(application: WpsApplication) {
  const path = String(application.ActiveWorkbook?.FullName ?? "");
  if (!path) return null;
  return readNativeRecoveryLookup(path, true);
}

export async function authorizeNativeSession(application:WpsApplication,indexes:readonly number[]):Promise<Context> {
  if(wpsApplicationWriteVersionStatus(application)==='blocked') throw new Error('当前宿主版本未开放原生会话写入。');
  if (!Number.isSafeInteger(application.Hwnd) || !application.Hwnd || application.Hwnd<1)
    throw new Error('当前宿主未提供原生桌面会话入口。');
  const authorization=authorizeWpsSheets(application,indexes);
  const path=authorization.workbookFullName;
  if (!path || !/^[A-Za-z]:[\\/].+\.xlsx$/i.test(path)) throw new Error('原生会话需要已保存的 xlsx 工作簿。');
  const hash=await nativePathHash(path);
  const client=new WpsNativeSessionClient(nativeSessionUrl());
  try {await client.call('authorize',{scope:{workbookPathHash:hash,sheets:authorization.sheets.map(({index,name})=>({index,name}))}});}
  catch(error) {client.close();throw error;}
  // Panel comparison uses retained native Window references. It must not probe
  // or connect the optional strip add-in (including changing its LoadBehavior).
  return {client,authorization,workbookPathHash:hash,pluginStorage:application.PluginStorage};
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
  const before=await context.client.call('prepare',{plan,trustedLiteral:true});
  return nativePreparedPlan(context,plan,before);
}

/**
 * Read-only, zero-business-write verification that a single-cell computed write is
 * still bound to its authorization, unchanged source and a still-valid result
 * reference. This is the gate that proves the durable path (gated on SId, which this
 * ET host lacks) can be safely replaced by the connection-owned session identity for
 * the *current* session only. It never prepares, commits or writes a cell.
 */
export async function verifyNativeCalculatedResult(context:Context,plan:AnalysisPlan,taskId:string):Promise<void> {
  const action=plan.actions[0];
  if(!action || action.type!=='writeValues' || !('range' in action)) throw new Error('当前原生会话只支持单格 writeValues 计算结果。');
  const result=await context.client.call('verifyCalculatedResult',{plan,taskId});
  if (result.state!=='verified' || result.sheet!==action.sheet || result.range!==action.range)
    throw new Error('原生会话未核实计算结果与目标身份，未写入。');
}

/**
 * Prepared computed single-cell write. Verifies the result binding (source + target
 * + still-valid ref) with zero writes, then binds the target and captures the
 * before-copy. Returns the same prepared shape as the literal path, so the existing
 * commit/readback/discard/review machinery is reused unchanged. Scope: exactly one
 * authorized target cell, one authorized continuous source range, source != target.
 */
export async function prepareNativeCalculatedPlan(context:Context,plan:AnalysisPlan,taskId:string):Promise<WpsPreparedPlan> {
  if(!plan.actions.length || plan.actions.length!==1) throw new Error('当前原生会话计算结果写入只支持一个目标格。');
  const action=plan.actions[0];
  if(action.type!=='writeValues') throw new Error('当前原生会话计算结果写入只支持白名单 writeValues。');
  const rect=parseExplicitA1Rect(action.range),sheet=context.authorization.sheets.find(s=>s.name===action.sheet);
  if(!sheet||!rect||rect.startRow!==rect.endRow||rect.startColumn!==rect.endColumn||action.values.length!==1||action.values[0]?.length!==1)
    throw new Error('当前原生会话计算结果写入只开放一个变更格。');
  const before=await context.client.call('prepareCalculated',{plan,taskId});
  return nativePreparedPlan(context,plan,before);
}


function nativePreparedPlan(context: Context, plan: AnalysisPlan, before: Result): WpsPreparedPlan {
  context.before=before;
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
export async function commitNativePlan(prepared:WpsPreparedPlan,messageId=''):Promise<WpsUndoRecord> {
  const context=preparedContexts.get(prepared);if (!context?.before) throw new Error('原生会话快照已失效。');
  if(context.record) {
    const current=await context.client.call('inspect');
    if(current.state!=='verified') throw new Error('本次原生执行已经结束，不能重复执行。');
    return context.record;
  }
  const executionId = context.before.executionId;
  if(executionId && !context.resumedResult) {
    saveScopeWithdrawal(context,executionId);
    saveNativeRecoveryLookup({executionId,workbookPathHash:context.workbookPathHash});
    saveReviewGrant(context,executionId,messageId);
  }
  let result:Result;
  try {result=context.resumedResult ?? await context.client.call('commit');}
  catch(error) {
    const reviewKey=context.before.reviewKey;
    if(!executionId || !reviewKey || context.client.active || context.client.leavingPage) throw error;
    result=await reconnectNativeReview(context,{executionId,workbookPathHash:context.workbookPathHash},reviewKey);
  }
  const expectedActions=prepared.actions.length;
  const progress=result.writeProgress;
  if (result.state!=='verified' || result.writeCalls!==expectedActions ||
      (progress!==undefined && (!progress || progress.totalActions!==expectedActions ||
        progress.verifiedActions!==expectedActions || progress.inFlightActionIndex!==null))) {
    throw new Error('原生会话没有核实各目标格只写入一次。');
  }
  const rows=beforeRows(context.before,prepared.plan);
  const record:WpsUndoRecord={version:2,executionId:executionId??crypto.randomUUID(),planId:prepared.plan.id,planTitle:prepared.plan.title,
    createdAt:new Date().toISOString(),workbookIdentity:prepared.workbookIdentity,
    authorizedSheetNames:prepared.authorization.sheets.map(s=>s.name),state:'verified',error:null,
    actions:prepared.actions.map((a,i)=>({...a,beforeFormulas:[[rows[i].beforeFormula ?? null]],beforeFingerprint:a.previewFingerprint,
      afterFingerprint:'session-readback',appliedRows:1}))};
  context.record=record;records.set(record.executionId,prepared);
  if(executionId && context.reviewAttached) {
    removeNativeRecoveryLookup(context.workbookPathHash,executionId);
    removeReviewGrant(context.workbookPathHash,executionId,context.pluginStorage);
    removeScopeWithdrawal(context.workbookPathHash,executionId);
  }
  return record;
}

/** Called after the existing review controller reaches a usable rendered review. */
export async function acknowledgeNativeReviewReceipt(executionId:string):Promise<void> {
  const prepared=records.get(executionId),context=prepared && preparedContexts.get(prepared);
  if(!prepared || !context || context.reviewAttached || context.receiptAcknowledged || !context.before?.executionId) return;
  if(context.receiptAcknowledgement) return context.receiptAcknowledgement;
  const acknowledge=async()=>{
    const result=await context.client.call('inspect',{reviewReceipt:executionId});
    if(result.state!=='verified' || result.reviewReceipt!==executionId || result.writeCalls!==prepared.actions.length)
      throw new Error('原任务审阅收件未核实，保留恢复信息。');
    context.receiptAcknowledged=true;
    // Retire the public status hint, not the original tab's bounded review grant.
    // A reload before settlement must recover the same plan and before-copy.
    removeNativeRecoveryLookup(context.workbookPathHash,executionId);
    removeScopeWithdrawal(context.workbookPathHash,executionId);
  };
  context.receiptAcknowledgement=acknowledge();
  try {await context.receiptAcknowledgement;} finally {context.receiptAcknowledgement=undefined;}
}

async function reconnectNativeReview(context: Context, lookup: WpsNativeRecoveryLookup, reviewKey: string,
  isCurrent=()=>true): Promise<Result> {
  const client=context.client.active ? context.client : new WpsNativeSessionClient(nativeSessionUrl());
  const started=Date.now();
  let attached=false;
  try {
    while(Date.now()-started<RECOVERY_CARD_MS+5_000 && !client.leavingPage && isCurrent()) {
      const state=await client.call('recoveryStatus',{recovery:lookup});
      if(state.state==='pending' && state.executionId===lookup.executionId && isCurrent()) {
        const result=await client.call('attachReview',{recovery:lookup,reviewKey,scope:{workbookPathHash:lookup.workbookPathHash,
          sheets:context.authorization.sheets.map(({index,name})=>({index,name}))}});
        if (!isCurrent()) throw new Error('当前工作簿已变化，未接回原审阅。');
        context.client=client;
        context.reviewAttached=true;
        attached=true;
        return result;
      }
      if(state.state==='scope_withdrawn' && state.executionId===lookup.executionId) break;
      if(state.state==='unavailable' && (state.executionId || Date.now()-started>=5_000)) break;
      await new Promise(resolve=>setTimeout(resolve,700));
    }
    throw new Error('原生任务已停止，未自动重试。请在原工作簿核对已写结果。');
  } finally {
    if(!attached) client.close();
  }
}

function isOfficialVisibleTaskPane(application: WpsApplication): boolean {
  if (window.top !== window || window.opener !== null) return false;
  if (window.location.hash !== '#/taskpane') return false;
  const pathname = window.location.pathname.toLowerCase();
  if (pathname.endsWith('/focus.html') || pathname.endsWith('/poc-dialog.html')) return false;
  try {
    const paneId = application.PluginStorage?.getItem(TASK_PANE_STORAGE_KEY);
    if ((typeof paneId !== 'string' && typeof paneId !== 'number') || paneId === '') return false;
    const pane = application.GetTaskPane?.(paneId);
    if (!pane || pane.Visible !== true || String(pane.ID) !== String(paneId)) return false;
    const expectedToken = application.PluginStorage?.getItem(TASK_PANE_OWNER_TOKEN_KEY);
    if (typeof expectedToken !== 'string' || expectedToken.length < 16) return false;
    const actualToken = captureOfficialTaskPaneToken();
    return actualToken === expectedToken;
  } catch {
    return false;
  }
}

export async function recoverNativeReview(application: WpsApplication, isCurrent: ()=>boolean) {
  if (window.top!==window || window.opener!==null) return null;
  const currentPath = () => nativePathKey(String(wpsReadWorkbook(application)?.FullName ?? ''));
  const path = currentPath();
  if (!path) return null;
  const workbookPathHash = await nativePathHash(path);
  const stillCurrent = () => isCurrent() && currentPath() === path;
  if (!stillCurrent()) return null;
  const grant = hasRawSessionReviewGrant(workbookPathHash)
    ? readRecoveryStorage<ReviewGrant>('sessionStorage', RECOVERY_REVIEW, workbookPathHash)?.value ?? null
    : isOfficialVisibleTaskPane(application)
      ? readPluginReviewGrant(application.PluginStorage, workbookPathHash)
      : null;
  if(!grant || !Number.isFinite(grant.expires) || Date.now()>grant.expires || !/^[0-9a-f]{48}$/.test(grant.key) ||
    !/^[0-9a-f-]{36}$/.test(grant.executionId) || !grant.messageId || !Array.isArray(grant.sheetIndexes) ||
    grant.sheetIndexes.length<1 || grant.sheetIndexes.length>capabilities.wpsNativeSession.maxTargetSheets ||
    !grant.sheetIndexes.every((index)=>Number.isSafeInteger(index) && index>0)) return null;
  const authorization=authorizeWpsSheets(application,grant.sheetIndexes);
  if(!authorization.workbookFullName || nativePathKey(authorization.workbookFullName)!==path || !stillCurrent()) return null;
  const client = new WpsNativeSessionClient(nativeSessionUrl());
  const context:Context={client,authorization,workbookPathHash:grant.workbookPathHash,pluginStorage:application.PluginStorage};
  try {
    await client.ready;
    const lookup={executionId:grant.executionId,workbookPathHash:grant.workbookPathHash};
    const result=await reconnectNativeReview(context,lookup,grant.key,stillCurrent);
    if (!result.recoveredPlan || !result.recoveredBefore || !stillCurrent()) throw new Error('原审阅恢复材料不完整或当前工作簿已改变。');
    context.resumedResult=result;
    const prepared=nativePreparedPlan(context,result.recoveredPlan,{state:'prepared',executionId:grant.executionId,...result.recoveredBefore});
    return {prepared,messageId:grant.messageId};
  } catch(error) {
    context.client.close();
    throw error;
  }
}

export async function finishNativeRecoveryReview(executionId: string, decision: 'confirmed'|'discarded') {
  const prepared=records.get(executionId);
  const context=prepared && preparedContexts.get(prepared);
  if (!context) return;
  removeScopeWithdrawal(context.workbookPathHash,executionId);
  if (!context.reviewAttached) {
    removeNativeRecoveryLookup(context.workbookPathHash,executionId);
    removeReviewGrant(context.workbookPathHash,executionId,context.pluginStorage);
    return;
  }
  await context.client.call('finishRecoveryReview',{reviewDecision:decision});
  context.reviewAttached=false;
  removeNativeRecoveryLookup(context.workbookPathHash,executionId);
  removeReviewGrant(context.workbookPathHash,executionId,context.pluginStorage);
  context.client.close();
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
