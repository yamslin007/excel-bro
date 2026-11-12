import type {AuthorizedTarget} from './authorizedTarget';

/** A submitted local consent record, never a picker draft or a recovery plan's names. */
export interface CommittedScopeAuthorization {
  version:1; conversationId:string; token:string; state:'committed'|'revoked';
  workbookIdentity:string; sheets:{name:string;id:string}[];
  execution?:{id:string;planId:string};
}
export interface ScopeAuthorizationStorage {getItem(key:string):string|null;setItem(key:string,value:string):void}
const key=(conversationId:string)=>`excelBro.committedOfficeScope.v1:${conversationId}`;
export function readCommittedScope(storage:ScopeAuthorizationStorage,conversationId:string):CommittedScopeAuthorization|null {
  const raw=storage.getItem(key(conversationId));if(!raw)return null;
  const value=JSON.parse(raw) as CommittedScopeAuthorization;
  if(value?.version!==1 || value.conversationId!==conversationId || !value.token ||
     !['committed','revoked'].includes(value.state) || !value.workbookIdentity || !Array.isArray(value.sheets) ||
     value.sheets.some(s=>!s.name || !s.id) || new Set(value.sheets.map(s=>s.id)).size!==value.sheets.length)
    throw new Error('已保存的范围授权材料不完整，请从数据范围重新选择。');
  return value;
}
export function saveCommittedScope(storage:ScopeAuthorizationStorage,conversationId:string,target:AuthorizedTarget,token:string):void {
  if(!target.fileKey || !target.selected.length)throw new Error('当前工作簿身份或已提交选表无法保存。');
  const sheets=target.selected.map(id=>target.sheets.find(s=>s.id===id));
  if(sheets.some(s=>!s || !s.id))throw new Error('已提交工作表身份不完整。');
  storage.setItem(key(conversationId),JSON.stringify({version:1,conversationId,token,state:'committed',workbookIdentity:target.fileKey,sheets}));
}
/** Any explicit edit revokes the old persisted decision before asynchronous verification. */
export function revokeCommittedScope(storage:ScopeAuthorizationStorage,conversationId:string):void {
  const value=readCommittedScope(storage,conversationId);
  if(value)storage.setItem(key(conversationId),JSON.stringify({...value,state:'revoked'}));
}
export function attachScopeExecution(storage:ScopeAuthorizationStorage,conversationId:string,state:{operationId:string;plan:{id:string};workbookIdentity:string;authorizedSheetNames:string[]}):void {
  const value=readCommittedScope(storage,conversationId);
  if(!value || value.state!=='committed' || value.workbookIdentity!==state.workbookIdentity ||
     JSON.stringify(value.sheets.map(s=>s.name).sort())!==JSON.stringify([...state.authorizedSheetNames].sort()))return;
  storage.setItem(key(conversationId),JSON.stringify({...value,execution:{id:state.operationId,planId:state.plan.id}}));
}
export async function restoreCommittedScope(input:{storage:ScopeAuthorizationStorage;conversationId:string;workbookIdentity:string|null;
  loadExecution:(id:string)=>Promise<{operationId:string;plan:{id:string};workbookIdentity:string;authorizedSheetNames:string[];taskOrigin?:{conversationId:string}|null}>;
  inspect:(names:string[])=>Promise<AuthorizedTarget>}):Promise<AuthorizedTarget|null> {
  const saved=readCommittedScope(input.storage,input.conversationId);if(!saved)return null;
  if(saved.state!=='committed')throw new Error('原固定选表已撤回或有未提交的修改，请在数据范围重新选择。');
  if(saved.workbookIdentity!==input.workbookIdentity)throw new Error('当前工作簿已变化，原固定选表未恢复，请在数据范围重新选择。');
  if(!saved.execution)throw new Error('固定选表缺少原任务绑定，请在数据范围重新选择。');
  const state=await input.loadExecution(saved.execution.id);
  if(state.operationId!==saved.execution.id || state.plan.id!==saved.execution.planId || state.workbookIdentity!==saved.workbookIdentity ||
    state.taskOrigin?.conversationId!==saved.conversationId || JSON.stringify([...state.authorizedSheetNames].sort())!==JSON.stringify(saved.sheets.map(s=>s.name).sort()))
    throw new Error('固定选表与原任务的绑定无法核实，请在数据范围重新选择。');
  const names=saved.sheets.map(s=>s.name);
  const actual=await input.inspect(names);
  if(actual.fileKey!==saved.workbookIdentity || actual.selected.length!==saved.sheets.length || saved.sheets.some(s=>
    !actual.selected.includes(s.id) || !actual.sheets.some(current=>current.id===s.id && current.name===s.name)))
    throw new Error('原授权工作表已缺失、替换或身份无法核实，请在数据范围重新选择。');
  // A second panel's withdrawal or a draft edited during the read wins.
  if(JSON.stringify(readCommittedScope(input.storage,input.conversationId))!==JSON.stringify(saved))
    throw new Error('核实期间范围授权已变化，请在数据范围重新选择。');
  return actual;
}
