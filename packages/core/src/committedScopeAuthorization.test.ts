import {beforeEach,expect,it,vi} from 'vitest';
import {saveCommittedScope,revokeCommittedScope,attachScopeExecution,restoreCommittedScope,readCommittedScope} from './committedScopeAuthorization';
import type {AuthorizedTarget} from './authorizedTarget';
const conversationId='conversation',names=['来源','结果1','结果2','结果3'];
const target:AuthorizedTarget={fileKey:'url:book',fileRef:{},name:'book',sheets:names.map((name,i)=>({name,id:`sheet-${i}`})),selected:names.map((_,i)=>`sheet-${i}`)};
const state={operationId:'execution',plan:{id:'plan'},workbookIdentity:'url:book',authorizedSheetNames:names,taskOrigin:{conversationId}};
let data:Map<string,string>;let storage:{getItem:(key:string)=>string|null;setItem:(key:string,value:string)=>void};
beforeEach(()=>{data=new Map();storage={getItem:key=>data.get(key)??null,setItem:(key,value)=>{data.set(key,value);}};});
function submitted(){saveCommittedScope(storage,conversationId,target,'consent-1');attachScopeExecution(storage,conversationId,state);}
function restore(overrides:Record<string,unknown>={}){return restoreCommittedScope({storage,conversationId,workbookIdentity:'url:book',loadExecution:async()=>state,inspect:async()=>({...target,fileRef:{}}),...overrides});}
it('restores submitted fixed four-table consent with original task and live identities, independent of active sheet',async()=>{
 submitted();expect((await restore())?.selected).toEqual(target.selected);expect(readCommittedScope(storage,conversationId)?.execution?.id).toBe(state.operationId);
});
it('ordinary new conversation has no inherited fixed authorization',async()=>{submitted();expect(await restore({conversationId:'new-conversation'})).toBeNull();});
it('picker names without submitted consent cannot authorize',async()=>{expect(await restore()).toBeNull();});
it('a submitted selection without original task binding stays blocked',async()=>{saveCommittedScope(storage,conversationId,target,'consent');await expect(restore()).rejects.toThrow('缺少原任务绑定');});
it('withdrawn selection cannot revive on refresh',async()=>{submitted();revokeCommittedScope(storage,conversationId);const inspect=vi.fn();await expect(restore({inspect})).rejects.toThrow('已撤回');expect(inspect).not.toHaveBeenCalled();});
it('same-name replacement rejects old consent',async()=>{submitted();const sheets=target.sheets.map(s=>({...s,id:s.id==='sheet-0'?'new-source':s.id}));await expect(restore({inspect:async()=>({...target,sheets})})).rejects.toThrow('替换');});
it('missing sheet rejects old consent',async()=>{submitted();await expect(restore({inspect:async()=>({...target,sheets:target.sheets.slice(1)})})).rejects.toThrow('缺失');});
it('switching workbook never falls back to current active sheet',async()=>{submitted();const inspect=vi.fn();await expect(restore({workbookIdentity:'url:other',inspect})).rejects.toThrow('工作簿已变化');expect(inspect).not.toHaveBeenCalled();});
it.each(['execution','plan','conversation','authorization'])('refuses wrong %s binding',async kind=>{
 submitted();const other={...state,...(kind==='execution'?{operationId:'other'}:kind==='plan'?{plan:{id:'other'}}:kind==='conversation'?{taskOrigin:{conversationId:'other'}}:{authorizedSheetNames:['结果3']})};
 await expect(restore({loadExecution:async()=>other})).rejects.toThrow('绑定无法核实');
});
it('withdrawal in another pane during metadata read wins',async()=>{submitted();await expect(restore({inspect:async()=>{revokeCommittedScope(storage,conversationId);return target;}})).rejects.toThrow('核实期间');});
