import { useEffect, useRef, useState } from 'react';
import type { ResultReviewState } from '@excel-bro/core/resultReview';
import { getOfficeExecutionStatus, getWpsExecutionStatus } from '../api';
import type {ProcessOutcomePhase} from '@excel-bro/core/processOutcome';
export type ReviewHistoryStatus = 'conflict'|'retained'|null;

/** Read-only ledger projection, keyed by host/book/execution; never changes history evidence. */
export function useReviewHistoryStatus(host:'office'|'wps',book:string|null,ids:readonly (string|null|undefined)[],live:ResultReviewState,
  known?:ReadonlyMap<string,{operationId:string;workbookIdentity:string;status:string;revision:number;review?:{state:string|null}|null}>) {
  const key=JSON.stringify([...new Set(ids.filter((id):id is string=>Boolean(id)))].sort());
  const knownKey=JSON.stringify((JSON.parse(key) as string[]).map(id=>{const s=known?.get(id);return s?[id,s.revision,s.status,s.review?.state]:[id];}));
  const [stored,setStored]=useState<{book:string|null;states:Record<string,{status:string;review:string|null}|null>}>({book:null,states:{}});
  // A settled in-memory receipt is newer than the registration-time pending
  // cache. Keep its execution binding when the next task starts; never move that
  // receipt to another workbook merely because the current book changed.
  const binding=useRef({host,book,id:live.executionId});
  if(binding.current.id!==live.executionId)binding.current={host,book,id:live.executionId};
  const scope=JSON.stringify([host,book]);
  const settled=useRef(new Map<string,Record<string,ProcessOutcomePhase>>());
  const registered=live.executionId?known?.get(live.executionId):undefined;
  const bound=registered?registered.workbookIdentity===book:
    binding.current.host===host && binding.current.book===book;
  if(bound && live.executionId && !live.pending && !live.decisionPending &&
    (live.phase==='confirmed'||live.phase==='discarded')) {
    const phases=settled.current.get(scope)??{};
    phases[live.executionId]=live.phase;
    settled.current.set(scope,phases);
  }
  useEffect(()=>{
    let active=true;
    const load=host==='office'?getOfficeExecutionStatus:getWpsExecutionStatus;
    void Promise.all((JSON.parse(key) as string[]).map(async id=>{
      try {
        // A live host receipt can also be a non-ledger legacy execution. Do not
        // invent an execution-status request for it; durable cached states win.
        if(host==='office' && id===live.executionId && !known?.has(id))return [id,null] as const;
        const s=known?.get(id)??await load(id);return [id,s.operationId===id&&s.workbookIdentity===book?{status:s.status,review:s.review?.state??null}:null] as const;
      }
      catch{return [id,null] as const;}
    })).then(entries=>{if(active)setStored({book,states:Object.fromEntries(entries)});});
    return ()=>{active=false;};
  },[host,book,key,knownKey,live.executionId,live.phase]);
  const reviewStatus=(id:string|null|undefined):ReviewHistoryStatus=>{
    if(!id)return null;
    if(bound&&live.executionId===id&&live.conflict)return 'conflict';
    if(bound&&live.executionId===id&&live.phase==='retained')return 'retained';
    return stored.book===book&&stored.states[id]?.review==='retained'?'retained':null;
  };
  return Object.assign(reviewStatus,{executionPhase:(id:string|null|undefined):ProcessOutcomePhase|undefined=>{
    if(!id)return undefined;
    if(settled.current.get(scope)?.[id])return settled.current.get(scope)![id];
    const state=stored.book===book?stored.states[id]:null;
    if(state?.status!=='completed')return undefined;
    if(state.review==='pending')return 'reviewing';
    if(state.review==='confirmed')return 'confirmed';
    if(state.review==='discarded')return 'discarded';
    if(state.review==='undone')return 'undone';
    return undefined;
  }});
}
