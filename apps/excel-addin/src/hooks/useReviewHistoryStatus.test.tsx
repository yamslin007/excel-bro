// @vitest-environment jsdom
import { renderHook,waitFor,cleanup } from '@testing-library/react';
import { afterEach,expect,it,vi } from 'vitest';
import { useReviewHistoryStatus } from './useReviewHistoryStatus';
import { getOfficeExecutionStatus,getWpsExecutionStatus } from '../api';
vi.mock('../api',()=>({getOfficeExecutionStatus:vi.fn(),getWpsExecutionStatus:vi.fn()}));
afterEach(()=>{cleanup();vi.clearAllMocks();});
it.each(['office','wps'] as const)('%s does not publish a discarded decision when recording failed; a successful retry settles only that execution',async host=>{
 const known=new Map([['exec',{operationId:'exec',workbookIdentity:'book-A',status:'completed',revision:8,review:{state:'pending'}}]]);
 const live={phase:'discarded' as const,key:'one',executionId:'exec',pending:false,comparing:false,notice:null,decisionPending:'discarded' as 'discarded'|null};
 const v=renderHook(({decisionPending})=>useReviewHistoryStatus(host,'book-A',['exec'],{...live,decisionPending},known),
   {initialProps:{decisionPending:'discarded' as 'discarded'|null}});
 await waitFor(()=>expect(v.result.current.executionPhase('exec')).toBe('reviewing'));
 v.rerender({decisionPending:null});
 expect(v.result.current.executionPhase('exec')).toBe('discarded');
});
it.each(['office','wps'] as const)('fresh %s pane keeps durable discarded state and a different pending task separate',async host=>{
 const load=host==='office'?getOfficeExecutionStatus:getWpsExecutionStatus;
 vi.mocked(load).mockImplementation(async id=>({operationId:id,workbookIdentity:'book-A',status:'completed',review:{state:id==='done'?'discarded':'pending'}} as never));
 const live={phase:'idle' as const,key:null,executionId:null,pending:false,comparing:false,notice:null};
 const v=renderHook(()=>useReviewHistoryStatus(host,'book-A',['done','other'],live));
 await waitFor(()=>expect(v.result.current.executionPhase('done')).toBe('discarded'));
 expect(v.result.current.executionPhase('other')).toBe('reviewing');
});
it.each(['office','wps'] as const)('%s settled live decision cannot be overwritten by cached pending, even after another execution starts',async host=>{
 const live={phase:'reviewing' as const,key:'one',executionId:'done',pending:false,comparing:false,notice:null};
 const known=new Map([['done',{operationId:'done',workbookIdentity:'book-A',status:'completed',revision:8,review:{state:'pending'}}],
  ['other',{operationId:'other',workbookIdentity:'book-A',status:'completed',revision:8,review:{state:'pending'}}]]);
 const v=renderHook(({phase,id,book,pending})=>useReviewHistoryStatus(host,book,['done','other'],{...live,executionId:id,phase,pending},known),
  {initialProps:{phase:'reviewing' as 'reviewing'|'discarded',id:'done',book:'book-A',pending:false}});
 await waitFor(()=>expect(v.result.current.executionPhase('done')).toBe('reviewing'));
 v.rerender({phase:'discarded',id:'done',book:'book-A',pending:true});
 expect(v.result.current.executionPhase('done')).toBe('reviewing'); // settlement has not returned yet
 v.rerender({phase:'discarded',id:'done',book:'book-A',pending:false});
 await waitFor(()=>expect(v.result.current.executionPhase('done')).toBe('discarded'));
 expect(v.result.current.executionPhase('other')).toBe('reviewing');
 v.rerender({phase:'reviewing',id:'other',book:'book-A',pending:false});
 await waitFor(()=>expect(v.result.current.executionPhase('done')).toBe('discarded'));
 v.rerender({phase:'reviewing',id:'other',book:'book-B',pending:false});
 expect(v.result.current.executionPhase('done')).toBeUndefined();
 v.rerender({phase:'reviewing',id:'other',book:'book-A',pending:false});
 expect(v.result.current.executionPhase('done')).toBe('discarded');
});
it.each(['office','wps'] as const)('fresh %s pane reads authoritative retained decision and keeps another execution separate',async host=>{
 const load=host==='office'?getOfficeExecutionStatus:getWpsExecutionStatus;
 vi.mocked(load).mockImplementation(async id=>({operationId:id,workbookIdentity:'book-A',review:{state:id==='retained-exec'?'retained':'pending'}} as never));
 const live={phase:'idle' as const,key:null,executionId:null,pending:false,comparing:false,notice:null};
 const v=renderHook(({book})=>useReviewHistoryStatus(host,book,['retained-exec','other-exec'],live),{initialProps:{book:'book-A'}});
 await waitFor(()=>expect(v.result.current('retained-exec')).toBe('retained'));
 expect(v.result.current('other-exec')).toBeNull();
 v.rerender({book:'book-B'});
 expect(v.result.current('retained-exec')).toBeNull();
 await waitFor(()=>expect(load).toHaveBeenCalledTimes(4));
 expect(v.result.current('retained-exec')).toBeNull();
});
it.each(['office','wps'] as const)('%s projects completed/pending only onto its execution and preserves another interruption',async host=>{
 const load=host==='office'?getOfficeExecutionStatus:getWpsExecutionStatus;
 const states={done:{operationId:'done',workbookIdentity:'book-A',status:'completed',revision:11,review:{state:'pending'}},waiting:{operationId:'waiting',workbookIdentity:'book-A',status:'failed',revision:5,review:null}};
 vi.mocked(load).mockImplementation(async id=>states[id as keyof typeof states] as never);
 const live={phase:'idle' as const,key:null,executionId:null,pending:false,comparing:false,notice:null};
 const v=renderHook(({book})=>useReviewHistoryStatus(host,book,['done','waiting'],live),{initialProps:{book:'book-A'}});
 await waitFor(()=>expect(v.result.current.executionPhase('done')).toBe('reviewing'));
 expect(v.result.current.executionPhase('waiting')).toBeUndefined();
 expect(v.result.current('done')).toBeNull();
 v.rerender({book:'book-B'});
 expect(v.result.current.executionPhase('done')).toBeUndefined();
});
it('uses the authoritative Office cache and updates the same execution after durable completion without refetching',async()=>{
 const known=new Map([['exec',{operationId:'exec',workbookIdentity:'book-A',status:'failed',revision:5,review:{state:null as string|null}}]]);
 const live={phase:'idle' as const,key:null,executionId:null,pending:false,comparing:false,notice:null};
 const v=renderHook(({revision})=>{void revision;return useReviewHistoryStatus('office','book-A',['exec'],live,known);},{initialProps:{revision:5}});
 await waitFor(()=>expect(v.result.current.executionPhase('exec')).toBeUndefined());
 known.set('exec',{operationId:'exec',workbookIdentity:'book-A',status:'completed',revision:11,review:{state:'pending'}});
 v.rerender({revision:11});
 await waitFor(()=>expect(v.result.current.executionPhase('exec')).toBe('reviewing'));
 expect(getOfficeExecutionStatus).not.toHaveBeenCalled();
});
