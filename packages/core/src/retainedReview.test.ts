import { describe, it, expect, vi } from 'vitest';
import { ResultReview, ReviewTargetConflictError } from './resultReview';

describe('metadata-only retained review', () => {
  it('two panes ending the same request converge on one ledger decision, with no host calls',async()=>{
    let decision:string|null=null,applied=0;
    const host=vi.fn();
    const retain=async()=>{if(!decision){decision='retained';applied++;}return 'retained' as const;};
    const panes=[new ResultReview(),new ResultReview()];
    for(const r of panes) await r.adoptCompleted('key',{}, {executionId:'exec-same',verified:true,undoable:true}, {
      isCurrent:()=>true,retain,mark:host,clearMarker:host,restore:host,closeBefore:host,showBefore:host,accepted:host,
      validateResult:async()=>{throw new ReviewTargetConflictError([{sheet:'结果2',range:'B2'}]);}
    });
    await Promise.all(panes.map(p=>p.retainCurrent('key')));
    expect(applied).toBe(1);expect(panes.every(p=>p.getSnapshot().phase==='retained')).toBe(true);expect(host).not.toHaveBeenCalled();
  });
  it('keeps a structured conflict through failure, retries ledger only and never invokes host cleanup', async () => {
    const host = { mark: vi.fn(), clearMarker: vi.fn(), restore: vi.fn(), closeBefore: vi.fn(), accepted: vi.fn() };
    const retain = vi.fn().mockRejectedValueOnce(new Error('ledger offline')).mockResolvedValue('retained');
    const r = new ResultReview();
    await r.adoptCompleted('key', {}, { executionId:'exec-12345678', verified:true, undoable:true }, {
      ...host, isCurrent:()=>true, showBefore:vi.fn(), retain,
      validateResult:async()=>{ throw new ReviewTargetConflictError([{sheet:'结果2',range:'B2'}]); }
    });
    expect(r.getSnapshot().conflict).toMatchObject({code:'target_content_changed',targets:[{sheet:'结果2',range:'B2'}]});
    expect(await r.retainCurrent('key')).toBe(false);
    expect(r.getSnapshot().conflict).toBeTruthy();
    await Promise.all([r.retainCurrent('key'),r.retainCurrent('key')]);
    expect(retain).toHaveBeenCalledTimes(2);
    expect(r.getSnapshot()).toMatchObject({phase:'retained',conflict:null,pending:false});
    for(const fn of Object.values(host)) expect(fn).not.toHaveBeenCalled();
  });
  it('reflects another pane winning without running its host side effects', async()=>{
    const r=new ResultReview(); const restore=vi.fn(),clearMarker=vi.fn(),closeBefore=vi.fn();
    await r.adoptCompleted('key',{}, {executionId:'exec-12345678',verified:true,undoable:true}, {
      isCurrent:()=>true,mark:vi.fn(),clearMarker,restore,closeBefore,showBefore:vi.fn(),accepted:vi.fn(),
      retain:async()=> 'discarded',validateResult:async()=>{throw new ReviewTargetConflictError([{sheet:'结果2',range:'B2'}]);}
    });
    await r.retainCurrent('key');
    expect(r.getSnapshot()).toMatchObject({phase:'discarded',conflict:null});
    expect(restore).not.toHaveBeenCalled();expect(clearMarker).not.toHaveBeenCalled();expect(closeBefore).not.toHaveBeenCalled();
  });
});
