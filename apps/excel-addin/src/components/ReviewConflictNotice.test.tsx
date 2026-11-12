// @vitest-environment jsdom
import { fireEvent, render, cleanup } from '@testing-library/react';
import { afterEach, expect, it, vi } from 'vitest';
import { ReviewConflictNotice } from './ReviewConflictNotice';
import { ExecutionResultCard } from './ExecutionResultCard';
import { ProcessResultSummary } from './ProcessResultSummary';
afterEach(cleanup);
it('later is reversible, and ledger failure keeps the exact execution action available',()=>{
 const retain=vi.fn();const state={phase:'failed' as const,key:'one',executionId:'exec-one',pending:false,comparing:false,notice:'internal',conflict:{code:'target_content_changed' as const,targets:[{sheet:'结果2',range:'B2'}]}};
 const v=render(<ReviewConflictNotice state={state} onRetain={retain}/>);
 expect(v.getByText(/结果2!B2/)).toBeTruthy();expect(v.queryByText('internal')).toBeNull();
 fireEvent.click(v.getByRole('button',{name:'稍后处理'}));expect(retain).not.toHaveBeenCalled();
 fireEvent.click(v.getByRole('button',{name:'继续处理目标内容变化'}));
 fireEvent.click(v.getByRole('button',{name:'保留当前内容并结束审阅'}));expect(retain).toHaveBeenCalledTimes(1);
 v.rerender(<ReviewConflictNotice state={{...state,retentionError:'ledger offline'}} onRetain={retain}/>);
 expect(v.getByRole('alert').textContent).toBe('ledger offline');
 expect(v.getByRole('button',{name:'保留当前内容并结束审阅'})).toBeTruthy();
});
it('history labels past verification, hides unsafe actions, and leaves another execution unchanged',()=>{
 const v=render(<><ExecutionResultCard reviewStatus="retained" tone="verified" title="验证通过" summary="6/6 项符合预期"><button>撤销</button></ExecutionResultCard>
 <ExecutionResultCard tone="verified" title="另一次执行验证通过" summary="2/2"/>
 <ProcessResultSummary reviewStatus="conflict" input={{live:false,phase:'idle',verification:{status:'verified',total:6,passed:6,unverified:0}}}/></>);
 expect(v.getByText('已保留当前内容并结束审阅')).toBeTruthy();expect(v.getAllByText('执行时回读：6/6 项符合预期')).toHaveLength(2);
 expect(v.queryByRole('button',{name:'撤销'})).toBeNull();expect(v.getByText('另一次执行验证通过')).toBeTruthy();
 expect(v.getByText('目标内容已变化，等待处理')).toBeTruthy();expect(v.container.textContent).not.toContain('没有需要你处理');
});
