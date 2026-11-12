import { useState } from 'react';
import type { ResultReviewState } from '@excel-bro/core/resultReview';
import './recoveryComposer.css';

/** One execution, one typed conflict; deferral never writes a decision. */
export function ReviewConflictNotice({state,onRetain}:{state:ResultReviewState;onRetain:()=>void}) {
  const [deferred,setDeferred]=useState(false);
  if (!state.conflict) return null;
  if (deferred) return <button type="button" className="secondary" onClick={()=>setDeferred(false)}>继续处理目标内容变化</button>;
  return <section className="recovery-composer" role="status" aria-label="目标内容已变化">
    <header className="recovery-composer-heading"><strong>目标内容已变化，等待处理</strong></header>
    <div className="recovery-composer-scroll">
      <p className="recovery-composer-line">{state.conflict.targets.map(t=>`${t.sheet}!${t.range}`).join('、')} 已被修改，当前内容已保留。本次不能自动撤回。</p>
      <p className="recovery-composer-line">结束审阅只关闭本条待办，不更改单元格、标记或对比副本，恢复材料继续保留。</p>
      {state.retentionError && <p className="recovery-composer-line" role="alert">{state.retentionError}</p>}
    </div>
    <div className="recovery-composer-actions">
      <button type="button" className="recovery-composer-ghost" disabled={state.pending} onClick={()=>setDeferred(true)}>稍后处理</button>
      <button type="button" className="recovery-composer-primary" disabled={state.pending} onClick={onRetain}>{state.pending?'正在记录…':'保留当前内容并结束审阅'}</button>
    </div>
  </section>;
}
