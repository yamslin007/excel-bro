import {expect,it} from 'vitest';
import {executionRecoveryResumeVerdict,executionRecoveryActions} from './executionRecoveryView';
import {processOutcomePhaseFrom,processOutcomeSummary,processMessageExecutionId} from './processOutcome';
it('target conflict carries exact address and remaining count without source instructions or resume',()=>{
 const verdict=executionRecoveryResumeVerdict(1,{state:'refused',blockReason:'target_modified',reason:'opaque diagnostic',target:{sheet:'结果3',range:'B2'}});
 expect(verdict).toEqual({kind:'blocked',reason:'target_modified',detail:'结果3!B2 已被修改，当前内容已保留，剩余 1 步已停止。'});
 expect(executionRecoveryActions(verdict)).not.toContain('resume');
});
it('real source-change remains source-specific and unavailable evidence does not invent source changes',()=>{
 expect(executionRecoveryResumeVerdict(2,{state:'refused',blockReason:'source_changed',reason:'原来源变化'})).toMatchObject({reason:'source_changed'});
 expect(executionRecoveryResumeVerdict(1,{state:'refused',reason:'缺材料'})).toMatchObject({detail:'缺材料（剩余 1 步已停止。）'});
});
it('current completed/pending outcome overrides stale process recovery while preserving verification',()=>{
 const phase=processOutcomePhaseFrom({currentExecutionPhase:'reviewing',recoveryKind:'reconcile'});
 expect(processOutcomeSummary({live:false,phase,pendingRecovery:true,verification:{status:'verified',passed:6,total:6,unverified:0}})).toMatchObject({verification:'6/6 项符合预期',nextStep:expect.stringContaining('执行已完成，等待审阅')});
 expect(processOutcomePhaseFrom({recoveryKind:'reconcile'})).toBe('needs_review');
});
it('binds history activity only to the same known execution, not another request or planning id',()=>{
 expect(processMessageExecutionId({activityLog:{operationId:'execution'}},['execution'])).toBe('execution');
 expect(processMessageExecutionId({activityLog:{operationId:'turn'}},['execution'])).toBeUndefined();
 expect(processMessageExecutionId({officeResume:{operationId:'other'}},['execution'])).toBe('other');
});
