import {describe,it,expect} from 'vitest';
import {buildPendingTargetEvidence,assertPendingTarget,type PendingTargetAction} from './pendingTargetState';
const binding={executionId:'operation',planId:'plan',workbookIdentity:'url:book'};
describe('historical pending targets',()=>{
  it('projects verified overlapping formula/value prefixes by cell, preserves formula identity',()=>{
    const actions:PendingTargetAction[]=[{type:'writeFormulas',sheet:'T',range:'A1:B1',formulas:[['=1','=2']]},{type:'writeValues',sheet:'T',range:'B1:C1',values:[[8,9]]}];
    const evidence=buildPendingTargetEvidence({...binding,actions,originals:[{sheetId:'id',projection:{content:[[null,null]]}},{sheetId:'id',projection:{content:[[null,null]]}}]});
    const check=(content:any)=>assertPendingTarget({...binding,evidence,actions,index:1,completed:1,sheetId:'id',authorized:['T'],projection:{content}});
    expect(()=>check([['=2',null]])).not.toThrow();expect(()=>check([[2,null]])).toThrow('已被修改');expect(()=>check([[999,null]])).toThrow('已被修改');
  });
  it('number format checks content and format, accounting for earlier own changes',()=>{
    const actions:PendingTargetAction[]=[{type:'setNumberFormat',sheet:'T',range:'A1',formatCode:'0.0'},{type:'setNumberFormat',sheet:'T',range:'A1',formatCode:'0.00'}];
    const evidence=buildPendingTargetEvidence({...binding,actions,originals:actions.map(()=>({sheetId:'id',projection:{content:[[1]],numberFormat:[['General']]}}))});
    const check=(content:any,numberFormat:any)=>assertPendingTarget({...binding,evidence,actions,index:1,completed:1,sheetId:'id',authorized:['T'],projection:{content,numberFormat}});
    expect(()=>check([[1]],[['0.0']])).not.toThrow();expect(()=>check([[999]],[['0.0']])).toThrow('已被修改');expect(()=>check([[1]],[['0.000']])).toThrow('已被修改');
  });
  it('refuses unprovable format overlap, old evidence, wrong execution and replaced sheet',()=>{
    const actions=[{type:'setFont',sheet:'T',range:'A1'},{type:'setFont',sheet:'T',range:'A1'}];
    const projection={content:[[1]],otherFormatDigest:'bold-before'};
    const evidence=buildPendingTargetEvidence({...binding,actions,originals:actions.map(()=>({sheetId:'id',projection}))});
    const input={...binding,evidence,actions,index:1,completed:1,sheetId:'id',authorized:['T'],projection};
    expect(()=>assertPendingTarget(input)).toThrow('无法区分');
    expect(()=>assertPendingTarget({...input,evidence:undefined})).toThrow('旧任务缺少');
    expect(()=>assertPendingTarget({...input,executionId:'other'})).toThrow('旧任务缺少');
    expect(()=>assertPendingTarget({...input,sheetId:'replacement'})).toThrow('身份或授权');
  });
});
