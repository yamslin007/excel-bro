import type {CellValue} from './contracts';
import {parsePythonPrepareRect} from './pythonPrepare';
import {calculatedInputFingerprint} from './calculatedResultEvidence';

/** Host-captured metadata only. Never a model-supplied authorization or source receipt. */
export interface PendingTargetEvidence {
  version:1; executionId:string; planId:string; workbookIdentity:string;
  targets:{actionIndex:number;type:string;sheet:string;sheetId:string;range:string;actionFingerprint:string;
    /** Expected projection after k verified prefix actions; null means overlap not provable. */
    prefixes:(string|null)[]}[];
}
export interface PendingTargetAction {type:string;sheet:string;range?:string;values?:unknown;formulas?:unknown;formulaR1C1?:string|null;formatCode?:string}
export interface PendingTargetProjection {content:CellValue[][];numberFormat?:string[][];otherFormatDigest?:string}
export const pendingTargetMissing='旧任务缺少待写目标的原始内容证据，已保留现场和恢复材料，不能继续剩余步骤。';
export function pendingTargetChanged(sheet:string,range:string) {return `${sheet}!${range} 已被修改，已保留当前内容，剩余步骤已停止。`;}
export class PendingTargetChanged extends Error {
  readonly blockReason='target_modified' as const;
  constructor(readonly sheet:string,readonly range:string){super(pendingTargetChanged(sheet,range));this.name='PendingTargetChanged';}
}
/** WPS immutable package already carries original/expected fingerprints. Same refusal semantics. */
export function assertPendingFingerprint(sheet:string,range:string,expected:string|null|undefined,current:string):void {
  if(!expected)throw new Error(pendingTargetMissing);
  if(expected!==current)throw new PendingTargetChanged(sheet,range);
}
export function pendingTargetFingerprint(p:PendingTargetProjection):string {
  // Preserve formula text and scalar types, but normalize the host representations of blank.
  return calculatedInputFingerprint([[JSON.stringify({...p,content:p.content.map(r=>r.map(v=>v===null?'':v))})]]);
}
export const pendingActionFingerprint=(a:PendingTargetAction)=>calculatedInputFingerprint([[JSON.stringify({type:a.type,sheet:a.sheet,range:a.range,
  values:a.values??null,formulas:a.formulas??null,formulaR1C1:a.formulaR1C1??null,formatCode:a.formatCode??null})]]);
export function pendingRangesOverlap(a:PendingTargetAction,b:PendingTargetAction):boolean {
  const x=parsePythonPrepareRect(a.range??''),y=parsePythonPrepareRect(b.range??'');
  return a.sheet===b.sheet && !!x && !!y && x.r1<=y.r2 && x.r2>=y.r1 && x.c1<=y.c2 && x.c2>=y.c1;
}
/** Deterministic projection of declared earlier mutations, never a reopen-time baseline. */
export function buildPendingTargetEvidence(input:{executionId:string;planId:string;workbookIdentity:string;
  actions:readonly PendingTargetAction[];originals:{sheetId:string;projection:PendingTargetProjection}[]}):PendingTargetEvidence {
  const targets=input.actions.map((target,i)=>{
    const rect=parsePythonPrepareRect(target.range??''); const original=input.originals[i];
    if(!rect || !original?.sheetId)throw new Error(pendingTargetMissing);
    const p:PendingTargetProjection=JSON.parse(JSON.stringify(original.projection));
    const rows=rect.r2-rect.r1+1,cols=rect.c2-rect.c1+1;
    if(p.content.length!==rows || p.content.some(r=>r.length!==cols) ||
       p.numberFormat && (p.numberFormat.length!==rows || p.numberFormat.some(r=>r.length!==cols)))throw new Error(pendingTargetMissing);
    const prefixes:(string|null)[]=[pendingTargetFingerprint(p)];let provable=true;
    for(let j=0;j<i;j++){
      const prior=input.actions[j];
      if(pendingRangesOverlap(prior,target)){
        const r=parsePythonPrepareRect(prior.range!)!;
        if(prior.type==='writeValues' || prior.type==='writeFormulas'){
          const matrix=(prior.type==='writeValues'?prior.values:prior.formulas) as CellValue[][]|undefined;
          if(!Array.isArray(matrix) || prior.formulaR1C1 || matrix.length!==r.r2-r.r1+1 || matrix.some(row=>!Array.isArray(row)||row.length!==r.c2-r.c1+1))provable=false;
          else for(let row=Math.max(r.r1,rect.r1);row<=Math.min(r.r2,rect.r2);row++)for(let col=Math.max(r.c1,rect.c1);col<=Math.min(r.c2,rect.c2);col++)
            p.content[row-rect.r1][col-rect.c1]=matrix[row-r.r1][col-r.c1];
        }else if(prior.type==='setNumberFormat'){
          if(p.numberFormat)for(let row=Math.max(r.r1,rect.r1);row<=Math.min(r.r2,rect.r2);row++)for(let col=Math.max(r.c1,rect.c1);col<=Math.min(r.c2,rect.c2);col++)p.numberFormat[row-rect.r1][col-rect.c1]=prior.formatCode!;
        }else if(p.otherFormatDigest)provable=false;
      }
      prefixes.push(provable?pendingTargetFingerprint(p):null);
    }
    return {actionIndex:i,type:target.type,sheet:target.sheet,sheetId:original.sheetId,range:target.range!,actionFingerprint:pendingActionFingerprint(target),prefixes};
  });
  return {version:1,executionId:input.executionId,planId:input.planId,workbookIdentity:input.workbookIdentity,targets};
}
export function assertPendingTarget(input:{evidence:PendingTargetEvidence|undefined;executionId:string;planId:string;workbookIdentity:string;
  actions:readonly PendingTargetAction[];index:number;completed:number;sheetId:string;authorized:readonly string[];projection:PendingTargetProjection}):void {
  const e=input.evidence,a=input.actions[input.index],t=e?.targets[input.index];
  if(!e || e.version!==1 || e.executionId!==input.executionId || e.planId!==input.planId || e.workbookIdentity!==input.workbookIdentity ||
    e.targets.length!==input.actions.length || !a || !t || t.actionIndex!==input.index || t.type!==a.type || t.sheet!==a.sheet || t.range!==a.range ||
    t.actionFingerprint!==pendingActionFingerprint(a) || t.prefixes.length!==input.index+1 || input.completed<0 || input.completed>input.index)throw new Error(pendingTargetMissing);
  if(!input.authorized.includes(t.sheet) || t.sheetId!==input.sheetId)throw new Error(`目标「${t.sheet}!${t.range}」身份或授权已变化，剩余步骤已停止。`);
  const expected=t.prefixes[input.completed];
  if(!expected)throw new Error(`目标「${t.sheet}!${t.range}」存在无法区分的重叠动作，已保留现场，剩余步骤已停止。`);
  assertPendingFingerprint(t.sheet,t.range,expected,pendingTargetFingerprint(input.projection));
}
