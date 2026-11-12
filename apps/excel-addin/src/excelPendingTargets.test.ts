import {beforeEach,afterEach,expect,it,vi} from 'vitest';
import {executePlan,PlanExecutionError,captureWorkbookSourceFingerprint,reconcileOfficeRangeAction,undoExecution,assertOfficePendingTargets} from './excel';
import {createOfficeTestHost,installOfficeTestHost,type TestOfficeHost} from './officeTestHost';
import type {AnalysisPlan,ExecutionUndoSnapshot} from './contracts';
import {stampLiteralPlanOrigin} from '@excel-bro/core/literalPlanOrigin';

let host:TestOfficeHost;
let setters:unknown[];
const operationId='pending-target-execution';
beforeEach(()=>{host=createOfficeTestHost({url:'https://example.test/m3.xlsx',sheets:[{name:'Source',values:[[2]]},{name:'Target',values:[['before'],['before'],['before']]}]});installOfficeTestHost(host);
  setters=[];host.transformWrites(()=>true,(matrix,event)=>{setters.push({...event,matrix:matrix.map(row=>[...row])});return matrix;});});
afterEach(ctx=>console.info('M3_SETTER_EVIDENCE '+JSON.stringify({case:ctx.task.name,scope:'Office.js substitute only; not native; user edits excluded',contentSetters:setters,remainingActionCalls:host.originalWrites()})));
async function interrupted(kind:'formulas'|'values'|'format'|'overlap'='formulas') {
  let plan:AnalysisPlan={id:'pending-plan',title:'test',summary:'test',assumptions:[],warnings:[],sourceDependencySheets:['Source'],
    sourceDependencyFingerprint:await captureWorkbookSourceFingerprint(['Source']),actions:[0,1,2].map(i=>kind==='format'?{type:'setNumberFormat',sheet:'Target',range:`A${i+1}`,formatCode:'0.000'}:
      kind==='values'?{type:'writeValues',sheet:'Target',range:`A${i+1}`,values:[[i+1]]}:
      {type:'writeFormulas',sheet:'Target',range:kind==='overlap'?'A1':`A${i+1}`,formulas:[[`=Source!A1*${i+1}`]]})};
  if(kind==='values')plan=stampLiteralPlanOrigin(plan,'literal_range_edit');
  let checkpoint:ExecutionUndoSnapshot|undefined;
  try {await executePlan(plan,{authorizedSheetNames:['Source','Target'],operationId,recovery:{startActionIndex:0,onBeforeAction:async()=>{},onActionCompleted:async({actionIndex})=>{if(actionIndex===1)throw new Error('lost receipt');}}});}
  catch(e){expect(e).toBeInstanceOf(PlanExecutionError);checkpoint=(e as PlanExecutionError).undoSnapshot!;}
  expect(checkpoint).toBeTruthy();host.resetWrites();return {plan,checkpoint:checkpoint!};
}
it('M3: reconciles action2 independently, refuses edited unstarted action3 before any setter',async()=>{
  const {plan,checkpoint}=await interrupted();host.setCell('Target','A3',999);
  const check=await reconcileOfficeRangeAction({plan,operationId,workbookIdentity:checkpoint.workbookIdentity!,actionIndex:1,before:checkpoint.ranges[1],previous:checkpoint,authorizedSheetNames:['Source','Target']});
  expect(check.outcome).toBe('applied');expect(host.originalWrites()).toEqual([]);
  await expect(executePlan(plan,{operationId,authorizedSheetNames:['Source','Target'],recovery:{isResume:true,startActionIndex:2,undoSnapshot:check.checkpoint!,onBeforeAction:async()=>{},onActionCompleted:async()=>{}}})).rejects.toThrow(/Target!A3.*已被修改/);
  expect(host.originalWrites()).toEqual([]);expect(host.cell('Target','A3')).toBe(999);
});
it.each(['after-check','after-claim'] as const)('refuses edits %s with zero suffix setters',async stage=>{
  const {plan,checkpoint}=await interrupted();
  await assertOfficePendingTargets(plan,operationId,['Source','Target'],2,checkpoint);
  if(stage==='after-check')host.setCell('Target','A3',999);
  const onBeforeAction=vi.fn(async()=>{if(stage==='after-claim')host.setCell('Target','A3',999);});
  await expect(executePlan(plan,{operationId,authorizedSheetNames:['Source','Target'],recovery:{isResume:true,startActionIndex:2,undoSnapshot:checkpoint,onBeforeAction,onActionCompleted:async()=>{}}})).rejects.toThrow(/Target!A3.*已被修改/);
  expect(onBeforeAction).toHaveBeenCalledTimes(stage==='after-claim'?1:0);
  expect(host.originalWrites()).toEqual([]);expect(host.cell('Target','A3')).toBe(999);
});
it('unchanged target writes only third once; stale duplicate cannot replay; full undo restores all',async()=>{
  const {plan,checkpoint}=await interrupted();
  const options={operationId,authorizedSheetNames:['Source','Target'],recovery:{isResume:true,startActionIndex:2,undoSnapshot:checkpoint,onBeforeAction:async()=>{},onActionCompleted:async()=>{}}};
  const result=await executePlan(plan,options);
  expect(host.originalWrites().map(w=>({target:w.sheet+'!'+w.address,kind:w.kind,formula:host.cell(w.sheet,w.address)}))).toEqual([{target:'Target!A3',kind:'formulas',formula:'=Source!A1*3'}]);
  await expect(executePlan(plan,options)).rejects.toThrow('已被修改');expect(host.originalWrites()).toHaveLength(1);
  await undoExecution(result.undoSnapshot!);expect([1,2,3].map(i=>host.cell('Target',`A${i}`))).toEqual(['before','before','before']);
});
it('M2 edited in-flight target stays unknown and zero reads are promoted to writes',async()=>{
  const {plan,checkpoint}=await interrupted();host.setCell('Target','A2',999);
  const result=await reconcileOfficeRangeAction({plan,operationId,workbookIdentity:checkpoint.workbookIdentity!,actionIndex:1,before:checkpoint.ranges[1],previous:checkpoint,authorizedSheetNames:['Source','Target']});
  expect(result.outcome).toBe('unknown');expect(host.originalWrites()).toEqual([]);
});
it('old checkpoint without original baseline cannot capture current values as history',async()=>{
  const {plan,checkpoint}=await interrupted();delete checkpoint.pendingTargetEvidence;
  await expect(executePlan(plan,{operationId,authorizedSheetNames:['Source','Target'],recovery:{isResume:true,startActionIndex:2,undoSnapshot:checkpoint,onBeforeAction:async()=>{},onActionCompleted:async()=>{}}})).rejects.toThrow('旧任务缺少待写目标');
  expect(host.originalWrites()).toEqual([]);
});
it('authorization withdrawal keeps suffix untouched',async()=>{
  const {plan,checkpoint}=await interrupted();
  await expect(executePlan(plan,{operationId,authorizedSheetNames:['Source'],recovery:{isResume:true,startActionIndex:2,undoSnapshot:checkpoint,onBeforeAction:async()=>{},onActionCompleted:async()=>{}}})).rejects.toThrow('授权');
  expect(host.originalWrites()).toEqual([]);
});
it.each(['values','format'] as const)('ordinary %s also protects unstarted target content',async kind=>{
  const {plan,checkpoint}=await interrupted(kind);host.setCell('Target','A3',999);
  await expect(executePlan(plan,{operationId,authorizedSheetNames:['Source','Target'],recovery:{isResume:true,startActionIndex:2,undoSnapshot:checkpoint,onBeforeAction:async()=>{},onActionCompleted:async()=>{}}})).rejects.toThrow(/Target!A3.*已被修改/);
  expect(host.originalWrites()).toEqual([]);expect(host.cell('Target','A3')).toBe(999);
});
it('number-format baseline also refuses changed format when contents are untouched',async()=>{
  const {plan,checkpoint}=await interrupted('format');host.setCellDisplay('Target','A3',{format:'0.00%'});
  await expect(executePlan(plan,{operationId,authorizedSheetNames:['Source','Target'],recovery:{isResume:true,startActionIndex:2,undoSnapshot:checkpoint,onBeforeAction:async()=>{},onActionCompleted:async()=>{}}})).rejects.toThrow('已被修改');
  expect(host.originalWrites()).toEqual([]);
});
it.each([false,true])('overlap respects verified own prefix and refuses external edits=%s',async edit=>{
  const {plan,checkpoint}=await interrupted('overlap');if(edit)host.setCell('Target','A1',999);
  const run=executePlan(plan,{operationId,authorizedSheetNames:['Source','Target'],recovery:{isResume:true,startActionIndex:2,undoSnapshot:checkpoint,onBeforeAction:async()=>{},onActionCompleted:async()=>{}}});
  if(edit){await expect(run).rejects.toThrow('已被修改');expect(host.originalWrites()).toEqual([]);}
  else {await run;expect(host.originalWrites().map(w=>w.address)).toEqual(['A1']);expect(host.cell('Target','A1')).toBe('=Source!A1*3');}
});
it('same-name replacement is refused before the new sheet receives any setter',async()=>{
  const {plan,checkpoint}=await interrupted();
  host.removeSheet('Target');
  await (globalThis as any).Excel.run(async(ctx:any)=>{ctx.workbook.worksheets.add('Target');await ctx.sync();});
  host.resetWrites();
  await expect(executePlan(plan,{operationId,authorizedSheetNames:['Source','Target'],recovery:{isResume:true,startActionIndex:2,undoSnapshot:checkpoint,onBeforeAction:async()=>{},onActionCompleted:async()=>{}}})).rejects.toThrow(/替换|身份/);
  expect(host.originalWrites()).toEqual([]);
});
