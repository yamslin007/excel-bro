import {afterEach,beforeEach,expect,it,vi} from 'vitest';
import {webcrypto} from 'node:crypto';
import {saveReviewBeforeFirstWrite,loadReviewBefore,saveReviewBefore} from './reviewBeforeStore';
import {loadVerifiedExcelBeforeResult} from '../excelNativeComparison';
import {ResultReview} from '@excel-bro/core/resultReview';
const identity='url:e:/review-new.xlsx';
let records:Map<string,unknown>;
const before=()=>({id:'stable-original',name:'Target',address:'A1:B2',values:[['context',0],[null,10]],formulas:[['context',0],[null,10]],numberFormat:[['@','0'],['General','0.00']],properties:[[{},{}],[{},{}]],rowHeights:[21,29],columnWidths:[80,100],formulaCells:[],startRow:1,startColumn:1});
beforeEach(()=>{
 records=new Map();vi.stubGlobal('crypto',webcrypto);
 vi.stubGlobal('Office',{context:{document:{url:'E:/review-new.xlsx'}}});
 vi.stubGlobal('Excel',{run:async(fn:any)=>fn({sync:async()=>{},workbook:{worksheets:{getItemOrNullObject:()=>({id:'stable-original',name:'Target',isNullObject:false,load(){}})}}})});
 vi.stubGlobal('indexedDB',{open(){const req:any={};setTimeout(()=>{req.result={close(){},transaction(){const tx:any={};tx.objectStore=()=>{
   const action=(kind:string,value:any,k:string)=>{const r:any={};setTimeout(()=>{if(kind==='add'&&records.has(k)){tx.onabort?.();return;}if(kind==='add'||kind==='put')records.set(k,structuredClone(value));r.result=kind==='get'?structuredClone(records.get(k)):k;tx.oncomplete?.();},0);return r;};
   return {get:(k:string)=>action('get',null,k),add:(v:any,k:string)=>action('add',v,k),put:(v:any,k:string)=>action('put',v,k)};};return tx;}};req.onsuccess?.();},0);return req;}});
});
afterEach(()=>vi.unstubAllGlobals());
it('commits the real full before-image before a simulated write; reload reads original context and format',async()=>{
 let memory:any=before();expect(await saveReviewBeforeFirstWrite(identity,'op',['Target'],'p',memory)).toBe(true);
 memory.values[1][1]=99;memory.numberFormat[1][1]='General';memory=null;
 const restored:any=await loadVerifiedExcelBeforeResult(identity,'op',{id:'p',actions:[{sheet:'Target'}]} as any,['Target']);
 expect(restored.values).toEqual([['context',0],[null,10]]);expect(restored.numberFormat[1][1]).toBe('0.00');expect(restored.rowHeights).toEqual([21,29]);
});
it('rebuilds review after losing the original controller; comparison reuses the first image and never writes business cells',async()=>{
 let writes=0,actual=10;
 const plan={id:'p',actions:[{sheet:'Target'}]} as any;
 const receipt={executionId:'op',verified:true,undoable:true};
 const show=vi.fn(async(image:any)=>({left:structuredClone(image),right:actual}));
 const operations={isCurrent:()=>true,prepare:async()=>before(),execute:async(image:any)=>{
   expect(await saveReviewBeforeFirstWrite(identity,'op',['Target'],'p',image)).toBe(true);
   expect(records.size).toBe(1);actual=99;writes++;return receipt;
 },mark:async()=>null,clearMarker:async()=>{},showBefore:show,closeBefore:async()=>null,restore:async()=>{actual=10;writes++;},accepted:()=>{}};
 let original:any=new ResultReview();expect(await original.start('task',operations)).toBe(true);original=null;
 const image=await loadVerifiedExcelBeforeResult(identity,'op',plan,['Target']);
 const restored=new ResultReview();expect(await restored.adoptCompleted('restored:op',image,receipt,operations)).toBe(true);
 expect(await restored.compare('restored:op')).toBe(true);expect(writes).toBe(1);
 expect(show.mock.calls[0][0].values[0][0]).toBe('context');expect(show.mock.calls[0][0].values[1][1]).toBe(10);
 expect(show.mock.calls[0][0].numberFormat[1][1]).toBe('0.00');expect(actual).toBe(99);
});
it('never replaces the original with a late snapshot or legacy put',async()=>{
 expect(await saveReviewBeforeFirstWrite(identity,'op',['Target'],'p',before())).toBe(true);
 const late=before();late.values[1][1]=99;
 expect(await saveReviewBeforeFirstWrite(identity,'op',['Target'],'p',late)).toBe(false);
 expect(await saveReviewBefore('office',identity,'op',['Target'],late)).toBe(false);
 expect((await loadReviewBefore<any>('office',identity,'op',['Target'],'p')).values[1][1]).toBe(10);
});
it('rejects missing, partial, wrong plan and corrupted material',async()=>{
 expect(await loadReviewBefore('office',identity,'missing',['Target'],'p')).toBeNull();
 expect(await saveReviewBeforeFirstWrite(identity,'partial',['Target'],'p',{...before(),properties:[]})).toBe(false);
 await saveReviewBeforeFirstWrite(identity,'op',['Target'],'p',before());
 expect(await loadReviewBefore('office',identity,'op',['Target'],'other')).toBeNull();
 (records.values().next().value as any).before.values[1][1]=99;
 expect(await loadReviewBefore('office',identity,'op',['Target'],'p')).toBeNull();
});
it('rejects changed workbook, authorization and same-name replacement without writes',async()=>{
 await saveReviewBeforeFirstWrite(identity,'op',['Target'],'p',before());
 expect(await loadReviewBefore('office','url:E:/other.xlsx','op',['Target'],'p')).toBeNull();
 expect(await loadReviewBefore('office',identity,'op',['Other'],'p')).toBeNull();
 const sync=vi.fn(async()=>{});const setter=vi.fn();
 vi.stubGlobal('Excel',{run:async(fn:any)=>fn({sync,workbook:{worksheets:{getItemOrNullObject:()=>({id:'replacement',name:'Target',isNullObject:false,load(){},set values(v:unknown){setter(v);}})}}})});
 expect(await loadVerifiedExcelBeforeResult(identity,'op',{id:'p',actions:[{sheet:'Target'}]} as any,['Target'])).toBeNull();expect(sync).toHaveBeenCalledTimes(1);expect(setter).not.toHaveBeenCalled();
});
