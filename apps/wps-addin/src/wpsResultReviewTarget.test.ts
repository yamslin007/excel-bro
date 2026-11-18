import {afterEach,expect,it} from 'vitest';
import {bindWpsReviewTarget,releaseWpsReviewTarget,resolveWpsReviewOriginal,isWpsReviewCopyWorkbook} from './wpsResultReviewTarget';
import type {WpsApplication,WpsWorkbook} from './wpsHost';
afterEach(releaseWpsReviewTarget);
it('routes only the exact three-sheet task copy back to its coexisting original',()=>{
  const names=['a','b','c'];const collection=(items:unknown[])=>({Count:items.length,Item:(i:number)=>items[i-1]});
  const original={Name:'original.xlsx',FullName:'C:/original.xlsx',Path:'C:/',Worksheets:collection(names.map(Name=>({Name})))} as unknown as WpsWorkbook;
  const sheets=names.map(Name=>({Name}));
  const copy={Name:'before',FullName:'before',Path:'',Worksheets:collection(sheets)} as unknown as WpsWorkbook;
  bindWpsReviewTarget({original,originalIdentity:{name:original.Name,fullName:original.FullName!,path:'C:/'},copyIdentity:{name:'before',fullName:'before',path:null},writeSheet:{index:1,name:'a'},copySheets:names.map((name,i)=>({index:i+1,name}))});
  const app={ActiveWorkbook:copy,Workbooks:collection([original,copy])} as unknown as WpsApplication;
  expect(resolveWpsReviewOriginal(app)).toBe(original);
  sheets[2].Name='unrelated';expect(resolveWpsReviewOriginal(app)).toBeNull();sheets[2].Name='c';
  (copy.Worksheets as {Count:number}).Count=4;expect(isWpsReviewCopyWorkbook(copy)).toBe(false);(copy.Worksheets as {Count:number}).Count=3;
  app.Workbooks=collection([copy]) as never;expect(resolveWpsReviewOriginal(app)).toBeNull();
});
