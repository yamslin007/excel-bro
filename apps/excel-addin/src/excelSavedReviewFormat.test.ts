import {afterEach,expect,it,vi} from 'vitest';
import {getExcelSavedReviewFormat} from './api';
import {ExcelSavedFormatError,savedFormatFailure} from './excelSavedFormatFailure';
const request={workbookPathHash:'a'.repeat(64),worksheetNameHash:'b'.repeat(64),startRow:1,startColumn:1,rowCount:1,columnCount:1};
const valid=()=>({version:1,rows:[{height:17.65,customHeight:false,hidden:false}],fills:[[{pattern:'None'}]]});
afterEach(()=>vi.unstubAllGlobals());
it('projects coordinate metadata only and validates automatic-row and fill witnesses',async()=>{
  const fetch=vi.fn(async(_url:RequestInfo | URL,_init?:RequestInit)=>new Response(JSON.stringify(valid()),{status:200}));vi.stubGlobal('fetch',fetch);
  expect(await getExcelSavedReviewFormat({...request,path:'PRIVATE',values:[['PRIVATE']]} as typeof request)).toEqual(valid());
  expect(JSON.parse(fetch.mock.calls[0][1]!.body as string)).toEqual(request);
});
it.each([
  {version:1,rows:[],fills:[[{pattern:'None'}]]},
  {...valid(),rows:[{height:17.65,customHeight:'false',hidden:false}]},
  {...valid(),fills:[[{pattern:'UNKNOWN'}]]},
  {...valid(),path:'PRIVATE'},
])('rejects incomplete or unrecognized format receipts',async value=>{
  vi.stubGlobal('fetch',vi.fn(async()=>new Response(JSON.stringify(value),{status:200})));
  await expect(getExcelSavedReviewFormat(request)).rejects.toThrow('证据不完整');
});

const diagnostic={requestId:'12345678-1234-1234-1234-123456789abc',stage:'saved-state-before' as const,
  exceptionType:'com_error',errorCode:null,hresult:-2147418111};
it('keeps safe 409 code and correlation without exposing raw COM/path messages or retrying',async()=>{
  const fetch=vi.fn(async()=>new Response(JSON.stringify({detail:{code:'FORMAT_SOURCE_NOT_SAVED',
    message:'PRIVATE E:/customer.xlsx',diagnostic:{...diagnostic,stack:'PRIVATE'}}}),{status:409}));
  vi.stubGlobal('fetch',fetch);
  const failure=await getExcelSavedReviewFormat(request).catch(e=>e);
  expect(failure).toBeInstanceOf(ExcelSavedFormatError);
  expect(failure.failure).toEqual({code:'FORMAT_SOURCE_NOT_SAVED',diagnostic});
  expect(failure.message).toContain(diagnostic.requestId);
  expect(JSON.stringify(failure)+failure.message).not.toContain('PRIVATE');
  expect(fetch).toHaveBeenCalledOnce();
});
it.each([null,{detail:{code:'PRIVATE',diagnostic}},{detail:{code:'FORMAT_SOURCE_CHANGED',diagnostic:{...diagnostic,requestId:'PRIVATE'}}}])
  ('rejects untrusted diagnostic fields',value=>{
    const safe=savedFormatFailure(value);
    expect(JSON.stringify(safe)).not.toContain('PRIVATE');
  });
it('retains a legacy 409 code without inventing the missing diagnostic',()=>{
  expect(savedFormatFailure({detail:{code:'FORMAT_WORKBOOK_AMBIGUOUS'}}))
    .toEqual({code:'FORMAT_WORKBOOK_AMBIGUOUS',diagnostic:null});
});
