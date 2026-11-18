import {afterEach,expect,it,vi} from 'vitest';
import {selectExcelReviewCopySheet,setExcelReviewCopyViewing} from './api';
import {ExcelReviewLayoutError,reviewLayoutFailure} from './excelReviewLayoutFailure';

const diagnostic = {requestId:'12345678-1234-1234-1234-123456789abc',stage:'viewport-readback' as const,
  exceptionType:'com_error',errorCode:5,hresult:-2147418111};
const request = {workbookPathHash:'a'.repeat(64),worksheetNameHash:'b'.repeat(64),copySheetName:'EB_'+'a'.repeat(20),
  viewport:{focusRow:40,focusColumn:13,topRow:37,leftColumn:11}};
afterEach(() => vi.unstubAllGlobals());

it.each(['already_parked','kept_current_placement'])('accepts %s and rejects an unknown restoration result', async restoration => {
  const receipt = {status:'suspended',copyRetained:true,restoration};
  const fetch = vi.fn()
    .mockResolvedValueOnce(new Response(JSON.stringify(receipt)))
    .mockResolvedValueOnce(new Response(JSON.stringify({...receipt,restoration:'unchecked'})));
  vi.stubGlobal('fetch',fetch);
  expect(await setExcelReviewCopyViewing(request,false)).toEqual(receipt);
  await expect(setExcelReviewCopyViewing(request,false)).rejects.toThrow('未能核实');
});

it('surfaces a rejected suspend without marking the retained copy parked or resending', async () => {
  const reason = {...diagnostic, stage:'suspend-link-check'};
  const fetch = vi.fn(async () => new Response(JSON.stringify({detail:{
    code:'LAYOUT_COMPARISON_AMBIGUOUS', diagnostic:reason}}), {status:409}));
  vi.stubGlobal('fetch',fetch);
  const error = await setExcelReviewCopyViewing(request,false).catch(e => e);
  expect(error.failure).toEqual({code:'LAYOUT_COMPARISON_AMBIGUOUS',diagnostic:reason});
  expect(error.message).toContain('退出窗口状态未核实');
  expect(fetch).toHaveBeenCalledOnce();
});

it.each(['LAYOUT_VIEWPORT_TARGET_MISSING','LAYOUT_VIEWPORT_TARGET_DUPLICATE',
  'LAYOUT_VIEWPORT_TOPOLOGY_CHANGED','LAYOUT_VIEWPORT_SYNC_UNVERIFIED','LAYOUT_WINDOW_CHANGED'])(
  'preserves distinct topology refusal %s without host metadata',code => {
    expect(reviewLayoutFailure({detail:{code,diagnostic:{...diagnostic,stage:'viewport-topology'}}}))
      .toEqual({code,diagnostic:{...diagnostic,stage:'viewport-topology'}});
  });

it('propagates one select-sheet refusal with safe stage and correlation, without retry',async () => {
  const fetch = vi.fn(async () => new Response(JSON.stringify({detail:{code:'LAYOUT_VIEWPORT_UNVERIFIED',
    message:'PRIVATE E:/customer.xlsx',diagnostic:{...diagnostic,stack:'PRIVATE'}}}),{status:409}));
  vi.stubGlobal('fetch',fetch);
  const error = await selectExcelReviewCopySheet(request).catch(e => e);
  expect(error).toBeInstanceOf(ExcelReviewLayoutError);
  expect(error.failure).toEqual({code:'LAYOUT_VIEWPORT_UNVERIFIED',diagnostic});
  expect(error.message).toContain(diagnostic.requestId);
  expect(error.message).toContain('viewport-readback');
  expect(JSON.stringify(error)+error.message).not.toContain('PRIVATE');
  expect(fetch).toHaveBeenCalledOnce();
});

it.each([
  null,{detail:{code:'PRIVATE',diagnostic}},
  {detail:{code:'LAYOUT_COPY_CHANGED',diagnostic:{...diagnostic,stage:'PRIVATE'}}},
  {detail:{code:'LAYOUT_COPY_CHANGED',diagnostic:{...diagnostic,hresult:true}}},
  {detail:{code:'LAYOUT_COPY_CHANGED',diagnostic:{...diagnostic,errorCode:4294967296}}},
])('discards unsafe metadata',value => {
  const safe = reviewLayoutFailure(value);
  expect(JSON.stringify(safe)).not.toContain('PRIVATE');
  if (value && 'detail' in value && value.detail.code === 'LAYOUT_COPY_CHANGED') expect(safe.diagnostic).toBeNull();
});

it('does not invent evidence for a legacy response',() => {
  expect(reviewLayoutFailure({detail:{code:'LAYOUT_SELECT_UNAVAILABLE'}}))
    .toEqual({code:'LAYOUT_SELECT_UNAVAILABLE',diagnostic:null});
});
