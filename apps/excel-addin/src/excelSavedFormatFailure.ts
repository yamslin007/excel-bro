import type {ExcelSavedReviewFormatDiagnostic,ExcelSavedReviewFormatFailure} from './contracts';

const codes = new Set(['FORMAT_UNAVAILABLE','FORMAT_DOCUMENT_UNAVAILABLE','FORMAT_SOURCE_NOT_SAVED',
  'FORMAT_WORKBOOK_CHANGED','FORMAT_WORKBOOK_AMBIGUOUS','FORMAT_SHEET_AMBIGUOUS','FORMAT_SOURCE_CHANGED',
  'LAYOUT_WINDOWS_ONLY','LAYOUT_DEPENDENCY_MISSING']);
const stages = new Set(['native-initialize','owner-selection','owner-recheck','document-binding',
  'saved-state-before','worksheet-binding','saved-file-read','live-range-read','saved-state-after','unknown']);
const record = (v:unknown):v is Record<string,unknown> => !!v && typeof v==='object' && !Array.isArray(v);
const number = (v:unknown):v is number|null => v===null || typeof v==='number' && Number.isInteger(v) && v>=-2147483648 && v<=4294967295;

/** Only allowlisted machine metadata survives. Never reflect server message/path/stack. */
export function savedFormatFailure(value:unknown):ExcelSavedReviewFormatFailure {
  const detail=record(value)&&record(value.detail)?value.detail:{};
  const code=typeof detail.code==='string'&&codes.has(detail.code)?detail.code:'FORMAT_UNAVAILABLE';
  const d=detail.diagnostic;
  const valid=record(d) && typeof d.requestId==='string' && /^[a-f0-9-]{36}$/.test(d.requestId) &&
    typeof d.stage==='string' && stages.has(d.stage) && typeof d.exceptionType==='string' &&
    /^[A-Za-z_][A-Za-z0-9_]{0,63}$/.test(d.exceptionType) && number(d.errorCode) && number(d.hresult);
  const diagnostic=valid?{requestId:d.requestId,stage:d.stage,exceptionType:d.exceptionType,
    errorCode:d.errorCode,hresult:d.hresult} as ExcelSavedReviewFormatDiagnostic:null;
  return {code,diagnostic};
}

export class ExcelSavedFormatError extends Error {
  constructor(readonly failure:ExcelSavedReviewFormatFailure) {
    super(`执行前格式未核实（${failure.code}${failure.diagnostic?`；${failure.diagnostic.stage}；诊断 ${failure.diagnostic.requestId}`:''}）；请在原表审阅。`);
    this.name='ExcelSavedFormatError';
  }
}

export function savedFormatComparisonNotice(failure: ExcelSavedReviewFormatFailure) {
  const diagnostic = failure.diagnostic;
  const comparisonDiagnostic = [failure.code, diagnostic?.stage, diagnostic?.requestId].filter(Boolean).join(' · ');
  const comparisonUnavailable = failure.code === 'FORMAT_SOURCE_NOT_SAVED'
    ? '这次执行没有可用于双视图的执行前记录。请查看原表中的审阅结果。'
    : '未能核实执行前的工作簿格式，本次无法打开双视图。请在原表审阅。';
  return { comparisonUnavailable, comparisonDiagnostic };
}
