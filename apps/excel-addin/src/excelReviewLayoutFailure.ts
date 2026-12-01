import type {ExcelReviewLayoutDiagnostic, ExcelReviewLayoutFailure} from './contracts';

const codes = new Set(['LAYOUT_SELECT_UNAVAILABLE','LAYOUT_UNAVAILABLE','LAYOUT_WINDOWS_ONLY',
  'LAYOUT_DEPENDENCY_MISSING','LAYOUT_WINDOW_CHANGED','LAYOUT_COPY_CHANGED','LAYOUT_COPY_AMBIGUOUS',
  'LAYOUT_COMPARISON_AMBIGUOUS','LAYOUT_DOCUMENT_UNAVAILABLE','LAYOUT_VIEWPORT_UNAVAILABLE',
  'LAYOUT_VIEWPORT_UNVERIFIED','LAYOUT_VIEWPORT_SPLIT_UNSUPPORTED',
  'LAYOUT_VIEWPORT_TARGET_MISSING','LAYOUT_VIEWPORT_TARGET_DUPLICATE',
  'LAYOUT_VIEWPORT_TOPOLOGY_CHANGED','LAYOUT_VIEWPORT_SYNC_UNVERIFIED','LAYOUT_SUSPEND_UNAVAILABLE',
  'LAYOUT_DPI_UNAVAILABLE','LAYOUT_POSITION_UNVERIFIED','LAYOUT_POSITION_FAILED','LAYOUT_ORIGINAL_PLACEMENT_MISSING']);
const stages = new Set(['native-initialize','owner-selection','owner-recheck','sheet-selection',
  'copy-document-binding','original-document-binding','sheet-activation','original-activation',
  'selected-sheet-recheck','viewport-binding','viewport-identity','viewport-topology',
  'viewport-sync-disable','viewport-selection','viewport-zoom','viewport-scroll',
  'viewport-sync-restore','viewport-readback','viewport-rebalance','viewport-final-recheck','unknown',
  'suspend-document-binding','suspend-link-check','suspend-break','suspend-window-restore']);
const record = (v:unknown):v is Record<string,unknown> => !!v && typeof v === 'object' && !Array.isArray(v);
const number = (v:unknown):v is number|null => v === null || typeof v === 'number' &&
  Number.isInteger(v) && v >= -2147483648 && v <= 4294967295;

/** Project only bounded machine metadata. Never reflect server messages or host data. */
export function reviewLayoutFailure(value:unknown, fallback = 'LAYOUT_SELECT_UNAVAILABLE'):ExcelReviewLayoutFailure {
  const detail = record(value) && record(value.detail) ? value.detail : {};
  const code = typeof detail.code === 'string' && codes.has(detail.code) ? detail.code : fallback;
  const d = detail.diagnostic;
  const valid = record(d) && typeof d.requestId === 'string' && /^[a-f0-9-]{36}$/.test(d.requestId) &&
    typeof d.stage === 'string' && stages.has(d.stage) && typeof d.exceptionType === 'string' &&
    /^[A-Za-z_][A-Za-z0-9_]{0,63}$/.test(d.exceptionType) && number(d.errorCode) && number(d.hresult);
  const diagnostic = valid ? {requestId:d.requestId,stage:d.stage,exceptionType:d.exceptionType,
    errorCode:d.errorCode,hresult:d.hresult} as ExcelReviewLayoutDiagnostic : null;
  return {code,diagnostic};
}

export class ExcelReviewLayoutError extends Error {
  constructor(readonly failure:ExcelReviewLayoutFailure, action: 'select-sheet'|'suspend' = 'select-sheet') {
    const d = failure.diagnostic;
    super(`${action === 'suspend' ? '退出窗口状态未核实' : '子表或视野未核实'}（${failure.code}${d ? `；阶段 ${d.stage}；诊断 ${d.requestId}` : ''}）；副本已保留`);
    if (action === 'suspend' && failure.code === 'LAYOUT_ORIGINAL_PLACEMENT_MISSING') {
      this.message += '。缺少进入对比前的原窗位置记录，当前窗口状态也无法核实。';
    }
    this.name = 'ExcelReviewLayoutError';
  }
}
