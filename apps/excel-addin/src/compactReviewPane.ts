import type { CompactPane } from './hooks/useCompactComparison';
import type { ExcelNativeComparison } from './excelNativeComparison';
import type { NativeReviewStripSession } from './contracts';
import { API_BASE_URL } from './api';
import capabilities from '../../../config/capabilities.json';
import { localWindowsPath, selectLocalExcelCopySheet } from './excelWindowLayout';
import { reviewViewport } from './reviewViewport';
import { runNativeReviewStrip } from './nativeReviewStrip';

const hash = async (value: string) => Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(value))), b => b.toString(16).padStart(2, '0')).join('');
async function request(action: 'open' | 'state' | 'close', body: unknown): Promise<NativeReviewStripSession> {
  const endpoint = new URL(API_BASE_URL);
  if (!['localhost', '127.0.0.1', '[::1]'].includes(endpoint.hostname) || !['http:', 'https:'].includes(endpoint.protocol)) throw new Error('原生对比条仅支持本机服务。');
  const response = await fetch(`${API_BASE_URL}/api/office/review-strip/${action}`, {
    method: 'POST', headers: {'Content-Type': 'application/json'}, body: JSON.stringify(body), redirect: 'error',
    signal: AbortSignal.timeout(capabilities.excelWindowLayout.requestTimeoutMs)
  });
  if (!response.ok) throw new Error('原生对比条未就绪，请核对本机组件安装与窗口归属；审阅面板和副本已保留。');
  const value: NativeReviewStripSession = await response.json();
  if (value.protocolVersion !== 1 || !/^[0-9a-f-]{36}$/.test(value.session) ||
      !['ready', 'exit_requested', 'closed', 'expired', 'unavailable'].includes(value.state) ||
      (action !== 'open' && value.session !== (body as {session: string}).session)) throw new Error('原生对比条版本或会话不符。');
  return value;
}

export const compactOfficeReviewPane: CompactPane<ExcelNativeComparison> = async (exit, copy, fallback) => {
  if (!copy || typeof Office === 'undefined' || !Office.addin?.hide || !Office.addin.showAsTaskpane)
    throw new Error('当前 Excel 不能切换原生对比条与审阅面板。');
  const opened = await request('open', {workbookPathHash: await hash(localWindowsPath(copy.workbookIdentity)),
    worksheetNameHash: await hash(copy.original.name), copySheetName: copy.copySheetName, copyIdentityVersion: 2});
  const session = {session: opened.session};
  return runNativeReviewStrip({
    read: async () => (await request('state', session)).state,
    close: async () => { await request('close', session); },
    hide: async () => { await Office.addin.hide(); },
    show: async () => { await Office.addin.showAsTaskpane(); },
    verifyViewport: async () => { await selectLocalExcelCopySheet(copy.workbookIdentity, copy.original.name, copy.copySheetName,
      reviewViewport(copy.original.focusAddress ?? copy.original.address.split(':')[0])); }
  }, exit, fallback);
};
