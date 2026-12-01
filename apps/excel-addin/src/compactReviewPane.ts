import { ComparisonMountError, type CompactPane } from './hooks/useCompactComparison';
import type { ExcelNativeComparison } from './excelNativeComparison';
import type { NativeReviewStripSession } from './contracts';
import { API_BASE_URL } from './api';
import capabilities from '../../../config/capabilities.json';
import { localWindowsPath, selectLocalExcelCopySheet } from './excelWindowLayout';
import { ExcelReviewLayoutError } from './excelReviewLayoutFailure';
import { reviewViewport } from './reviewViewport';
import { runNativeReviewStrip } from './nativeReviewStrip';

const hash = async (value: string) => Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(value))), b => b.toString(16).padStart(2, '0')).join('');
const discoveryMissing = 'STRIP_ADDIN_NOT_DISCOVERED';
const safeStripCodes = new Set([
  discoveryMissing, 'STRIP_PAIR_AMBIGUOUS', 'STRIP_OWNER_CHANGED', 'STRIP_DOCUMENT_UNAVAILABLE',
  'STRIP_DISCOVERY_FAILED', 'STRIP_DISCOVERY_REFRESH_FAILED', 'STRIP_NOT_CONNECTED',
  'STRIP_CONNECTION_FAILED', 'STRIP_COMPONENT_UNAVAILABLE', 'STRIP_VERSION_MISMATCH',
  'STRIP_FACTORY_UNAVAILABLE', 'STRIP_BUSY', 'STRIP_NOT_READY', 'STRIP_SESSION_MISMATCH',
  'STRIP_INVALID_RESPONSE', 'STRIP_UNAVAILABLE',
  // 组件 `VerifyPair` 的窗口摆放结论：排列本身没成立，不是加载项缺失。
  'STRIP_PAIR_NOT_LEFT_RIGHT', 'STRIP_FRAME_UNAVAILABLE',
  // 条在 XLDESK 里放不下退出按钮（通常是聊天窗格还停靠在同一窗口）。
  'STRIP_BUTTON_CLIPPED',
  // 条上要切的那张表已经不在本租约的对比清单里。
  'STRIP_SHEET_SCOPE_CHANGED',
  // 组件版本旧（缺 `ConfigureSheets`）：说得出的处置是"升级组件"，不是"窗口没排好"。
  'STRIP_COMPONENT_OUTDATED'
]);
const windowShapeReasons: Record<string, string> = {
  STRIP_PAIR_NOT_LEFT_RIGHT: '原表和对比副本的两个窗口没有真正左右并排，请左右并排（不要最大化或上下排列）后重试。',
  STRIP_FRAME_UNAVAILABLE: '读不到原表或对比副本窗口的可见边框，无法确认左右并排，请恢复窗口后重试。',
  STRIP_BUTTON_CLIPPED: '桌面窗口太窄，原生对比栏放不下退出按钮，请把 Excel 窗口拉宽后重试。',
  STRIP_SHEET_SCOPE_CHANGED: '条上要切的工作表已经不在本次对比范围里，请退出双视图后重新选择。'
};
/**
 * 组件版本过旧。这句话必须能照着做 —— 否则用户只会看到「通信失败」，
 * 而真相是本机装的是没有表导航的旧组件（升级步骤见 docs/DEVELOPMENT.md）。
 */
const componentReasons: Record<string, string> = {
  STRIP_COMPONENT_OUTDATED: '本机对比栏组件版本过旧，不支持在条上切换工作表。请升级对比栏组件后重开 Excel。'
};
const actionStage = {open: '打开原生对比栏', state: '读取原生对比栏状态', configure: '切换对比工作表', close: '关闭原生对比栏'};

class NativeReviewStripRequestError extends ComparisonMountError {
  constructor(readonly code: string, action: keyof typeof actionStage) {
    const reason = windowShapeReasons[code] ?? componentReasons[code]
      ?? (['STRIP_PAIR_AMBIGUOUS', 'STRIP_OWNER_CHANGED', 'STRIP_DOCUMENT_UNAVAILABLE'].includes(code)
      ? '无法核实原工作簿和对比副本的窗口身份。'
      : code === 'STRIP_NOT_READY' ? '原生对比栏尚未就绪。'
      : code.startsWith('HTTP_') || code === 'STRIP_TRANSPORT_UNAVAILABLE' || code === 'STRIP_LOCAL_SERVICE_REQUIRED'
        ? '无法与本机对比栏服务完成通信。' : 'Excel 未能载入本机原生对比栏。');
    super(reason, actionStage[action] + '，' + code);
  }
}

export function canMountOfficeReviewStrip(copy: ExcelNativeComparison | undefined): boolean {
  return copy?.windowLayout === 'arranged' && !copy.suspended &&
    (copy.synchronousScrolling === 'enabled' || copy.synchronousScrolling === 'unavailable');
}

async function request(action: keyof typeof actionStage, body: unknown): Promise<NativeReviewStripSession> {
  const endpoint = new URL(API_BASE_URL);
  if (!['localhost', '127.0.0.1', '[::1]'].includes(endpoint.hostname) || !['http:', 'https:'].includes(endpoint.protocol))
    throw new NativeReviewStripRequestError('STRIP_LOCAL_SERVICE_REQUIRED', action);
  let response: Response;
  try {
    response = await fetch(API_BASE_URL + '/api/office/review-strip/' + action, {
      method: 'POST', headers: {'Content-Type': 'application/json'}, body: JSON.stringify(body), redirect: 'error',
      signal: AbortSignal.timeout(capabilities.excelWindowLayout.requestTimeoutMs)
    });
  } catch {
    throw new NativeReviewStripRequestError('STRIP_TRANSPORT_UNAVAILABLE', action);
  }
  if (!response.ok) {
    const failure = response.status === 409 ? await response.json().catch(() => null) : null;
    const code = failure?.detail?.code;
    throw new NativeReviewStripRequestError(safeStripCodes.has(code) ? code : 'HTTP_' + response.status, action);
  }
  const value: NativeReviewStripSession | null = await response.json().catch(() => null);
  if (!value || value.protocolVersion !== 1 || !/^[0-9a-f-]{36}$/.test(value.session) ||
      !['ready', 'exit_requested', 'closed', 'expired', 'unavailable'].includes(value.state) ||
      (action !== 'open' && value.session !== (body as {session: string}).session))
    throw new NativeReviewStripRequestError('STRIP_INVALID_RESPONSE', action);
  return value;
}

export const compactOfficeReviewPane: CompactPane<ExcelNativeComparison> = async (exit, copy, fallback, ownsComparison = () => true, navigation) => {
  if (!copy || typeof Office === 'undefined' || !Office.addin?.hide || !Office.addin.showAsTaskpane)
    throw new ComparisonMountError('当前 Excel 无法切换聊天窗格。', '检查窗格接口，STRIP_PANE_API_UNAVAILABLE');
  // 多表任务：条上要显示「表名 + 第几张/共几张」，还能前后切。
  const sheets = (navigation?.sheets ?? []).filter(name => typeof name === 'string' && name.length > 0 && name.length <= 31);
  // 面板第一次挂条时还不知道「当前对比表」，传下来的可能是空串；`??` 不挡空串，
  // 而空串一旦进了请求体，后端就以「当前对比表不在清单里」把整个 /open 拒掉（422）。
  // 屏幕上此刻真正在看的是原表那张，所以先认它；它不在清单里再退到第一张 —— 但始终是清单内的一个值。
  const preferred = navigation?.selected || copy.original.name;
  const navigate = sheets.length > 1
    ? {sheets, selected: sheets.includes(preferred) ? preferred : sheets[0]}
    : undefined;
  const verifyViewport = (paneWidthCssPx = 0) => {
    const viewport = reviewViewport(copy.original.focusAddress ?? copy.original.address.split(':')[0]);
    const width = paneWidthCssPx > 0 && paneWidthCssPx <= capabilities.reviewPaneSizing.maxHostWidthCssPx ? paneWidthCssPx : 0;
    return selectLocalExcelCopySheet(copy.workbookIdentity, copy.original.name, copy.copySheetName,
      width > 0 ? {...viewport, occupiedPaneWidthCssPx: width} : viewport);
  };
  const viewportFailure = (reason: unknown, afterMissingComponent: boolean) => {
    const failure = reason instanceof ExcelReviewLayoutError ? reason.failure : null;
    const diagnostic = failure?.diagnostic;
    const details = [failure?.code ?? 'LAYOUT_VIEWPORT_UNVERIFIED', diagnostic?.stage, diagnostic?.requestId]
      .filter(Boolean).join('，');
    const reasonText = afterMissingComponent
      ? 'Excel 未加载原生对比栏，两侧目标格也未能同时核实可见。'
      : '收起聊天窗格后，无法核实两侧目标区域。';
    const failedStage = afterMissingComponent
      ? '打开原生对比栏，' + discoveryMissing + '；保留窗格时复核双侧视野'
      : '收起聊天后复核双侧视野';
    return new ComparisonMountError(reasonText, failedStage + '，' + details);
  };
  let openRequest;
  try {
    openRequest = {workbookPathHash: await hash(localWindowsPath(copy.workbookIdentity)),
      worksheetNameHash: await hash(copy.original.name), copySheetName: copy.copySheetName, copyIdentityVersion: 2,
      sheets: navigate?.sheets ?? [], selected: navigate?.selected ?? ''};
  } catch {
    throw new ComparisonMountError('无法核实原工作簿和对比副本的身份。', '构造本机窗口请求，STRIP_REQUEST_IDENTITY_UNAVAILABLE');
  }
  let opened: NativeReviewStripSession;
  // 原表窗口里停靠着聊天窗格时，原生条所在容器（XLDESK）的宽度是「窗口宽 − 窗格宽」。
  // 实测：窗口 720 逻辑像素、窗格约 607 逻辑像素 ⇒ 容器只剩约 113，条放不下退出按钮，
  // 组件报 STRIP_BUTTON_CLIPPED。而挂条成功之后窗格本来立刻就要收起 —— 停靠只是途中一站。
  // 所以先收起再挂，而且**只挂一次**：组件的 OpenCore 第一次就已经 DeletePanes 过，
  // 第二次进来报的往往不再是那个明确的宽度码（实测退化成无从归类的失败）。
  let paneHidden = false;
  // 收起之前量窗格自己的宽度：「未发现加载项」那条回退视图要的是停靠时的占用宽度，
  // 收起之后 window.innerWidth 已经不是它了。
  const paneWidthCssPx = typeof window !== 'undefined' ? Math.round(window.innerWidth) : 0;
  const hidePane = async () => {
    try { await Office.addin.hide(); }
    catch { throw new ComparisonMountError('Excel 未能收起聊天窗格。', '收起聊天窗格，STRIP_PANE_HIDE_FAILED'); }
    paneHidden = true;
  };
  const showPane = async () => {
    if (!paneHidden) return;
    paneHidden = false;
    await Office.addin.showAsTaskpane().catch(() => undefined);
  };
  try {
    await hidePane();
    opened = await request('open', openRequest);
  } catch (reason) {
    // 原因要留在面板里讲：先把窗格放回去，再决定是到此为止还是继续核对视野。
    await showPane();
    if (!(reason instanceof NativeReviewStripRequestError) || reason.code !== discoveryMissing ||
        copy.windowLayout !== 'arranged' || !ownsComparison()) throw reason;
    try { await verifyViewport(paneWidthCssPx); }
    catch (failure) { throw viewportFailure(failure, true); }
    return {panelExit: '当前 Excel 未加载原生对比栏。两侧已定位，可以从本面板退出。'};
  }
  const session = {session: opened.session};
  let firstStateCheck = true;
  /**
   * 用户在条上点了另一张表：先走完整那条已验证的切表（重算并复核两侧视口），
   * 成功之后再把回执交给条。失败就让它照原来的方式落成「连接中断」——
   * **不先改条上的显示**：条说切了、实际没切，比报错更难查。
   */
  const switchSheet = async (sheet: string) => {
    if (!navigate || !navigation?.switchSheet) return;
    await navigation.switchSheet(sheet);
    await request('configure', {session: session.session, sheets: navigate.sheets, selected: sheet});
    navigate.selected = sheet;
  };
  // 谁收起谁负责放回：读状态就失败时，`runNativeReviewStrip` 还没来得及记下"我收的窗格"
  // （它自己的 hidden 标志在 read 之后才置位），所以这一层必须补上，否则窗格会一直藏着。
  try {
    return await runNativeReviewStrip({
      read: async () => {
        if (firstStateCheck && opened.state !== 'ready')
          throw new NativeReviewStripRequestError('STRIP_NOT_READY', 'open');
        const result = await request('state', session);
        if (firstStateCheck && result.state !== 'ready')
          throw new NativeReviewStripRequestError('STRIP_NOT_READY', 'state');
        firstStateCheck = false;
        if (result.requestedSheet) await switchSheet(result.requestedSheet);
        return result.state;
      },
      close: async () => { await request('close', session); },
      hide: async () => { if (!paneHidden) await hidePane(); },
      show: async () => { paneHidden = false; await Office.addin.showAsTaskpane(); },
      verifyViewport: async () => {
        try { await verifyViewport(); }
        catch (reason) { throw viewportFailure(reason, false); }
      }
    }, exit, fallback);
  } catch (reason) {
    await showPane();
    throw reason;
  }
};
