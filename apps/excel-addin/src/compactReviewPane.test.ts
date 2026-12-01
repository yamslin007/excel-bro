// @vitest-environment jsdom
import {afterEach, beforeEach, expect, it, vi} from 'vitest';
import {compactOfficeReviewPane} from './compactReviewPane';
import type {ExcelNativeComparison} from './excelNativeComparison';
import {ExcelReviewLayoutError, reviewLayoutFailure} from './excelReviewLayoutFailure';

const select = vi.hoisted(() => vi.fn());
vi.mock('./api', () => ({API_BASE_URL: 'http://127.0.0.1:8765'}));
vi.mock('./excelWindowLayout', () => ({
  localWindowsPath: () => 'c:/synthetic.xlsx',
  selectLocalExcelCopySheet: select
}));

const copy = {
  windowLayout: 'arranged', workbookIdentity: 'url:C:/synthetic.xlsx',
  original: {name: 'QA', address: 'A1:A9', focusAddress: 'A9'}, copySheetName: 'EB_1234567890abcdefabcd'
} as ExcelNativeComparison;
const session = '12345678-4321-4321-4321-0123456789ab';
const diagnosis = '12345678-1234-1234-1234-123456789012';
const privateText = 'C:/private/metadata-must-not-reach-UI.xlsx';
const fetchStub = vi.fn<typeof fetch>();
const hide = vi.fn();
const show = vi.fn();
const mount = () => compactOfficeReviewPane(vi.fn(), copy, vi.fn());
const receipt = (state: string) => Response.json({protocolVersion: 1, session, state});
/** 挂条前必先收起窗格；任何失败都必须把它放回去。 */
const expectPaneRestored = () => {
  expect(hide).toHaveBeenCalledOnce();
  expect(show).toHaveBeenCalledOnce();
};
const openCalls = () => fetchStub.mock.calls.filter(([url]) => String(url).endsWith('/open'));
/** 第一次挂条时发出去的请求体（多表任务里 `/open` 只会有一条）。 */
const openBody = () => JSON.parse(String(openCalls()[0]![1]!.body));

function layoutError(code: string) {
  return new ExcelReviewLayoutError(reviewLayoutFailure({detail: {code, message: privateText,
    diagnostic: {requestId: diagnosis, stage: 'viewport-readback', exceptionType: 'WindowLayoutError',
      errorCode: null, hresult: null}}}));
}

beforeEach(() => {
  fetchStub.mockReset();
  select.mockReset().mockResolvedValue({status: 'selected'});
  hide.mockReset().mockResolvedValue(undefined);
  show.mockReset().mockResolvedValue(undefined);
  vi.stubGlobal('fetch', fetchStub);
  vi.stubGlobal('Office', {addin: {hide, showAsTaskpane: show}});
});

afterEach(() => vi.unstubAllGlobals());

it.each([['STRIP_OWNER_CHANGED', 'STRIP_OWNER_CHANGED'], ['STRIP_UNTRUSTED_PRIVATE', 'HTTP_409']])(
  'retains only a safe open failure code for %s and puts the pane back', async (serverCode, shownCode) => {
    fetchStub.mockResolvedValueOnce(Response.json({detail: {code: serverCode, message: privateText}}, {status: 409}));
    const error = await mount().catch(reason => reason);
    expect(error.diagnostic).toBe('打开原生对比栏，' + shownCode);
    expect(error.message).not.toContain(shownCode);
    expect(error.message).not.toContain(privateText);
    expect(select).not.toHaveBeenCalled();
    // 挂条前先收窗格；失败就要把窗格放回来，原因得能留在面板里讲。
    expectPaneRestored();
  }
);

it('retains absence and the independent first viewport failure and puts the pane back', async () => {
  fetchStub.mockResolvedValueOnce(Response.json({detail: {code: 'STRIP_ADDIN_NOT_DISCOVERED'}}, {status: 409}));
  select.mockRejectedValueOnce(layoutError('LAYOUT_VIEWPORT_UNVERIFIED'));
  const error = await mount().catch(reason => reason);
  expect(error.message).toContain('Excel 未加载原生对比栏');
  expect(error.diagnostic).toContain('STRIP_ADDIN_NOT_DISCOVERED');
  expect(error.diagnostic).toContain('保留窗格时复核双侧视野，LAYOUT_VIEWPORT_UNVERIFIED，viewport-readback，' + diagnosis);
  expect(error.message).not.toContain(privateText);
  expectPaneRestored();
});

it('keeps the existing panel exit when the independently verified pair is safe', async () => {
  fetchStub.mockResolvedValueOnce(Response.json({detail: {code: 'STRIP_ADDIN_NOT_DISCOVERED'}}, {status: 409}));
  await expect(mount()).resolves.toEqual({panelExit: expect.stringContaining('两侧已定位')});
  expect(select).toHaveBeenCalledOnce();
  expectPaneRestored();
});

it('names the window arrangement when the component refuses a pair that is not left/right', async () => {
  // 组件的 VerifyPair 说「两窗没有真正左右并排」。这既不是加载项缺失（不能走
  // 「两侧已定位」的退出），也不是「未能载入」，必须把窗口摆放这件事说出来。
  fetchStub.mockResolvedValueOnce(Response.json({detail: {code: 'STRIP_PAIR_NOT_LEFT_RIGHT',
    message: privateText}}, {status: 409}));
  const error = await mount().catch(reason => reason);
  expect(error.diagnostic).toBe('打开原生对比栏，STRIP_PAIR_NOT_LEFT_RIGHT');
  expect(error.message).toContain('没有真正左右并排');
  expect(error.message).not.toContain('未能载入');
  expect(error.message).not.toContain('两侧已定位');
  expect(error.message).not.toContain(privateText);
  expect(select).not.toHaveBeenCalled();
  expectPaneRestored();
});

it('hides the docked pane before mounting, and mounts exactly once', async () => {
  // 原表窗口里停靠着聊天窗格时，XLDESK 只剩「窗口宽 − 窗格宽」，条放不下退出按钮。
  // 窗格在挂条之后本来就要收起，所以先收起再挂 —— 而不是挂失败了再收起重挂：
  // 组件的 OpenCore 第一次就已经 DeletePanes，第二次进来报的往往不是宽度码。
  fetchStub
    .mockResolvedValueOnce(receipt('ready'))
    .mockResolvedValueOnce(receipt('ready'))
    .mockResolvedValueOnce(receipt('closed'));
  const mounted = await mount();
  if (typeof mounted !== 'function') throw new Error('收起窗格后应当成功挂上原生对比栏');
  expect(openCalls()).toHaveLength(1);
  expect(hide.mock.invocationCallOrder[0]).toBeLessThan(fetchStub.mock.invocationCallOrder[0]);
  // 挂条前不许量视野：那时量到的是「窗格还在」的形状。
  expect(select.mock.calls.every(([, , , options]) => !('occupiedPaneWidthCssPx' in (options ?? {})))).toBe(true);
  expect(show).not.toHaveBeenCalled();
  await mounted();
  expect(show).toHaveBeenCalledOnce();
});

it('reports a clipped strip instead of mounting a second time', async () => {
  fetchStub.mockResolvedValueOnce(Response.json({detail: {code: 'STRIP_BUTTON_CLIPPED'}}, {status: 409}));
  const error = await mount().catch(reason => reason);
  expect(error.diagnostic).toBe('打开原生对比栏，STRIP_BUTTON_CLIPPED');
  expect(error.message).toContain('太窄');
  expect(openCalls()).toHaveLength(1);
  expectPaneRestored();
  expect(select).not.toHaveBeenCalled();
});

it('lets the verified native bridge use the measured fallback pane width even on older Excel', async () => {
  vi.stubGlobal('innerWidth', 420);
  fetchStub.mockResolvedValueOnce(Response.json({detail: {code: 'STRIP_ADDIN_NOT_DISCOVERED'}}, {status: 409}));
  await expect(mount()).resolves.toMatchObject({panelExit: expect.stringContaining('两侧已定位')});
  // 宽度要在收起之前量：收起之后 innerWidth 已经不是窗格的占用宽度了。
  expect(select).toHaveBeenCalledExactlyOnceWith(copy.workbookIdentity, copy.original.name, copy.copySheetName,
    expect.objectContaining({focusRow: 9, focusColumn: 1, occupiedPaneWidthCssPx: 420}));
  expectPaneRestored();
});

it('never sends a fallback viewport request if the comparison was replaced', async () => {
  fetchStub.mockResolvedValueOnce(Response.json({detail: {code: 'STRIP_ADDIN_NOT_DISCOVERED'}}, {status: 409}));
  const stale = compactOfficeReviewPane(vi.fn(), copy, vi.fn(), () => false);
  await expect(stale).rejects.toMatchObject({diagnostic: expect.stringContaining('STRIP_ADDIN_NOT_DISCOVERED')});
  expect(select).not.toHaveBeenCalled();
});

it('reports a failed initial native state without leaving the pane hidden', async () => {
  fetchStub.mockResolvedValueOnce(receipt('ready')).mockResolvedValueOnce(receipt('unavailable')).mockResolvedValueOnce(receipt('closed'));
  await expect(mount()).rejects.toMatchObject({message: '原生对比栏尚未就绪。', diagnostic: '读取原生对比栏状态，STRIP_NOT_READY'});
  expectPaneRestored();
  expect(fetchStub.mock.calls[2][0]).toContain('/close');
});

it('keeps the first viewport error while cleaning up a native lease and showing the pane again', async () => {
  fetchStub.mockResolvedValueOnce(receipt('ready')).mockResolvedValueOnce(receipt('ready'))
    .mockRejectedValueOnce(new Error(privateText));
  select.mockRejectedValueOnce(layoutError('LAYOUT_VIEWPORT_TOPOLOGY_CHANGED'));
  const error = await mount().catch(reason => reason);
  expect(error.message).toContain('无法核实两侧目标区域');
  expect(error.diagnostic).toContain('收起聊天后复核双侧视野，LAYOUT_VIEWPORT_TOPOLOGY_CHANGED');
  expect(error.diagnostic).not.toContain(privateText);
  expect(error.message).not.toContain(privateText);
  expect(hide).toHaveBeenCalledOnce();
  expect(show).toHaveBeenCalledOnce();
  expect(select.mock.calls[0][3]).not.toHaveProperty('occupiedPaneWidthCssPx');
});

const sheetSession = (state: string, extra: Record<string, unknown> = {}) =>
  Response.json({protocolVersion: 1, session, state, ...extra});
const navigateStub = vi.fn(async () => true);
const mountWithSheets = (selected = '会员表') => compactOfficeReviewPane(vi.fn(), copy, vi.fn(), () => true, {
  sheets: ['汇总表', '会员表', '订单表'], selected, switchSheet: navigateStub
});

it('tells the reader to upgrade an outdated strip component instead of blaming the connection', async () => {
  // 旧组件缺 ConfigureSheets：属性访问就会抛，服务端必须翻成这个码，
  // 面板也必须说「升级组件」——说成「通信失败」等于把可操作的事藏起来。
  fetchStub.mockResolvedValueOnce(Response.json({detail: {code: 'STRIP_COMPONENT_OUTDATED', message: privateText}}, {status: 409}));
  const error = await mount().catch(reason => reason);
  expect(error.diagnostic).toBe('打开原生对比栏，STRIP_COMPONENT_OUTDATED');
  expect(error.message).toContain('升级');
  expect(error.message).not.toContain('通信');
  expect(error.message).not.toContain(privateText);
  expectPaneRestored();
});

it('sends the comparison sheet list only when the task spans several sheets', async () => {
  // 单表：清单为空 —— 后端就不会去配导航，条上只有退出按钮。
  fetchStub.mockResolvedValueOnce(receipt('ready')).mockResolvedValueOnce(receipt('ready')).mockResolvedValueOnce(receipt('closed'));
  const single = await compactOfficeReviewPane(vi.fn(), copy, vi.fn(), () => true,
    {sheets: ['汇总表'], selected: '汇总表'});
  if (typeof single !== 'function') throw new Error('单表也应当挂上原生条');
  await single();
  expect(openBody()).toMatchObject({sheets: [], selected: ''});
  expect(fetchStub.mock.calls.some(([url]) => String(url).endsWith('/configure'))).toBe(false);

  fetchStub.mockReset();
  fetchStub.mockResolvedValueOnce(receipt('ready')).mockResolvedValueOnce(receipt('ready'))
    .mockResolvedValueOnce(sheetSession('ready')).mockResolvedValueOnce(receipt('closed'));
  const many = await mountWithSheets();
  if (typeof many !== 'function') throw new Error('多表也应当挂上原生条');
  await many();
  expect(openBody()).toMatchObject({
    sheets: ['汇总表', '会员表', '订单表'], selected: '会员表'});
});

it('never sends an empty or out-of-list selected sheet with the sheet list', async () => {
  // 面板第一次挂条时「当前对比表」还没有值。空串若进了请求体，后端会以
  // 「当前对比表不在清单里」把整个 /open 拒掉（422），面板只能看到一句
  // 「无法与本机对比栏服务完成通信」—— 原因离现场很远。
  fetchStub.mockResolvedValueOnce(receipt('ready')).mockResolvedValueOnce(receipt('ready')).mockResolvedValueOnce(receipt('closed'));
  const empty = await mountWithSheets('');
  if (typeof empty !== 'function') throw new Error('多表也应当挂上原生条');
  await empty();
  expect(openBody()).toMatchObject({
    sheets: ['汇总表', '会员表', '订单表'], selected: '汇总表'});

  // 屏幕上真正在看的那张（原表那张）优先，不硬塞清单第一张。
  fetchStub.mockReset();
  fetchStub.mockResolvedValueOnce(receipt('ready')).mockResolvedValueOnce(receipt('ready')).mockResolvedValueOnce(receipt('closed'));
  const onScreen = await compactOfficeReviewPane(vi.fn(),
    {...copy, original: {...copy.original, name: '会员表'}}, vi.fn(), () => true,
    {sheets: ['汇总表', '会员表', '订单表'], selected: ''});
  if (typeof onScreen !== 'function') throw new Error('多表也应当挂上原生条');
  await onScreen();
  expect(openBody()).toMatchObject({selected: '会员表'});

  // 传下来的名字不在清单里（例如那张表已经离开对比范围）同样要落回清单内。
  fetchStub.mockReset();
  fetchStub.mockResolvedValueOnce(receipt('ready')).mockResolvedValueOnce(receipt('ready')).mockResolvedValueOnce(receipt('closed'));
  const outside = await mountWithSheets('不在清单里的表');
  if (typeof outside !== 'function') throw new Error('多表也应当挂上原生条');
  await outside();
  expect(openBody()).toMatchObject({selected: '汇总表'});
});

it('switches to the sheet picked on the strip, then acknowledges it', async () => {
  fetchStub
    .mockResolvedValueOnce(receipt('ready'))
    .mockResolvedValueOnce(sheetSession('ready', {requestedSheet: '订单表'}))
    .mockResolvedValueOnce(sheetSession('ready', {comparisonSheet: '订单表'}))
    .mockResolvedValueOnce(receipt('closed'));
  navigateStub.mockClear();
  const mounted = await mountWithSheets();
  if (typeof mounted !== 'function') throw new Error('应当挂上原生条');
  // 切表走的是完整那条已验证的路径（重算并复核两侧视口），不是条自己硬切。
  expect(navigateStub).toHaveBeenCalledExactlyOnceWith('订单表');
  const configure = fetchStub.mock.calls.find(([url]) => String(url).endsWith('/configure'));
  expect(JSON.parse(String(configure![1]!.body))).toEqual({session, sheets: ['汇总表', '会员表', '订单表'], selected: '订单表'});
  expect(navigateStub.mock.invocationCallOrder[0]).toBeLessThan(fetchStub.mock.invocationCallOrder[2]);
  await mounted();
});

it('leaves the strip showing the old sheet when the switch itself fails', async () => {
  fetchStub
    .mockResolvedValueOnce(receipt('ready'))
    .mockResolvedValueOnce(sheetSession('ready', {requestedSheet: '订单表'}));
  navigateStub.mockClear();
  navigateStub.mockRejectedValueOnce(new Error('两侧视口未能核实'));
  await expect(mountWithSheets()).rejects.toThrow('两侧视口未能核实');
  // 没切成功就绝不能回执 —— 条上说切了、实际没切，比报错更难查。
  expect(fetchStub.mock.calls.some(([url]) => String(url).endsWith('/configure'))).toBe(false);
  expectPaneRestored();
});

it('names a sheet that left the comparison scope instead of blaming the strip', async () => {
  fetchStub.mockResolvedValueOnce(Response.json({detail: {code: 'STRIP_SHEET_SCOPE_CHANGED'}}, {status: 409}));
  const error = await mountWithSheets().catch(reason => reason);
  expect(error.message).toContain('已经不在本次对比范围里');
  expect(error.message).not.toContain('未能载入');
  expect(error.diagnostic).toBe('打开原生对比栏，STRIP_SHEET_SCOPE_CHANGED');
});
