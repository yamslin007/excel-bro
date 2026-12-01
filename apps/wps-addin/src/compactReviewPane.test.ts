import {afterEach, expect, it, vi} from 'vitest';
import {compactWpsReviewPane} from './compactReviewPane';
import {wpsComparisonStripWindows, type WpsNativeComparison} from './wpsNativeComparison';
import {TASK_PANE_STORAGE_KEY} from './wpsReviewPaneLease';
import type {WpsApplication, WpsWorkbook} from './wpsHost';
import * as nativeSessions from './wpsNativeSession';

afterEach(() => { delete window.Application; location.hash = ''; vi.useRealTimers();vi.restoreAllMocks(); });

it('fresh open readiness still requires post-hide proof and restores the pane on failure',async()=>{
  const {staged,pane}=setup();staged.plan.actions=[{},{}] as typeof staged.plan.actions;
  const operations:string[]=[];
  const call=vi.fn(async(op:string)=>{operations.push(op);if(op==='configureComparison')throw new Error('identity changed');return {state:'suspended'};});
  vi.spyOn(nativeSessions,'nativeComparisonContext').mockReturnValue({client:{call}} as unknown as ReturnType<typeof nativeSessions.nativeComparisonContext>);
  vi.spyOn(nativeSessions,'consumeNativeMountReady').mockReturnValue(true);
  const exit=vi.fn();await expect(compactWpsReviewPane(exit,staged,vi.fn())).rejects.toThrow('identity changed');
  expect(operations).toEqual(['configureComparison','hideComparison']);expect(pane.Visible).toBe(true);expect(exit).not.toHaveBeenCalled();
});
function setup() {
  const collection = <T,>(items: T[]) => ({Count: items.length, Item: (index: number | string) => items[Number(index) - 1]});
  const original: WpsWorkbook = {Name: 'Strip.xlsx', FullName: 'E:/Strip.xlsx', Path: 'E:/', Worksheets: collection([]), Windows: collection([{Caption: 'after'}])};
  const copy: WpsWorkbook = {Name: 'Book2', FullName: 'Book2', Path: '', Worksheets: collection([]), Windows: collection([{Caption: 'before'}])};
  const staged = {original, copy, copyIdentity: {name: 'Book2', fullName: 'Book2', path: null},
    plan: {authorization: {workbookName: 'Strip.xlsx', workbookFullName: 'E:/Strip.xlsx', workbookPath: 'E:/'}}} as unknown as WpsNativeComparison;
  const pane = {ID: 17, Visible: true};
  const component = {ProtocolVersion: 1, FactoryReady: true, OpenComparison: vi.fn(() => 'ready'), ReadState: vi.fn(() => 'ready'), CloseComparison: vi.fn()};
  const app: WpsApplication = {Workbooks: collection([original, copy]), GetTaskPane: () => pane, CreateTaskPane: vi.fn(),
    PluginStorage: {getItem: key => key === TASK_PANE_STORAGE_KEY ? 17 : undefined, setItem: vi.fn()},
    COMAddIns: {Item: vi.fn(() => ({Connect: true, Object: component}))}};
  window.Application = app; location.hash = '/taskpane';
  return {app, staged, pane, component};
}
it('uses the native pair and restores the same pane without creating a WebDialog or replaying a plan', async () => {
  vi.useFakeTimers(); const {staged, pane, component} = setup(), exit = vi.fn();
  const restore = await compactWpsReviewPane(exit, staged, vi.fn());
  expect(component.OpenComparison.mock.calls[0].slice(0, 2)).toEqual([staged.copy.Windows!.Item(1), staged.original.Windows!.Item(1)]);
  expect(pane.Visible).toBe(false);
  component.ReadState.mockReturnValue('exit_requested');
  await vi.advanceTimersByTimeAsync(1500);
  expect(exit).toHaveBeenCalledOnce();
  if (typeof restore !== 'function') throw new Error('Expected the WPS pane restore callback');
  await restore();
  expect(pane.Visible).toBe(true); expect(component.CloseComparison).toHaveBeenCalledOnce();
});
it('refuses native mount when COM is absent and leaves the pane visible', async () => {
  const {staged, app, pane} = setup(); delete app.COMAddIns;
  await expect(compactWpsReviewPane(vi.fn(), staged, vi.fn())).rejects.toThrow('组件入口');
  expect(pane.Visible).toBe(true);
});
it('checks duplicate originals and changed copy metadata before mounting, without reading ranges', () => {
  const {staged, app, component} = setup();
  staged.original.Windows = {Count: 2, Item: () => { throw new Error('not called'); }};
  expect(() => wpsComparisonStripWindows(app, staged)).toThrow('唯一');
  expect(component.OpenComparison).not.toHaveBeenCalled();
});
