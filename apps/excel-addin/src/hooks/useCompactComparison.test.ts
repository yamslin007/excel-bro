// @vitest-environment jsdom
import { cleanup, renderHook } from '@testing-library/react';
import { ResultReview } from '@excel-bro/core/resultReview';
import { afterEach, expect, it, vi } from 'vitest';
import { ComparisonMountError, useCompactComparison, type CompactPane } from './useCompactComparison';

afterEach(cleanup);
async function setup(help?: string) {
  const receipt = {executionId: 'e1', verified: true, undoable: true};
  const review = new ResultReview<string, typeof receipt, string, string>();
  const operations = {
    isCurrent: () => true, prepare: async () => 'before', execute: vi.fn(async () => receipt),
    mark: async () => 'mark', clearMarker: vi.fn(), showBefore: vi.fn(async () => 'copy'),
    suspendComparison: vi.fn(async () => null), activateComparison: vi.fn(), closeBefore: vi.fn(), restore: vi.fn(), accepted: vi.fn(),
    comparisonHelp: () => ({layout: help})
  };
  await review.start('r', operations);
  return {review, operations};
}

it('mounts only for the actual opened copy and returns once to the same pending review, retaining the copy for re-entry', async () => {
  const {review, operations} = await setup();
  let click!: () => Promise<void>;
  const show = vi.fn(async () => {});
  const pane: CompactPane<string> = vi.fn(async (exit, copy) => {
    expect(copy).toBe('copy'); expect(review.getSnapshot().comparing).toBe(true);
    click = exit; return show;
  });
  const hook = renderHook(() => useCompactComparison(review, review.getSnapshot(), pane));
  await hook.result.current.compare();
  await Promise.all([click(), click()]);
  expect(operations.suspendComparison).toHaveBeenCalledOnce();
  expect(show).toHaveBeenCalledOnce();
  expect(review.getSnapshot()).toMatchObject({key: 'r', phase: 'reviewing', comparing: false});
  await hook.result.current.compare();
  await click();
  expect(operations.showBefore).toHaveBeenCalledOnce();
  expect(operations.execute).toHaveBeenCalledOnce();
  expect(operations.closeBefore).not.toHaveBeenCalled();
  expect(operations.restore).not.toHaveBeenCalled();
  expect(operations.accepted).not.toHaveBeenCalled();
  expect(operations.suspendComparison).toHaveBeenCalledTimes(2);
});

it('leaves the review and retained copy usable when native mounting is refused', async () => {
  const {review, operations} = await setup();
  const pane: CompactPane<string> = async () => { throw new Error('原生组件不可用'); };
  const hook = renderHook(() => useCompactComparison(review, review.getSnapshot(), pane));
  expect(await hook.result.current.compare()).toBe(false);
  await vi.waitFor(() => expect(hook.result.current.stripIssue).toBe('原生组件不可用'));
  expect(hook.result.current.hostHidden).toBe(false);
  expect(review.getSnapshot()).toMatchObject({comparing: true, phase: 'reviewing'});
  await hook.result.current.exit();
  expect(operations.suspendComparison).toHaveBeenCalledOnce();
});

it.each(['refused', 'no exit control'])('returns Excel to the original review if the strip has %s and reuses the copy on retry', async failure => {
  const {review, operations} = await setup();
  const pane = vi.fn<CompactPane<string>>().mockResolvedValue(async () => {});
  if (failure === 'refused') pane.mockRejectedValueOnce(new Error('STRIP_ADDIN_NOT_DISCOVERED'));
  else pane.mockResolvedValueOnce(undefined);
  const hook = renderHook(() => useCompactComparison(review, review.getSnapshot(), pane, 'returnToReview'));
  expect(await hook.result.current.compare()).toBe(false);
  expect(review.getSnapshot()).toMatchObject({key: 'r', phase: 'reviewing', comparing: false, pending: false,
    notice: expect.stringContaining('已返回原表')});
  expect(operations.suspendComparison).toHaveBeenCalledExactlyOnceWith('copy');
  expect(await hook.result.current.compare()).toBe(true);
  expect(review.getComparisonCopy()).toBe('copy');
  expect(pane.mock.calls[1][1]).toBe(pane.mock.calls[0][1]);
  expect(review.getSnapshot()).toMatchObject({comparing: true, notice: null});
  expect(operations.execute).toHaveBeenCalledOnce();
  expect(operations.showBefore).toHaveBeenCalledOnce();
  expect(operations.closeBefore).not.toHaveBeenCalled();
  expect(operations.restore).not.toHaveBeenCalled();
  expect(operations.accepted).not.toHaveBeenCalled();
});

it('keeps a working exit if the Excel adapter could not verify parking the pair', async () => {
  const {review, operations} = await setup();
  operations.suspendComparison.mockRejectedValueOnce(new Error('无法核实对比窗口'));
  const pane: CompactPane<string> = async () => { throw new Error('STRIP_ADDIN_NOT_DISCOVERED'); };
  const hook = renderHook(() => useCompactComparison(review, review.getSnapshot(), pane, 'returnToReview'));
  expect(await hook.result.current.compare()).toBe(false);
  expect(review.getSnapshot()).toMatchObject({phase: 'reviewing', comparing: true, notice: expect.stringContaining('未退出双视图')});
  await hook.result.current.exit();
  expect(review.getSnapshot()).toMatchObject({key: 'r', phase: 'reviewing', comparing: false});
  expect(operations.suspendComparison).toHaveBeenCalledTimes(2);
  expect(operations.execute).toHaveBeenCalledOnce();
});

it('ignores a delayed mount refusal from the previous review', async () => {
  const {review, operations} = await setup();
  let refuse!: (reason: Error) => void;
  const pane = vi.fn<CompactPane<string>>(() => new Promise((_, reject) => { refuse = reject; }));
  const hook = renderHook(() => useCompactComparison(review, review.getSnapshot(), pane, 'returnToReview'));
  const opening = hook.result.current.compare();
  await vi.waitFor(() => expect(pane).toHaveBeenCalledOnce());
  expect(await review.confirm('r')).toBe(true);
  expect(await review.start('next', operations)).toBe(true);
  expect(await review.compare('next')).toBe(true);
  refuse(new Error('late response from first pair'));
  expect(await opening).toBe(false);
  expect(review.getSnapshot()).toMatchObject({key: 'next', comparing: true, notice: null});
  expect(operations.suspendComparison).not.toHaveBeenCalled();
});

it('does not hide the explanation when viewport or sync prerequisites failed', async () => {
  const {review} = await setup('同步滚动未核实');
  const pane = vi.fn();
  const hook = renderHook(() => useCompactComparison(review, review.getSnapshot(), pane));
  expect(await hook.result.current.compare()).toBe(true);
  expect(pane).not.toHaveBeenCalled();
  expect(hook.result.current.hostHidden).toBe(false);
});

it.each([true, false])('retains the validated first refusal on the same review (parked: %s)', async parked => {
  const {review, operations} = await setup();
  if (!parked) operations.suspendComparison.mockRejectedValueOnce(new Error('未核实停放'));
  const message = '无法核实原工作簿和对比副本的窗口身份。';
  const code = '打开原生对比栏，STRIP_OWNER_CHANGED';
  const pane = vi.fn<CompactPane<string>>().mockRejectedValueOnce(new ComparisonMountError(message, code))
    .mockResolvedValue(async () => {});
  const hook = renderHook(() => useCompactComparison(review, review.getSnapshot(), pane, 'returnToReview'));
  expect(await hook.result.current.compare()).toBe(false);
  expect(review.getSnapshot()).toMatchObject({key: 'r', phase: 'reviewing', comparing: !parked});
  if (parked) expect(review.getSnapshot().notice).toContain(message);
  else {
    expect(review.getSnapshot().notice).toContain('未退出双视图');
    await vi.waitFor(() => expect(hook.result.current.stripIssue).toBe(message));
  }
  await vi.waitFor(() => expect(hook.result.current.stripDiagnostic).toBe(code));
  expect(review.getSnapshot().notice).not.toContain(code);
  if (parked) {
    expect(await hook.result.current.compare()).toBe(true);
    await vi.waitFor(() => expect(hook.result.current.stripDiagnostic).toBeUndefined());
  }
  expect(review.getComparisonCopy()).toBe('copy');
  expect(operations.execute).toHaveBeenCalledOnce();
  expect(operations.restore).not.toHaveBeenCalled();
  expect(operations.accepted).not.toHaveBeenCalled();
});
