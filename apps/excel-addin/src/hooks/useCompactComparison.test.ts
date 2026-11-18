// @vitest-environment jsdom
import { cleanup, renderHook } from '@testing-library/react';
import { ResultReview } from '@excel-bro/core/resultReview';
import { afterEach, expect, it, vi } from 'vitest';
import { useCompactComparison, type CompactPane } from './useCompactComparison';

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

it('does not hide the explanation when viewport or sync prerequisites failed', async () => {
  const {review} = await setup('同步滚动未核实');
  const pane = vi.fn();
  const hook = renderHook(() => useCompactComparison(review, review.getSnapshot(), pane));
  expect(await hook.result.current.compare()).toBe(true);
  expect(pane).not.toHaveBeenCalled();
  expect(hook.result.current.hostHidden).toBe(false);
});
