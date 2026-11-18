// @vitest-environment jsdom
import { act, cleanup, fireEvent, render, screen, waitFor } from '@testing-library/react';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { ResultReviewState } from '@excel-bro/core/resultReview';
import { createReviewMarkRecords, type ReviewMarkExecution, type ReviewMarkRecord } from '@excel-bro/core/reviewMarkRecords';
import {
  useLiveReviewMarkFailure, useReviewMarkRecovery, type ReviewMarkRecoveryOptions
} from '@excel-bro/core/useReviewMarkRecovery';
import { ReviewMarkHistoryAction, ReviewMarkRecoveryNotice } from '../components/ReviewMarkRecoveryNotice';

const idle: ResultReviewState = { phase: 'idle', key: null, executionId: null, pending: false, comparing: false, notice: null };
const marker = (identity: string, index: number, executionId?: string): ReviewMarkRecord => ({
  identity, executionId, formula: `=N("EB_REVIEW_${index.toString(16).padStart(32, '0')}")=0`
});
const completed = (record: ReviewMarkRecord, state: string | null): ReviewMarkExecution => ({
  operationId: record.executionId!, workbookIdentity: record.identity, status: 'completed', review: { state }
});

function Panel({ options, owner = null, retryCleanup }: {
  options: ReviewMarkRecoveryOptions<ReviewMarkRecord>;
  owner?: { identity: string; executionId: string } | null;
  retryCleanup: () => Promise<boolean>;
}) {
  const marks = useReviewMarkRecovery(options);
  const live = useLiveReviewMarkFailure(options.host, options.identity, owner, options.live, options.readIdentity, retryCleanup);
  return <>
    <ReviewMarkRecoveryNotice failure={live.visible || Boolean(marks.failure)} pending={marks.pending} busy={marks.checking}
      onClear={live.visible ? live.retry : marks.retry} onDismiss={live.visible ? live.dismiss : marks.dismiss} onOpen={marks.openPending} />
    <div aria-label="历史"><ReviewMarkHistoryAction disabled={false}
      hint={marks.historyHint('row')} onOpen={() => void marks.inspectHistory('row', 'task-a')} /></div>
  </>;
}

beforeEach(() => localStorage.clear());
afterEach(cleanup);

describe.each([
  ['office', 'url:e:/review/a/Book.xlsx', 'url:e:/review/b/Book.xlsx', 'e:/review/a/Book.xlsx'],
  ['wps', 'wps-path:e:\\review\\a\\book.xlsx', 'wps-path:e:\\review\\b\\book.xlsx', 'e:\\review\\a\\book.xlsx']
] as const)('%s 跨工作簿审阅高亮', (host, bookA, bookB, location) => {
  function fixture() {
    const legacy = marker(bookA, 9);
    const store = createReviewMarkRecords<ReviewMarkRecord>(host, value => value as ReviewMarkRecord | null, () => [legacy]);
    const first = marker(bookA, 1, 'task-a');
    const other = marker(bookB, 2, 'task-b');
    store.save(first);
    store.save(other);
    const openPending = vi.fn();
    const retryCleanup = vi.fn(async () => true);
    const load = vi.fn<(id: string) => Promise<ReviewMarkExecution>>();
    const clear = vi.fn((record: ReviewMarkRecord, isCurrent: () => boolean) => {
      if (isCurrent()) store.remove(record);
    });
    let active: string | null = bookA;
    const options = (live = idle): ReviewMarkRecoveryOptions<ReviewMarkRecord> => ({
      host, identity: active, readIdentity: () => active, live, store, load, clear, openPending, openLive: () => false
    });
    return { legacy, store, first, other, clear, load, openPending, retryCleanup, options,
      switchTo: (book: string | null) => { active = book; } };
  }

  it('身份未知静默等待；B 不查 A，A 的指路只出现在主动点击的历史行', async () => {
    const f = fixture();
    f.load.mockImplementation(async id => completed(id === 'task-a' ? f.first : f.other, null));
    f.switchTo(null);
    const view = render(<Panel options={f.options()} retryCleanup={f.retryCleanup} />);
    await act(async () => {});
    expect(f.load).not.toHaveBeenCalled();
    expect(screen.queryByLabelText('审阅高亮')).toBeNull();
    f.switchTo(bookB);
    view.rerender(<Panel options={f.options()} retryCleanup={f.retryCleanup} />);
    await waitFor(() => expect(f.load).toHaveBeenCalledWith('task-b'));
    expect(f.load).not.toHaveBeenCalledWith('task-a');
    expect(f.clear).not.toHaveBeenCalled();
    expect(screen.queryByText(/请回到本次执行/)).toBeNull();
    fireEvent.click(screen.getByRole('button', { name: '查看变更' }));
    expect(await screen.findByText(`请回到本次执行的工作簿查看变更：${location}`)).toBeTruthy();
    expect(f.openPending).not.toHaveBeenCalled();
    expect(f.clear).not.toHaveBeenCalled();
    expect(screen.queryByLabelText('审阅高亮')).toBeNull();
  });

  it('同簿待审阅保留，旧记录和未知状态静默，终态清理只删同簿的精确记录', async () => {
    const f = fixture();
    const unknown = marker(bookA, 3, 'unknown');
    const wrongBook = marker(bookA, 4, 'wrong-book');
    f.store.save(unknown);
    f.store.save(wrongBook);
    let review = 'pending';
    f.load.mockImplementation(async id => {
      if (id === 'wrong-book') return { ...completed(wrongBook, 'confirmed'), workbookIdentity: bookB };
      if (id === 'unknown') throw new Error('unavailable');
      return completed(f.first, review);
    });
    render(<Panel options={f.options()} retryCleanup={f.retryCleanup} />);
    expect(await screen.findByText('有变更待审阅')).toBeTruthy();
    fireEvent.click(screen.getByLabelText('审阅高亮').querySelector('button')!);
    expect(f.openPending).toHaveBeenCalledWith(completed(f.first, 'pending'), expect.any(Function));
    expect(f.clear).not.toHaveBeenCalled();
    expect(f.load).not.toHaveBeenCalledWith(undefined);
    review = 'confirmed';
    fireEvent.focus(window);
    await waitFor(() => expect(f.store.owns(f.first)).toBe(false));
    expect(f.clear).toHaveBeenCalledExactlyOnceWith(f.first, expect.any(Function));
    expect(f.store.list()).toEqual(expect.arrayContaining([f.other, unknown, wrongBook, f.legacy]));
    expect(screen.queryByLabelText('审阅高亮')).toBeNull();
  });

  it('切到 B 后，A 的迟到终态不能触发清理或跨簿提醒', async () => {
    const f = fixture();
    let send!: (receipt: ReviewMarkExecution) => void;
    f.load.mockImplementation(id => id === 'task-a'
      ? new Promise(resolve => { send = resolve; })
      : Promise.resolve(completed(f.other, null)));
    const view = render(<Panel options={f.options()} retryCleanup={f.retryCleanup} />);
    await waitFor(() => expect(f.load).toHaveBeenCalledWith('task-a'));
    f.switchTo(bookB);
    view.rerender(<Panel options={f.options()} retryCleanup={f.retryCleanup} />);
    await act(async () => { send(completed(f.first, 'discarded')); });
    expect(f.clear).not.toHaveBeenCalled();
    expect(screen.queryByLabelText('审阅高亮')).toBeNull();
    expect(f.store.owns(f.first)).toBe(true);
  });

  it('持久失败只能单独重试清标记，关闭后重开时没有清理或提醒', async () => {
    const f = fixture();
    f.load.mockResolvedValue(completed(f.first, 'undone'));
    f.clear.mockImplementation(() => { throw new Error('host fault'); });
    const firstView = render(<Panel options={f.options()} retryCleanup={f.retryCleanup} />);
    const retry = await screen.findByRole('button', { name: '清除高亮' });
    expect(screen.getByRole('status').textContent).toContain('清除只移除审阅高亮，单元格内容会保留。');
    fireEvent.click(retry);
    await waitFor(() => expect(f.clear).toHaveBeenCalledTimes(2));
    expect(f.retryCleanup).not.toHaveBeenCalled();
    expect(f.openPending).not.toHaveBeenCalled();
    fireEvent.click(screen.getByRole('button', { name: '关闭提醒' }));
    firstView.unmount();
    render(<Panel options={f.options()} retryCleanup={f.retryCleanup} />);
    await act(async () => {});
    expect(f.clear).toHaveBeenCalledTimes(2);
    expect(screen.queryByLabelText('审阅高亮')).toBeNull();
    expect(f.store.owns(f.first)).toBe(true);
  });

  it('关闭 live 失败不会换成持久提醒，重开后同一失败仍关闭，独立任务仍能提示', async () => {
    const f = fixture();
    const unrelated = marker(bookA, 3, 'task-c');
    f.load.mockResolvedValue(completed(f.first, 'confirmed'));
    f.clear.mockImplementation(() => { throw new Error('host fault'); });
    const owner = { identity: bookA, executionId: 'task-a' };
    const view = render(<Panel options={f.options()} retryCleanup={f.retryCleanup} />);
    expect(await screen.findByRole('button', { name: '清除高亮' })).toBeTruthy();
    view.rerender(<Panel owner={owner} options={f.options({ ...idle, phase: 'discarded', executionId: 'task-a', markerPending: true })}
      retryCleanup={f.retryCleanup} />);
    fireEvent.click(screen.getByRole('button', { name: '关闭提醒' }));
    expect(screen.queryByRole('button', { name: '清除高亮' })).toBeNull();
    view.unmount();
    const reopened = render(<Panel options={f.options()} retryCleanup={f.retryCleanup} />);
    await act(async () => {});
    expect(screen.queryByRole('button', { name: '清除高亮' })).toBeNull();
    expect(f.clear).toHaveBeenCalledTimes(1);
    f.store.save(unrelated);
    f.load.mockImplementation(async id => completed(id === 'task-a' ? f.first : unrelated, 'confirmed'));
    fireEvent.focus(window);
    expect(await screen.findByRole('button', { name: '清除高亮' })).toBeTruthy();
    expect(f.clear.mock.calls.map(([record]) => record.executionId)).toEqual(['task-a', 'task-c']);
    reopened.unmount();
  });
});
