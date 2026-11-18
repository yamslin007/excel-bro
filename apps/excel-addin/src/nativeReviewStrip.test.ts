import {afterEach, expect, it, vi} from 'vitest';
import {runNativeReviewStrip, type NativeStripHost} from './nativeReviewStrip';

afterEach(() => vi.useRealTimers());
function host() {
  return {read: vi.fn<NativeStripHost['read']>(async () => 'ready'), close: vi.fn(async () => {}), hide: vi.fn(async () => {}),
    show: vi.fn(async () => {}), verifyViewport: vi.fn(async () => {})};
}
it('checks ready before hiding, then checks viewport and consumes native exit once', async () => {
  vi.useFakeTimers();
  const h = host(), exit = vi.fn(async () => {});
  const restore = await runNativeReviewStrip(h, exit, vi.fn());
  expect(h.read.mock.invocationCallOrder[0]).toBeLessThan(h.hide.mock.invocationCallOrder[0]);
  expect(h.hide.mock.invocationCallOrder[0]).toBeLessThan(h.verifyViewport.mock.invocationCallOrder[0]);
  h.read.mockResolvedValue('exit_requested');
  await vi.advanceTimersByTimeAsync(2000);
  expect(exit).toHaveBeenCalledOnce();
  await restore(); await restore();
  expect(h.close).toHaveBeenCalledOnce(); expect(h.show).toHaveBeenCalledOnce();
});
it('restores chat even if the native close acknowledgement is lost', async () => {
  const h = host(); h.close.mockRejectedValue(new Error('native unavailable'));
  const restore = await runNativeReviewStrip(h, vi.fn(), vi.fn());
  await expect(restore()).rejects.toThrow('native unavailable');
  expect(h.show).toHaveBeenCalledOnce();
});
it('does not hide chat when the strip was not proven ready', async () => {
  const h = host(); h.read.mockResolvedValue('unavailable');
  await expect(runNativeReviewStrip(h, vi.fn(), vi.fn())).rejects.toThrow('未就绪');
  expect(h.hide).not.toHaveBeenCalled(); expect(h.close).toHaveBeenCalledOnce();
});
it('restores chat on a lost native session without executing or settling the review', async () => {
  vi.useFakeTimers(); const h = host(), exit = vi.fn(), fallback = vi.fn();
  await runNativeReviewStrip(h, exit, fallback);
  h.read.mockResolvedValue('expired');
  await vi.advanceTimersByTimeAsync(1000);
  expect(h.show).toHaveBeenCalledOnce(); expect(fallback).toHaveBeenCalledOnce(); expect(exit).not.toHaveBeenCalled();
});
