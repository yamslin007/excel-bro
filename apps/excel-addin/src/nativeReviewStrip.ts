import capabilities from '../../../config/capabilities.json';
import type { NativeReviewStripSession } from './contracts';

export type NativeStripHost = {
  read(): Promise<NativeReviewStripSession['state']>;
  close(): Promise<void>;
  hide(): Promise<void>;
  show(): Promise<void>;
  verifyViewport(): Promise<void>;
};

/** Same lease, click consumption and fallback rules in both host adapters. */
export async function runNativeReviewStrip(host: NativeStripHost, exit: () => Promise<void>, fallback: (issue: string) => void) {
  let closed = false, polling = false, consumed = false, hidden = false;
  let timer: ReturnType<typeof setInterval> | undefined;
  async function restore() {
    if (closed) return;
    closed = true;
    if (timer !== undefined) clearInterval(timer);
    try { await host.close(); }
    finally { if (hidden) await host.show(); }
  }
  try {
    if (await host.read() !== 'ready') throw new Error('原生对比条未就绪。');
    hidden = true;
    await host.hide();
    await host.verifyViewport();
    timer = setInterval(async () => {
      if (closed || polling || consumed) return;
      polling = true;
      try {
        const state = await host.read();
        if (closed) return;
        if (state === 'exit_requested') {
          consumed = true;
          await exit();
        } else if (state !== 'ready') throw new Error('原生对比条已失效。');
      } catch {
        if (!closed) {
          fallback('原生对比条连接已中断，已恢复审阅面板。');
          await restore().catch(() => {});
        }
      } finally { polling = false; }
    }, capabilities.nativeReviewStrip.pollIntervalMs);
    return restore;
  } catch (error) {
    await restore().catch(() => {});
    throw error;
  }
}
