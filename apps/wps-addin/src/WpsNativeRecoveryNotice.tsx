import {useEffect, useState} from 'react';
import {openNativeRecoveryReader, readNativeRecoveryLookup, RECOVERY_REVIEW_MS, type WpsNativeRecoveryResult} from './wpsNativeSession';

export function WpsNativeRecoveryNotice({workbookPath}: {workbookPath: string | null}) {
  const [notice, setNotice] = useState<{path: string; result: WpsNativeRecoveryResult} | null>(null);
  useEffect(() => {
    setNotice(null);
    if (!workbookPath) return;
    let stopped = false;
    let timer: ReturnType<typeof setTimeout> | undefined;
    let reader: ReturnType<typeof openNativeRecoveryReader> | undefined;
    const start = async () => {
      const lookup = await readNativeRecoveryLookup(workbookPath);
      if (stopped || !lookup) return;
      reader = openNativeRecoveryReader(lookup);
      const until = Date.now() + RECOVERY_REVIEW_MS;
      const firstReadUntil = Date.now() + 5_000;
      const poll = async () => {
        try {
          const result = await reader!.read();
          if (stopped) return;
          const sameExecution = result.executionId === lookup.executionId;
          setNotice(sameExecution ? {path: workbookPath, result} : null);
          const settled = sameExecution && ['confirmed','discarded','scope_withdrawn'].includes(result.state);
          const unavailable = result.state === 'unavailable' && (sameExecution || !result.executionId);
          const now = Date.now();
          if (settled || now >= until || (unavailable && now >= firstReadUntil)) {
            reader!.close();
            return;
          }
          timer = setTimeout(() => void poll(), 900);
        } catch {
          if (!stopped) setNotice(null);
          reader?.close();
        }
      };
      await poll();
    };
    void start().catch(() => { if (!stopped) setNotice(null); });
    return () => { stopped = true; clearTimeout(timer); reader?.close(); };
  }, [workbookPath]);

  if (!notice || notice.path !== workbookPath) return null;
  const {result} = notice;
  const progress = result.writeProgress;
  if (!progress) return null;
  const state = result.state;
  /*
   * 只有服务端说 `resumeEntryAvailable === true` 才叫用户去点卡。
   *
   * 这不是"保守"，是**唯一能查证的方向**：卡存不存在只有持有任务的那一侧知道，
   * 面板看不到它。没开卡（本版默认）时还照旧叫用户去点「继续上次任务」，就是把人
   * 指向一张不存在的卡 —— 那正是这条要修的错。反过来，服务端说 false 而我们画了卡
   * 的场景不存在（判据就在开卡那一侧），所以按"非 true 即无入口"处理。
   */
  const hasResumeEntry = result.resumeEntryAvailable === true;
  const done = progress.verifiedActions;
  const total = progress.totalActions;
  const remaining = Math.max(0, total - done);
  return <article className="wps-write-recovery" role="status" data-native-recovery-execution={result.executionId}>
    <div className="wps-write-recovery-head">
      <strong>{state === 'pending' ? '待审阅' : '上次任务'}</strong>
      <span>{done} / {total}</span>
    </div>
    {state === 'waiting_native' && hasResumeEntry &&
      <p>请切回「{workbookPath?.split(/[\\/]/).pop()}」窗口，在「Excel Bro · 上次任务」卡点击「继续上次任务」。</p>}
    {state === 'waiting_native' && !hasResumeEntry && <>
      <p>已写入并核对 {done}/{total} 步，剩余 {remaining} 步已暂停。你可以在原表查看已写入的 {done} 处修改。</p>
      <p>本次未提供可自动续写的入口；已完成的写入不会重试。</p>
    </>}
    {state === 'pending' && <p>已核实写入结果。原 Excel Bro 面板接回后可审阅。</p>}
    {state === 'reviewing' && <p>请在已接回原任务的 Excel Bro 面板审阅。</p>}
    {state === 'confirmed' && <p>已确认变更。</p>}
    {state === 'discarded' && <p>已放弃变更并核实恢复。</p>}
    {state === 'scope_withdrawn' && <p>工作表授权范围已收窄，本次续写已停止。已完成并核对 {done}/{total} 步，可在原表查看。</p>}
    {state === 'unavailable' && <p>本次接续入口已失效，任务已停止。请在原工作簿核对已写入的结果；不会自动重试。</p>}
  </article>;
}
