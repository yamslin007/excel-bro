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
          if (result.executionId === lookup.executionId) setNotice({path: workbookPath, result});
          if (result.state === 'confirmed' || result.state === 'discarded' || Date.now() >= until ||
              (result.state === 'unavailable' && Date.now() >= firstReadUntil)) {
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
  return <article className="wps-write-recovery" role="status" data-native-recovery-execution={result.executionId}>
    <div className="wps-write-recovery-head">
      <strong>{state === 'pending' ? '待审阅' : '上次任务'}</strong>
      <span>{progress.verifiedActions} / {progress.totalActions}</span>
    </div>
    {state === 'waiting_native' && <p>请切回「{workbookPath?.split(/[\\/]/).pop()}」窗口，在「Excel Bro · 上次任务」卡点击「继续上次任务」。</p>}
    {state === 'pending' && <p>已核实写入结果。原 Excel Bro 面板接回后可审阅。</p>}
    {state === 'reviewing' && <p>请在已接回原任务的 Excel Bro 面板审阅。</p>}
    {state === 'confirmed' && <p>已确认变更。</p>}
    {state === 'discarded' && <p>已放弃变更并核实恢复。</p>}
    {state === 'unavailable' && <p>本次接续入口已失效，任务已停止。请在原工作簿核对已写入的结果；不会自动重试。</p>}
  </article>;
}
