import type { SourceAuthorizationTask } from '../hooks/useSourceAuthorizationTask';
import './recoveryComposer.css';

export function SourceAuthorizationComposer({ task, busy, canSelect, onSelect, onDefer }: {
  task: SourceAuthorizationTask; busy: boolean; canSelect: boolean; onSelect: () => void; onDefer: () => void;
}) {
  return <section className="recovery-composer source-authorization-composer" aria-label="原查询等待选表">
    <header className="recovery-composer-heading">
      <p className="recovery-composer-headline">读取范围待授权</p>
    </header>
    <div className="recovery-composer-scroll">
      <p className="recovery-composer-line">原查询将读取：{task.required.map(name => `「${name}」`).join('、')}{task.intent.request.arguments.range ? ` · ${task.intent.request.arguments.range}` : ''}。</p>
      <p className="recovery-composer-line">请在数据范围中选择来源工作表。其他已勾选表不会自动参与本次查询。</p>
      {task.freshSelectionBook && <p className="recovery-composer-line">确认选表后，将打开原生选区框。请核对并确认上述区域；仅在这次确认中读取一次，不取得写入或跨重开恢复权限。</p>}
      {task.error && <p className="recovery-composer-line" role="alert">{task.error}</p>}
    </div>
    <div className="recovery-composer-actions">
      <button type="button" className="recovery-composer-ghost" disabled={busy || task.status === 'running'} onClick={onDefer}>稍后处理</button>
      {canSelect && <button type="button" className="recovery-composer-primary" disabled={busy || task.status === 'running'} onClick={onSelect}>选择工作表</button>}
    </div>
  </section>;
}
