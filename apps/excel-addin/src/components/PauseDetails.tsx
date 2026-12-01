import type { ReactNode } from "react";
import { SOURCE_CHANGED_TASK_STOPPED } from "@excel-bro/core/planningSourceInvalidation";

/** Routine pause is one line; recovery diagnostics remain available on demand. */
export function PauseDetails({ children, blocked = false, active = false, resolved = false, sourceStopped = false }: {
  children: ReactNode; blocked?: boolean; active?: boolean; resolved?: boolean; sourceStopped?: boolean;
}) {
  return <details className="pause-details" open={blocked || sourceStopped || undefined}>
    <summary>{sourceStopped ? SOURCE_CHANGED_TASK_STOPPED : resolved ? "已接续" : active ? "正在继续…" : blocked ? "暂时无法继续" : "已暂停"}
      <span>详情</span>
    </summary>
    {children}
  </details>;
}
