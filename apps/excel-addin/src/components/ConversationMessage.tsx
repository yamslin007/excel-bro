import type { ReactNode } from "react";
import type { TaskMessageOrigin } from "@excel-bro/core/taskMessageOrigin";

/** Shared conversation layout. Hosts supply facts and actions, not separate message shells. */
export function ConversationMessage({ id, role, groupStart = false, author = false, badge,
  executionResult = false, className = "", actions, feedback, origin, requestText, workbookName, children }: {
  id?: string; role: string; groupStart?: boolean; author?: boolean; badge?: string | null;
  executionResult?: boolean; className?: string; actions?: ReactNode;
  origin?: TaskMessageOrigin | null;
  requestText?: string;
  workbookName?: string;
  /** 归属到这条执行记录的操作反馈；由宿主按 executionId 精确匹配后传入。 */
  feedback?: ReactNode; children: ReactNode;
}) {
  const isUser = role === "user";
  return <article className={`message-row conversation-message ${role} ${className}`.trim()}
    data-message-id={id} data-group={groupStart ? "start" : "continue"}>
    <div className={`message-content conversation-reading${executionResult ? " has-execution-result" : ""}${actions ? " has-copy-action" : ""}`}>
      {isUser && actions && <div className="message-copy-row conversation-actions conversation-inline-actions">{actions}</div>}
      {author && <span className={`message-author${badge ? " has-source" : " sr-only"}`}>
        <span className="sr-only">Excel Bro</span>{badge && <em>{badge}</em>}
      </span>}
      {origin !== undefined && <small className="task-message-origin">
        {origin ? <>{origin.restored ? "历史任务" : workbookName && origin.workbookName && workbookName !== origin.workbookName
          ? "其他工作簿的任务" : "任务记录"} · {origin.workbookName ?? "原工作簿未记录"} · {requestText &&
          <span>{requestText.length > 36 ? requestText.slice(0, 36) + "…" : requestText} · </span>}{origin.taskId ?? "任务编号未记录"}</>
          : "历史消息 · 原工作簿与任务未记录"}
      </small>}
      {children}
      {feedback}
      {!isUser && actions && <div className="message-copy-row conversation-actions conversation-inline-actions">{actions}</div>}
    </div>
  </article>;
}
