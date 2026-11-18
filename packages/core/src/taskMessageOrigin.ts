import { redactCredentials } from "./redact";

/** Local display metadata only. Never use a display name to authorize a workbook. */
export interface TaskMessageOrigin {
  workbookName: string | null;
  taskId: string | null;
  requestMessageId?: string;
  restored?: true;
}

function displayId(value: unknown): string | undefined {
  return typeof value === "string" && /^[\w.-]{1,160}$/.test(value) && redactCredentials(value) === value
    ? value : undefined;
}

export function taskMessageOrigin(name: unknown, id: unknown, requestMessageId?: string | null): TaskMessageOrigin {
  const filename = typeof name === "string" ? name.trim().split(/[\\/]/).pop() : "";
  const request = displayId(requestMessageId);
  return {
    workbookName: filename ? redactCredentials(filename) : null,
    taskId: displayId(id) ?? null,
    ...(request ? { requestMessageId: request } : {})
  };
}

export function restoredMessageOrigin(message: {
  role: string; text?: string; feedback?: unknown; taskOriginLabel?: TaskMessageOrigin | null;
  localResultBinding?: { workbookName?: string; taskId?: string };
  officeExecutionId?: string; changeReviewExecutionId?: string; executedExecutionId?: string;
}): TaskMessageOrigin | null | undefined {
  if (message.taskOriginLabel) {
    const { workbookName, taskId, requestMessageId } = message.taskOriginLabel;
    return { ...taskMessageOrigin(workbookName, taskId, requestMessageId), restored: true };
  }
  // Old, unstructured system messages can be either errors or ordinary notices.
  // Never infer their owner from the active workbook or a nearby turn.
  if (message.role !== "system" || !message.text || message.feedback) return undefined;
  const binding = message.localResultBinding;
  const id = binding?.taskId ?? message.officeExecutionId ?? message.changeReviewExecutionId ?? message.executedExecutionId;
  return id ? { ...taskMessageOrigin(binding?.workbookName, id), restored: true } : null;
}

export function originRequestText(origin: TaskMessageOrigin | null | undefined,
  messages: readonly { id: string; role: string; text?: string }[]): string | undefined {
  if (!origin?.requestMessageId) return undefined;
  const text = messages.find(msg => msg.id === origin.requestMessageId && msg.role === "user")?.text;
  return text && redactCredentials(text).replace(/\s+/g, " ").trim();
}
