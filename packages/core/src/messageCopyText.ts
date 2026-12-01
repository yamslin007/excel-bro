/**
 * Shared readable plain-text extractor for conversation messages and cards.
 *
 * Used by both Excel and WPS so clicking the copy control on any card or
 * reply extracts consistent, human-readable text without UI chrome noise.
 */

export interface MessageCopyClarificationInput {
  summary?: string | null;
  question?: string | null;
  reason?: string | null;
  status?: string | null;
  resolvedLabel?: string | null;
  options?: Array<{ label: string; description?: string | null }> | null;
}

export interface MessageCopyLocalResultInput {
  title?: string | null;
  rowCount?: number;
  columnCount?: number;
  headers?: string[] | null;
  sourceSheets?: string[] | null;
  warnings?: string[] | null;
}

export interface MessageCopyResultContextInput {
  title?: string | null;
  headers?: string[] | null;
  rows?: unknown[][] | null;
  sourceSheets?: string[] | null;
  warnings?: string[] | null;
}

export interface MessageCopyActivityStepInput {
  label?: string | null;
  detail?: string | null;
}

export interface MessageCopyInput {
  text?: string | null;
  suppressText?: boolean;
  staleSourceConfirm?: { bakedActionCount: number } | null;
  scopeSelectionGuidance?: { keeperName: string; missingSheetNames: string[] } | null;
  clarification?: MessageCopyClarificationInput | null;
  localResult?: MessageCopyLocalResultInput | null;
  resultContext?: MessageCopyResultContextInput | null;
  plan?: { title?: string | null; summary?: string | null } | null;
  verification?: { title?: string | null; summary?: string | null; targets?: string[] | null } | null;
  planningResume?: { heading?: string | null; reason?: string | null; detail?: string | null } | null;
  recovery?: { title?: string | null; detail?: string | null } | null;
  activity?: { summary?: string | null; steps?: MessageCopyActivityStepInput[] | null } | null;
  errorDetail?: string | null;
  attachmentNames?: string[] | null;
}

const MAX_CONTEXT_ROWS = 10;

function cleanLine(value: string | null | undefined): string {
  return typeof value === "string" ? value.trim() : "";
}

function appendUniqueSection(sections: string[], raw: string | null | undefined): void {
  const value = cleanLine(raw);
  if (!value) return;
  if (sections.some((existing) => existing === value || existing.includes(value))) return;
  sections.push(value);
}

function formatClarification(sections: string[], clarification: MessageCopyClarificationInput): void {
  appendUniqueSection(sections, clarification.summary);
  appendUniqueSection(sections, clarification.question);
  appendUniqueSection(sections, clarification.reason);
  if (clarification.status === "resolved" && cleanLine(clarification.resolvedLabel)) {
    appendUniqueSection(sections, `已选择：${cleanLine(clarification.resolvedLabel)}`);
    return;
  }
  if (clarification.status === "cancelled") {
    appendUniqueSection(sections, "已取消当前问题。");
    return;
  }
  const options = clarification.options ?? [];
  for (let index = 0; index < options.length; index += 1) {
    const option = options[index];
    const label = cleanLine(option?.label);
    const description = cleanLine(option?.description);
    if (!label) continue;
    appendUniqueSection(
      sections,
      description ? `${index + 1}. ${label}：${description}` : `${index + 1}. ${label}`
    );
  }
}

function formatSourceHeader(
  sections: string[],
  rawTitle: string | null | undefined,
  rawSources: string[] | null | undefined
): void {
  const title = cleanLine(rawTitle);
  const sources = (rawSources ?? []).map(cleanLine).filter(Boolean);
  const hasTitle = Boolean(title) && !sections.some((existing) => existing === title || existing.includes(title));
  const parts = [hasTitle ? title : "", sources.length > 0 ? `来源：${sources.join("、")}` : ""].filter(Boolean);
  if (parts.length > 0) {
    appendUniqueSection(sections, parts.join(" · "));
  }
}

function formatLocalResult(sections: string[], localResult: MessageCopyLocalResultInput): void {
  formatSourceHeader(sections, localResult.title, localResult.sourceSheets);
  if (localResult.rowCount === 0 && (localResult.headers?.length ?? 0) > 0) {
    appendUniqueSection(sections, "当前条件下未查询到符合要求的结果行。");
  }
  for (const warning of localResult.warnings ?? []) {
    appendUniqueSection(sections, warning);
  }
}

function formatResultContext(sections: string[], context: MessageCopyResultContextInput): void {
  formatSourceHeader(sections, context.title, context.sourceSheets);
  const headers = (context.headers ?? []).map(cleanLine);
  const rows = context.rows ?? [];
  if (headers.some(Boolean) && rows.length > 0) {
    const previewLines = [
      headers.join("\t"),
      ...rows
        .slice(0, MAX_CONTEXT_ROWS)
        .map((row) => row.map((cell) => (cell == null ? "" : String(cell).trim())).join("\t"))
    ];
    if (rows.length > MAX_CONTEXT_ROWS) {
      previewLines.push(`…（共 ${rows.length} 行）`);
    }
    appendUniqueSection(sections, previewLines.join("\n"));
  }
  for (const warning of context.warnings ?? []) {
    appendUniqueSection(sections, warning);
  }
}

/** Build structured copy text across text messages and any attached card UI. */
export function formatMessageCopyText(input: MessageCopyInput): string {
  const sections: string[] = [];
  if (!input.suppressText) {
    appendUniqueSection(sections, input.text);
  }
  if (input.staleSourceConfirm) {
    appendUniqueSection(sections, "数据源已发生变化");
    appendUniqueSection(
      sections,
      `这份计划里有 ${input.staleSourceConfirm.bakedActionCount} 处写入使用了预览时计算的固定值。继续执行会写入旧结果。`
    );
  }
  if (input.scopeSelectionGuidance) {
    const missing = input.scopeSelectionGuidance.missingSheetNames.map(cleanLine).filter(Boolean);
    appendUniqueSection(
      sections,
      missing.length > 0
        ? `需要先授权工作表：${missing.join("、")}（写入目标：${cleanLine(input.scopeSelectionGuidance.keeperName)}）`
        : `目标工作表：${cleanLine(input.scopeSelectionGuidance.keeperName)}`
    );
  }
  if (input.clarification) {
    formatClarification(sections, input.clarification);
  }
  if (input.localResult) {
    formatLocalResult(sections, input.localResult);
  }
  if (input.resultContext) {
    formatResultContext(sections, input.resultContext);
  }
  if (input.plan) {
    appendUniqueSection(sections, input.plan.title);
    appendUniqueSection(sections, input.plan.summary);
  }
  if (input.verification) {
    appendUniqueSection(sections, input.verification.title);
    appendUniqueSection(sections, input.verification.summary);
    const targets = (input.verification.targets ?? []).map(cleanLine).filter(Boolean);
    if (targets.length > 0) {
      appendUniqueSection(sections, `涉及目标：${targets.join("、")}`);
    }
  }
  if (input.planningResume) {
    appendUniqueSection(sections, input.planningResume.heading);
    appendUniqueSection(sections, input.planningResume.reason);
    appendUniqueSection(sections, input.planningResume.detail);
  }
  if (input.recovery) {
    appendUniqueSection(sections, input.recovery.title);
    appendUniqueSection(sections, input.recovery.detail);
  }
  if (sections.length === 0 && input.activity) {
    appendUniqueSection(sections, input.activity.summary);
    for (const step of input.activity.steps ?? []) {
      const label = cleanLine(step.label);
      const detail = cleanLine(step.detail);
      if (!label && !detail) continue;
      appendUniqueSection(sections, detail && detail !== label ? `${label}：${detail}` : label || detail);
    }
  }
  appendUniqueSection(sections, input.errorDetail);
  if (sections.length === 0 && (input.attachmentNames?.length ?? 0) > 0) {
    const names = (input.attachmentNames ?? []).map(cleanLine).filter(Boolean);
    if (names.length > 0) {
      appendUniqueSection(sections, `附件：${names.join("、")}`);
    }
  }
  return sections.join("\n");
}
