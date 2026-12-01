import {
  clarificationSubmission,
  type ClarificationFieldLike,
  type ClarificationOptionLike
} from "@excel-bro/core/clarificationComposer";
import "./clarificationComposer.css";

/**
 * 澄清回答区（Excel / WPS 共用），嵌入 composer-box 内部。
 *
 * 长背景说明（`summary` / `reason`）默认折入题干旁的 `<details>`，
 * 让窄侧栏首屏直接露出选项胶囊或填空框，消除上下双份大段文字堆叠。
 */
export function ClarificationComposer({
  question,
  summary,
  reason,
  options,
  selected,
  multiple,
  fields,
  fieldValues,
  freeText,
  busy,
  onToggle,
  onFieldChange
}: {
  question: string;
  summary?: string;
  reason?: string;
  options: readonly ClarificationOptionLike[];
  selected: readonly string[];
  multiple: boolean;
  fields?: readonly ClarificationFieldLike[];
  fieldValues?: Record<string, string>;
  freeText: string;
  busy: boolean;
  onToggle: (optionId: string) => void;
  onFieldChange: (values: Record<string, string>) => void;
}) {
  const submission = clarificationSubmission({
    options,
    selected,
    freeText,
    fields,
    fieldValues
  });
  const cleanReason = reason?.trim() || "";
  const cleanSummary = summary?.trim() || "";
  const inlineBrief =
    cleanReason && cleanReason.length <= 72 && !cleanSummary ? cleanReason : "";
  const hasFoldedContext = Boolean(cleanSummary || (cleanReason && !inlineBrief));

  return (
    <section className="clarification-composer" aria-label="回答待确认的问题">
      <header className="clarification-composer-heading">
        <span className="clarification-composer-mode">待确认</span>
        <div className="clarification-composer-title-stack">
          <p className="clarification-composer-question">{question}</p>
          {inlineBrief && (
            <p role="status" className="clarification-composer-inline-reason">
              {inlineBrief}
            </p>
          )}
        </div>
      </header>
      {hasFoldedContext && (
        <details className="clarification-composer-context">
          <summary>问题背景</summary>
          {cleanSummary && <p className="clarification-composer-summary">{cleanSummary}</p>}
          {cleanReason && <p role="status" className="clarification-composer-reason">{cleanReason}</p>}
        </details>
      )}
      <div className="clarification-choices-scroll">
        {fields && fields.length > 0 ? (
          <div className="clarification-fields">
            {fields.map((field) => (
              <label key={field.id}>
                <span>{field.label}</span>
                <textarea
                  aria-label={field.label}
                  rows={2}
                  maxLength={1000}
                  placeholder="请填写你的选择或处理方式"
                  value={fieldValues?.[field.id] ?? ""}
                  disabled={busy}
                  onChange={(event) =>
                    onFieldChange({ ...(fieldValues ?? {}), [field.id]: event.target.value })
                  }
                />
              </label>
            ))}
          </div>
        ) : null}
        {options.length > 0 ? (
          <div
            className="clarification-options"
            role="group"
            aria-label={multiple ? "可多选" : "单选"}
          >
            {options.map((option, index) => {
              const chosen = selected.includes(option.id);
              return (
                <button
                  key={option.id}
                  type="button"
                  aria-pressed={chosen}
                  data-selected={chosen ? "true" : "false"}
                  disabled={busy}
                  title={chosen ? "再点一次取消选中" : "选中它；也可在下方补充附加条件后一并提交"}
                  onClick={() => onToggle(option.id)}
                >
                  <span className="clarification-option-main">
                    <i className="clarification-option-index" aria-hidden="true">
                      {index + 1}
                    </i>
                    <strong>{option.label}</strong>
                  </span>
                  {option.description ? <span>{option.description}</span> : null}
                </button>
              );
            })}
          </div>
        ) : null}
        {(submission.ok || submission.missing.length > 0) && (
          <p
            className="clarification-composer-preview"
            role="status"
            data-ready={submission.ok ? "true" : "false"}
          >
            {submission.ok
              ? `将发送：${submission.answer.replace(/\n/g, " / ")}`
              : submission.reason}
          </p>
        )}
      </div>
    </section>
  );
}

export default ClarificationComposer;
