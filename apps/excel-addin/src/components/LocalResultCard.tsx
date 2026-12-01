/**
 * 本地查询结果卡（四态自适应：0行直说空态 / 1×1 标量主指标 / 1×N 指标组 / M×N 极简细横线表）。
 *
 * 服务端只下发**引用与结构**（没有值）；真实值由本机回环端点按 ``resultRef``
 * 取回后在这里渲染。这样值既不进模型提示，也不进聊天历史与持久账本。
 *
 * 取不到值时必须**如实**呈现：结果已过保留期、或本端已不再持有该任务的授权
 * （换簿/重授权）都会走到「不可用」分支，而不是渲染一张空表冒充成功。
 */

import { useEffect, useRef, useState } from "react";

import {
  classifyLocalResultDisplay,
  describeIncompleteReasons,
  describeTruncation,
  formatLocalResultClipboardText,
  isNumericResultCell,
  resolveResultContextHeading,
  resolveScalarMetricHeading,
  type LocalResultDisplayMode
} from "@excel-bro/core";
import type { LocalResultCard as LocalResultPointer } from "../contracts";
import type { SdkBridgeResultResponse } from "../contracts";

export type LocalResultState =
  | { status: "loading" }
  | { status: "ready"; payload: SdkBridgeResultResponse }
  | { status: "unavailable" };

export function LocalResultCard({
  card,
  load,
  assistantNote
}: {
  card: LocalResultPointer;
  /** 按引用取回值；失败（过期/授权不符/断线）返回 null。 */
  load: (resultRef: string) => Promise<SdkBridgeResultResponse | null>;
  /** 模型附带的复述说明；有数据行时收进底部口径栏，0 行空结果时直接平铺展示原因。 */
  assistantNote?: string | null;
}) {
  const [state, setState] = useState<LocalResultState>({ status: "loading" });
  const [copied, setCopied] = useState(false);
  const copyTimerRef = useRef<number | null>(null);
  const loadRef = useRef(load);
  loadRef.current = load;

  useEffect(() => {
    let active = true;
    setState({ status: "loading" });
    void loadRef
      .current(card.resultRef)
      .then((payload) => {
        if (!active) return;
        setState(payload ? { status: "ready", payload } : { status: "unavailable" });
      })
      .catch(() => {
        if (active) setState({ status: "unavailable" });
      });
    return () => {
      active = false;
    };
  }, [card.resultRef]);

  useEffect(() => {
    return () => {
      if (copyTimerRef.current !== null) {
        window.clearTimeout(copyTimerRef.current);
      }
    };
  }, []);

  const effectiveRowCount =
    state.status === "ready" ? state.payload.rows.length : card.rowCount;
  const effectiveColumnCount =
    state.status === "ready"
      ? Math.max(state.payload.headers.length, card.columnCount)
      : card.columnCount;

  const mode = classifyLocalResultDisplay({
    rowCount: effectiveRowCount,
    columnCount: effectiveColumnCount,
    rows: state.status === "ready" ? state.payload.rows : undefined
  });

  const incompleteText = (() => {
    const described = describeIncompleteReasons(card.incomplete ?? []);
    if (described) return `结果不完整：${described}`;
    if (card.complete === false) {
      return "结果不完整，但这次没有记录到具体原因。";
    }
    return null;
  })();
  const truncationText = card.truncation
    ? `列表已截断：${describeTruncation(card.truncation)}`
    : null;

  const headingTitle =
    mode === "scalar"
      ? resolveScalarMetricHeading(
          card.title,
          state.status === "ready" ? state.payload.headers[0] ?? card.headers[0] : card.headers[0]
        )
      : resolveResultContextHeading(card.title, card.sourceSheets);

  const showSeparateSource =
    card.sourceSheets.length > 0 &&
    !card.sourceSheets.every((sheet) => headingTitle.includes(sheet));

  const showShapeBadge =
    mode !== "empty" && !(mode === "scalar" && state.status === "ready");

  const showCopyButton = state.status === "ready" && mode !== "empty";

  const handleCopy = () => {
    if (state.status !== "ready" || mode === "empty") return;
    const text = formatLocalResultClipboardText({
      mode,
      headers: state.payload.headers,
      rows: state.payload.rows
    });
    void navigator.clipboard?.writeText?.(text)?.catch(() => {});
    setCopied(true);
    if (copyTimerRef.current !== null) {
      window.clearTimeout(copyTimerRef.current);
    }
    copyTimerRef.current = window.setTimeout(() => {
      copyTimerRef.current = null;
      setCopied(false);
    }, 1400);
  };

  return (
    <section
      className="local-result-card"
      data-display-mode={mode}
      aria-label="本地查询结果"
    >
      <div className="local-result-card-head">
        <div className="local-result-card-title-group">
          <strong>{headingTitle}</strong>
          {showSeparateSource && (
            <span className="local-result-card-source">
              来源：{card.sourceSheets.join("、")}
            </span>
          )}
        </div>
        <div className="local-result-card-head-actions">
          {showShapeBadge && (
            <span className="local-result-card-shape">
              {effectiveRowCount} 行 × {effectiveColumnCount} 列
            </span>
          )}
          {showCopyButton && (
            <button
              type="button"
              className="local-result-card-copy"
              onClick={handleCopy}
              aria-label={mode === "scalar" ? "复制数值" : "复制结果表格"}
            >
              {copied ? "✓ 已复制" : mode === "scalar" ? "复制数值" : "复制表格"}
            </button>
          )}
        </div>
      </div>
      {incompleteText && (
        <p className="local-result-card-partial">{incompleteText}</p>
      )}
      {truncationText && (
        <p className="local-result-card-truncated">{truncationText}</p>
      )}
      {state.status === "loading" && (
        <p className="local-result-card-status" role="status">
          正在取回本机结果…
        </p>
      )}
      {state.status === "unavailable" && (
        <p className="local-result-card-status local-result-card-unavailable" role="status">
          结果已不可用（可能已过保留期，或本端已不再持有该任务的授权）。请重新发起查询。
        </p>
      )}
      {state.status === "ready" && (
        <LocalResultBody
          payload={state.payload}
          mode={mode}
          assistantNote={assistantNote}
        />
      )}
    </section>
  );
}

function LocalResultBody({
  payload,
  mode,
  assistantNote
}: {
  payload: SdkBridgeResultResponse;
  mode: LocalResultDisplayMode;
  assistantNote?: string | null;
}) {
  const warnings = payload.warnings.filter(
    (warning): warning is string => typeof warning === "string" && warning.trim().length > 0
  );
  const cleanNote = assistantNote?.trim() || "";

  if (mode === "empty") {
    const fallbackEmptyNote =
      payload.rows.length > 0
        ? "所选字段在当前范围内没有可参与计算的数值，请检查列位置或工作表范围。"
        : "当前查询条件下未匹配到符合要求的数据行，请检查筛选条件或数据区域。";
    return (
      <div className="local-result-card-empty" data-display-mode="empty">
        <p className="local-result-card-empty-note">
          {cleanNote || fallbackEmptyNote}
        </p>
        {warnings.length > 0 && (
          <ul className="local-result-card-warnings">
            {warnings.map((warning, index) => (
              <li key={`w-${index}`}>{warning}</li>
            ))}
          </ul>
        )}
        {payload.calculation && (
          <p className="local-result-card-calculation">{payload.calculation}</p>
        )}
      </div>
    );
  }

  const numericCols = payload.headers.map((_, colIndex) =>
    payload.rows.length > 0 &&
    payload.rows.every((row) => row[colIndex] == null || row[colIndex] === "" || isNumericResultCell(row[colIndex]))
  );

  return (
    <div className="local-result-card-table-wrap" data-display-mode={mode}>
      <table className="local-result-card-table" data-display-mode={mode}>
        <thead>
          <tr>
            {payload.headers.map((header, index) => (
              <th
                key={`h-${index}`}
                data-numeric={numericCols[index] ? "true" : undefined}
              >
                {header === null ? "" : String(header)}
              </th>
            ))}
          </tr>
        </thead>
        <tbody>
          {payload.rows.map((row, rowIndex) => (
            <tr key={`r-${rowIndex}`}>
              {row.map((cell, cellIndex) => (
                <td
                  key={`c-${rowIndex}-${cellIndex}`}
                  data-numeric={numericCols[cellIndex] ? "true" : undefined}
                >
                  {cell === null ? "" : String(cell)}
                </td>
              ))}
            </tr>
          ))}
        </tbody>
      </table>
      {warnings.length > 0 && (
        <ul className="local-result-card-warnings">
          {warnings.map((warning, index) => (
            <li key={`w-${index}`}>{warning}</li>
          ))}
        </ul>
      )}
      {(payload.calculation || cleanNote) && (
        <details className="local-result-card-meta">
          <summary className="local-result-card-meta-summary">
            {cleanNote ? "计算口径与说明" : "计算口径"}
          </summary>
          {payload.calculation && (
            <p className="local-result-card-calculation">{payload.calculation}</p>
          )}
          {cleanNote && (
            <p className="local-result-card-note">{cleanNote}</p>
          )}
        </details>
      )}
    </div>
  );
}

export default LocalResultCard;
