import {
  THINKING_STREAM_UNAVAILABLE_NOTE,
  type ThinkingStreamArtifact
} from "@excel-bro/core/thinkingStreamArtifact";
import { useLayoutEffect, useRef } from "react";

interface ThinkingStreamBlockProps {
  artifact: ThinkingStreamArtifact;
  live?: boolean;
  open?: boolean;
  previewLines?: number;
  expandedView?: boolean;
  elapsedLabel?: string | null;
  onToggle?: () => void;
}

/**
 * Antigravity 原生风格左导轨无框思考流：
 * - 流式生成期：`▾ 正在思考…`（流光文字 + 右侧读秒）+ 左侧细竖线承载 4~5 行柔和正文，无外框嵌套；
 * - 思考结束后：自动收为单行 `▸ 已思考 · N字`，点击整行随时展开/收起回看。
 */
export function ThinkingStreamBlock({
  artifact,
  live = false,
  open = true,
  previewLines = 5,
  expandedView = false,
  elapsedLabel = null,
  onToggle
}: ThinkingStreamBlockProps) {
  const bodyRef = useRef<HTMLDivElement>(null);
  const stickBottomRef = useRef(true);

  const handleScroll = () => {
    const el = bodyRef.current;
    if (!el) return;
    const distance = el.scrollHeight - el.scrollTop - el.clientHeight;
    stickBottomRef.current = distance <= 20;
  };

  useLayoutEffect(() => {
    if (!open) return;
    const el = bodyRef.current;
    if (!el || !stickBottomRef.current) return;
    el.scrollTop = el.scrollHeight;
  }, [open, artifact.text, artifact.version]);

  const hasText = artifact.text.trim().length > 0;
  const streaming = live && artifact.stage === "streaming";
  const charMeta =
    artifact.chars > 0
      ? `${artifact.chars}字${artifact.truncated ? " · 已截断" : ""}`
      : "";
  const collapsedTitle = charMeta ? `已思考 · ${charMeta}` : "已思考";

  return (
    <div
      className={
        "thinking-stream-rail" +
        (open ? " is-open" : " is-collapsed") +
        (streaming ? " is-streaming" : "") +
        (expandedView ? " is-expanded-view" : "")
      }
      data-stage={artifact.stage}
      style={{
        ["--thinking-preview-lines" as string]: String(previewLines)
      }}
    >
      <button
        type="button"
        className="thinking-stream-trigger"
        aria-expanded={open}
        aria-label={streaming ? "正在思考" : `思考过程${charMeta ? ` (${charMeta})` : ""}`}
        onClick={onToggle}
      >
        <span className="thinking-stream-trigger-main">
          <span className="thinking-stream-chevron" aria-hidden="true">
            {open ? "▾" : "▸"}
          </span>
          <span
            className={
              "thinking-stream-label" + (streaming ? " agy-live-shimmer" : "")
            }
          >
            {streaming ? "正在思考…" : collapsedTitle}
          </span>
          {streaming && charMeta && (
            <small className="thinking-stream-meta">{charMeta}</small>
          )}
        </span>
        {streaming && elapsedLabel && (
          <span className="thinking-stream-elapsed">{elapsedLabel}</span>
        )}
      </button>

      {open && (
        <div
          ref={bodyRef}
          className={
            "thinking-stream-body" +
            (streaming ? " thinking-stream-block is-streaming" : " thinking-stream-block")
          }
          onScroll={handleScroll}
          role="log"
          aria-live={streaming ? "polite" : undefined}
          aria-label="模型思考过程"
        >
          {hasText ? (
            <p className="thinking-stream-text">{artifact.text}</p>
          ) : (
            <p className="thinking-stream-unavailable">
              {THINKING_STREAM_UNAVAILABLE_NOTE}
            </p>
          )}
        </div>
      )}
    </div>
  );
}

export default ThinkingStreamBlock;
