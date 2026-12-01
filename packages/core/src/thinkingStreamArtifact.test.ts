import { describe, expect, it } from "vitest";
import {
  applyThinkingStreamEvent,
  DEFAULT_THINKING_STREAM_LIMITS,
  latestThinkingFocusLine,
  latestThinkingStream,
  stepInlineThinkingDisplay
} from "./thinkingStreamArtifact";

describe("thinkingStreamArtifact", () => {
  it("merges streaming deltas monotonically, deduplicates replays, and seals completed stage", () => {
    let art = applyThinkingStreamEvent(null, {
      streamId: "think_1",
      stage: "streaming",
      version: 1,
      delta: "先检查订单表结构："
    });
    expect(art.text).toBe("先检查订单表结构：");
    expect(art.stage).toBe("streaming");

    // 重复帧不会拼两遍
    art = applyThinkingStreamEvent(art, {
      streamId: "think_1",
      stage: "streaming",
      version: 1,
      delta: "先检查订单表结构："
    });
    expect(art.text).toBe("先检查订单表结构：");

    art = applyThinkingStreamEvent(art, {
      streamId: "think_1",
      stage: "streaming",
      version: 2,
      delta: "\nB列为金额列，准备汇总。"
    });
    expect(art.text).toBe("先检查订单表结构：\nB列为金额列，准备汇总。");
    expect(latestThinkingFocusLine(art)).toBe("B列为金额列，准备汇总。");

    art = applyThinkingStreamEvent(art, {
      streamId: "think_1",
      stage: "completed",
      version: 3,
      chars: art.text.length
    });
    expect(art.stage).toBe("completed");
    expect(art.text).toContain("B列为金额列");
  });

  it("auto-expands as peek while live on current step and auto-folds to chip once step advances or settles", () => {
    const art = applyThinkingStreamEvent(
      null,
      { streamId: "think_2", stage: "streaming", version: 1, delta: "正在核对字段口径…" },
      DEFAULT_THINKING_STREAM_LIMITS
    );

    expect(
      stepInlineThinkingDisplay({
        artifact: art,
        isCurrentStep: true,
        hasLaterStep: false,
        live: true,
        userExpanded: null
      })
    ).toBe("peek");

    // 进入下一步后自动收拢
    expect(
      stepInlineThinkingDisplay({
        artifact: art,
        isCurrentStep: false,
        hasLaterStep: true,
        live: true,
        userExpanded: null
      })
    ).toBe("chip");

    // 整轮结束后自动收拢，但用户手动点开优先
    expect(
      stepInlineThinkingDisplay({
        artifact: { ...art, stage: "completed" },
        isCurrentStep: false,
        hasLaterStep: false,
        live: false,
        userExpanded: null
      })
    ).toBe("chip");
    expect(
      stepInlineThinkingDisplay({
        artifact: { ...art, stage: "completed" },
        isCurrentStep: false,
        hasLaterStep: false,
        live: false,
        userExpanded: true
      })
    ).toBe("peek");
    expect(latestThinkingStream([{ thinking: art }])?.streamId).toBe("think_2");
  });
});
