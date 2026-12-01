// @vitest-environment jsdom
import { act, cleanup, fireEvent, render, screen } from "@testing-library/react";
import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it, vi } from "vitest";
import type { ActivityLog } from "../hooks/useActivityProgress";
import { TaskProgressTimeline } from "./TaskProgressTimeline";

afterEach(() => cleanup());

it("普通聊天展开后只显示完成说明，不重复阶段和过时的准备文案", () => {
  const log: ActivityLog = {
    operationId: "chat", outcome: "completed", totalMs: 2100,
    steps: [{ id: "message-intent", label: "理解消息", phase: "intent", status: "completed",
      elapsedMs: 2100, note: "已理解并直接回复；未读取工作表",
      detail: "先判断是否需要工作簿上下文；尚未读取字段或数据。" }]
  };
  const view = render(<TaskProgressTimeline log={log} />);
  fireEvent.click(screen.getByRole("button", { name: "查看过程" }));
  expect(screen.getByText("已理解并直接回复；未读取工作表")).toBeTruthy();
  expect(screen.queryByText("理解消息")).toBeNull();
  expect(screen.queryByText(log.steps[0].detail!)).toBeNull();
  expect(view.container.querySelector(".activity-step-badges")).toBeNull();
  view.rerender(<TaskProgressTimeline log={{ ...log, outcome: "failed" }} />);
  expect(screen.getByText(log.steps[0].detail!)).toBeTruthy();
});

function sampleLog(): ActivityLog {
  return {
    operationId: "operation-timeline-test",
    totalMs: 10800,
    steps: [
      {
        id: "planning.tool.1.1",
        label: "已读取数据范围",
        elapsedMs: 420,
        phase: "planning",
        status: "completed",
        toolName: "read_range",
        actionType: "splitGroupAggregate",
        target: { file: "报表.xlsx", sheet: "sheet-dc1", range: "A1:W811" },
        facts: [
          { label: "结果", value: "811 行 × 23 列", style: "text" }
        ],
        trace: {
          id: "planning.tool.1.1:evidence",
          kind: "evidence",
          summary: "只读取已授权范围",
          basis: "工作表授权"
        }
      }
    ]
  };
}

describe("TaskProgressTimeline", () => {
  it("keeps an explicit question compact without hiding pause or recovery controls", () => {
    const log = { ...sampleLog(), outcome: "awaiting_input" as const };
    const view = render(<TaskProgressTimeline log={log} awaitingAnswer />);
    expect(screen.getByRole("button", { name: "查看过程" }).getAttribute("aria-expanded")).toBe("false");
    expect(view.container.querySelector('.task-progress-heading strong')?.textContent).toContain("等待你的回答");
    fireEvent.click(screen.getByRole("button", { name: "查看过程" }));
    expect(screen.getByText("read_range")).toBeTruthy();
    view.rerender(<TaskProgressTimeline log={log} awaitingAnswer />);
    expect(screen.getByRole("button", { name: "收起" }).getAttribute("aria-expanded")).toBe("true");
  });
  it("freezes the entire stopped segment even while backend status is unknown", () => {
    vi.useFakeTimers();
    try {
      vi.setSystemTime(2000);
      const { container } = render(<TaskProgressTimeline log={{ ...sampleLog(),
        timelineStartedAt: 1000, totalMs: 1000, excludedKind: "waiting",
        excludedSince: 2000, outcome: "awaiting_input" }} />);
      const before = container.textContent;
      act(() => vi.advanceTimersByTime(10000));
      expect(container.textContent).toBe(before);
      expect(vi.getTimerCount()).toBe(0);
    } finally { vi.useRealTimers(); }
  });

  it("keeps a live task running after its latest step has completed", () => {
    const { container } = render(<TaskProgressTimeline log={sampleLog()} live />);
    expect(container.querySelector(".task-progress-timeline")?.getAttribute("data-status")).toBe("progress");
    expect(container.querySelector(".task-progress-overall")?.textContent).toBe("进行中");
    expect(container.querySelector(".activity-steps > li")?.getAttribute("data-status")).toBe("completed");
  });

  it("shows pause and progress-wait time separately from foreground time", () => {
    const log = { ...sampleLog(), totalMs: 10000, pausedMs: 2000, waitingMs: 3000, outcome: "completed" as const };
    render(<TaskProgressTimeline log={log} />);
    /*
     * 正常结束后过程框收起成一行：**阶段结论 + 前台耗时**（5.0s = 10s − 2s 暂停 − 3s 等待）。
     * 计时分账没有变，只是标题从"执行过程 · N 步 · …"换成结论。
     */
    expect(screen.getByText("已完成 · 5.0s")).toBeTruthy();
    // 分账明细留在折叠区**外**：收起不该把"暂停/等待各多久"一起藏起来。
    expect(screen.getByText("暂停 2.0s · 等待进度 3.0s")).toBeTruthy();

    fireEvent.click(screen.getByRole("button", { name: "查看过程" }));
    expect(screen.getByText("执行过程 · 1 步 · 5.0s")).toBeTruthy();
  });

  it("keeps early continuation compact inside the original timeline", () => {
    const resume = vi.fn();
    const { container } = render(<TaskProgressTimeline log={sampleLog()} onContinue={resume} />);
    expect(screen.getByText("已暂停")).toBeTruthy();
    const button = screen.getByRole("button", { name: "继续分析" });
    expect(button.closest(".task-progress-actions")).not.toBeNull();
    expect(container.querySelector(".folder-resume-card, .pause-details")).toBeNull();
    expect(screen.queryByText(/尚未生成规划检查点/)).toBeNull();
    fireEvent.click(button);
    expect(resume).toHaveBeenCalledOnce();
  });

  it("labels the non-submitting interruption action as pause", () => {
    const pause = vi.fn();
    render(<TaskProgressTimeline log={sampleLog()} live onStop={pause} />);
    const button = screen.getByRole("button", { name: "暂停" });
    expect(button.getAttribute("type")).toBe("button");
    expect(screen.queryByRole("button", { name: "停止" })).toBeNull();
    fireEvent.click(button);
    expect(pause).toHaveBeenCalledOnce();
  });

  it("streams expanded during its live phase, then folds completed ordinary chat while keeping details expandable", () => {
    const log = { ...sampleLog(), defaultCollapsed: true, outcome: "completed" as const };
    const view = render(<TaskProgressTimeline log={{ ...log, outcome: undefined }} live />);
    expect(screen.getByRole("button", { name: "收起" }).getAttribute("aria-expanded")).toBe("true");
    expect(screen.getByText("read_range")).toBeTruthy();
    view.rerender(<TaskProgressTimeline log={log} />);
    expect(screen.getByRole("button", { name: "查看过程" }).getAttribute("aria-expanded")).toBe("false");
    expect(screen.queryByText("read_range")).toBeNull();
    fireEvent.click(screen.getByRole("button", { name: "查看过程" }));
    view.rerender(<TaskProgressTimeline log={{ ...log, totalMs: 12000 }} />);
    expect(screen.getByText("read_range")).toBeTruthy();
  });

  it.each(["failed", "awaiting_input", "warning", "interrupted"] as const)("does not fold %s even with a chat presentation flag", (outcome) => {
    render(<TaskProgressTimeline log={{ ...sampleLog(), outcome, defaultCollapsed: true }} />);
    expect(screen.getByRole("button", { name: "收起" }).getAttribute("aria-expanded")).toBe("true");
    expect(screen.getByText("read_range")).toBeTruthy();
  });

  it("is expanded by default and shows tools, actions, targets and facts", () => {
    render(<TaskProgressTimeline log={sampleLog()} />);

    expect(
      screen.getByRole("button", { name: "收起" }).getAttribute("aria-expanded")
    ).toBe("true");
    expect(screen.getByText("read_range")).toBeTruthy();
    expect(screen.getByText("splitGroupAggregate")).toBeTruthy();
    expect(
      screen.getByText("报表.xlsx › sheet-dc1!A1:W811")
    ).toBeTruthy();
    expect(screen.getByText("811 行 × 23 列")).toBeTruthy();
    expect(screen.getByText("判断：只读取已授权范围")).toBeTruthy();
    expect(
      screen.queryByRole("button", { name: /收起执行过程/ })
    ).toBeNull();
  });

  it("only collapses after the user chooses to collapse it", () => {
    render(<TaskProgressTimeline log={sampleLog()} />);

    fireEvent.click(screen.getByRole("button", { name: "收起" }));

    expect(
      screen.getByRole("button", { name: "查看过程" }).getAttribute("aria-expanded")
    ).toBe("false");
    expect(screen.queryByText("read_range")).toBeNull();
  });

  it("shows a deterministic fallback when all optional details are absent", () => {
    const log: ActivityLog = {
      totalMs: 50,
      steps: [
        {
          id: "minimal",
          label: "基础步骤",
          elapsedMs: 50,
          phase: "planning",
          status: "progress"
        }
      ]
    };

    render(<TaskProgressTimeline log={log} live />);

    expect(screen.getByText("基础步骤")).toBeTruthy();
    expect(screen.getAllByText("进行中").length).toBeGreaterThan(0);
  });

  it("labels a completed intent analysis as waiting for confirmation", () => {
    const log = sampleLog();
    log.outcome = "awaiting_input";

    render(<TaskProgressTimeline log={log} />);

    expect(screen.getByText(/需求分析过程 · 1 步/)).toBeTruthy();
    expect(screen.getByText("等待下一步操作")).toBeTruthy();
    expect(screen.queryByText("已完成")).toBeNull();
  });

  it("adds a bottom collapse control when the expanded content is long", () => {
    const originalDescriptor = Object.getOwnPropertyDescriptor(
      HTMLElement.prototype,
      "scrollHeight"
    );
    Object.defineProperty(HTMLElement.prototype, "scrollHeight", {
      configurable: true,
      get() {
        return this.classList.contains("task-progress-content-body") ? 600 : 0;
      }
    });

    try {
      render(<TaskProgressTimeline log={sampleLog()} />);

      fireEvent.click(
        screen.getByRole("button", { name: /收起执行过程/ })
      );

      expect(
        screen.getByRole("button", { name: "查看过程" }).getAttribute(
          "aria-expanded"
        )
      ).toBe("false");
      expect(screen.queryByText("read_range")).toBeNull();
    } finally {
      if (originalDescriptor) {
        Object.defineProperty(
          HTMLElement.prototype,
          "scrollHeight",
          originalDescriptor
        );
      } else {
        Reflect.deleteProperty(HTMLElement.prototype, "scrollHeight");
      }
    }
  });
});


it("distinguishes superseded segments and interrupted steps from real warnings", () => {
  const log: ActivityLog = { totalMs: 90, outcome: "awaiting_input", closedByFinish: ["interrupted"], steps: [
    { id: "interrupted", label: "规划阶段", status: "warning", elapsedMs: 90 },
    { id: "real-warning", label: "数据异常", status: "warning", elapsedMs: 10 }
  ] };
  render(<TaskProgressTimeline log={log} segment={{ continuesTask: true, onShowLater: () => {} }} />);
  expect(screen.getByText("本段已结束 · 已接续")).toBeTruthy();
  expect(screen.queryByText("等待下一步操作")).toBeNull();
  expect(screen.getByLabelText("本段已中断").textContent).toBe("Ⅱ");
  expect(screen.getByLabelText("需要注意").textContent).toBe("!");
  expect(screen.getByText(/接续过程 · 2 步/)).toBeTruthy();
});

it("identifies the model stage cleanly without reordering its completed tool calls or appending developer jargon", () => {
  const log: ActivityLog = { totalMs: 1000, steps: [
    { id: "planning.model", label: "正在生成操作方案", status: "progress", elapsedMs: 1000 },
    { id: "tool-1", label: "查询完成", status: "completed", elapsedMs: 30 }
  ] };
  const view = render(<TaskProgressTimeline log={log} live />);
  expect(screen.getByText("正在生成操作方案")).toBeTruthy();
  expect(view.container.textContent).not.toContain("整体阶段，包含工具调用");
  expect([...view.container.querySelectorAll(".activity-step-label")].map(el => el.textContent)).toEqual([
    "正在生成操作方案", "查询完成"
  ]);
});

it("only describes a write preview with completed preflight evidence", () => {
  render(<TaskProgressTimeline log={{ totalMs: 10, outcome: "awaiting_input", steps: [
    { id: "preflight-plan", label: "计划校验", elapsedMs: 10, status: "completed" }
  ] }} />);
  expect(screen.getByText("预览已生成 · 待确认写入")).toBeTruthy();
});

describe("限高与内部滚动（A 批）", () => {
  function scrollableBody(container: HTMLElement): HTMLElement {
    const body = container.querySelector<HTMLElement>(".task-progress-content-body");
    expect(body).not.toBeNull();
    return body!;
  }

  it("进行中默认 160px，靠内部滚动而不是把输入框挤出窗格", () => {
    const { container } = render(<TaskProgressTimeline log={sampleLog()} live />);
    const body = scrollableBody(container);
    expect(body.style.getPropertyValue("--process-panel-max-height")).toBe("160px");
    // 限高必须真的由 CSS 执行，不能只写在变量里没人读。
    expect(readFileSync("src/styles.css", "utf8")).toContain(
      "max-height: min(var(--process-panel-max-height, 560px), 46vh)"
    );
    expect(body.getAttribute("role")).toBe("group");
    // 可键盘滚动：没有 tabIndex 的滚动容器键盘用户根本进不去。
    expect(body.getAttribute("tabindex")).toBe("0");
  });

  it("用户要求看更多时才放宽到 420px，并能还原", () => {
    const originalDescriptor = Object.getOwnPropertyDescriptor(
      HTMLElement.prototype,
      "scrollHeight"
    );
    Object.defineProperty(HTMLElement.prototype, "scrollHeight", {
      configurable: true,
      get() {
        return this.classList.contains("task-progress-content-body") ? 900 : 0;
      }
    });
    try {
      const { container } = render(<TaskProgressTimeline log={sampleLog()} live />);
      const body = scrollableBody(container);
      fireEvent.click(screen.getByRole("button", { name: "多显示几行" }));
      expect(body.style.getPropertyValue("--process-panel-max-height")).toBe("420px");
      fireEvent.click(screen.getByRole("button", { name: "还原高度" }));
      expect(body.style.getPropertyValue("--process-panel-max-height")).toBe("160px");
    } finally {
      if (originalDescriptor) {
        Object.defineProperty(HTMLElement.prototype, "scrollHeight", originalDescriptor);
      } else {
        Reflect.deleteProperty(HTMLElement.prototype, "scrollHeight");
      }
    }
  });

  it("正常结束后收起成一行阶段结论 + 耗时，且不把阅读位置顶走", () => {
    const scrollIntoView = vi.fn();
    (Element.prototype as unknown as { scrollIntoView: () => void }).scrollIntoView = scrollIntoView;
    try {
      const originalDescriptor = Object.getOwnPropertyDescriptor(
        HTMLElement.prototype,
        "scrollHeight"
      );
      Object.defineProperty(HTMLElement.prototype, "scrollHeight", {
        configurable: true,
        get() {
          return this.classList.contains("task-progress-content-body") ? 600 : 0;
        }
      });
      try {
        render(<TaskProgressTimeline log={{ ...sampleLog(), outcome: "completed" }} live />);
        fireEvent.click(screen.getByRole("button", { name: "收起" }));
        expect(screen.getByText("已完成 · 10.8s")).toBeTruthy();
        // 关键：收起**不许**替用户决定"现在该看哪"。
        expect(scrollIntoView).not.toHaveBeenCalled();
      } finally {
        if (originalDescriptor) {
          Object.defineProperty(HTMLElement.prototype, "scrollHeight", originalDescriptor);
        } else {
          Reflect.deleteProperty(HTMLElement.prototype, "scrollHeight");
        }
      }
    } finally {
      Reflect.deleteProperty(Element.prototype, "scrollIntoView");
    }
  });

  it("用户上翻内部日志后给出回到最新步骤的入口，贴底时不出现", () => {
    const { container } = render(<TaskProgressTimeline log={sampleLog()} live />);
    const body = scrollableBody(container);
    Object.defineProperties(body, {
      scrollHeight: { configurable: true, value: 900 },
      clientHeight: { configurable: true, value: 160 }
    });
    body.scrollTop = 700;
    expect(screen.queryByRole("button", { name: /最新步骤/ })).toBeNull();

    body.scrollTop = 100;
    fireEvent.scroll(body);
    const jump = screen.getByRole("button", { name: /最新步骤/ });
    // 还在跑 ⇒ 说"有新进展"；停下之后同一个位置说"回到底部"。
    expect(jump.textContent).toBe("有新进展");

    fireEvent.click(jump);
    expect(body.scrollTop).toBe(900);
    expect(screen.queryByRole("button", { name: /最新步骤/ })).toBeNull();
  });

  it("等待回答时状态栏说的是「等待你的回答」，而不是通用的等待下一步", () => {
    render(<TaskProgressTimeline log={{ ...sampleLog(), outcome: "awaiting_input" }} awaitingAnswer />);
    expect(screen.getByText("等待你的回答")).toBeTruthy();
    expect(screen.queryByText("等待下一步操作")).toBeNull();
  });

  it("区分只读分析期与写入期脉冲语义，渲染 2px 进度丝，且正常步折叠 L2 审计而异常步自动展开", () => {
    const writeLog: ActivityLog = {
      totalMs: 3200,
      steps: [
        { id: "s1", label: "读取汇总来源", phase: "planning", status: "completed", elapsedMs: 900, toolName: "query_table" },
        { id: "s2", label: "写入目标表", phase: "executing", status: "progress", elapsedMs: 2300, current: 3, total: 5, unit: "actions" }
      ]
    };
    const { container, rerender } = render(<TaskProgressTimeline log={writeLog} live />);
    expect(container.querySelector(".task-progress-timeline")?.getAttribute("data-live-tone")).toBe("writing");
    const hairline = container.querySelector<HTMLElement>(".task-progress-hairline > i");
    expect(hairline).not.toBeNull();
    expect(hairline?.style.width).toBe("60%");

    const completedAudit = container.querySelector<HTMLDetailsElement>(".activity-step-audit");
    expect(completedAudit).not.toBeNull();
    expect(completedAudit?.open).toBe(false);

    rerender(
      <TaskProgressTimeline
        log={{
          totalMs: 3500,
          outcome: "failed",
          steps: [
            { id: "s1", label: "读取失败", phase: "planning", status: "failed", elapsedMs: 500, detail: "目标区域已变更" }
          ]
        }}
      />
    );
    const failedAudit = container.querySelector<HTMLDetailsElement>(".activity-step-audit");
    expect(failedAudit?.open).toBe(true);
  });

  it("仿 Antigravity 四阶段编排：运行中在对应步骤下展示 6 行代码微视窗与流光焦点，下一步自动收为芯片，完成后顶栏保留一键代码抽屉", () => {
    const tenLineCode = Array.from({ length: 10 }, (_, idx) => `step_${idx} = ${idx}`).join("\n");
    const pyRunning = {
      codeId: "code_py_agy",
      attemptId: "att_1",
      stage: "running" as const,
      code: tenLineCode,
      complete: true,
      truncated: false,
      gap: false,
      executedVersion: 1,
      version: 1,
      codeRetained: true
    };

    // 阶段 ②：Python 步骤正在沙箱运行 → checklist 模式 + 节点下方内联 6 行微视窗 + 底部流光焦点栏
    const { container, rerender } = render(
      <TaskProgressTimeline
        live
        log={{
          operationId: "turn-py-1",
          totalMs: 1200,
          steps: [
            { id: "s1", label: "读取授权数据", status: "completed", elapsedMs: 300 },
            { id: "s2", label: "隔离沙箱运行 Python 分析", status: "progress", elapsedMs: 900, pythonCode: pyRunning }
          ]
        }}
      />
    );

    expect(container.querySelector(".task-progress-timeline")?.getAttribute("data-stream-mode")).toBe("checklist");
    expect(container.querySelector(".task-progress-live-focus")?.textContent).toContain(
      "正在无网络隔离沙箱内执行 Python 分析"
    );
    const inlineBlock = container.querySelector(".activity-steps > li:nth-child(2) .python-code-block");
    expect(inlineBlock).not.toBeNull();
    expect(inlineBlock?.querySelector(".python-code-body")?.textContent?.split("\n")).toHaveLength(6);
    expect(inlineBlock?.querySelector(".python-code-more")?.textContent).toContain("还有 4 行未展开");

    // 阶段 ③：Python 算完进入下一步「写入汇总表」→ Python 步自动收为芯片，不占高
    const pyDone = { ...pyRunning, stage: "analysis_completed" as const };
    rerender(
      <TaskProgressTimeline
        live
        log={{
          operationId: "turn-py-1",
          totalMs: 1800,
          steps: [
            { id: "s1", label: "读取授权数据", status: "completed", elapsedMs: 300 },
            { id: "s2", label: "Python 沙箱分析已完成", status: "completed", elapsedMs: 1000, pythonCode: pyDone },
            { id: "s3", label: "写入汇总表并回读", phase: "executing", status: "progress", elapsedMs: 500 }
          ]
        }}
      />
    );
    expect(container.querySelector(".python-code-block")).toBeNull();
    const stepChip = container.querySelector<HTMLButtonElement>(".python-step-chip");
    expect(stepChip?.textContent).toContain("10 行 · 查看代码");

    // 阶段 ④：整轮任务正常完成 → 顶栏单行收拢，同时直接露出 `</> Python 代码 (10行)` 一键抽屉
    rerender(
      <TaskProgressTimeline
        log={{
          operationId: "turn-py-1",
          outcome: "completed",
          totalMs: 2300,
          steps: [
            { id: "s1", label: "读取授权数据", status: "completed", elapsedMs: 300 },
            { id: "s2", label: "Python 沙箱分析已完成", status: "completed", elapsedMs: 1000, pythonCode: pyDone },
            { id: "s3", label: "写入汇总表并回读", phase: "executing", status: "completed", elapsedMs: 1000 }
          ]
        }}
      />
    );
    expect(container.querySelector(".task-progress-timeline")?.getAttribute("data-folded")).toBe("true");
    const headerPill = container.querySelector<HTMLButtonElement>(".task-progress-python-pill");
    expect(headerPill?.textContent).toContain("Python 代码 (10行)");
    expect(container.querySelector(".task-progress-settled-python")).toBeNull();

    fireEvent.click(headerPill!);
    const settledDrawer = container.querySelector(".task-progress-settled-python .python-code-block");
    expect(settledDrawer).not.toBeNull();
    expect(settledDrawer?.querySelector(".python-code-body")?.textContent?.split("\n")).toHaveLength(10);
    expect(settledDrawer?.textContent).toContain("已运行");
  });

  it("单步与多步运行中全程实时展示总耗时与每步独立读秒，CSS 不隐藏 lightweight 顶栏秒表", () => {
    const css = readFileSync("src/styles.css", "utf8");
    expect(css).not.toMatch(
      /\.task-progress-timeline\.is-live\[data-stream-mode="lightweight"\]\s*>\s*\.task-progress-header\s*\{[\s\S]*?display:\s*none/
    );

    vi.useFakeTimers();
    try {
      vi.setSystemTime(10_000);
      const { container, rerender } = render(
        <TaskProgressTimeline
          live
          log={{
            timelineStartedAt: 10_000,
            totalMs: 0,
            steps: [
              { id: "s1", label: "理解需求", phase: "intent", status: "started", elapsedMs: 0, startedAt: 10_000 }
            ]
          }}
        />
      );
      expect(container.querySelector(".task-progress-heading strong")?.textContent).toContain("0.1s");
      expect(container.querySelector(".activity-step-duration.is-live")?.textContent).toBe("0.1s");

      act(() => vi.advanceTimersByTime(1400));
      expect(container.querySelector(".task-progress-heading strong")?.textContent).toContain("1.4s");
      expect(container.querySelector(".activity-step-duration.is-live")?.textContent).toBe("1.4s");

      rerender(
        <TaskProgressTimeline
          live
          log={{
            timelineStartedAt: 10_000,
            totalMs: 1400,
            steps: [
              { id: "s1", label: "理解需求", phase: "intent", status: "completed", elapsedMs: 1400 },
              { id: "s2", label: "生成方案", phase: "planning", status: "progress", elapsedMs: 0, startedAt: 11_400 }
            ]
          }}
        />
      );
      act(() => vi.advanceTimersByTime(600));
      const stepDurations = [...container.querySelectorAll(".activity-step-duration")].map((el) => el.textContent);
      expect(stepDurations).toEqual(["1.4s", "0.6s"]);
    } finally {
      vi.useRealTimers();
    }
  });

  it("暂停与取消双闭环：运行中并列显示「暂停」与「取消」，已暂停显示「取消」与「继续分析」，取消后自动收拢为「已取消 · Xs」并提供一键「重试」", () => {
    const onStop = vi.fn();
    const onCancel = vi.fn();
    const onContinue = vi.fn();
    const onCancelPaused = vi.fn();
    const onRetry = vi.fn();
    const { container, rerender } = render(
      <TaskProgressTimeline
        live
        onStop={onStop}
        onCancel={onCancel}
        log={{
          timelineStartedAt: 1000,
          totalMs: 22_200,
          steps: [{ id: "message-intent", label: "理解消息", phase: "intent", status: "progress", elapsedMs: 22_200 }]
        }}
      />
    );
    fireEvent.click(screen.getByRole("button", { name: "暂停" }));
    expect(onStop).toHaveBeenCalledOnce();
    fireEvent.click(screen.getByRole("button", { name: "取消" }));
    expect(onCancel).toHaveBeenCalledOnce();

    rerender(
      <TaskProgressTimeline
        onContinue={onContinue}
        onCancelPaused={onCancelPaused}
        log={{
          timelineStartedAt: 1000,
          totalMs: 22_228,
          outcome: "awaiting_input",
          steps: [{ id: "message-intent", label: "理解消息", phase: "intent", status: "warning", elapsedMs: 22_200 }]
        }}
      />
    );
    fireEvent.click(screen.getByRole("button", { name: "取消" }));
    expect(onCancelPaused).toHaveBeenCalledOnce();

    rerender(
      <TaskProgressTimeline
        onRetry={onRetry}
        log={{
          timelineStartedAt: 1000,
          totalMs: 22_228,
          outcome: "cancelled",
          steps: [{ id: "message-intent", label: "理解消息", phase: "intent", status: "cancelled", elapsedMs: 22_200 }]
        }}
      />
    );
    const root = container.querySelector(".task-progress-timeline")!;
    expect(root.getAttribute("data-expanded")).toBe("false");
    expect(container.querySelector(".task-progress-heading strong")?.textContent).toBe("已取消 · 22.2s");
    expect(container.textContent).not.toContain("暂停 0ms");
    expect(container.textContent).not.toContain("等待进度");
    fireEvent.click(screen.getByRole("button", { name: "重试" }));
    expect(onRetry).toHaveBeenCalledOnce();
  });

  it("双层执行透明：运行中直出步骤说明/判断依据并内联展示 4~5 行思考微视窗，完成后自动收拢并提供顶栏思考抽屉", () => {
    const thinkingLive = {
      streamId: "think_plan_1",
      stage: "streaming" as const,
      version: 2,
      text: "先核对订单表字段：\nB列为金额，准备调用 query_table 做聚合汇总。",
      chars: 37,
      textRetained: true,
      truncated: false
    };
    const { container, rerender } = render(
      <TaskProgressTimeline
        live
        log={{
          timelineStartedAt: 1000,
          totalMs: 3200,
          steps: [
            {
              id: "planning.model",
              label: "正在生成操作方案",
              phase: "planning",
              status: "progress",
              elapsedMs: 3200,
              note: "正在结合已授权表结构（订单表）推导分析步骤",
              toolName: "query_table",
              target: { sheet: "订单表", range: "B1:B5" },
              facts: [{ label: "授权表", value: "订单表" }],
              trace: {
                id: "planning.model:understanding",
                kind: "understanding",
                summary: "锁定订单表金额列进行求和",
                basis: "订单表!B1:B5"
              },
              thinking: thinkingLive
            }
          ]
        }}
      />
    );

    // 第一层：运行中步骤说明、目标、工具与判断依据默认行内直出，不展开突兀的「依据 / 理解」二级折叠壳
    expect(container.querySelector(".activity-step-note")?.textContent).toContain("正在结合已授权表结构");
    expect(container.querySelector<HTMLDetailsElement>(".activity-step-audit")?.open).toBe(false);
    expect(container.querySelector(".activity-step-audit")?.classList.contains("is-live-quiet")).toBe(true);
    expect(container.textContent).toContain("判断：锁定订单表金额列进行求和");
    expect(container.querySelector(".activity-step-inline-facts")?.textContent).toContain("query_table");

    // 第二层：运行中自动展开 4~5 行思考微视窗，底部焦点栏同步反映最新思考行
    const liveThinkingBox = container.querySelector(".thinking-stream-block");
    expect(liveThinkingBox).not.toBeNull();
    expect(liveThinkingBox?.textContent).toContain("B列为金额，准备调用 query_table 做聚合汇总");
    expect(container.querySelector(".task-progress-live-focus")?.textContent).toContain("正在思考：B列为金额");

    // 步骤推进到下一步后：上一步的思考框与依据自动收拢为紧凑芯片
    rerender(
      <TaskProgressTimeline
        live
        log={{
          timelineStartedAt: 1000,
          totalMs: 4500,
          steps: [
            {
              id: "planning.model",
              label: "正在生成操作方案",
              phase: "planning",
              status: "completed",
              elapsedMs: 3500,
              trace: {
                id: "planning.model:understanding",
                kind: "understanding",
                summary: "锁定订单表金额列进行求和",
                basis: "订单表!B1:B5"
              },
              thinking: { ...thinkingLive, stage: "completed", version: 3 }
            },
            {
              id: "bridge.query_table:op_1",
              label: "正在本机执行数据查询",
              phase: "planning",
              status: "started",
              elapsedMs: 1000,
              toolName: "query_table",
              target: { sheet: "订单表", range: "B1:B5" }
            }
          ]
        }}
      />
    );
    expect(container.querySelector(".thinking-stream-block")).toBeNull();
    expect(container.querySelector<HTMLDetailsElement>(".activity-step-audit")?.open).toBe(false);
    expect(screen.getByRole("button", { name: /思考过程 \(37字\)/ })).toBeTruthy();

    // 整轮完成后：过程卡自动收拢，顶栏提供一键「💭 思考过程 (37字)」抽屉
    rerender(
      <TaskProgressTimeline
        log={{
          timelineStartedAt: 1000,
          totalMs: 4800,
          outcome: "completed",
          steps: [
            {
              id: "planning.model",
              label: "模型已给出本轮结果",
              phase: "planning",
              status: "completed",
              elapsedMs: 3500,
              thinking: { ...thinkingLive, stage: "completed", version: 3 }
            }
          ]
        }}
      />
    );
    expect(container.querySelector(".task-progress-timeline")?.getAttribute("data-expanded")).toBe("false");
    const settledThinkingPill = screen.getByRole("button", { name: /思考过程 \(37字\)/ });
    fireEvent.click(settledThinkingPill);
    expect(container.querySelector(".task-progress-settled-thinking .thinking-stream-block")?.textContent).toContain("先核对订单表字段");
  });

  it("Antigravity 原生流：多步运行期将暂停/取消收口至底部流光焦点栏，步骤单行点击展开细项，完成后显示极简步骤数足迹", () => {
    const onStop = vi.fn();
    const onCancel = vi.fn();
    const { container, rerender } = render(
      <TaskProgressTimeline
        live
        onStop={onStop}
        onCancel={onCancel}
        log={{
          timelineStartedAt: 1000,
          totalMs: 3600,
          steps: [
            {
              id: "read-schemas",
              label: "读取已授权表结构",
              phase: "preflight",
              status: "completed",
              elapsedMs: 51,
              note: "已识别「订单表」（4 行 · 字段：会员编号、金额）",
              detail: "本地扫描 A1:B5 表头元数据，未上传原始数据行"
            },
            {
              id: "query",
              label: "执行本地查询",
              phase: "planning",
              status: "progress",
              elapsedMs: 1200,
              toolName: "query_table",
              target: { sheet: "订单表", range: "A1:B5" },
              note: "正在本地扫描 4 行数据"
            }
          ]
        }}
      />
    );

    // 底部流光焦点栏承载实时说明与同行「暂停 / 取消」，顶栏不重复渲染第二套按钮
    const focusBar = container.querySelector(".task-progress-live-focus");
    expect(focusBar).not.toBeNull();
    expect(focusBar?.querySelector(".task-progress-focus-controls")?.textContent).toContain("暂停");
    expect(focusBar?.querySelector(".task-progress-focus-controls")?.textContent).toContain("取消");
    expect(screen.getAllByRole("button", { name: "暂停" })).toHaveLength(1);
    expect(screen.getAllByRole("button", { name: "取消" })).toHaveLength(1);

    // 点击单行步骤可按需展开左竖线细项
    expect(container.querySelector(".activity-step-expanded-detail")).toBeNull();
    const firstRow = container.querySelector(".agy-single-line-row.is-expandable")!;
    fireEvent.click(firstRow);
    expect(container.querySelector(".activity-step-expanded-detail")?.textContent).toContain("未上传原始数据行");

    // 完成后自动收拢为极简一行足迹（含步骤数，点击标题行即可展开）
    rerender(
      <TaskProgressTimeline
        log={{
          timelineStartedAt: 1000,
          totalMs: 4200,
          outcome: "completed",
          steps: [
            { id: "s1", label: "读取已授权表结构", status: "completed", elapsedMs: 51 },
            { id: "s2", label: "执行本地查询", status: "completed", elapsedMs: 1200 }
          ]
        }}
      />
    );
    expect(container.querySelector(".task-progress-timeline")?.getAttribute("data-folded")).toBe("true");
    expect(container.querySelector(".task-progress-step-count")?.textContent).toContain("2 个步骤");
    fireEvent.click(container.querySelector(".task-progress-heading.is-clickable-trace")!);
    expect(container.querySelector(".task-progress-timeline")?.getAttribute("data-expanded")).toBe("true");
  });

  it("防止长说明挤压「正在生成操作方案」步骤标题：全局提供 .sr-only 且活跃步不重复渲染已在底部焦点栏展示的说明", () => {
    const cssText = readFileSync("src/styles.css", "utf8");
    expect(cssText).toContain(".sr-only {");
    expect(cssText).toMatch(/\.agy-single-line-row \.activity-step-label\s*\{[^}]*flex:\s*0 0 auto/s);

    const { container } = render(
      <TaskProgressTimeline
        live
        log={{
          timelineStartedAt: 1000,
          totalMs: 6100,
          steps: [
            { id: "s1", label: "读取已授权表结构", status: "completed", elapsedMs: 51 },
            {
              id: "planning.model",
              label: "正在生成操作方案",
              phase: "planning",
              status: "progress",
              elapsedMs: 6000,
              note: "正在结合已授权表结构（会员表）推导分析与工具调用步骤",
              trace: {
                id: "planning.model:understanding",
                kind: "understanding",
                summary: "已锁定 1 张已授权工作表结构，按表头元数据推理下一步动作"
              }
            }
          ]
        }}
      />
    );

    const activeLi = container.querySelector('li[data-current="true"]')!;
    expect(activeLi.querySelector(".activity-step-label")?.textContent).toBe("正在生成操作方案");
    // 活跃步不重复塞入已在底部流光栏显示的同文副标题，避免把主标题挤成「正在生成...」
    expect(activeLi.querySelector(".activity-step-inline-summary")).toBeNull();
    expect(container.querySelector(".task-progress-live-focus")?.textContent).toContain(
      "正在结合已授权表结构（会员表）推导分析与工具调用步骤"
    );
  });
});
