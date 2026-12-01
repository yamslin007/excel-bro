// @vitest-environment jsdom
import { act, createElement } from "react";
import { createRoot } from "react-dom/client";
import { afterEach, describe, expect, it } from "vitest";
import TaskProgressTimeline from "../../excel-addin/src/components/TaskProgressTimeline";
import { advanceWpsActivity, finishWpsActivity, startWpsActivity } from "./wpsActivityLog";

(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;

let cleanupFns: Array<() => void> = [];
afterEach(() => {
  cleanupFns.forEach((fn) => fn());
  cleanupFns = [];
});

describe("WPS 端 Antigravity 式 Python 里程碑流对齐", () => {
  it("WPS 活动日志驱动下：沙箱运行期展示 6 行微视窗与流光焦点，写表期收为芯片，完成后顶栏保留一键代码入口", async () => {
    const container = document.createElement("div");
    document.body.appendChild(container);
    const root = createRoot(container);
    cleanupFns.push(() => {
      act(() => root.unmount());
      container.remove();
    });

    const code = Array.from({ length: 12 }, (_, i) => `df_${i} = ${i}`).join("\n");
    let log = startWpsActivity(
      { id: "read", label: "读取已授权表结构", operationId: "wps-turn-py", sequence: 1, status: "completed" },
      100
    );
    log = advanceWpsActivity(
      log,
      {
        id: "py",
        label: "隔离沙箱执行 Python 分析",
        operationId: "wps-turn-py",
        sequence: 2,
        status: "progress",
        pythonCode: {
          codeId: "wps_code_1",
          attemptId: "att_wps_1",
          stage: "running",
          version: 1,
          executedVersion: 1,
          code,
          complete: true
        }
      },
      100,
      900
    );

    await act(async () => {
      root.render(createElement(TaskProgressTimeline, { log, live: true }));
    });
    expect(container.querySelector(".task-progress-live-focus")?.textContent).toContain(
      "正在无网络隔离沙箱内执行 Python 分析"
    );
    expect(container.querySelector(".python-code-body")?.textContent?.split("\n")).toHaveLength(6);

    // 交棒写表阶段：Python 步骤完成，后续写入步骤进入 progress
    log = advanceWpsActivity(
      log,
      {
        id: "py",
        label: "Python 分析完成",
        operationId: "wps-turn-py",
        sequence: 3,
        status: "completed",
        pythonCode: {
          codeId: "wps_code_1",
          attemptId: "att_wps_1",
          stage: "analysis_completed",
          version: 1,
          executedVersion: 1,
          code,
          complete: true
        }
      },
      100,
      1400
    );
    log = advanceWpsActivity(
      log,
      {
        id: "write",
        label: "写入汇总表并回读",
        phase: "executing",
        operationId: "wps-turn-py",
        sequence: 4,
        status: "progress"
      },
      100,
      1600
    );

    await act(async () => {
      root.render(createElement(TaskProgressTimeline, { log, live: true }));
    });
    expect(container.querySelector(".python-code-block")).toBeNull();
    expect(container.querySelector(".python-step-chip")?.textContent).toContain("12 行 · 查看代码");

    // 完成终态：自动收拢并露出顶栏一键代码胶囊
    const settled = finishWpsActivity(log, "completed", 100, 2100);
    await act(async () => {
      root.render(createElement(TaskProgressTimeline, { log: settled, live: false }));
    });
    const pill = container.querySelector<HTMLButtonElement>(".task-progress-python-pill");
    expect(pill?.textContent).toContain("Python 代码 (12行)");
    await act(async () => {
      pill?.click();
    });
    expect(container.querySelector(".task-progress-settled-python .python-code-body")?.textContent?.split("\n")).toHaveLength(12);
  });
});
