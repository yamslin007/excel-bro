// @vitest-environment jsdom
import { act, type ReactElement } from "react";
import { createRoot } from "react-dom/client";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { listModels, getModelSettings } from "../../excel-addin/src/api";
import { getWpsApplication } from "./wpsHost";
import type { WpsTurnResult } from "./wpsReadonlyAgent";

vi.mock("./wpsReadonlyAgent", async (importOriginal) => {
  const actual = await importOriginal<typeof import("./wpsReadonlyAgent")>();
  return {
    ...actual,
    runWpsReadonlyTurn: vi.fn(),
    resumeWpsPlanning: vi.fn()
  };
});

vi.mock("./wpsPlanningStream", async (importOriginal) => {
  const actual = await importOriginal<typeof import("./wpsPlanningStream")>();
  return {
    ...actual,
    getWpsPlanningTaskStatus: vi.fn(),
    getWpsPlanningTaskEvents: vi.fn(async () => {
      throw new TypeError("Failed to fetch");
    })
  };
});

vi.mock("../../excel-addin/src/api", async (importOriginal) => {
  const actual = await importOriginal<typeof import("../../excel-addin/src/api")>();
  const discovery = await import("./wpsPendingDiscovery.testHost");
  const gate = await import("@excel-bro/core/testNetworkGate");
  return {
    ...actual,
    ...discovery.pendingDiscoveryApiStubs(),
    pollSdkBridgeTool: vi.fn(gate.guardNetworkSeam(actual.pollSdkBridgeTool)),
    pausePlanningTask: vi.fn(gate.guardNetworkSeam(actual.pausePlanningTask)),
    validatePlan: vi.fn(gate.guardNetworkSeam(actual.validatePlan)),
    checkIntent: vi.fn(),
    understandMessage: vi.fn(async () => ({ kind: "needs_workbook_context", summary: "需要字段结构", provider: "model" })),
    listModels: vi.fn(),
    getModelSettings: vi.fn()
  };
});

vi.mock("./wpsHost", async (importOriginal) => {
  const actual = await importOriginal<typeof import("./wpsHost")>();
  return { ...actual, getWpsApplication: vi.fn(() => ({})) };
});

const { default: WpsAgentPanel } = await import("./WpsAgentPanel");
const { runWpsReadonlyTurn } = await import("./wpsReadonlyAgent");

(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
if (!Element.prototype.scrollIntoView) {
  Element.prototype.scrollIntoView = () => undefined;
}

const listModelsMock = vi.mocked(listModels);
const getModelSettingsMock = vi.mocked(getModelSettings);
const runTurnMock = vi.mocked(runWpsReadonlyTurn);
const getWpsApplicationMock = vi.mocked(getWpsApplication);

const connection = {
  id: "connection:first",
  label: "第一个连接",
  provider: "model" as const,
  available: true,
  supportsVision: false
};

let mounted: Array<{ container: HTMLElement; unmount: () => void }> = [];

async function mount(element: ReactElement) {
  const container = document.createElement("div");
  document.body.appendChild(container);
  const root = createRoot(container);
  await act(async () => {
    root.render(element);
  });
  const entry = {
    container,
    unmount: () => {
      act(() => root.unmount());
      container.remove();
    }
  };
  mounted.push(entry);
  return entry;
}

async function settle(): Promise<void> {
  await act(async () => {
    await new Promise<void>((resolve) => setTimeout(resolve, 0));
  });
}

async function until(check: () => boolean, message: string): Promise<void> {
  for (let index = 0; index < 80; index += 1) {
    if (check()) return;
    await settle();
  }
  throw new Error(message);
}

async function type(element: HTMLTextAreaElement | null, value: string) {
  if (!element) throw new Error("没有输入框");
  const setter = Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, "value")?.set;
  await act(async () => {
    setter?.call(element, value);
    element.dispatchEvent(new Event("input", { bubbles: true }));
  });
}

async function submit(element: HTMLTextAreaElement | null): Promise<void> {
  const form = element?.closest("form");
  if (!form) throw new Error("没有输入区表单");
  await act(async () => {
    form.dispatchEvent(new Event("submit", { bubbles: true, cancelable: true }));
  });
  await settle();
}

function makeReadonlyHost() {
  const writes: string[] = [];
  const makeRange = (rows: number, columns: number) => {
    const range = { Rows: { Count: rows }, Columns: { Count: columns }, Row: 1, Column: 1, MergeCells: false } as Record<string, unknown>;
    Object.defineProperties(range, {
      Value2: {
        get: () => (rows === 3 ? [["类别", "归属"], ["甲", "华东"], ["乙", "华南"]] : [["类别", "归属"]]),
        set: (v: unknown) => { writes.push(JSON.stringify(v)); }
      },
      Formula: {
        get: () => (rows === 3 ? [["类别", "归属"], ["甲", "华东"], ["乙", "华南"]] : [["类别", "归属"]]),
        set: (v: unknown) => { writes.push(JSON.stringify(v)); }
      },
      Interior: { value: { Color: undefined } },
      Item: { value: () => range }
    });
    return range;
  };
  const sheet = {
    Name: "Sheet1",
    Index: 1,
    CodeName: "SheetCode1",
    ProtectContents: false,
    UsedRange: makeRange(3, 2),
    Range: () => makeRange(1, 2)
  };
  const storage = new Map<string, unknown>();
  const host = {
    Version: "12.0",
    ActiveWorkbook: {
      Name: "测试.xlsx",
      FullName: "C:\\Data\\测试.xlsx",
      Path: "C:\\Data",
      ReadOnly: false,
      Worksheets: { Count: 1, Item: () => sheet },
      ActiveSheet: sheet
    },
    ActiveSheet: sheet,
    Selection: { Address: () => "$A$1" },
    PluginStorage: {
      getItem: (key: string) => storage.get(key),
      setItem: (key: string, item: unknown) => { storage.set(key, item); }
    }
  } as never;
  return { host, writes };
}

beforeEach(() => {
  vi.clearAllMocks();
  mounted = [];
  localStorage.clear();
});

afterEach(() => {
  mounted.forEach((entry) => entry.unmount());
  vi.restoreAllMocks();
});

describe("运行期补充队列（WPS 双端对齐）", () => {
  it("运行中输入展示补充与独立停止，收作待补充不打断当前请求，只读完成后自动派发；停在澄清态时安全挂起", async () => {
    const { host, writes } = makeReadonlyHost();
    getWpsApplicationMock.mockReturnValue(host);
    listModelsMock.mockResolvedValue({ defaultModelId: connection.id, models: [connection] });
    getModelSettingsMock.mockResolvedValue({} as never);

    let finishFirst: ((result: WpsTurnResult) => void) | null = null;
    let finishSecond: ((result: WpsTurnResult) => void) | null = null;
    runTurnMock
      .mockImplementationOnce(
        (input) =>
          new Promise<WpsTurnResult>((resolve, reject) => {
            input.signal?.addEventListener("abort", () => reject(new DOMException("aborted", "AbortError")));
            finishFirst = resolve;
          })
      )
      .mockImplementationOnce(
        () =>
          new Promise<WpsTurnResult>((resolve) => {
            finishSecond = resolve;
          })
      );

    const { container } = await mount(
      <WpsAgentPanel
        selectedSheetIndexes={[1]}
        scopeDock={<div className="eb-scope-dock">当前表 Sheet1</div>}
      />
    );
    await until(
      () => Boolean(container.querySelector<HTMLButtonElement>(".model-picker-trigger")?.title.includes("当前模型")),
      "WPS 模型目录就绪"
    );

    const textarea = container.querySelector<HTMLTextAreaElement>(".composer textarea");
    await type(textarea, "统计各区域行数");
    await submit(textarea);
    await until(() => runTurnMock.mock.calls.length === 1, "首轮请求已发出");

    await type(textarea, "排除空行");
    expect(container.textContent).toContain("当前任务不中断，跑完后自动补充执行");
    expect(container.querySelector('[aria-label="停止当前任务"]')).not.toBeNull();
    expect(container.querySelector('[aria-label="补充"]')).not.toBeNull();

    await submit(textarea);
    await until(
      () => Boolean(container.querySelector('.queued-supplement-bar[data-state="queued"]')),
      "补充已入列且未打断首轮请求"
    );
    expect(textarea?.value).toBe("");
    expect(runTurnMock.mock.calls.length).toBe(1);

    // 点击「编辑」将待补充拉回输入框再改写
    const editBtn = Array.from(container.querySelectorAll("button")).find((b) => b.textContent?.trim() === "编辑");
    await act(async () => {
      editBtn?.click();
    });
    expect(textarea?.value).toBe("排除空行");
    await type(textarea, "排除空行并按数量降序");
    await submit(textarea);
    expect(container.textContent).toContain("排除空行并按数量降序");

    // 首轮只读回答完成 → 自动无缝派发待补充！
    await act(async () => {
      finishFirst?.({
        kind: "answer",
        message: "华东 1 行，华南 1 行",
        outcome: "completed",
        provider: "model"
      });
    });
    await until(() => runTurnMock.mock.calls.length === 2, "待补充自动作为下一轮派发");
    expect(runTurnMock.mock.calls[1][0].prompt).toBe("排除空行并按数量降序");

    // 在第二轮运行期间再入列一条补充，而第二轮最终停在澄清态 → 必须安全挂起（held），不越过澄清！
    await type(textarea, "再补一列占比");
    await submit(textarea);
    await until(() => Boolean(container.querySelector('.queued-supplement-bar[data-state="queued"]')), "第二条补充入列");

    await act(async () => {
      finishSecond?.({
        kind: "clarification",
        clarification: {
          response: {
            kind: "clarification",
            provider: "model",
            clarification: {
              id: "wps-qs-clarify",
              summary: "确认排序字段",
              question: "按哪一列统计数量？",
              reason: "需要确认汇总维度",
              scopeLabel: "Sheet1",
              options: [{ id: "o1", label: "归属", description: "按归属列统计", resolution: "按归属列汇总数量" }]
            }
          }
        }
      });
    });
    await until(
      () => Boolean(container.querySelector('.queued-supplement-bar[data-state="held"]')),
      "停在澄清态时待补充进入安全挂起态"
    );
    expect(runTurnMock.mock.calls.length).toBe(2);
    expect(container.textContent).toContain("请先完成上方待确认事项");
    expect(writes).toEqual([]);
  });
});
