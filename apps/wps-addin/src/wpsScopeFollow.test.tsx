// @vitest-environment jsdom
import { act, type ReactElement } from "react";
import { createRoot } from "react-dom/client";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { getModelSettings, listModels } from "../../excel-addin/src/api";
import { getWpsApplication } from "./wpsHost";
import { inspectWpsScopeAdmission } from "./wpsAuthorizedTarget";

vi.mock("./devProbe", async (importOriginal) => ({
  ...(await importOriginal<typeof import("./devProbe")>()),
  reportDevProbe: vi.fn()
}));

vi.mock("./wpsReadonlyAgent", async (importOriginal) => {
  const actual = await importOriginal<typeof import("./wpsReadonlyAgent")>();
  return {
    ...actual,
    runWpsReadonlyTurn: vi.fn(async () => ({
      response: { kind: "answer" as const, provider: "model" as const, message: "WPS 已按当前表处理。" },
      selectedSheetNames: ["订单表"],
      scannedRows: 3
    })),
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
    understandMessage: vi.fn(async () => ({
      kind: "needs_workbook_context" as const,
      summary: "需要字段结构",
      provider: "model" as const
    })),
    listModels: vi.fn(),
    getModelSettings: vi.fn()
  };
});

vi.mock("./wpsHost", async (importOriginal) => {
  const actual = await importOriginal<typeof import("./wpsHost")>();
  return { ...actual, getWpsApplication: vi.fn(() => ({})) };
});

vi.mock("./wpsAuthorizedTarget", async (importOriginal) => {
  const actual = await importOriginal<typeof import("./wpsAuthorizedTarget")>();
  return {
    ...actual,
    inspectWpsScopeAdmission: vi.fn(actual.inspectWpsScopeAdmission)
  };
});

const { default: WpsProbePanel } = await import("./WpsProbePanel");

(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
if (!Element.prototype.scrollIntoView) {
  Element.prototype.scrollIntoView = () => undefined;
}

const listModelsMock = vi.mocked(listModels);
const getModelSettingsMock = vi.mocked(getModelSettings);
const getWpsApplicationMock = vi.mocked(getWpsApplication);
const inspectWpsScopeAdmissionMock = vi.mocked(inspectWpsScopeAdmission);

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

function makeTwoSheetWpsHost() {
  const makeRange = (rows: number, columns: number) => ({
    Rows: { Count: rows },
    Columns: { Count: columns },
    Row: 1,
    Column: 1,
    MergeCells: false,
    Value2: rows === 3 ? [["金额"], [100], [200]] : [["金额"]],
    Formula: rows === 3 ? [["金额"], [100], [200]] : [["金额"]],
    Interior: { Color: undefined },
    Item: function () {
      return this;
    }
  });
  const sheet1 = {
    Name: "明细表",
    Index: 1,
    CodeName: "SheetCode1",
    ProtectContents: false,
    UsedRange: makeRange(3, 1),
    Range: () => makeRange(1, 1)
  };
  const sheet2 = {
    Name: "订单表",
    Index: 2,
    CodeName: "SheetCode2",
    ProtectContents: false,
    UsedRange: makeRange(3, 1),
    Range: () => makeRange(1, 1)
  };
  const sheets = [sheet1, sheet2];
  const storage = new Map<string, unknown>();
  const workbook = {
    Name: "Python验收-WPS-重建.xlsx",
    FullName: "C:\\Data\\Python验收-WPS-重建.xlsx",
    Path: "C:\\Data",
    ReadOnly: false,
    Worksheets: {
      Count: 2,
      Item: (index: number | string) =>
        typeof index === "number"
          ? sheets[index - 1]
          : sheets.find((s) => s.Name === index)
    },
    ActiveSheet: sheet1
  };
  const app = {
    Version: "12.0",
    ActiveWorkbook: workbook,
    ActiveSheet: sheet1,
    Selection: { Address: () => "$A$1" },
    PluginStorage: {
      getItem: (key: string) => storage.get(key),
      setItem: (key: string, item: unknown) => {
        storage.set(key, item);
      }
    }
  };
  return {
    app: app as never,
    activateSheet: (targetIndex: 1 | 2) => {
      const next = targetIndex === 1 ? sheet1 : sheet2;
      workbook.ActiveSheet = next;
      app.ActiveSheet = next;
    },
    switchWorkbookFile: (name: string, fullName: string) => {
      const otherBook = {
        ...workbook,
        Name: name,
        FullName: fullName,
        ActiveSheet: sheet2
      };
      app.ActiveWorkbook = otherBook;
      app.ActiveSheet = sheet2;
    }
  };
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

describe("WPS 跟随当前切表与范围确认自愈（双端对齐）", () => {
  it("跟随当前模式下同一工作簿内来回切换工作表自动同步、零弹窗；换工作簿文件仍照常提示", async () => {
    const host = makeTwoSheetWpsHost();
    getWpsApplicationMock.mockReturnValue(host.app);
    listModelsMock.mockResolvedValue({ defaultModelId: connection.id, models: [connection] });
    getModelSettingsMock.mockResolvedValue({} as never);

    const { container } = await mount(<WpsProbePanel />);
    await until(
      () => Boolean(container.querySelector(".scope-trigger")?.textContent?.includes("当前表 明细表")),
      "WPS 默认跟随当前工作表已就绪"
    );
    expect(container.querySelector(".target-scope-notice")).toBeNull();

    // 切换到第二张工作表「订单表」：后台焦点检查自动跟随，不弹出旧范围确认弹窗
    host.activateSheet(2);
    await act(async () => {
      window.dispatchEvent(new Event("focus"));
    });
    await until(
      () => Boolean(container.querySelector(".scope-trigger")?.textContent?.includes("当前表 订单表")),
      "切换工作表后范围触发器自动同步为订单表"
    );
    expect(container.querySelector(".target-scope-notice")).toBeNull();

    // 切回已看过的「明细表」同样静默同步、零弹窗
    host.activateSheet(1);
    await act(async () => {
      window.dispatchEvent(new Event("focus"));
    });
    await until(
      () => Boolean(container.querySelector(".scope-trigger")?.textContent?.includes("当前表 明细表")),
      "切回原工作表同样自动同步"
    );
    expect(container.querySelector(".target-scope-notice")).toBeNull();

    // 跨文件切换到另一本工作簿时必须照常弹出文件变化提醒，绝不跨文件自动放行
    host.switchWorkbookFile("另一本账表.xlsx", "C:\\Data\\另一本账表.xlsx");
    await act(async () => {
      window.dispatchEvent(new Event("focus"));
    });
    await until(
      () => Boolean(container.querySelector(".target-scope-notice")?.textContent?.includes("当前文件与已授权文件不同")),
      "切换工作簿文件时正常弹出跨文件拦截提示"
    );
  });

  it("选表面板若遇暂态核验不可用（1 张不可用），点击「确认」主动刷新自愈并收起面板", async () => {
    const host = makeTwoSheetWpsHost();
    getWpsApplicationMock.mockReturnValue(host.app);
    listModelsMock.mockResolvedValue({ defaultModelId: connection.id, models: [connection] });
    getModelSettingsMock.mockResolvedValue({} as never);

    const { container } = await mount(<WpsProbePanel />);
    await until(
      () => Boolean(container.querySelector(".scope-trigger")?.textContent?.includes("当前表 明细表")),
      "WPS 初始就绪"
    );

    // 模拟打开选表面板时首次准入检查暂态失败
    inspectWpsScopeAdmissionMock.mockRejectedValueOnce(new Error("transient host busy"));
    await act(async () => {
      container.querySelector<HTMLButtonElement>(".scope-trigger")?.click();
    });
    await until(
      () => Boolean(container.textContent?.includes("暂时无法核实目标")),
      "复现暂态 1 张不可用状态"
    );

    // 直接点击「确认」按钮即可触发重读 + 准入重核验并关窗，不再假死
    await act(async () => {
      container.querySelector<HTMLButtonElement>(".scope-close")?.click();
    });
    await until(
      () => container.querySelector(".wps-scope-overlay, .scope-popover") === null,
      "点击确认后自愈提交并关闭选表弹窗"
    );
  });
});
