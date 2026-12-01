// @vitest-environment jsdom
/**
 * **固定三格输入接到隔离版普通面板**：一条链路走完「产品的计划校验 → 恢复准备 → 停在 2/3」。
 *
 * 与 `wpsOnlineLink.test.tsx` 的关系：那个文件是双端在线连续集成（Python 分析链）；
 * 本文件是**接管前置**——用 `outputs/wps-a1-takeover-20261126/plan.json` 那三个
 * 固定单格写入，把面板停在「两步已写、第三步未写」的位置，供随后的两窗格认领使用。
 *
 * 允许的替身只有两类（与在线用例同一口径）：
 *
 * 1. **模型推理** —— `server/tests/takeover_entry.py` 注入一次 `plan_literal_edits`
 *    调用。它只产出工具调用，不绕过分派、授权校验、`compile_plan_tool` 或账本。
 * 2. **WPS 原生对象** —— 本文件底部的有状态宿主替身，注入点只有 `./wpsHost` 的
 *    `getWpsApplication()`。
 *
 * 中断本身走**产品的恢复验收探针**（`@excel-bro/core/recoveryProbe`）：它只允许
 * 恰好三个互不相同的单格写入，在第二步回读之后、完成回执之前抛出。也就是说
 * "停在 2/3" 是产品路径产生的，不是测试直接改游标改出来的。
 *
 * 环境阻断即不报成功：没有 `EB_ONLINE=1` + `VITE_API_BASE_URL` 时整个套件跳过，
 * 由 `outputs/wps-a1-takeover-wiring-20261126/run.mjs` 判定"未完成"。
 */
import { act } from "react";
import { createRoot } from "react-dom/client";
import { existsSync, writeFileSync } from "node:fs";
import { resolve } from "node:path";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { transferableAbortController } from "node:util";
import { fetch as nodeFetch } from "undici";

import WpsAgentPanel from "./WpsAgentPanel";
import { wpsWorkbookIdentity } from "./wpsExecutionLedger";
import { armRecoveryProbe, readRecoveryProbe } from "@excel-bro/core/recoveryProbe";
import {
  getWpsApplication,
  type WpsApplication,
  type WpsRange,
  type WpsWorkbook,
  type WpsWorksheet
} from "./wpsHost";

const ONLINE = process.env.EB_ONLINE === "1";
const API_BASE = process.env.VITE_API_BASE_URL ?? "";
if (ONLINE && !API_BASE) {
  throw new Error("EB_ONLINE=1 但没有 VITE_API_BASE_URL：在线用例不能指向真实服务端。");
}

/** 与 `outputs/wps-a1-takeover-20261126/plan.json` 同一份固定输入。 */
const PROMPT =
  "只改这三格：在「结果1」的 B2 填入 24，在「结果2」的 E7 填入 135，在「结果3」的 H12 填入 99。保留其余单元格。";
const WORKBOOK = "WPS-A1-TAKEOVER-3CELL-20261126.xlsx";
const FULL_NAME = "C:\\Data\\WPS-A1-TAKEOVER-3CELL-20261126.xlsx";
const S1 = "结果1";
const S2 = "结果2";
const S3 = "结果3";
const CONTROL = "未授权";
const ALL_SHEETS = [S1, S2, S3, CONTROL];
/** 勾选三张结果表；对照表**不勾选**。 */
const SHEET_INDEXES = [1, 2, 3];

type Matrix = (string | number | null)[][];
type Rect = { startRow: number; startColumn: number; endRow: number; endColumn: number };

/** 12×8 的空网格：容得下 B2 / E7 / H12 三个目标。 */
function blank(rows = 12, columns = 8): Matrix {
  return Array.from({ length: rows }, () => Array.from({ length: columns }, () => null as null));
}

function withCell(grid: Matrix, address: string, value: number): Matrix {
  const rect = parseA1(address);
  grid[rect.startRow - 1][rect.startColumn - 1] = value;
  return grid;
}

function parseA1(address: string): Rect {
  const [start, end = start] = address.split(":");
  const toCell = (text: string) => {
    const match = /^([A-Z]+)(\d+)$/i.exec(text.trim());
    if (!match) throw new Error(`无法解析区域：${address}`);
    let column = 0;
    for (const char of match[1].toUpperCase()) column = column * 26 + (char.charCodeAt(0) - 64);
    return { column, row: Number(match[2]) };
  };
  const from = toCell(start);
  const to = toCell(end);
  return { startRow: from.row, startColumn: from.column, endRow: to.row, endColumn: to.column };
}

/**
 * 唯一被顶替的入口：拿到原生 WPS Application 对象。
 *
 * 与在线用例的差别：这里四张表，每张都带一个已知初值；`未授权!C1` 是 999，
 * 用来验证"未勾选的表一格未动"。
 */
vi.mock("./wpsHost", async (importOriginal) => ({
  ...(await importOriginal<typeof import("./wpsHost")>()),
  getWpsApplication: () => currentHost.application()
}));

let currentHost: WpsHostDouble;

type WpsHostDouble = {
  application: () => WpsApplication;
  matrix: (sheet: string) => Matrix;
  cell: (sheet: string, row: number, column: number) => string | number | null;
  writes: () => number;
  copyWrites: () => number;
};

function createWpsHostDouble(gridsIn: Record<string, Matrix>): WpsHostDouble {
  const grids: Record<string, Matrix> = Object.fromEntries(
    Object.entries(gridsIn).map(([name, rows]) => [name, rows.map((row) => [...row])])
  );
  let originalWrites = 0;
  let copyWrites = 0;
  const storage = new Map<string, unknown>();
  let active: WpsWorkbook;

  function rectangle(read: () => Matrix, isOriginal: boolean, rect: Rect): WpsRange {
    const rows = rect.endRow - rect.startRow + 1;
    const columns = rect.endColumn - rect.startColumn + 1;
    const slice = () =>
      Array.from({ length: rows }, (_, rowOffset) =>
        Array.from({ length: columns }, (_, columnOffset) =>
          read()[rect.startRow - 1 + rowOffset]?.[rect.startColumn - 1 + columnOffset] ?? null
        )
      );
    const store = (incoming: unknown): void => {
      if (isOriginal) originalWrites += 1;
      else copyWrites += 1;
      const normalized = Array.isArray(incoming) ? (incoming as unknown[][]) : [[incoming]];
      const grid = read();
      for (let rowOffset = 0; rowOffset < rows; rowOffset += 1) {
        const rowIndex = rect.startRow - 1 + rowOffset;
        if (!grid[rowIndex]) grid[rowIndex] = [];
        for (let columnOffset = 0; columnOffset < columns; columnOffset += 1) {
          const value = normalized[rowOffset]?.[columnOffset];
          if (value !== undefined) grid[rowIndex][rect.startColumn - 1 + columnOffset] = value as never;
        }
      }
    };
    const range: Record<string, unknown> = {
      Rows: { Count: rows },
      Columns: { Count: columns },
      MergeCells: false,
      Interior: { Color: 0 },
      Item: (row: number, column = 1) =>
        rectangle(read, isOriginal, {
          startRow: rect.startRow + row - 1,
          startColumn: rect.startColumn + column - 1,
          endRow: rect.startRow + row - 1,
          endColumn: rect.startColumn + column - 1
        })
    };
    Object.defineProperties(range, {
      Value2: {
        get: () => {
          const current = slice();
          return rows === 1 && columns === 1 ? current[0][0] : current;
        },
        set: store,
        enumerable: true
      },
      Formula: {
        get: () => {
          const current = slice();
          return rows === 1 && columns === 1 ? current[0][0] : current;
        },
        set: store,
        enumerable: true
      },
      Text: { get: () => slice().map((row) => row.map((value) => (value == null ? "" : String(value)))), enumerable: true },
      NumberFormat: { get: () => slice().map((row) => row.map(() => "General")), enumerable: true }
    });
    return range as unknown as WpsRange;
  }

  function buildSheet(name: string, read: () => Matrix, isOriginal: boolean, onCopy?: () => void): WpsWorksheet {
    const grid = () => read();
    const sheet: Record<string, unknown> = {
      Name: name,
      CodeName: `Code_${name}`,
      /*
       * **稳定工作表身份**：产品只认 `Worksheet.SId`（`wpsStableSheetId`）。
       * 没有它就没有可恢复执行 —— 这是产品判据，不是替身的方便：真机上
       * 拿不到 SId 时产品会明确拒绝（"WPS 未提供目标工作表稳定 SId"），
       * 所以替身必须给出它，否则测的是一条产品本来就不走的路径。
       */
      ...(process.env.EB_TAKEOVER_CONTROL === "no-sid" ? {} : { SId: `sid-${name}` }),
      ProtectContents: false,
      Range: (first: unknown, last?: unknown) => {
        if (typeof first === "string") return rectangle(grid, isOriginal, parseA1(first));
        const start = first as { Row?: number; Column?: number };
        const end = (last ?? first) as { Row?: number; Column?: number };
        return rectangle(grid, isOriginal, {
          startRow: Number(start.Row ?? 1),
          startColumn: Number(start.Column ?? 1),
          endRow: Number(end.Row ?? start.Row ?? 1),
          endColumn: Number(end.Column ?? start.Column ?? 1)
        });
      }
    };
    Object.defineProperties(sheet, {
      UsedRange: {
        get: () => {
          const current = grid();
          const columnCount = Math.max(0, ...current.map((row) => row.length));
          const used: Record<string, unknown> = {
            Row: 1,
            Column: 1,
            Rows: { Count: current.length },
            Columns: { Count: columnCount },
            Item: (row: number, column = 1) => ({ Row: row, Column: column }),
            MergeCells: false
          };
          Object.defineProperty(used, "Value2", { get: () => current.map((row) => [...row]), enumerable: true });
          return used;
        },
        enumerable: true
      }
    });
    if (onCopy) sheet.Copy = onCopy;
    return sheet as unknown as WpsWorksheet;
  }

  const originalSheets = new Map<string, WpsWorksheet>();
  function originalSheet(name: string): WpsWorksheet {
    const cached = originalSheets.get(name);
    if (cached) return cached;
    const built = buildSheet(name, () => grids[name] ?? [], true, () => {
      const snapshot = (grids[name] ?? []).map((row) => [...row]);
      active = buildCopyBook(name, () => snapshot);
    });
    originalSheets.set(name, built);
    return built;
  }

  function buildCopyBook(sheetName: string, read: () => Matrix): WpsWorkbook {
    const sheet = buildSheet(sheetName, read, false);
    const book: WpsWorkbook = {
      Name: "Book1",
      FullName: "",
      Path: "",
      ReadOnly: false,
      Worksheets: { Count: 1, Item: () => sheet },
      ActiveSheet: sheet,
      Windows: { Count: 1, Item: () => ({ Caption: "Book1" }) },
      Activate: () => {
        active = book;
      },
      Close: (saveChanges?: boolean) => {
        if (saveChanges !== false) throw new Error("副本不得保存");
        if (active === book) active = originalBook;
        return true;
      }
    };
    return book;
  }

  const originalBook: WpsWorkbook = {
    Name: WORKBOOK,
    FullName: FULL_NAME,
    Path: "C:\\Data",
    ReadOnly: false,
    Worksheets: {
      get Count() {
        return ALL_SHEETS.length;
      },
      Item: (key: number | string) => {
        if (typeof key === "string" && !/^\d+$/.test(key)) {
          return ALL_SHEETS.includes(key) ? originalSheet(key) : undefined;
        }
        const name = ALL_SHEETS[Number(key) - 1];
        return name ? originalSheet(name) : undefined;
      }
    } as unknown as WpsWorkbook["Worksheets"],
    ActiveSheet: originalSheet(S1),
    Windows: { Count: 1, Item: () => ({ Caption: WORKBOOK }) },
    Activate: () => {
      active = originalBook;
    }
  };
  active = originalBook;

  const application = {
    Version: "12.0",
    get ActiveWorkbook() {
      return active;
    },
    get ActiveSheet() {
      return active.ActiveSheet;
    },
    Windows: {
      Count: 1,
      Item: () => ({ Caption: active.Name }),
      CompareSideBySideWith: () => true,
      SyncScrollingSideBySide: false
    },
    PluginStorage: {
      getItem: (key: string) => storage.get(key),
      setItem: (key: string, value: unknown) => {
        storage.set(key, value);
      }
    },
    CreateTaskPane: () => ({ ID: 1, Visible: true }),
    GetTaskPane: () => undefined
  } as unknown as WpsApplication;

  return {
    application: () => application,
    matrix: (sheet: string) => (grids[sheet] ?? []).map((row) => [...row]),
    cell: (sheet: string, row: number, column: number) => grids[sheet]?.[row - 1]?.[column - 1] ?? null,
    writes: () => originalWrites,
    copyWrites: () => copyWrites
  };
}

(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;

type Mounted = { container: HTMLElement; unmount: () => void };
let mounted: Mounted[] = [];

if (!Element.prototype.scrollIntoView) {
  Element.prototype.scrollIntoView = () => undefined;
}

async function settle(): Promise<void> {
  await act(async () => {
    await new Promise<void>((resolve) => setTimeout(resolve, 0));
  });
}

async function until(check: () => boolean, message: () => string): Promise<void> {
  for (let index = 0; index < 600; index += 1) {
    if (check()) return;
    await settle();
  }
  throw new Error(message());
}

async function mount(element: React.ReactElement): Promise<HTMLElement> {
  const container = document.createElement("div");
  document.body.appendChild(container);
  const root = createRoot(container);
  await act(async () => {
    root.render(element);
  });
  await settle();
  mounted.push({ container, unmount: () => act(() => root.unmount()) });
  return container;
}

function panel(): React.ReactElement {
  return (
    <WpsAgentPanel
      selectedSheetIndexes={SHEET_INDEXES}
      scopeDock={<div className="eb-scope-dock">当前表 结果1、结果2、结果3</div>}
    />
  );
}

async function type(element: HTMLTextAreaElement | null, value: string): Promise<void> {
  if (!element) throw new Error("没有找到输入框");
  const setter = Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, "value")?.set;
  await act(async () => {
    setter?.call(element, value);
    element.dispatchEvent(new Event("input", { bubbles: true }));
  });
}

async function submit(element: HTMLTextAreaElement | null): Promise<void> {
  const form = element?.closest("form");
  if (!form) throw new Error("没有找到输入区表单");
  await act(async () => {
    form.dispatchEvent(new Event("submit", { bubbles: true, cancelable: true }));
  });
  await settle();
}

function findButton(container: HTMLElement, name: string): HTMLButtonElement | null {
  return (
    Array.from(container.querySelectorAll("button")).find(
      (item) => (item.textContent ?? "").trim() === name || item.getAttribute("aria-label") === name
    ) ?? null
  );
}

async function click(element: Element | null): Promise<void> {
  if (!element) throw new Error("要点击的元素不存在");
  await act(async () => {
    element.dispatchEvent(new MouseEvent("click", { bubbles: true }));
  });
  await settle();
}

/** 继续入口按前缀找：主树写「继续剩余 1 步」，隔离树写「继续剩余动作」。 */
function findResumeButton(container: HTMLElement): () => HTMLButtonElement | null {
  return () =>
    Array.from(container.querySelectorAll("button")).find((item) =>
      /^继续剩余/.test((item.textContent ?? "").trim())
    ) ?? null;
}

function snapshotText(container: HTMLElement): string {
  return (container.textContent ?? "").slice(-800);
}

beforeEach(() => {
  vi.stubGlobal("AbortController", transferableAbortController().constructor);
  /*
   * 显式把 `fetch` 换成**指向本次隔离实例**的真实实现。
   *
   * 网络闸门（`@excel-bro/core/testNetworkGate`）要挡的是"悄悄打到用户正在用的
   * 127.0.0.1:8765"；本用例的目标是 `EB_ONLINE=1` 时由跑批脚本起的那一个临时服务端，
   * 它必须在用例里被**显式**接管一次 —— 闸门的判据就是"globalThis.fetch 不再等于
   * 它自己那一个"。这里用的是 Node 的 fetch（jsdom 里拿不到未被闸门替换的那一个）。
   */
  vi.stubGlobal("fetch", nodeFetch as unknown as typeof fetch);
  localStorage.clear();
  vi.clearAllMocks();
  currentHost = createWpsHostDouble({
    [S1]: withCell(blank(), "B2", 20),
    [S2]: withCell(blank(), "E7", 130),
    [S3]: withCell(blank(), "H12", 90),
    [CONTROL]: withCell(blank(), "C1", 999)
  });
  vi.spyOn(console, "log").mockImplementation(() => {});
});

afterEach(() => {
  mounted.forEach((entry) => entry.unmount());
  mounted = [];
  document.body.innerHTML = "";
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
});

describe.skipIf(!ONLINE)("固定三格接管（隔离面板 + 真实服务端）", () => {
  /**
   * 对照支（`EB_TAKEOVER_CONTROL=no-probe`）：**不 arm 探针**，同一份固定输入应该
   * 一路写满三格并给出审阅入口。它证明"停在 2/3"不是这份夹具的默认结局 ——
   * 少了这支，2/3 可能只是"代码本来就没走到第三步"的巧合。
   */
  const NO_PROBE = process.env.EB_TAKEOVER_CONTROL === "no-probe";
  /**
   * 第三条支：`EB_TAKEOVER_CONTROL=no-sid` —— 宿主**不提**稳定工作表身份。
   * 产品应当在写入前拒绝（这是真机硬前提），所以这条支断言的正是那句拒绝，
   * 而不是"我们没走到 2/3 就算了"。
   */
  const NO_SID = process.env.EB_TAKEOVER_CONTROL === "no-sid";

  it(NO_SID
      ? "无稳定工作表身份：产品在写入前拒绝，零写入"
      : NO_PROBE
      ? "对照：不启用中断时同一份输入写满三格并进入审阅"
      : "产品计划校验 → 前两格写一次 → 第二步回读后中断 → 面板停在 2/3 且给出继续入口",
    async () => {
    const identity = wpsWorkbookIdentity(FULL_NAME);
    expect(identity, "宿主路径必须能算出工作簿身份").not.toBeNull();
    if (!NO_PROBE) {
      // 恢复验收探针：只允许恰好三个互不相同的单格写入，第二步回读后中断。
      armRecoveryProbe(true, identity as string);
      expect(readRecoveryProbe()?.phase).toBe("armed");
    }

    const container = await mount(panel());
    await until(
      () =>
        container.querySelector<HTMLButtonElement>(".model-picker-trigger")?.title.includes("当前模型") ??
        false,
      () => "应加载模型目录：" + snapshotText(container)
    );

    const textarea = container.querySelector("textarea");
    await type(textarea, PROMPT);
    await submit(textarea);

    /*
     * 先等一个**收敛点**：要么中断、要么审阅、要么明确失败。
     *
     * 不能只等"任务中断"——它同时也是"根本没执行"的症状之一，失败信息会退化成
     * 一整页面板文本，读不出停在哪一步。这里把三个可能的落点一次判掉，失败时
     * 只报**短标记**（写次数 + 命中的是哪一支），面板全文另存到文件。
     */
    const marker = () => {
      const text = container.textContent ?? "";
      if (text.includes("任务中断")) return "interrupted";
      if (text.includes("确认变更")) return "review";
      if (text.includes("执行失败") || text.includes("未执行")) return "failed";
      return "";
    };
    await until(
      () => marker() !== "",
      () => `应到达中断/审阅/失败之一（writes=${currentHost.writes()}）`
    );
    if (marker() !== "interrupted") {
      /*
       * 失败现场留给事后读：面板全文很长，落成文件比塞进断言消息有用。
       * 目录不存在时**不许**把写入失败当成产品失败（本轮就踩过一次：另一棵树的
       * outputs 里没有这个目录，ENOENT 盖掉了真正的落点），所以只在目录已存在时写。
       */
      const text = container.textContent ?? "";
      const at = Math.max(text.indexOf("执行失败"), text.indexOf("未执行"), text.indexOf("无法"));
      const dir = process.env.EB_TAKEOVER_OUT ?? resolve(process.cwd(), "..", "..", "outputs", "wps-a1-takeover-wiring-20261126");
      try {
        if (existsSync(dir)) {
          writeFileSync(
            resolve(dir, "panel-text.log"),
            `${marker()}\nwrites=${currentHost.writes()}\n\n${text.slice(Math.max(0, at - 400), at + 1200)}\n\n===FULL===\n${text}`
          );
        }
      } catch {
        // 诊断落盘失败不影响判据。
      }
    }
    if (NO_SID) {
      // 拒绝必须发生在**任何写入之前**：三格与对照格全部保持初值。
      expect(marker(), `应停在明确失败（writes=${currentHost.writes()}）`).toBe("failed");
      expect(container.textContent ?? "").toContain("稳定 SId");
      expect(currentHost.writes()).toBe(0);
      expect(currentHost.cell(S1, 2, 2)).toBe(20);
      expect(currentHost.cell(S2, 7, 5)).toBe(130);
      expect(currentHost.cell(S3, 12, 8)).toBe(90);
      expect(currentHost.cell(CONTROL, 1, 3)).toBe(999);
      return;
    }

    if (NO_PROBE) {
      // 对照支：三步全写、进入审阅、「任务中断」不得出现。
      expect(marker(), `对照支应进入审阅（writes=${currentHost.writes()}）`).toBe("review");
      expect(currentHost.cell(S1, 2, 2)).toBe(24);
      expect(currentHost.cell(S2, 7, 5)).toBe(135);
      expect(currentHost.cell(S3, 12, 8)).toBe(99);
      expect(currentHost.cell(CONTROL, 1, 3)).toBe(999);
      expect(currentHost.writes()).toBe(3);
      expect(container.textContent ?? "").not.toContain("任务中断");
      return;
    }

    expect(marker(), `落点应是中断而不是「${marker()}」（writes=${currentHost.writes()}）`).toBe(
      "interrupted"
    );

    expect(readRecoveryProbe()?.phase, "探针应被这一次执行消费掉").toBe("interrupted");

    // 前两格各写一次；第三格一格未动；未授权对照格保持 999。
    expect(currentHost.cell(S1, 2, 2)).toBe(24);
    expect(currentHost.cell(S2, 7, 5)).toBe(135);
    expect(currentHost.cell(S3, 12, 8)).toBe(90);
    expect(currentHost.cell(CONTROL, 1, 3)).toBe(999);
    // 三次动作里只有两个单格写入落到原表（写一次 = 一次 setter）。
    expect(currentHost.writes()).toBe(2);
    expect(currentHost.copyWrites()).toBe(0);

    /*
     * 「核对」与「续跑」是两件事，产品要求先核对再给续跑结论
     * （`executionRecoveryView`：两个互斥结论、两个按钮）。
     * 所以这里先点「检查已写入结果」，再等「继续剩余动作」出现 ——
     * 这正是两窗格认领时要面对的那个状态。
     */
    const check = findButton(container, "检查已写入结果");
    expect(
      check,
      "中断后应先给核对入口：" +
        JSON.stringify(
          Array.from(container.querySelectorAll("button"))
            .map((button) => (button.textContent ?? "").trim())
            .slice(-14)
        )
    ).toBeTruthy();
    await click(check);
    const resumeButton = findResumeButton(container);
    await until(
      () => resumeButton() !== null,
      () =>
        "核对后应给继续入口；当前按钮：" +
        JSON.stringify(
          Array.from(container.querySelectorAll("button"))
            .map((button) => (button.textContent ?? "").trim())
            .slice(-14)
        )
    );
    // 步数必须是 1：前两格已完成，只剩第三格。
    expect(resumeButton()?.textContent?.trim()).toBe("继续剩余 1 步");
  }, 240_000);
});
