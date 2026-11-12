/**
 * WPS 原生选区返回能力 · 最小实机探测（DEV-only）。
 *
 * 目的：验证官方 `Application.InputBox(..., Type=8)` 在当前桌面版本
 * （Windows WPS 12.1.0.29158 / xlsx / 桌面加载项）里，是否**真正**返回
 * 用户确认的那个 `Range` 对象，以及该对象的生命周期与读取窗口。
 *
 * 这是 `WPS_READONLY_CONFIRMATION_WINDOW_ASSESSMENT_2026-11-09.md` 第 4 条
 * 的候选路径的最小能力验证 —— 不是生产功能。通过之前不接生产按钮、不声称
 * "同步 JS 即安全"。
 *
 * 取证纪律（本轮强化）：
 *  - **归属核实先于值读取**：读 `Value2` 之前，用返回的同一个 Range 核实
 *    工作簿、工作表、单一区域与准确地址。错簿、错表、超范围、多选区或归属
 *    不可核实时直接返回（outcome="rejected"），**绝不触碰 Value2 getter**。
 *  - **值读取只允许命中期望的单一区域**；读取后验证完整形状并逐格比对期望值，
 *    报告只记录匹配结果（match/mismatch/unreadable），**不记录原始数据行**。
 *  - **getter 分别计数**：`valueAttempts`（尝试）与 `valueSuccesses`（成功）。
 *    测试用 getter spy 断言反例零尝试、正例恰好一次。
 *  - **日志按窗格实例分片**：每个 page 独立存储键，双页面交错不互相覆盖。
 *  - 不写隐藏标记、不修改 Cancel、不锁工作簿、不自动操作原任务；
 *    只在独立测试簿上运行（面板要求用户明确勾选确认）；
 *    不把返回的 Range 地址/表名/簿名当作持久恢复身份。
 */
import type {WpsApplication, WpsRange} from "./wpsHost";

export const WPS_SELECTION_PROBE_VERSION = "selection-inputbox-20261110-v4";

/** 选区框 Type 常量：xlA1 / xlCellReference = 8（Range 引用）。 */
export const WPS_INPUTBOX_TYPE_RANGE = 8;

export type WpsSelectionOutcome =
  | "awaiting-read"
  | "returned-range"
  | "rejected"
  | "canceled"
  | "host-unavailable"
  | "unexpected-return";

export type WpsSelectionRejectReason =
  | "lifecycle-invalidated"
  | "wrong-workbook"
  | "wrong-sheet"
  | "address-mismatch"
  | "multi-area"
  | "identity-unresolvable";

/** 逐格比对结果。只记结论，不记原始数据行。 */
export type WpsSelectionMatch = "match" | "mismatch" | "unreadable" | "not-verified";

/** 本次请求期望命中的目标（由调用方传入，探针据此核实返回 Range）。 */
export interface WpsSelectionExpectation {
  /** 触发 InputBox 前读到的当前工作簿名（用于核实返回 Range 属于本次测试簿）。 */
  workbookName: string;
  /** 期望工作表名（如「综合票房」）。 */
  sheetName: string;
  /** 期望地址（如 "$B$2:$B$4"）。单一区域，归一化后逐字比对。 */
  address: string;
  /** 期望行数。 */
  rows: number;
  /** 期望列数。 */
  columns: number;
  /** 期望值矩阵（夹具值），用于读取成功后逐格比对。 */
  expectedValues: unknown[][];
}

export interface WpsSelectionFailure {
  kind: "interface-missing" | "property-access-threw" | "call-threw" | "value-read-threw";
  stage: "inputbox-lookup" | "inputbox-call" | "value-read";
  exceptionType: string | null;
  errorCode: number | string | null;
  errorNumber: number | string | null;
  hresult: number | string | null;
}

export interface WpsSelectionReport {
  version: 1;
  probeVersion: typeof WPS_SELECTION_PROBE_VERSION;
  purpose: "observation-only-not-authorization";
  capturedUtc: string;
  page: string;
  applicationVersion: string | null;
  /** 触发前读到的窗口标题（用于核对桌面控制与当前簿归属）。 */
  windowCaption: string | null;
  outcome: WpsSelectionOutcome;
  /** DEV-only scalar diagnostics; no error messages, stacks or host objects. */
  failure: WpsSelectionFailure | null;
  /** 归属核实失败时的具体原因；outcome=rejected 时非空。 */
  rejectReason: WpsSelectionRejectReason | null;
  /** 返回值的 JS 类型（"object" / "boolean" / "string" / "number" / "undefined" / "null"）。 */
  returnType: string | null;
  /** 取消时 InputBox 文档约定返回 false；这里只记录"是否等于 false"，不把它当授权依据。 */
  canceled: boolean | null;
  /** 返回 Range 时的归属核实与值读取结果（不含单元格原始值）。 */
  range: {
    /** 返回 Range 的地址（原样，供采证；归一化比对在内部完成）。 */
    address: string | null;
    /** 返回 Range 的父表名。 */
    sheetName: string | null;
    /** 返回 Range 的父簿名。 */
    workbookName: string | null;
    rows: number | null;
    columns: number | null;
    /** 归属核实是否通过（错簿/错表/错地址/多选区/归属不可核实均为 false）。 */
    identityVerified: boolean;
    /** Value2 getter 的**尝试**次数（归属核实失败时恒为 0）。 */
    valueAttempts: number;
    /** Value2 getter 的**成功**次数（尝试但抛异常不计成功）。 */
    valueSuccesses: number;
    /** 实际值矩阵的行列数（不记录原始数据行内容）。 */
    valueShape: {rows: number; columns: number} | null;
    /** 逐格比对期望值的结果（只记结论）。 */
    matchResult: WpsSelectionMatch;
  } | null;
}

type ReadOnlyApp = Pick<WpsApplication, "Version" | "InputBox" | "ActiveWorkbook" | "ActiveSheet" | "Caption">;

function readCaption(application: ReadOnlyApp): string | null {
  try {
    const caption = (application as WpsApplication & {Caption?: unknown}).Caption;
    if (typeof caption === "string" && caption.trim()) return caption.trim();
  } catch {
    // 读不到标题只是桌面控制观察的缺口，不是选区能力结论。
  }
  try {
    const windows = (application as WpsApplication).Windows;
    const first = windows?.Item(1) as {Caption?: unknown} | undefined;
    if (first && typeof first.Caption === "string" && first.Caption.trim()) return first.Caption.trim();
  } catch {
    // 同上。
  }
  return null;
}

/** 读返回 Range 的地址；可能是属性或函数。 */
function readRangeAddress(range: WpsRange): string | null {
  try {
    const address = range.Address;
    if (typeof address === "function") {
      const value = address.call(range);
      return value == null || value === "" ? null : String(value);
    }
    return address == null || address === "" ? null : String(address);
  } catch {
    return null;
  }
}

/**
 * 归一化地址用于比对：去掉 `$` 与空白、转大写、去掉工作表前缀（`!` 之前），
 * 并把 `:` 归一。返回 null 表示无法归一（地址不可核实）。
 */
export function normalizeRangeAddress(raw: string | null): string | null {
  if (!raw) return null;
  let text = String(raw).trim();
  const bang = text.lastIndexOf("!");
  if (bang >= 0) text = text.slice(bang + 1);
  text = text.replace(/\$/g, "").replace(/\s+/g, "").toUpperCase();
  if (!/^[A-Z]+[0-9]+:[A-Z]+[0-9]+$/.test(text)) return null;
  return text;
}

/** 单一区域 = 归一化后恰好一个冒号且不含逗号（多选区用逗号分隔）。 */
function isSingleArea(normalized: string | null): boolean {
  if (!normalized) return false;
  if (normalized.includes(",")) return false;
  return (normalized.match(/:/g) ?? []).length === 1;
}

function cellEquals(actual: unknown, expected: unknown): boolean {
  // 逐格比对：数字按数值比较（17.125 vs "17.125" 视为相等），其余按宽松相等。
  if (actual === expected) return true;
  const a = Number(actual);
  const e = Number(expected);
  if (Number.isFinite(a) && Number.isFinite(e)) return a === e;
  return String(actual ?? "") === String(expected ?? "");
}

function matrixShape(value: unknown): {rows: number; columns: number} | null {
  if (!Array.isArray(value)) return null;
  if (value.length === 0) return {rows: 0, columns: 0};
  const firstIsArray = Array.isArray(value[0]);
  const rows = firstIsArray ? value.length : 1;
  const columns = firstIsArray ? (Array.isArray(value[0]) ? value[0].length : 1) : value.length;
  if (!Number.isFinite(rows) || !Number.isFinite(columns)) return null;
  return {rows, columns};
}

/** Error fields may themselves be throwing host getters. Never stringify the exception. */
function errorField(error: unknown, key: string): unknown {
  if (error === null || (typeof error !== "object" && typeof error !== "function")) return undefined;
  try { return (error as Record<string, unknown>)[key]; } catch { return undefined; }
}
function numericErrorCode(value: unknown): number | string | null {
  if (typeof value === "number") return Number.isInteger(value) && value >= -2147483648 && value <= 4294967295 ? value : null;
  if (typeof value !== "string" || !/^(?:0x[0-9a-f]{1,8}|-?[0-9]{1,10})$/i.test(value)) return null;
  const number = Number(value);
  return Number.isInteger(number) && number >= -2147483648 && number <= 4294967295 ? value : null;
}
function selectionFailure(kind: WpsSelectionFailure["kind"], stage: WpsSelectionFailure["stage"], error?: unknown): WpsSelectionFailure {
  const name = errorField(error, "name");
  const known = ["Error", "TypeError", "RangeError", "ReferenceError", "SyntaxError", "URIError", "EvalError", "DOMException", "AggregateError"];
  const code = errorField(error, "code");
  return {kind, stage,
    exceptionType: kind === "interface-missing" ? null : typeof name === "string" && known.includes(name) ? name : error === null ? "null" : typeof error,
    errorCode: numericErrorCode(code) ?? (typeof code === "string" && /^(?:E_|DISP_E_|RPC_E_)[A-Z0-9_]{1,40}$/.test(code) ? code : null),
    errorNumber: numericErrorCode(errorField(error, "number")),
    hresult: numericErrorCode(errorField(error, "hresult")) ?? numericErrorCode(errorField(error, "HRESULT"))};
}

/**
 * 触发 Type=8 选区框，核实返回 Range 归属后**直接读同一个 Range**。
 *
 * 顺序（不可颠倒）：InputBox → 核实归属（簿/表/单一区域/准确地址）→ 读 Value2 → 形状 → 逐格比对。
 * 归属核实失败直接 rejected，**不触碰 Value2 getter**（测试用 getter spy 断言零尝试）。
 */
export interface SelectionProbeControls {
  /** DEV checkpoint only. The closure must remain in this page and never be serialized. */
  checkpoint?(read: () => WpsSelectionReport, report: WpsSelectionReport): void;
  canRead?(): boolean;
  phase?(kind: "getter-attempt" | "getter-success"): void;
}

export function probeWpsSelection(
  application: ReadOnlyApp,
  page: string,
  expectation: WpsSelectionExpectation,
  controls?: SelectionProbeControls
): WpsSelectionReport {
  const report: WpsSelectionReport = {
    version: 1,
    probeVersion: WPS_SELECTION_PROBE_VERSION,
    purpose: "observation-only-not-authorization",
    capturedUtc: new Date().toISOString(),
    page,
    applicationVersion: null,
    windowCaption: readCaption(application),
    outcome: "host-unavailable",
    failure: null,
    rejectReason: null,
    returnType: null,
    canceled: null,
    range: null
  };

  try {
    const version = (application as WpsApplication).Version;
    if (typeof version === "string" && /^[\d.]{1,40}$/.test(version)) report.applicationVersion = version;
  } catch {
    // 版本读不到不影响选区探测。
  }

  let returned: unknown;
  let stage: "inputbox-lookup" | "inputbox-call" = "inputbox-lookup";
  try {
    if (typeof application.InputBox !== "function") {
      report.outcome = "host-unavailable";
      report.returnType = "undefined";
      report.failure = selectionFailure("interface-missing", stage);
      return report;
    }
    stage = "inputbox-call";
    // Preserve the actual host receiver and all eight original arguments.
    // 参数顺序：Prompt, Title, Default, Left, Top, HelpFile, HelpContextId, Type。
    returned = application.InputBox(
      "请用鼠标框选一个单元格区域（本测试簿可丢弃）：",
      "选区能力探测",
      "$B$2",
      0,
      0,
      "",
      0,
      WPS_INPUTBOX_TYPE_RANGE
    );
  } catch (error) {
    report.outcome = "host-unavailable";
    report.returnType = "threw";
    report.failure = selectionFailure(stage === "inputbox-call" ? "call-threw" : "property-access-threw", stage, error);
    return report;
  }

  report.returnType = returned === null ? "null" : typeof returned;

  // 取消：文档约定返回 false。只记录现象，不作为任何授权/失效依据。
  if (returned === false) {
    report.canceled = returned === false;
    report.outcome = "canceled";
    return report;
  }

  // 期望返回 Range 对象。
  if (returned === null || returned === undefined || typeof returned !== "object") {
    report.canceled = false;
    report.outcome = "unexpected-return";
    return report;
  }

  const range = returned as WpsRange & {
    Parent?: {Name?: unknown; Parent?: {Name?: unknown}};
    Worksheet?: {Name?: unknown};
    Rows?: {Count: number};
    Columns?: {Count: number};
    Value2?: unknown;
  };

  // ---- 归属核实：先于任何值读取。----
  const rawAddress = readRangeAddress(range);
  const rows = Number(range.Rows?.Count ?? 0);
  const columns = Number(range.Columns?.Count ?? 0);

  let sheetName: string | null = null;
  let workbookName: string | null = null;
  try {
    const sheet = (range.Parent ?? range.Worksheet) as {Name?: unknown; Parent?: {Name?: unknown}} | undefined;
    if (sheet && typeof sheet.Name === "string") sheetName = sheet.Name;
    if (sheet?.Parent && typeof sheet.Parent.Name === "string") workbookName = sheet.Parent.Name;
  } catch {
    // 归属读不到 = 不可核实。
  }

  // 归属不可核实（缺表名/簿名/地址）→ 拒绝，不读值。
  if (sheetName == null || workbookName == null || rawAddress == null) {
    report.outcome = "rejected";
    report.rejectReason = "identity-unresolvable";
    report.range = {
      address: rawAddress, sheetName, workbookName,
      rows: Number.isFinite(rows) && rows > 0 ? rows : null,
      columns: Number.isFinite(columns) && columns > 0 ? columns : null,
      identityVerified: false, valueAttempts: 0, valueSuccesses: 0, valueShape: null, matchResult: "not-verified"
    };
    return report;
  }

  // 错簿 / 错表 → 拒绝，不读值。
  if (workbookName !== expectation.workbookName) {
    report.outcome = "rejected";
    report.rejectReason = "wrong-workbook";
    report.range = {
      address: rawAddress, sheetName, workbookName,
      rows: Number.isFinite(rows) && rows > 0 ? rows : null,
      columns: Number.isFinite(columns) && columns > 0 ? columns : null,
      identityVerified: false, valueAttempts: 0, valueSuccesses: 0, valueShape: null, matchResult: "not-verified"
    };
    return report;
  }
  if (sheetName !== expectation.sheetName) {
    report.outcome = "rejected";
    report.rejectReason = "wrong-sheet";
    report.range = {
      address: rawAddress, sheetName, workbookName,
      rows: Number.isFinite(rows) && rows > 0 ? rows : null,
      columns: Number.isFinite(columns) && columns > 0 ? columns : null,
      identityVerified: false, valueAttempts: 0, valueSuccesses: 0, valueShape: null, matchResult: "not-verified"
    };
    return report;
  }

  const normalized = normalizeRangeAddress(rawAddress);
  // 多选区（逗号分隔或非单冒号）→ 拒绝，不读值。
  if (!isSingleArea(normalized)) {
    report.outcome = "rejected";
    report.rejectReason = "multi-area";
    report.range = {
      address: rawAddress, sheetName, workbookName,
      rows: Number.isFinite(rows) && rows > 0 ? rows : null,
      columns: Number.isFinite(columns) && columns > 0 ? columns : null,
      identityVerified: false, valueAttempts: 0, valueSuccesses: 0, valueShape: null, matchResult: "not-verified"
    };
    return report;
  }
  // 地址不符（含 B2:B5 等超范围）→ 拒绝，不读值。
  const expectedNormalized = normalizeRangeAddress(expectation.address);
  if (normalized !== expectedNormalized) {
    report.outcome = "rejected";
    report.rejectReason = "address-mismatch";
    report.range = {
      address: rawAddress, sheetName, workbookName,
      rows: Number.isFinite(rows) && rows > 0 ? rows : null,
      columns: Number.isFinite(columns) && columns > 0 ? columns : null,
      identityVerified: false, valueAttempts: 0, valueSuccesses: 0, valueShape: null, matchResult: "not-verified"
    };
    return report;
  }
  // 行列数不符 → 拒绝，不读值。
  if (rows !== expectation.rows || columns !== expectation.columns) {
    report.outcome = "rejected";
    report.rejectReason = "address-mismatch";
    report.range = {
      address: rawAddress, sheetName, workbookName,
      rows: Number.isFinite(rows) && rows > 0 ? rows : null,
      columns: Number.isFinite(columns) && columns > 0 ? columns : null,
      identityVerified: false, valueAttempts: 0, valueSuccesses: 0, valueShape: null, matchResult: "not-verified"
    };
    return report;
  }

  report.outcome = "awaiting-read";
  report.range = {address: rawAddress, sheetName, workbookName, rows, columns,
    identityVerified: true, valueAttempts: 0, valueSuccesses: 0, valueShape: null, matchResult: "not-verified"};
  let consumed = false;
  const read = (): WpsSelectionReport => {
    if (consumed) return report;
    consumed = true;
    if (controls?.canRead && !controls.canRead()) {
      report.outcome = "rejected"; report.rejectReason = "lifecycle-invalidated";
      return report;
    }
  // ---- 归属核实通过，才读值（直接读同一个 Range）。----
  let valueAttempts = 0;
  let valueSuccesses = 0;
  let valueShape: {rows: number; columns: number} | null = null;
  let matchResult: WpsSelectionMatch = "unreadable";
  try {
    valueAttempts = 1;
    controls?.phase?.("getter-attempt");
    const value = range.Value2;
    valueSuccesses = 1;
    controls?.phase?.("getter-success");
    valueShape = matrixShape(value);
    if (valueShape && valueShape.rows === expectation.rows && valueShape.columns === expectation.columns) {
      // 逐格比对期望值，只记结论。
      const matrix = value as unknown[];
      let allMatch = true;
      if (Array.isArray(matrix) && matrix.length > 0 && Array.isArray(matrix[0])) {
        const rowsArr = matrix as unknown[][];
        for (let r = 0; r < expectation.rows; r += 1) {
          for (let c = 0; c < expectation.columns; c += 1) {
            if (!cellEquals(rowsArr[r]?.[c], expectation.expectedValues[r]?.[c])) { allMatch = false; break; }
          }
          if (!allMatch) break;
        }
      } else {
        // 单列可能拍平成单层数组。
        const flat = matrix as unknown[];
        for (let i = 0; i < expectation.rows * expectation.columns; i += 1) {
          const r = Math.floor(i / expectation.columns);
          const c = i % expectation.columns;
          if (!cellEquals(flat[i], expectation.expectedValues[r]?.[c])) { allMatch = false; break; }
        }
      }
      matchResult = allMatch ? "match" : "mismatch";
    } else {
      matchResult = "mismatch";
    }
  } catch (error) {
    // 读值抛异常：attempts 已 +1，successes 保持 0。
    report.failure = selectionFailure("value-read-threw", "value-read", error);
  }

  report.outcome = "returned-range";
  report.canceled = false;
  report.range = {
    address: rawAddress,
    sheetName,
    workbookName,
    rows: Number.isFinite(rows) && rows > 0 ? rows : null,
    columns: Number.isFinite(columns) && columns > 0 ? columns : null,
    identityVerified: true,
    valueAttempts,
    valueSuccesses,
    valueShape,
    matchResult
  };
  if (controls?.canRead && !controls.canRead()) {
    report.outcome = "rejected";
    report.rejectReason = "lifecycle-invalidated";
  }
  return report;
  };
  if (controls?.checkpoint) { controls.checkpoint(read, report); return report; }
  return read();
}

/** 每个窗格实例（page）独立的存储键，避免双页面交错互相覆盖。 */
export const WPS_SELECTION_PROBE_STORAGE = "excel-bro-dev-selection-probe-v2";

type StorageLike = Pick<Storage, "getItem" | "setItem">;

function storageKey(page: string): string {
  return `${WPS_SELECTION_PROBE_STORAGE}:${page}`;
}

/** 读回指定窗格实例的选区探测时间线；只认当前页自己的键。 */
export function loadSelectionLog(storage: StorageLike | undefined, page: string): WpsSelectionReport[] {
  if (!storage) return [];
  try {
    const raw = storage.getItem(storageKey(page));
    if (!raw) return [];
    const parsed = JSON.parse(raw) as {reports: WpsSelectionReport[]};
    if (!parsed || !Array.isArray(parsed.reports)) return [];
    return parsed.reports.slice(-50);
  } catch {
    return [];
  }
}

/** 保存指定窗格实例的时间线；只写当前页自己的键，不影响其它页。 */
export function saveSelectionLog(
  storage: StorageLike | undefined,
  page: string,
  reports: WpsSelectionReport[]
): boolean {
  if (!storage) return false;
  try {
    storage.setItem(storageKey(page), JSON.stringify({reports: reports.slice(-50)}));
    return true;
  } catch {
    return false;
  }
}
