import { ReviewTargetConflictError } from '@excel-bro/core/resultReview';
import {assertWpsTargetWorksheets, captureWpsTargetWorksheets} from "./wpsTargetWorksheetIdentity";
import type {TargetWorksheetEvidence} from "@excel-bro/core/targetWorksheetIdentity";
import { calculatedEvidenceIssue } from "@excel-bro/core/calculatedResultEvidence";
import { assertWpsCalculatedSources, assertWpsCopyTargets } from "./wpsCalculatedResultEvidence";
import { sameJsonEvidence } from "@excel-bro/core/jsonEvidence";
import {assertPendingFingerprint} from '@excel-bro/core/pendingTargetState';
import {
  assertFormulaPlanReference,
  FORMULA_SOURCE_CHANGED_MESSAGE,
  FORMULA_SOURCE_EVIDENCE_MISSING_MESSAGE,
  FORMULA_SOURCE_UNVERIFIABLE_MESSAGE,
  formulaMatrixSite,
  formulaResumeGate,
  formulaSheetReferences,
  formulaSourceEvidenceRequirement,
  formulaWriteMatrixIssue
} from "@excel-bro/core/formulaWriteback";
import {isTrustedLiteralPlan, stampLiteralPlanOrigin} from "@excel-bro/core/literalPlanOrigin";
import {
  anchorSheetsWithin,
  judgePlanSourceGate,
  planHasBakedValues,
  planSourceAnchor,
  planSourceComparisonNeeded,
  planSourceGateMessage
} from "@excel-bro/core/planSourceAnchor";
import { BORDER_FIELDS, borderField, borderTarget, applyWpsBorders, expandWpsBorders, type BorderAction } from "./wpsBorders";
import type { CellBorderSide } from "@excel-bro/core/borderEdges";
import { filteredSourceRows } from "./wpsFilteredPlan";
import { computationPresentation, computedValuesPlan, isCompleteSourceMatrix } from "./wpsComputedPlan";
import { copyRangePlan } from "@excel-bro/core/copyRangePlan";
import { writeTableLayout, WRITE_TABLE_HEADER_FILL } from "@excel-bro/core/writeTableLayout";
import capabilities from "../../../config/capabilities.json";
import { readWpsRangeValues } from "./wpsRangeValues";
import { writeWpsMatrix } from "./wpsWriteMatrix";
import {
  beginHostWriteScope,
  endHostWriteScope,
  countHostWrite
} from "./wpsHostWriteCounter";
import type { HostWriteAudit } from "@excel-bro/core/hostWriteAudit";
import type { WorkbookLocator } from "@excel-bro/core/contracts";
import {
  buildRangeChangeReview,
  type ChangeReviewStatus,
  type ChangeSnapshot,
  type RangeChangeReview
} from "@excel-bro/core/changeReview";
import type { AnalysisPlan, CellValue, ExcelAction, WpsResumeContext, WpsExecutionState } from "../../excel-addin/src/contracts";
import { numberFormatResumeEligible, rebuildNumberFormatRecovery, assertNumberFormatContents, readNumberFormatContent } from "./wpsNumberFormatRecovery";
import { assertFormatActionFields, assertWpsRecoveryDescriptor } from "../../excel-addin/src/contracts";
import {
  assertRectangularValues,
  blankCellMatrix,
  parseExplicitA1Rect,
  writeMatrixShapeIssue
} from "../../excel-addin/src/planCore";
import { assertSafeFormula } from "../../excel-addin/src/formulaSafety";
import type { WpsApplication, WpsRange, WpsWorksheet } from "./wpsHost";
import { wpsReadWorkbook } from "./wpsResultReviewTarget";
import {
  assertWpsAuthorization,
  authorizeWpsSheets,
  listWpsWorksheets,
  normalizeWpsMatrix,
  wpsAuthorizedSourceFingerprint,
  type WpsReadAuthorization
} from "./wpsWorkbookReader";
import { wpsApplicationWriteVersionStatus } from "./wpsWriteVersionGate";
import { wpsUndoReadbackTargets } from "./wpsAppliedActions";
import {
  assertWpsVerifiedSetAlignment,
  assertWpsVerifiedResizeRange,
  wpsColorFromHex,
  wpsOleColorFromHex,
  wpsHorizontalAlignment,
  wpsVerticalAlignment
} from "./wpsFormatCapability";
import {
  captureWpsFormatSnapshot,
  restoreWpsFormatSnapshot,
  sameWpsFormatSnapshot,
  wpsUniformCellStyle,
  type WpsFormatField,
  type WpsFormatSnapshot
} from "./wpsFormatSnapshot";
/*
 * 排序/去重的**顺序语义**来自共享层：两端必须排出同一个结果，
 * 不能各写一份比较器。范围/格式/公式等宿主相关的守卫留在本文件。
 */
import { sortedMatrix } from "@excel-bro/core/tableTransforms";

const STORAGE_KEY = "excel-bro.wps.undo.v1";

// 双栏对照的规模上限只影响"展示与采集"，不影响写入与撤销的正确性。
// WPS 自有 wpsWrite.maxCells（当前 1000，见 prepareWpsPlan）远小于此处，
// 这里是配置被调大之后的第二道闸：超限就不再采集显示值，只留公式判定改动。
const CHANGE_REVIEW_CAPTURE_MAX_CELLS = capabilities.changeReview.captureMaxCells;
const CHANGE_REVIEW_LIMIT = {
  maxRows: capabilities.changeReview.maxRows,
  maxTotalCells: capabilities.changeReview.maxTotalCells
};

type SupportedAction =
  | Extract<ExcelAction, { type: "writeValues" }>
  | Extract<ExcelAction, { type: "writeFormulas" }>
  | Extract<ExcelAction, { type: "clearRange" }>
  | Extract<ExcelAction, { type: "setFont" }>
  | Extract<ExcelAction, { type: "setAlignment" }>
  | Extract<ExcelAction, { type: "resizeRange" }>
  | Extract<ExcelAction, { type: "setFill" }>
  | Extract<ExcelAction, { type: "setNumberFormat" }>
  | Extract<ExcelAction, { type: "sortRange" }>
  | BorderAction;

/** 值动作（writeValues / writeFormulas / clearRange）—— 走值矩阵路径。 */
type ValueAction = Extract<SupportedAction, { type: "writeValues" | "writeFormulas" | "clearRange" }>;

/** 格式动作（setFont / setAlignment / resizeRange）—— 走格式快照路径。 */
type FormatAction = Extract<SupportedAction, { type: "setFont" | "setAlignment" | "resizeRange" | "setFill" | "setNumberFormat" | "setBorders" }>;

/** 格式动作在 StoredAction 里可用的字段形状（不含 sheet/range 定位字段，那些单独传）。 */
export type FormatActionFields =
  | { type: "setFont"; bold?: boolean | null; italic?: boolean | null; name?: string | null; size?: number | null; color?: string | null }
  | { type: "setAlignment"; horizontal?: string | null; vertical?: string | null; wrapText?: boolean | null }
  | { type: "resizeRange"; rowHeight?: number | null; columnWidth?: number | null }
  | { type: "setFill"; color: string }
  | { type: "setNumberFormat"; formatCode: string }
  | BorderAction;

/** 从 ExcelAction 格式动作提取 FormatActionFields（prepareFormatAction 用）。 */
function asFormatFieldsFromExcelAction(
  action: Extract<ExcelAction, { type: "setFont" | "setAlignment" | "resizeRange" | "setFill" | "setNumberFormat" | "setBorders" }>
): FormatActionFields {
  switch (action.type) {
    case "setBorders": return action;
    case "setFill": return { type: "setFill", color: action.color };
    case "setNumberFormat": return { type: "setNumberFormat", formatCode: action.formatCode };
    case "setFont":
      return { type: "setFont", bold: action.bold, italic: action.italic, name: action.name, size: action.size, color: action.color };
    case "setAlignment":
      return { type: "setAlignment", horizontal: action.horizontal, vertical: action.vertical, wrapText: action.wrapText };
    case "resizeRange":
      return { type: "resizeRange", rowHeight: action.rowHeight, columnWidth: action.columnWidth };
  }
}

/**
 * 把 prepared/stored 动作收窄成格式动作字段形状（供 apply/回读/恢复/副本审阅使用）。
 * 优先从 `formatAction` 字段读取（`prepareFormatAction` 已把具体字段存进去）。
 */
export function asFormatFields(action: { formatAction?: FormatActionFields } | StoredAction): FormatActionFields {
  return action.formatAction ?? asFormatFieldsFromExcelAction(action as unknown as Extract<ExcelAction, { type: "setFont" | "setAlignment" | "resizeRange" | "setFill" | "setNumberFormat" | "setBorders" }>);
}

/**
 * 执行器**真正**能跑完闭环（预览快照 / 执行 / 回读 / 撤销）的动作键。
 *
 * 之所以要有这份运行期清单，而不只靠类型：`capabilities.wpsWrite.allowedActions`
 * 是**配置**，`supportedAction()` 是**类型**，两者之间没有任何东西保证一致。
 * 曾经的风险形态就是"配置里放开了某个动作、执行器其实不认"——它在运行期
 * 表现成"计划被静默拒绝"，而配置读起来却像是已接通。
 *
 * `assertAllowedAction` 与漂移检测测试都认这一份，`clearRange` 按 `applyTo` 细分。
 *
 * 格式动作按已实现且可采集恢复证据的属性子集开放，实机证据另行记录：
 * 动作名进了这份清单只说明"执行器认这个动作类型"，属性级守卫在
 * `assertWpsVerifiedSetFont`/`assertWpsVerifiedSetAlignment`/`assertWpsVerifiedResizeRange`
 * 与 `prepareWpsPlan` 预检里兜住（underline/columnWidth 等未实现属性明确拒绝）。
 */
export const WPS_SUPPORTED_ACTION_KEYS: readonly string[] = [
  "writeValues",
  "writeFormulas",
  "clearRange:contents",
  "setFont",
  "setAlignment",
  "resizeRange",
  "setFill",
  "setNumberFormat",
  "writeTable",
  "copyRange",
  "computeValues",
  "setBorders",
  "sortRange"
];

type Rect = {
  startRow: number;
  startColumn: number;
  endRow: number;
  endColumn: number;
};

export type WpsPreparedAction = {
  actionIndex: number;
  type: "writeValues" | "writeFormulas" | "clearRange" | "setFont" | "setAlignment" | "resizeRange" | "setFill" | "setNumberFormat" | "setBorders" | "sortRange";
  sheetIndex: number;
  sheetName: string;
  range: string;
  rowCount: number;
  columnCount: number;
  cellCount: number;
  values: CellValue[][];
  preview: CellValue[][];
  /**
   * 预览生成那一刻、目标区域在宿主里的**真实原值**（与 `previewFingerprint` 同源同一次读取）。
   *
   * 只活在内存里，供确认卡首屏的「修改前」列使用 —— 让用户在写入前看到"到底改了什么"。
   * 出站闸 `wpsRecoveryDescriptor` 是**白名单投影**，不会取这两个字段，所以它
   * 没有路径进入登记请求；执行时会随既有撤销记录保存在宿主 PluginStorage。
   */
  beforeValues: CellValue[][];
  /** false = 宿主这次没交出 `Value2`，确认卡必须标"原值未取得"，不得拿公式顶替。 */
  beforeValuesCaptured: boolean;
  /** Target state when the user was shown this preview. */
  previewFingerprint: string;
  rect: Rect;
  /**
   * 格式动作（setFont/setAlignment/resizeRange）专属：预览时采集的**逐格/逐行格式快照**。
   * 值动作（writeValues 等）没有此字段。
   */
  formatSnapshot?: WpsFormatSnapshot;
  /** 格式动作的具体字段（bold/horizontal/rowHeight 等），供执行/回读/恢复使用。 */
  formatAction?: FormatActionFields;
};

/** Kept in memory only: source values are never sent to the model or persisted as confirmation metadata. */
export type WpsSourceSnapshot = {
  sheetName: string;
  range: string;
  values: CellValue[][];
};

type WpsPreparedSource = {
  presentationFingerprint?: string;
  sheetIndex: number;
  sheetName: string;
  range: string;
  rowCount: number;
  columnCount: number;
  previewFingerprint: string;
  /**
   * 这条证据**只为精确恢复**而采（公式依赖表的整张有效区域），不参与"预览后源变了就
   * 不许执行"那道闸。
   *
   * 为什么要分开：公式写下去的是**文本**，宿主执行时按当时的源值自己算 —— 预览之后
   * 源值变了，正常执行本来就该按新值算（产品规则：该规则针对恢复，不改变正常公式的
   * 自动重算）。把恢复用的基线也塞进执行期复核，等于让"来源变了就停"顺手改掉了
   * 正常写入行为，还会和 Excel 端不一致（那边这份基线只喂续跑闸）。
   */
  coverageOnly?: boolean;
};

export type WpsPreparedPlan = {
  targetWorksheetEvidence?: TargetWorksheetEvidence;
  plan: AnalysisPlan;
  /** Original parameterized operation for saved tools, never a replacement for execution evidence. */
  originalPlan?: AnalysisPlan;
  /** In-memory only; needed to recheck the original calculation input after a preview edit. */
  sourceSnapshots: WpsSourceSnapshot[];
  authorization: WpsReadAuthorization;
  workbookIdentity: string;
  hostVersion: string | null;
  actions: WpsPreparedAction[];
  sources: WpsPreparedSource[];
  totalCells: number;
  /**
   * 这份 SDK / 本地结果引用计划需要来源锚点。由宿主入口提供出处，
   * 准备时在动作展开之前按 `planHasBakedValues` 固定，并纳入不可变快照。
   *
   * 为什么要记而不是事后从 `prepared.plan` 反推：`copyRange` / `computeValues`
   * 会被准备阶段展开成带具体值的 `writeValues`，可它们的值**是刚刚读出来的**，
   * 由 `sources` 的逐区域指纹复核兜住。反过来，一份"服务端算好的 writeValues
   * 顺带一个 copyRange"的计划展开后也长这样，但它那部分固定值没有任何本机依据。
   * 事后反推就会把两者混成一种，等于给混装计划开后门。
   */
  sourceAnchorRequired: boolean;
  /**
   * 公式依赖表的**覆盖记账**：表名 → 已经登记证据的那块区域（含该表当时的整张有效区域）。
   *
   * 为什么表名不够（2026-10-30 补的缺口）：`sources` 里的证据是**读过的区域**，
   * 不是整张表。以前只要"这张表出现在读取记录里"就放行，于是"公式读 `来源!B10`、
   * 读取记录只盖到 `来源!A1:A3`"这种形状能登记，改掉 B10 也拦不住续跑。
   * 现在登记时按依赖表的整张有效区域补一块证据，并把"哪块区域算覆盖"记在这里；
   * 续跑前还要核对现场的有效区域仍落在登记的那块里（见 `assertWpsFormulaSourceCoverage`）。
   *
   * 这张**映射表**只在内存里：`wpsRecoveryDescriptor` 是白名单投影，不取这个字段。
   * 别把它读成"覆盖证据不落盘"：那块矩形与两个指纹会作为 `resumeContext.sources` 进登记请求，
   * 并随恢复包（`sourceEvidence`）由本机后端落盘；只有**值矩阵**留在 `sourceSnapshots`。
   * 续跑侧的判据靠持久化的"公式文本 + `context.sources` 的矩形/行列数/两个指纹"重建
   * （第二十三轮核实）。
   */
  formulaSourceCoverage?: Record<string, string>;
  previewRevision: string;
  confirmationSnapshot: string;
};

export type StoredAction = WpsPreparedAction & {
  numberFormatRecovery?: {formatCode:string;beforeFormat:string;contentFingerprint:string};
  beforeValues: CellValue[][];
  beforeFormulas: CellValue[][];
  beforeFingerprint: string;
  afterFingerprint: string | null;
  appliedRows: number;
  /** 格式动作的写前格式快照（执行前采集，撤销用）。值动作无此字段。 */
  beforeFormatSnapshot?: WpsFormatSnapshot;
  /**
   * 格式动作**整份计划执行后**的最终格式快照（按本动作区域采集）。值动作无此字段。
   *
   * 撤销冲突检测按**最终恢复影响范围**比对：本动作声明过的属性，现场是否仍等于
   * 计划整体产出的最终格式。**不能**用"本动作声明的目标值"—— 同属性后续覆盖
   * （字号先 12→14 再 14→16）时第一步声明的 14 早被覆盖成 16，按目标值判会误报冲突。
   */
  afterFormatSnapshot?: WpsFormatSnapshot;
};

/** 一次动作写完之后回读到的整块结果。只活在内存里 —— 不进 `WpsUndoRecord`（那个会落 PluginStorage）。 */
export type WpsActionAfter = {
  values: CellValue[][];
  formulas: CellValue[][];
  /** false = 宿主这次没把 Value2 暴露出来，双栏只能显示"显示值未采集"。 */
  valuesCaptured: boolean;
};

export type WpsUndoRecord = {
  targetWorksheetEvidence?: TargetWorksheetEvidence;
  resume?: { taskId: string; context: WpsResumeContext };
  /**
   * 本机恢复包的到期时间（ISO）。**只有从持久恢复包水合出来的记录才有这个字段。**
   *
   * 两个窗口必须分开：
   * - 仅宿主缓存（同一进程/同一窗格）：沿用 `wpsResumeMaxAgeSeconds`（默认 30 分钟），
   *   这是"临时缓存还能信多久"的经验值；
   * - 持久恢复包：按服务端登记的保留期（默认 7 天）。完整退出宿主后还能续跑，
   *   靠的正是这一条，而不是把 30 分钟调大。
   * 到期时间不随查询刷新：它是保存那一刻算出来的固定点。
   */
  resumeExpiresAt?: string;
  version: 1 | 2;
  executionId: string;
  planId: string;
  planTitle: string;
  createdAt: string;
  workbookIdentity: string;
  authorizedSheetNames: string[];
  state: "ready" | "applying" | "verified" | "partial_write_recoverable" | "undoing" | "restored" | "undo_conflict";
  actions: StoredAction[];
  error: string | null;
};

export type WpsExecutionProgress = {
  stage: "snapshot" | "writing" | "verifying" | "undoing";
  message: string;
  actionIndex?: number;
  actionType?: WpsPreparedAction["type"];
  sheetName?: string;
  range?: string;
  completedRows?: number;
  totalRows?: number;
  actionCount?: number;
  cellCount?: number;
};

function columnName(index: number): string {
  let value = index;
  let result = "";
  while (value > 0) {
    const remainder = (value - 1) % 26;
    result = String.fromCharCode(65 + remainder) + result;
    value = Math.floor((value - 1) / 26);
  }
  return result;
}

function parseA1Range(address: string): Rect {
  const rect = parseExplicitA1Rect(address);
  if (!rect) throw new Error(`WPS 首版只支持明确的 A1 矩形区域，无法执行「${address}」。`);
  return rect;
}

function rangeAddress(rect: Rect, offsetRows = 0, rowCount?: number): string {
  const startRow = rect.startRow + offsetRows;
  const endRow = rowCount == null ? rect.endRow : startRow + rowCount - 1;
  const first = `${columnName(rect.startColumn)}${startRow}`;
  const last = `${columnName(rect.endColumn)}${endRow}`;
  return first === last ? first : `${first}:${last}`;
}

function rangeFor(sheet: WpsWorksheet, address: string): WpsRange {
  const range = sheet.Range?.(address);
  if (!range) throw new Error(`WPS 无法读取区域「${sheet.Name}!${address}」。`);
  return range;
}

/** `inner` 是否整块落在 `outer` 里（含边界）。 */
function rectContains(outer: Rect, inner: Rect): boolean {
  return (
    outer.startRow <= inner.startRow &&
    outer.startColumn <= inner.startColumn &&
    outer.endRow >= inner.endRow &&
    outer.endColumn >= inner.endColumn
  );
}

/**
 * 工作表**当前**的已用区域（可读时）。
 *
 * 只认宿主明确给出的四个整数；缺一个就返回 `null` —— "不知道有效区域多大"和
 * "有效区域是 A1"是两件事，后者会让覆盖判定凭空通过。
 */
function usedSheetRect(sheet: WpsWorksheet): Rect | null {
  let used: WpsRange | undefined;
  try {
    used = sheet.UsedRange;
  } catch {
    return null;
  }
  if (!used) return null;
  const startRow = Number(used.Row);
  const startColumn = Number(used.Column);
  const rows = Number(used.Rows?.Count ?? 0);
  const columns = Number(used.Columns?.Count ?? 0);
  if (!Number.isInteger(startRow) || startRow < 1 || !Number.isInteger(startColumn) || startColumn < 1) return null;
  if (!Number.isInteger(rows) || rows < 1 || !Number.isInteger(columns) || columns < 1) return null;
  return { startRow, startColumn, endRow: startRow + rows - 1, endColumn: startColumn + columns - 1 };
}

function canonicalCell(value: unknown): CellValue {
  if (value == null || value === "") return null;
  if (typeof value === "string" || typeof value === "boolean") return value;
  if (typeof value === "number") return Number.isFinite(value) ? value : String(value);
  return String(value);
}

function canonicalMatrix(values: readonly (readonly unknown[])[]): CellValue[][] {
  return values.map((row) => row.map(canonicalCell));
}

function legacyMatrixFingerprint(values: CellValue[][], formulas: CellValue[][]): string {
  const normalizedValues = canonicalMatrix(values);
  const normalizedFormulas = canonicalMatrix(formulas);
  const logicalCells = normalizedValues.map((row, rowIndex) =>
    row.map((value, columnIndex) => {
      const formula = normalizedFormulas[rowIndex]?.[columnIndex];
      return typeof formula === "string" && formula.startsWith("=")
        ? { formula }
        : { value };
    })
  );
  const text = JSON.stringify(logicalCells);
  let hash = 0x811c9dc5;
  for (let index = 0; index < text.length; index += 1) {
    hash ^= text.charCodeAt(index);
    hash = Math.imul(hash, 0x01000193);
  }
  return `${text.length}:${(hash >>> 0).toString(16).padStart(8, "0")}`;
}

function typedCell(value: CellValue): readonly [string, CellValue?] {
  if (value === null) return ["null"];
  return [typeof value, value];
}

/** v2 keeps null and empty string distinct and binds a formula ahead of its displayed value. */
export function matrixFingerprintV2(values: CellValue[][], formulas: CellValue[][]): string {
  const logicalCells = values.map((row, rowIndex) =>
    row.map((value, columnIndex) => {
      const formula = formulas[rowIndex]?.[columnIndex];
      return typeof formula === "string" && formula.startsWith("=")
        ? ["formula", formula]
        : typedCell(value);
    })
  );
  const text = JSON.stringify(logicalCells);
  let hash = 0x811c9dc5;
  for (let index = 0; index < text.length; index += 1) {
    hash ^= text.charCodeAt(index);
    hash = Math.imul(hash, 0x01000193);
  }
  return `v2:${text.length}:${(hash >>> 0).toString(16).padStart(8, "0")}`;
}

function fingerprintForVersion(values: CellValue[][], formulas: CellValue[][], version: 1 | 2): string {
  return version === 1
    ? legacyMatrixFingerprint(values, formulas)
    : matrixFingerprintV2(values, formulas);
}

function readMatrices(range: WpsRange, rows: number, columns: number, version: 1 | 2 = 2) {
  const { values, valuesCaptured } = readWpsRangeValues(range, rows, columns);
  const formulas = normalizeWpsMatrix(range.Formula, rows, columns);
  return {
    values,
    formulas,
    fingerprint: fingerprintForVersion(values, formulas, version),
    // 宿主没把 Value2 交出来时不能拿公式顶替：`normalizeWpsMatrix` 会把 undefined
    // 归一成 null，看上去跟"空单元格"一模一样。这里如实记一笔，交给双栏显示。
    valuesCaptured
  };
}

/**
 * `range.Formula` 对常量单元格返回的是常量本身（"123"、"abc"），只有 `=` 开头才是
 * 真公式 —— 与 `legacyMatrixFingerprint` / `matrixFingerprintV2` 的口径一致，
 * 双栏不得另立一套，否则同一格在两处会有不同身份。
 */
export function toChangeFormulas(matrix: CellValue[][]): (string | null)[][] {
  return matrix.map((row) =>
    row.map((cell) => (typeof cell === "string" && cell.startsWith("=") ? cell : null))
  );
}

/**
 * 由「本次写前快照 + 本次写后回读」生成一份双栏对照。纯函数，不碰宿主。
 *
 * `matched` 三态：true = 回读与计划一致；false = 不一致；null = 根本没走到比对
 * （写了但中途抛错）。三者都不能算"已核对通过"，只有 true 能得到 `applied`。
 */
export function wpsActionChangeReview(
  action: StoredAction,
  after: WpsActionAfter | null,
  matched: boolean | null
): RangeChangeReview {
  const status: ChangeReviewStatus =
    action.appliedRows === 0
      ? "not_executed"
      : matched === true
        ? "applied"
        : matched === false
          ? "readback_mismatch"
          : "readback_failed";
  const capture = action.rowCount * action.columnCount <= CHANGE_REVIEW_CAPTURE_MAX_CELLS;
  const before: ChangeSnapshot = {
    values: capture
      ? action.beforeValues
      : action.beforeValues.map((row) => row.map(() => null)),
    formulas: toChangeFormulas(action.beforeFormulas),
    valuesCaptured: capture
  };
  // 没有 after（压根没写、或没读成）时**不**用空矩阵冒充"写成了空"：
  // 整块标成未采集，界面只会看到"显示值未采集"。
  const afterSnapshot: ChangeSnapshot =
    after && capture
      ? {
          values: after.values,
          formulas: toChangeFormulas(after.formulas),
          valuesCaptured: after.valuesCaptured
        }
      : { values: [], formulas: [], valuesCaptured: false };
  return buildRangeChangeReview({
    sheet: action.sheetName,
    range: action.range,
    phase: "actual",
    status,
    before,
    after: afterSnapshot,
    appliedRows: action.appliedRows,
    limit: CHANGE_REVIEW_LIMIT
  });
}

function hasAmbiguousLogicalCell(values: CellValue[][], formulas: CellValue[][]): boolean {
  return values.some((row, rowIndex) => row.some((value, columnIndex) => {
    const formula = formulas[rowIndex]?.[columnIndex];
    return !(typeof formula === "string" && formula.startsWith("=")) && (value === null || value === "");
  }));
}

function confirmationSnapshot(prepared: WpsPreparedPlan): string {
  return JSON.stringify({
    plan: prepared.plan,
    targetWorksheetEvidence: prepared.targetWorksheetEvidence,
    originalPlan: prepared.originalPlan,
    sourceSnapshots: prepared.sourceSnapshots,
    sheets: prepared.authorization.sheets.map(({ index, name }) => ({ index, name })),
    workbookIdentity: prepared.workbookIdentity,
    hostVersion: prepared.hostVersion,
    actions: prepared.actions,
    sources: prepared.sources,
    sourceAnchorRequired: prepared.sourceAnchorRequired,
    totalCells: prepared.totalCells,
    previewRevision: prepared.previewRevision
  });
}

/** A staged native comparison must not bypass the preview's immutable confirmation snapshot. */
export function assertWpsPreparedPlanUnchanged(prepared: WpsPreparedPlan): void {
  if (confirmationSnapshot(prepared) !== prepared.confirmationSnapshot) {
    throw new Error("写入计划或预览已变化，请重新预览并确认后再执行。");
  }
}

function matricesEqual(actual: CellValue[][], expected: CellValue[][]): boolean {
  // Readback must preserve the plan's cell values. The legacy fingerprint above
  // intentionally folds empty strings for existing undo records, but that
  // compatibility rule must not make a failed write look verified.
  return JSON.stringify(actual) === JSON.stringify(expected);
}

function overlaps(left: WpsPreparedAction, right: WpsPreparedAction): boolean {
  if (left.sheetName !== right.sheetName) return false;
  const geometric = !(
    left.rect.endRow < right.rect.startRow ||
    right.rect.endRow < left.rect.startRow ||
    left.rect.endColumn < right.rect.startColumn ||
    right.rect.endColumn < left.rect.startColumn
  );
  if (!geometric) return false;
  // Values and declared format fields have separate snapshots and restoration.
  // Only two value writes are ambiguous; value + format is needed by writeTable.
  if (isFormatActionType(left.type) || isFormatActionType(right.type)) return false;
  return true;
}

function workbookIdentity(authorization: WpsReadAuthorization): string {
  const identity = authorization.workbookFullName?.trim();
  if (!identity || !/^[A-Za-z]:\\[^\r\n]+\.xlsx$/i.test(identity)) {
    throw new Error("WPS 写入需要已保存到本地磁盘的 .xlsx 工作簿。请先保存为 .xlsx，核对授权范围，再重新发起任务。原表未写入。");
  }
  return identity.toLowerCase();
}

/**
 * WPS 身份的共享层内部表示（方案 §2.3 第 1 条）。
 *
 * 值沿用 `workbookIdentity` 的既有归一（仅小写，**不**把反斜杠转正斜杠）——
 * 已落盘的 `WpsUndoRecord.workbookIdentity` 就是这个形态，改动会让现有撤销记录
 * 对不上。core 的 `sameLocator` 比对 wps-path 时对两种分隔符都归一，故不受影响。
 *
 * 这个 locator **不会**出网：WPS 恢复按方案 §2.3 第 2 条保持客户端权威，
 * 服务端不参与，也不存在折叠成 `url:` 字符串的路径。
 */
export function wpsWorkbookLocator(
  authorization: WpsReadAuthorization
): WorkbookLocator {
  return { kind: "wps-path", value: workbookIdentity(authorization) };
}

function selectedSheet(
  application: WpsApplication,
  authorization: WpsReadAuthorization,
  sheetName: string
): { index: number; sheet: WpsWorksheet } {
  const authorized = authorization.sheets.find((sheet) => sheet.name === sheetName);
  if (!authorized) throw new Error(`计划引用了未授权工作表「${sheetName}」，已拒绝整份计划。`);
  return {
    index: authorized.index,
    sheet: assertWpsAuthorization(application, authorization, authorized)
  };
}

/**
 * 公式文本里点名的**已存在**工作表必须都在本次授权范围内 —— 写入前拒绝整份计划。
 *
 * 为什么需要这一条：`writeFormulas` 的动作只声明**写入目标**，跨表依赖藏在文本里
 * （`=其他!A1*2`）。`selectedSheet` 的授权闸只看 `action.sheet`，于是这条公式会把
 * 一张**没被勾选**的表的值算进已授权目标格 —— 用户没有授权的数据被读出来并留在
 * 表里，等于把授权边界从"勾选的那几张"放大到"任何一张"。所以这里的结论是
 * **拒绝，零写入**，而不是"照写、只是不登记精确恢复"（后者是恢复口径，不是授权口径）。
 *
 * 判据与 Excel 端 `validatePlan` 的公式引用闸**逐条同口径**（同一份
 * `formulaSheetReferences`，`apps/excel-addin/src/excel.ts` 的 `references.dynamic` /
 * `isUnauthorizedExistingSheet`），顺序也一致：先动态、再未授权。
 * - **动态引用**（`INDIRECT` / `OFFSET`）解析不出它读哪张表 ⇒ 无法核对依赖是否在
 *   授权内 ⇒ **先拒再说**。这里不能退成"照写、只是不登记精确恢复"：恢复口径管的是
 *   "能不能精确回滚"，授权口径管的是"能不能读"。读不出依赖就意味着这条闸**无法
 *   判定**，而无法判定不等于通过 —— 放行等于让公式自己去读任何一张表。
 *   与 Excel 端文案同源（"公式含动态引用（INDIRECT / OFFSET），无法核对依赖的工作表"）。
 * - 只拒**已存在且未授权**的表。WPS 没有建表动作，计划引用的新表此刻不存在，
 *   不按越界处理（真写下去宿主会给 `#REF!`，那是公式问题，不是授权问题）；
 * - 外部工作簿引用（`[Book.xlsx]Sheet1`）不是本工作簿的表，交给
 *   `assertSafeFormula` 外部引用策略，不在这里重复一套。
 *
 * 两条都在 `prepareWpsPlan` 里、任何宿主读取/写入之前调用，所以拒绝时是零写入；
 * 也**不依赖恢复验收探针是否启用** —— 探针只管中断点，不管授权。
 */
function assertWpsFormulaDependenciesAuthorized(
  application: WpsApplication,
  authorization: WpsReadAuthorization,
  actions: readonly ExcelAction[]
): void {
  if (!actions.some((action) => action.type === "writeFormulas")) return;
  const authorized = new Set(
    authorization.sheets.map((sheet) => sheet.name.toLocaleLowerCase())
  );
  const existing = new Set(
    listWpsWorksheets(application).sheets.map((sheet) => sheet.name.toLocaleLowerCase())
  );
  actions.forEach((action, index) => {
    if (action.type !== "writeFormulas") return;
    const references = formulaSheetReferences(action.formulas ?? []);
    if (references.dynamic) {
      throw new Error(
        `第 ${index + 1} 步公式含动态引用（INDIRECT / OFFSET），无法核对依赖的工作表，` +
          "已拒绝整份计划；原表未被修改。"
      );
    }
    const unauthorized = references.sheets.filter((raw) => {
      const key = String(raw ?? "").trim().toLocaleLowerCase();
      return Boolean(key) && existing.has(key) && !authorized.has(key);
    });
    if (unauthorized.length) {
      throw new Error(
        `第 ${index + 1} 步公式引用了未授权的工作表「${unauthorized.join("、")}」，` +
          "已拒绝整份计划；原表未被修改。"
      );
    }
  });
}


/* ------------------------------------------------------------------------- *
 * 排序（sortRange）：值重排，格式/公式/表格对象三类影响必须先核对
 * ------------------------------------------------------------------------- */

/**
 * 排序前的**影响面核对**，任何一条不成立就整份拒绝。
 *
 * 为什么不能只把值矩阵重排一遍写回去：排序的真实语义是"数据行带着它自己的
 * 格式一起换位置"。本实现只重排值，所以必须先证明三件事：
 *  1. 区域里**没有公式** —— 公式的重排会改变相对引用指向（`=B2*2` 搬到第 5 行
 *     仍指向 B2 就是错的）。当前不做相对引用重写，因此一律拒绝。
 *  2. 数据行的**内容级格式一致**（字体/填充/数字格式/对齐/换行）—— 不一致时
 *     "只换值"会让格式与数据脱钩，用户看到的是错位的结果。
 *     边框与行高属于网格/物理行属性，本来就不随行移动，不在此列。
 *  3. 区域不与**表格对象**重叠 —— 在表格内重排值而不移动表格对象，会破坏表头、
 *     汇总行与结构化引用。宿主没有 `ListObjects` 时报"无法确认"而不是"没有"。
 *
 * 这些场景一律**写入前拒绝**，不静默丢内容或格式。
 */
function assertSortableRange(
  sheet: WpsWorksheet,
  hostRange: WpsRange,
  rect: Rect,
  sheetName: string,
  address: string,
  rowCount: number,
  columnCount: number,
  hasHeaders: boolean,
  before: { formulas: CellValue[][] }
): void {
  const formulaCells = before.formulas
    .flat()
    .filter((value) => typeof value === "string" && value.startsWith("="));
  if (formulaCells.length) {
    throw new Error(
      `区域「${sheetName}!${address}」包含 ${formulaCells.length} 个公式：重排会改变相对引用的指向，` +
      "当前不支持排序含公式的区域。请先转成值，或缩小到不含公式的数据区域。"
    );
  }
  const style = wpsUniformCellStyle(hostRange, rowCount, columnCount, hasHeaders ? 1 : 0);
  if (!style.captured) {
    throw new Error(`区域「${sheetName}!${address}」的单元格格式无法完整核对（${style.detail}），排序会让格式与数据脱钩，未写入。`);
  }
  if (!style.uniform) {
    throw new Error(
      `区域「${sheetName}!${address}」的数据行存在不同格式（${style.detail}）：` +
      "排序只重排值，格式不会跟着行走，结果会错位。请先统一格式，或缩小到格式一致的区域。"
    );
  }
  const objects = sheet.ListObjects;
  if (!objects || typeof objects.Item !== "function") {
    throw new Error(
      `无法确认「${sheetName}!${address}」是否属于表格对象（宿主未提供 ListObjects）：` +
      "在表格内重排值会破坏表头与结构化引用，未写入。"
    );
  }
  const count = Number(objects.Count ?? 0);
  for (let index = 1; index <= count; index += 1) {
    const object = objects.Item(index);
    const objectRect = parseExplicitA1Rect(String((object?.Range as { Address?: unknown } | undefined)?.Address ?? ""));
    if (!objectRect) continue;
    const geometric = !(
      rect.endRow < objectRect.startRow || objectRect.endRow < rect.startRow ||
      rect.endColumn < objectRect.startColumn || objectRect.endColumn < rect.startColumn
    );
    if (geometric) {
      throw new Error(
        `区域「${sheetName}!${address}」与表格对象「${String(object?.Name ?? index)}」重叠：` +
        "在表格内排序会破坏表头与结构化引用，未写入。"
      );
    }
  }
}

/** 排序动作的预检 + 目标矩阵计算（目标矩阵 = 当前值的稳定重排）。 */
function prepareSortRangeAction(
  action: Extract<ExcelAction, { type: "sortRange" }>,
  actionIndex: number,
  sheetIndex: number,
  sheet: WpsWorksheet,
  hostRange: WpsRange,
  targetRange: string,
  rect: Rect,
  rowCount: number,
  columnCount: number
): WpsPreparedAction {
  if (!(capabilities.wpsWrite.allowedActions as readonly string[]).includes("sortRange")) {
    throw new Error("WPS 当前未开放 sortRange。");
  }
  const keys = Array.isArray(action.keys) ? action.keys : [];
  if (!keys.length) throw new Error("排序至少需要一个键。");
  if (keys.length > 20) throw new Error("排序键最多 20 个。");
  for (const key of keys) {
    if (!Number.isInteger(key.column) || key.column < 0 || key.column >= columnCount) {
      throw new Error(`排序列索引 ${key.column} 超出「${action.sheet}!${targetRange}」的 ${columnCount} 列范围。`);
    }
  }
  const dataRows = action.hasHeaders ? rowCount - 1 : rowCount;
  if (dataRows < 1) throw new Error(`区域「${action.sheet}!${targetRange}」没有可排序的数据行（只有表头）。`);
  if (hostRange.Formula === undefined) throw new Error(`区域「${action.sheet}!${targetRange}」无法保存恢复快照。`);
  const before = readMatrices(hostRange, rowCount, columnCount);
  if (!before.valuesCaptured) {
    throw new Error(`区域「${action.sheet}!${targetRange}」的显示值未完整取得，排序不可核对，未写入。`);
  }
  assertSortableRange(sheet, hostRange, rect, action.sheet, targetRange, rowCount, columnCount, action.hasHeaders, before);
  const values = sortedMatrix(before.values, keys, action.hasHeaders);
  return {
    actionIndex,
    type: "sortRange",
    sheetIndex,
    sheetName: action.sheet,
    range: targetRange,
    rowCount,
    columnCount,
    cellCount: rowCount * columnCount,
    values,
    preview: values.slice(0, 5).map((row) => row.slice(0, 5)),
    beforeValues: before.values,
    beforeValuesCaptured: before.valuesCaptured,
    previewFingerprint: before.fingerprint,
    rect
  };
}

function valuesForAction(action: ValueAction, rows: number, columns: number): CellValue[][] {
  if (action.type === "clearRange") {
    if (action.applyTo !== "contents" || (action.filters?.length ?? 0) > 0) {
      throw new Error("WPS 当前只支持清空明确区域的内容，不支持清除格式、超链接或带筛选条件的删除。");
    }
    return blankCellMatrix(rows, columns);
  }
  if (action.type === "writeFormulas") {
    /*
     * 按**真值**判，与 Excel（`excel.ts` 的 `if (action.formulaR1C1)`）和服务端
     * （`main.py` 的 `if action.formulaR1C1`）同一口径：`""`/`null`/省略 都是
     * "没有 R1C1"。这里以前写的是 `!== undefined`，于是同一个 `""` 在 Excel 是
     * "照常写 A1 公式"、在 WPS 变成"整份计划被拒" —— 一份合法的 A1 计划会因为
     * 一个空字段在两个宿主上有两种命运。
     */
    if (action.formulaR1C1) {
      throw new Error("WPS 的 R1C1 铺满公式尚未完成独立回读验收；请使用与目标区域同形的 A1 公式矩阵。");
    }
    if (!Array.isArray(action.formulas) || action.formulas.some((row) => !Array.isArray(row))) {
      throw new Error(`区域「${action.sheet}!${action.range}」的公式不是二维数组。`);
    }
    assertRectangularValues(action.formulas);
    const shapeIssue = writeMatrixShapeIssue(action.range, action.formulas);
    if (shapeIssue) throw new Error(shapeIssue);
    action.formulas.forEach((row, rowIndex) => row.forEach((formula, columnIndex) => {
      if (typeof formula !== "string" || !formula.startsWith("=")) {
        throw new Error(`区域「${action.sheet}!${action.range}」第 ${rowIndex + 1} 行第 ${columnIndex + 1} 列不是 A1 公式。`);
      }
      assertSafeFormula(formula, `${action.sheet}!${action.range} 第 ${rowIndex + 1} 行第 ${columnIndex + 1} 列`);
    }));
    return action.formulas.map((row) => [...row]);
  }
  if (!Array.isArray(action.values) || action.values.some((row) => !Array.isArray(row))) {
    throw new Error(`区域「${action.sheet}!${action.range}」的写入数据不是二维数组。`);
  }
  assertRectangularValues(action.values);
  const shapeIssue = writeMatrixShapeIssue(action.range, action.values);
  if (shapeIssue) throw new Error(shapeIssue);
  const values = action.values.map((row) => row.map((value) =>
    value === "" ? "" : canonicalCell(value)
  ));
  if (values.some((row) => row.some((value) => typeof value === "string" && value.startsWith("=")))) {
    throw new Error("WPS 不允许通过 writeValues 注入公式；请使用 writeFormulas 动作并预览确认。");
  }
  return values;
}

function supportedAction(action: ExcelAction): action is SupportedAction {
  return (
    action.type === "writeValues" ||
    action.type === "writeFormulas" ||
    action.type === "clearRange" ||
    action.type === "setFont" ||
    action.type === "setAlignment" ||
    action.type === "resizeRange" || action.type === "setFill" || action.type === "setNumberFormat" || action.type === "setBorders" ||
    action.type === "sortRange"
  );
}

function assertAllowedAction(action: SupportedAction): void {
  const key = action.type === "clearRange" ? `${action.type}:${action.applyTo}` : action.type;
  // 两道闸，缺一不可：① 执行器真的实现了这个动作；② 配置真的开放了它。
  // 只查配置会让"配置放开了但执行器不认"溜过去，只查实现会让"实现好了但还没
  // 验收就对外放开"溜过去。
  if (!WPS_SUPPORTED_ACTION_KEYS.includes(key)) {
    throw new Error(`WPS 当前未实现「${key}」，已拒绝整份计划。`);
  }
  if (!(capabilities.wpsWrite.allowedActions as readonly string[]).includes(key)) {
    throw new Error(`WPS 当前未开放「${key}」，已拒绝整份计划。`);
  }
}

/** 是否为格式动作（走格式快照路径，而非值矩阵路径）。 */
export function isFormatActionType(type: string): type is "setFont" | "setAlignment" | "resizeRange" | "setFill" | "setNumberFormat" | "setBorders" {
  return type === "setFont" || type === "setAlignment" || type === "resizeRange" || type === "setFill" || type === "setNumberFormat" || type === "setBorders";
}

/**
 * 格式动作的预检 + 逐格/逐行快照采集。
 *
 * 与值动作不同：格式动作**不改值/公式**，但为了记录目标区域的可信前态（执行前快照
 * 会读值矩阵与 `previewFingerprint` 比对"值没被外部改过"），这里仍采集目标区域的
 * **真实值矩阵**作为 `values`/`beforeValues`/`previewFingerprint`。值在格式动作里
 * 保持不变（`values === beforeValues`），回读与撤销的**格式维度**依据是
 * `formatSnapshot`（逐格字体/对齐/换行 + 逐行行高）。
 */
function prepareFormatAction(
  action: Extract<ExcelAction, { type: "setFont" | "setAlignment" | "resizeRange" | "setFill" | "setNumberFormat" | "setBorders" }>,
  actionIndex: number,
  sheetIndex: number,
  sheet: WpsWorksheet,
  hostRange: WpsRange,
  targetRange: string,
  rect: Rect,
  rowCount: number,
  columnCount: number
): WpsPreparedAction {
  // 属性级守卫：未验证属性明确拒绝（不静默忽略）。
  if (action.type === "setAlignment") {
    assertWpsVerifiedSetAlignment(action);
  } else if (action.type === "resizeRange") {
    assertWpsVerifiedResizeRange(action);
  }

  // 逐格/逐行格式快照。采集不完整（任一目标属性读不到）→ 拒绝，不产生不可撤销的修改。
  const formatSnapshot = captureWpsFormatSnapshot(hostRange, rowCount, columnCount);
  if (!formatSnapshot.captured) {
    throw new Error(
      `区域「${action.sheet}!${targetRange}」的格式无法完整逐格采集（宿主未返回全部属性），已拒绝整份计划。`
    );
  }

  // 值矩阵：格式动作不改值，但需要真实值作为副本审阅的"值没变"基线。
  if (hostRange.Formula === undefined) {
    throw new Error(`区域「${action.sheet}!${targetRange}」无法生成公式快照。`);
  }
  const beforePreview = readMatrices(hostRange, rowCount, columnCount);
  const formatAction = asFormatFieldsFromExcelAction(action);
  // Fail before the first write if the new action cannot be restored.
  formatEvidenceFingerprint(formatAction, formatSnapshot);
  return {
    actionIndex,
    type: action.type,
    sheetIndex,
    sheetName: action.sheet,
    range: targetRange,
    rowCount,
    columnCount,
    cellCount: rowCount * columnCount,
    values: beforePreview.values,
    preview: beforePreview.values.slice(0, 5).map((row) => row.slice(0, 5)),
    beforeValues: beforePreview.values,
    beforeValuesCaptured: beforePreview.valuesCaptured,
    previewFingerprint: beforePreview.fingerprint,
    rect,
    formatSnapshot,
    formatAction
  };
}

/** Expand before snapshots, ledger registration and execution so every effect is recoverable. */
export function expandWpsPlanActions(plan: AnalysisPlan): AnalysisPlan {
  if (!plan.actions.some(action => action.type === "writeTable")) return plan;
  const actions = plan.actions.flatMap((action): ExcelAction[] => {
    if (action.type !== "writeTable") return [action];
    if (!(capabilities.wpsWrite.allowedActions as readonly string[]).includes("writeTable")) {
      throw new Error("WPS 当前未开放 writeTable。");
    }
    const layout = writeTableLayout(action);
    return [
      {type:"writeValues", sheet:action.sheet, range:layout.range, values:layout.values},
      {type:"setFont", sheet:action.sheet, range:layout.headerRange, bold:true},
      {type:"setFill", sheet:action.sheet, range:layout.headerRange, color:WRITE_TABLE_HEADER_FILL}
    ];
  });
  return {...plan, actions};
}

export function prepareWpsPlan(
  application: WpsApplication,
  selectedSheetIndexes: readonly number[],
  plan: AnalysisPlan,
  sourceSnapshots: readonly WpsSourceSnapshot[] = [],
  options: { requireSourceAnchor?: boolean } = {}
): WpsPreparedPlan {
  assertFormulaPlanReference(plan);
  if (!capabilities.wpsWrite.enabled) throw new Error("WPS 写入功能当前已由能力开关关闭。");
  const hostVersion = String(application.Version ?? "").trim();
  if (wpsApplicationWriteVersionStatus(application) === "blocked") {
    throw new Error(`当前 WPS JSAPI 版本「${hostVersion || "未知"}」尚未开放写入。`);
  }
  const workbook = wpsReadWorkbook(application);
  if (!workbook || workbook.ReadOnly !== false) throw new Error("当前 WPS 工作簿没有明确处于可编辑状态。");
  if (!plan.actions.length) throw new Error("计划中没有可执行操作。");
  /*
   * **展开之前**的形状才说明"这份计划本来有没有服务端算好的固定值"。
   * 展开之后 `copyRange` / `computeValues` 也会变成 `writeValues`，那时再反推
   * 就分不清"本机刚读出来算的"和"服务端送来就算好的"（见类型注释）。
   */
  // Host-owned provenance, never accepted from model-supplied plan fields.
  const sourceAnchorRequired = planHasBakedValues(plan) &&
    (options.requireSourceAnchor === true || Boolean(plan.localResultRef));
  plan.actions.forEach(assertFormatActionFields);
  /*
   * 去重会**物理删除行**并把下方数据上移，属于结构变更：没有经过实机取证的
   * `EntireRow.Insert` 恢复链路之前，不提供这条入口。这里给出具体原因而不是
   * 让用户看到泛泛的"未开放" —— 并且**不**用"把值压实后清空尾行"冒充去重。
   */
  if (plan.actions.some((action) => action.type === "removeDuplicates")) {
    throw new Error(
      "WPS 端暂不支持 removeDuplicates：它需要删除整行并把下方数据上移，" +
      "恢复必须先经实机验证行插入与整块还原；当前不提供该入口，也不会用清空尾行冒充去重。"
    );
  }
  const originalPlan: AnalysisPlan | undefined = plan.actions.some(action => action.type === "setBorders" || action.type === "writeTable" || action.type === "copyRange" || action.type === "computeValues" || action.type === "sortRange" || action.type === "removeDuplicates" || (action.type === "clearRange" && Boolean(action.filters?.length)))
    ? JSON.parse(JSON.stringify(plan)) : undefined;
  if (plan.actions.some(action=>action.type==="setBorders") && !(capabilities.wpsWrite.allowedActions as readonly string[]).includes("setBorders")) throw new Error("WPS 当前未开放 setBorders。");
  plan = {...plan, actions:expandWpsBorders(plan.actions, capabilities.wpsWrite.maxCells, capabilities.wpsWrite.maxExpandedActions)};
  plan = expandWpsPlanActions(plan);
  const authorization = authorizeWpsSheets(application, selectedSheetIndexes);
  const identity = workbookIdentity(authorization);
  // Resolve every named source and target before reading any source values.
  for (const action of plan.actions) {
    selectedSheet(application, authorization, action.sheet);
    if (action.type === "copyRange" || action.type === "computeValues") selectedSheet(application, authorization, action.sourceSheet);
  }
  /*
   * 公式的**跨表读**也受授权边界约束：动作只声明写入目标，依赖藏在公式文本里。
   * 必须在这里（任何宿主读取/写入之前）拒，见函数注释。
   */
  assertWpsFormulaDependenciesAuthorized(application, authorization, plan.actions);
  const computedSources: WpsSourceSnapshot[] = [];
  const computationEvidence = new Map<string, string>();
  if (plan.actions.some(action => action.type === "computeValues")) plan = { ...plan, actions: plan.actions.flatMap((action, index): ExcelAction[] => {
    if (action.type !== "computeValues") return [action];
    if (!(capabilities.wpsWrite.allowedActions as readonly string[]).includes("computeValues")) throw new Error("WPS 当前未开放 computeValues。");
    if (index > 0) throw new Error("计算动作须在本计划的其他修改前读取来源；请分开执行后重新计算。");
    const { sheet } = selectedSheet(application, authorization, action.sourceSheet);
    const used = action.sourceRange ? null : sheet.UsedRange;
    const address = action.sourceRange ?? (used && Number.isInteger(used.Row) && Number.isInteger(used.Column)
      && Number.isInteger(used.Rows?.Count) && Number.isInteger(used.Columns?.Count)
      ? `${columnName(used.Column!)}${used.Row}:${columnName(used.Column! + used.Columns!.Count - 1)}${used.Row! + used.Rows!.Count - 1}` : "");
    const rect = parseExplicitA1Rect(address);
    if (!rect || rect.rows * rect.columns > capabilities.wpsWrite.maxCells) throw new Error("计算来源区域无效、未完整取得或超过单次限额。");
    const source = rangeFor(sheet, address);
    if (source.MergeCells !== false || source.Formula === undefined || source.Value2 === undefined) throw new Error("计算来源包含合并区域或无法完整读取。");
    if (!isCompleteSourceMatrix(source.Value2, rect.rows, rect.columns) || !isCompleteSourceMatrix(source.Formula, rect.rows, rect.columns)) throw new Error("计算来源矩阵不完整，未写入。");
    const before = readMatrices(source, rect.rows, rect.columns);
    if (!before.valuesCaptured) throw new Error("计算来源值未完整取得。");
    const presentation = computationPresentation(source, rect.rows, rect.columns);
    computedSources.push({ sheetName: action.sourceSheet, range: address, values: before.values });
    computationEvidence.set(JSON.stringify([action.sourceSheet, address]), JSON.stringify(presentation));
    return computedValuesPlan(action, before.values, presentation, capabilities.wpsWrite.maxCells);
  }) };
  sourceSnapshots = [...sourceSnapshots, ...computedSources];
  const filteredSources: WpsSourceSnapshot[] = [];
  if (plan.actions.some(action => action.type === "clearRange" && action.filters?.length)) plan = { ...plan, actions: plan.actions.flatMap((action, index): ExcelAction[] => {
    if (action.type !== "clearRange" || !action.filters?.length) return [action];
    if (action.applyTo !== "contents") throw new Error("WPS 条件清空当前只支持内容。");
    if (plan.actions.slice(0, index).some(previous => !isFormatActionType(previous.type))) throw new Error("条件清空需要先读取来源，请拆分前序数据修改后重新生成计划。");
    const rect = parseExplicitA1Rect(action.range);
    if (!rect || rect.rows * rect.columns > capabilities.wpsWrite.maxCells) throw new Error("条件清空范围无效或超过限额。");
    const { sheet } = selectedSheet(application, authorization, action.sheet);
    const source = rangeFor(sheet, action.range);
    if (source.MergeCells !== false || !isCompleteSourceMatrix(source.Value2, rect.rows, rect.columns) || !isCompleteSourceMatrix(source.Formula, rect.rows, rect.columns)) throw new Error("条件清空来源无法完整读取，未写入。");
    const before = readMatrices(source, rect.rows, rect.columns);
    const rows = filteredSourceRows(before.values, action.filters, action.hasHeaders ?? true);
    if (!rows.length) throw new Error("没有命中清空条件的行，原表未修改。");
    filteredSources.push({ sheetName: action.sheet, range: action.range, values: before.values });
    return rows.map(row => ({ type: "clearRange", sheet: action.sheet, applyTo: "contents",
      range: `${columnName(rect.startColumn)}${rect.startRow + row}:${columnName(rect.endColumn)}${rect.startRow + row}` }));
  }) };
  sourceSnapshots = [...sourceSnapshots, ...filteredSources];
  const independentValueCopies = plan.actions.length > 1 && plan.actions.every(action =>
    action.type === "copyRange" && action.copyType === "values" && !action.skipBlanks && !action.filters?.length &&
    !plan.actions.some(target => target.sheet === action.sourceSheet));
  const copySources: WpsSourceSnapshot[] = [];
  if (plan.actions.some(action => action.type === "copyRange")) plan = {...plan, actions:plan.actions.flatMap((action, actionIndex):ExcelAction[] => {
    if(action.type !== "copyRange") return [action];
    if (!(capabilities.wpsWrite.allowedActions as readonly string[]).includes("copyRange")) throw new Error("WPS 当前未开放 copyRange。");
    if (!independentValueCopies && plan.actions.slice(0, actionIndex).some(previous => !isFormatActionType(previous.type))) {
      throw new Error("复制来源必须在本计划的数据写入前读取；请先完成前序数据修改，再生成复制计划。");
    }
    const rect=parseExplicitA1Rect(action.sourceRange);
    if(!rect || rect.rows*rect.columns>capabilities.wpsWrite.maxCells) throw new Error("复制来源区域无效或超过单次单元格限额。");
    if (!(capabilities.wpsWrite.copyTypes as readonly string[]).includes(action.copyType)) {
      throw new Error("WPS 当前复制支持值或链接，可转置和跳过空白；完整格式、相对公式复制尚未实现。");
    }
    const {sheet}=selectedSheet(application,authorization,action.sourceSheet);
    const source=rangeFor(sheet,action.sourceRange);
    if(source.MergeCells!==false || source.Value2===undefined || source.Formula===undefined) throw new Error("复制来源包含合并单元格或无法完整读取。");
    if (!isCompleteSourceMatrix(source.Value2, rect.rows, rect.columns) || !isCompleteSourceMatrix(source.Formula, rect.rows, rect.columns)) throw new Error("复制来源矩阵不完整，未写入。");
    const snapshot=readMatrices(source,rect.rows,rect.columns);
    if(!snapshot.valuesCaptured) throw new Error("复制来源值未完整取得。");
    if (independentValueCopies && snapshot.formulas.some(row => row.some(value => typeof value === "string" && value.startsWith("="))))
      throw new Error("多动作值复制的来源含公式依赖，无法保证预读与逐步复制等价；未写入。");
    copySources.push({sheetName:action.sourceSheet,range:action.sourceRange,values:snapshot.values});
    const matched = action.filters?.length ? filteredSourceRows(snapshot.values, action.filters, action.hasHeaders ?? true) : undefined;
    if (matched && !matched.length) throw new Error("没有命中复制条件的行，原表未修改。");
    return copyRangePlan(action, snapshot.values, matched ? [0, ...matched] : undefined);
  })};
  sourceSnapshots=[...sourceSnapshots,...copySources];
  if (plan.actions.length > capabilities.wpsWrite.maxExpandedActions) throw new Error("展开后的 WPS 动作超过恢复记录限额，请缩小目标区域。");
  if (copySources.length || computedSources.length || filteredSources.length) {
    const sourceDependencySheets = [...new Set([...(plan.sourceDependencySheets ?? []), ...[...copySources, ...computedSources, ...filteredSources].map(source=>source.sheetName)])];
    plan={...plan,sourceDependencySheets};
    if(originalPlan) originalPlan.sourceDependencySheets=[...sourceDependencySheets];
  }
  const actions: WpsPreparedAction[] = plan.actions.map((action, actionIndex) => {
    if (!supportedAction(action)) {
      throw new Error(`WPS 当前不执行「${action.type}」。请使用当前已开放的写入动作。`);
    }
    assertAllowedAction(action);
    const targetRange = action.range;
    const rect = parseA1Range(targetRange);
    const rowCount = rect.endRow - rect.startRow + 1;
    const columnCount = rect.endColumn - rect.startColumn + 1;
    const { index, sheet } = selectedSheet(application, authorization, action.sheet);
    if (sheet.ProtectContents !== false) throw new Error(`工作表「${action.sheet}」受保护或保护状态未知。`);
    const hostRange = rangeFor(sheet, targetRange);
    if (hostRange.MergeCells !== false) throw new Error(`区域「${action.sheet}!${targetRange}」包含合并单元格或状态未知。`);

    // 格式动作：属性级守卫 + 逐格/逐行格式快照，不采集值矩阵。
    if (action.type === "setFont" || action.type === "setAlignment" || action.type === "resizeRange" || action.type === "setFill" || action.type === "setNumberFormat" || action.type === "setBorders") {
      return prepareFormatAction(action, actionIndex, index, sheet, hostRange, targetRange, rect, rowCount, columnCount);
    }

    // 排序：目标矩阵 = 当前值的稳定重排；影响面先核对，不成立就整份拒绝。
    if (action.type === "sortRange") {
      return prepareSortRangeAction(action, actionIndex, index, sheet, hostRange, targetRange, rect, rowCount, columnCount);
    }

    if (hostRange.Formula === undefined) throw new Error(`区域「${action.sheet}!${targetRange}」无法生成公式快照。`);
    const beforePreview = readMatrices(hostRange, rowCount, columnCount);
    const values = valuesForAction(action, rowCount, columnCount);
    return {
      actionIndex,
      type: action.type,
      sheetIndex: index,
      sheetName: action.sheet,
      range: targetRange,
      rowCount,
      columnCount,
      cellCount: rowCount * columnCount,
      values,
      preview: values.slice(0, 5).map((row) => row.slice(0, 5)),
      // 与 `previewFingerprint` 来自同一次 `readMatrices`（零额外宿主读取）。
      beforeValues: beforePreview.values,
      beforeValuesCaptured: beforePreview.valuesCaptured,
      previewFingerprint: beforePreview.fingerprint,
      rect
    };
  });
  const sources: WpsPreparedSource[] = sourceSnapshots.map((snapshot) => {
    const rect = parseA1Range(snapshot.range);
    const rowCount = rect.endRow - rect.startRow + 1;
    const columnCount = rect.endColumn - rect.startColumn + 1;
    if (snapshot.values.length !== rowCount || snapshot.values.some((row) => row.length !== columnCount)) {
      throw new Error(`源区域「${snapshot.sheetName}!${snapshot.range}」的读取矩阵尺寸不符。`);
    }
    const { index, sheet } = selectedSheet(application, authorization, snapshot.sheetName);
    const current = readMatrices(rangeFor(sheet, snapshot.range), rowCount, columnCount);
    const emptyFormulas = blankCellMatrix(rowCount, columnCount);
    if (matrixFingerprintV2(current.values, emptyFormulas) !== matrixFingerprintV2(snapshot.values, emptyFormulas)) {
      throw new Error(`源区域「${snapshot.sheetName}!${snapshot.range}」在计算后发生变化，请重新生成计划。`);
    }
    return {
      sheetIndex: index,
      sheetName: snapshot.sheetName,
      range: snapshot.range,
      rowCount,
      columnCount,
      previewFingerprint: current.fingerprint,
      presentationFingerprint: computationEvidence.get(JSON.stringify([snapshot.sheetName, snapshot.range]))
    };
  });
  for (let left = 0; left < actions.length; left += 1) {
    for (let right = left + 1; right < actions.length; right += 1) {
      if (overlaps(actions[left], actions[right])) {
        throw new Error("同一计划中存在重叠的 WPS 写入区域，已拒绝整份计划。");
      }
    }
  }
  const totalCells = actions.reduce((sum, action) => sum + action.cellCount, 0);
  if (totalCells > capabilities.wpsWrite.maxCells) {
    throw new Error(`本次计划涉及 ${totalCells} 个单元格，超过 WPS 单次 ${capabilities.wpsWrite.maxCells} 个单元格的上限。`);
  }
  /*
   * 公式计划的**依赖覆盖**：给每张依赖表补一块含它整张有效区域的证据。
   *
   * 必须放在这里而不是"等续跑时再补读"：续跑那一刻读到的值是**现场**，拿它当
   * "当时是什么值"的基线，等于自己跟自己对账。证据只在这里采一次，续跑只做比对。
   * 采不到（没授权、读不全、有效区域超限）就**不登记精确恢复**，但计划本身照常执行 ——
   * 产品规则针对的是恢复，不是普通写入。
   */
  const coverageCapture = captureWpsFormulaSourceCoverage(application, plan, authorization, sources);
  if (coverageCapture) {
    sources.push(...coverageCapture.sources);
    sourceSnapshots = [...sourceSnapshots, ...coverageCapture.snapshots];
  }
  const prepared: WpsPreparedPlan = {
    targetWorksheetEvidence: captureWpsTargetWorksheets(application, actions.map(a=>a.sheetName), authorization.sheets.map(s=>s.name)),
    plan,
    ...(originalPlan ? {originalPlan} : {}),
    sourceSnapshots: sourceSnapshots.map((snapshot) => ({
      sheetName: snapshot.sheetName,
      range: snapshot.range,
      values: snapshot.values.map((row) => [...row])
    })),
    authorization,
    workbookIdentity: identity,
    hostVersion,
    actions,
    sources,
    totalCells,
    sourceAnchorRequired,
    ...(coverageCapture ? { formulaSourceCoverage: coverageCapture.coverage } : {}),
    previewRevision: randomId(),
    confirmationSnapshot: ""
  };
  prepared.confirmationSnapshot = confirmationSnapshot(prepared);
  return prepared;
}

/**
 * 给公式依赖表补**整块有效区域**的来源证据（只在准备阶段跑一次，值不出本机）。
 *
 * 返回 `null` 表示**无法证明覆盖**：没授权、有效区域读不出/超限、含合并单元格。
 * 调用方不得把它当成"没有依赖"—— 那正是这条缺口以前的样子。
 */
function captureWpsFormulaSourceCoverage(
  application: WpsApplication,
  plan: AnalysisPlan,
  authorization: WpsReadAuthorization,
  sources: readonly WpsPreparedSource[]
): { coverage: Record<string, string>; sources: WpsPreparedSource[]; snapshots: WpsSourceSnapshot[] } | null {
  const requirement = formulaSourceEvidenceRequirement(plan);
  if (!requirement.ok) return null;
  if (requirement.sheets.length === 0) return null;
  const coverage: Record<string, string> = {};
  const added: WpsPreparedSource[] = [];
  const snapshots: WpsSourceSnapshot[] = [];
  try {
    for (const name of requirement.sheets) {
      // 不在本次授权里就不读：授权与证据是两道闸，不能互相冒充。
      const authorized = authorization.sheets.find((sheet) => sheet.name === name);
      if (!authorized) return null;
      const sheet = assertWpsAuthorization(application, authorization, authorized);
      const used = usedSheetRect(sheet);
      if (!used) return null;
      const rowCount = used.endRow - used.startRow + 1;
      const columnCount = used.endColumn - used.startColumn + 1;
      if (rowCount * columnCount > capabilities.taskRecovery.wpsResumeMaxSourceCells) return null;
      // 已经有证据盖住整张有效区域（比如模型读得比有效区域还大）就复用，不重复读。
      const existing = sources
        .concat(added)
        .find((source) => source.sheetName === name && rectContains(parseA1Range(source.range), used));
      if (existing) {
        coverage[name] = existing.range;
        continue;
      }
      const address = rangeAddress(used);
      const hostRange = rangeFor(sheet, address);
      if (hostRange.MergeCells !== false) return null;
      const read = readMatrices(hostRange, rowCount, columnCount);
      if (!read.valuesCaptured) return null;
      added.push({
        sheetIndex: authorized.index,
        sheetName: name,
        range: address,
        rowCount,
        columnCount,
        previewFingerprint: read.fingerprint,
        coverageOnly: true
      });
      snapshots.push({ sheetName: name, range: address, values: read.values.map((row) => [...row]) });
      coverage[name] = address;
    }
  } catch {
    // 读不到就是读不到：不登记精确恢复，也不让异常打断普通执行。
    return null;
  }
  return { coverage, sources: added, snapshots };
}

/**
 * 精确续写放行的动作类型：**值写入**与**公式写入**。
 *
 * 为什么公式可以进来：`writeFormulas` 的恢复点结构与 `writeValues` 同构（行×列矩阵），
 * 差别只在"矩阵里装的是公式文本"。写后身份由 `matrixFingerprintV2` 的 formula-first
 * 规则给出（公式格按文本记，不按显示值），共享判据在
 * `@excel-bro/core/formulaWriteback`。
 *
 * 其他格式/结构不进入值/公式通道。单格非重叠数字格式另走 version 3，
 * 在首次写入前保存原格式与内容，不能仅靠扩大本函数的动作名单放行。
 */
function isResumableValueAction(type: string): type is "writeValues" | "writeFormulas" {
  return type === "writeValues" || type === "writeFormulas";
}

/** Only complete, disjoint source evidence qualifies; no cell matrix leaves this host. */
export interface WpsResumeContextOutcome {
  context: WpsResumeContext | null;
  /** `context` 为 null 时给出**同源**原因；成功时为 null。原因里只出现表名，不含单元格值。 */
  reason: string | null;
}

/**
 * 精确恢复资格的唯一判据，**一份分支、两个出口**：
 * `wpsResumeContext` 只要结果，`wpsResumeContextOutcome` 连"为什么不行"一起给。
 *
 * 为什么要原因：2026-11-01 真机（WPS 公式 B 首轮）在上游就丢了资格，界面与账本都只剩
 * "没有恢复材料"，事后分不清是公式不可分离、证据没盖住、还是计划没声明依赖 —— 三种
 * 成因要用户做的事完全不同。判据一个字没放宽，只是不再把原因合并成 null。
 */
export function wpsResumeContextOutcome(prepared: WpsPreparedPlan): WpsResumeContextOutcome {
  if (prepared.plan.localResultRef || prepared.plan.calculatedResultEvidence) {
    const reason = calculatedEvidenceIssue(prepared.plan, prepared.authorization.sheets.map(s=>s.name));
    return reason || !prepared.hostVersion ? {context:null, reason:reason ?? "无法核对宿主版本。"} :
      {context:{version:4,hostVersion:prepared.hostVersion,sources:[],calculatedResultEvidence:prepared.plan.calculatedResultEvidence},reason:null};
  }
  if(numberFormatResumeEligible(prepared)) return {context:{version:3,hostVersion:prepared.hostVersion!,sources:[]},reason:null};
  if (prepared.actions.every(action => action.type === "setNumberFormat") &&
      (prepared.sources.length || prepared.plan.sourceDependencySheets?.length || prepared.plan.localResultRef)) {
    return { context: null, reason: "这份格式计划有来源依赖，当前数字格式恢复材料只记录目标现场，无法跨中断复核来源。" };
  }
  const fail = (reason: string): WpsResumeContextOutcome => ({context: null, reason});
  /*
   * **公式依赖面**（与 Excel 读同一份判据，产品规则 2026-10-30）：
   * `writeFormulas` 写的是公式文本，宿主执行时自己求值，所以它不会出现在下面
   * "读写重叠"的判断里（依赖表≠读过的表）。要求是三条，缺一条都不登记：
   * - 依赖面必须可分离（同表引用／动态／外部工作簿／名称／引用表=写入目标 ⇒ 不登记）；
   * - 公式读的那几张表必须都有值指纹证据（下面每一条保证 dep ⊆ sources）；
   * - **证据必须真的盖住那块表**：只有"表名出现在读取记录里"不算数 —— 读取记录
   *   可能只盖到 `A1:A3`，公式却读 `B10`。`formulaSourceCoverage` 是准备阶段
   *   按依赖表整张有效区域补证据时留下的记账（见 `captureWpsFormulaSourceCoverage`）。
   *
   * 证据粒度说清楚：登记的是**依赖表当时的整张有效区域**这块矩形，不是"引用到的
   * 那几个单元格"。矩形之外的格（当时为空、后来被填上）由续跑前的有效区域核对兜住
   * （`assertWpsFormulaSourceCoverage`：现场有效区域必须仍落在登记的那块矩形里）。
   */
  const formulaRequirement = formulaSourceEvidenceRequirement(prepared.plan);
  if (!formulaRequirement.ok) return fail(formulaRequirement.reason);
  // Only a live trusted compiler seal can create this context. Missing read
  // evidence on an ordinary calculated plan never becomes a literal context.
  if (prepared.hostVersion && isTrustedLiteralPlan(prepared.plan) && prepared.actions.every(a => isResumableValueAction(a.type))) {
    if (formulaRequirement.sheets.length === 0)
      return {context: {version:2,hostVersion:prepared.hostVersion,sources:[]}, reason: null};
    // 公式要证据：不能走"没有来源"的 version 2 通道。
    return fail("这份计划的可信编译凭据只覆盖字面值；公式要从来源表重新求值，需要来源证据而不是字面上下文");
  }
  /*
   * 依赖表的**权威来源是公式文本的解析结果**，`plan.sourceDependencySheets` 只是声明。
   *
   * 2026-11-01 真机（WPS 公式 B 首轮，`wps-execution-4998b190…`）：`prepareWpsPlan`
   * 已经从 `=来源!B2*1` 解析出 `来源`，也把 `来源!A1:B5` 的证据采进了 `sources`
   * （`formulaSourceCoverage` 有值），唯独 `sourceDependencySheets` 为空 —— 判据读声明，
   * `!deps?.length` 直接返回 null，于是登记不带 `resumeContext`、恢复包不生成，恢复卡
   * 只能说"本机没有这次执行的恢复材料"。**声明缺失不等于"没有依赖"**：解析结果就是
   * 同一份事实，而且它是从公式本身读出来的，比声明更贴近现场。
   *
   * 边界没有放宽：解析结果为空仍返回 null；声明存在时照旧按声明逐条校验（两份事实
   * 冲突时保守拒绝）；后面每一条"证据必须盖住、不得是目标表、不超限额"全部保留。
   */
  const declaredDeps = prepared.plan.sourceDependencySheets;
  const deps = declaredDeps?.length ? declaredDeps : formulaRequirement.sheets;
  const coverage = prepared.formulaSourceCoverage ?? {};
  const uncovered = formulaRequirement.sheets.find(name => {
    const range = coverage[name];
    return !range || !prepared.sources.some(source => source.sheetName === name && source.range === range);
  });
  if (uncovered)
    return fail(`来源表「${uncovered}」没有"整张有效区域"的值证据，续跑时无法判断外部有没有改过它`);
  if (deps.length === 0) return fail("计划与公式都没有给出依赖表，续跑时不知道该核对哪张来源表");
  if (!prepared.hostVersion) return fail("没有读到宿主版本，登记后无法核对是不是同一个宿主");
  if (!prepared.sources.length) return fail("这份计划没有读过任何来源区域，没有可核对的值基线");
  const undeclared = formulaRequirement.sheets.find(name => !deps.includes(name));
  if (undeclared)
    return fail(`公式读了「${undeclared}」，但计划的来源依赖里没有声明它（两份事实不一致）`);
  if (prepared.actions.some(a => !isResumableValueAction(a.type)))
    return fail("计划里有不支持精确恢复的动作类型，只有值写入与公式写入可以登记");
  const depIsTarget = deps.find(name => prepared.actions.some(a => a.sheetName === name));
  if (depIsTarget) return fail(`来源表「${depIsTarget}」同时是本次写入目标，无法把本次写入与外部修改分开核对`);
  const depWithoutEvidence = deps.find(name => !prepared.sources.some(s => s.sheetName === name));
  if (depWithoutEvidence) return fail(`依赖表「${depWithoutEvidence}」没有读到任何值证据`);
  if (prepared.sources.some(s => s.presentationFingerprint !== undefined || !deps.includes(s.sheetName)))
    return fail("来源证据里混入了非依赖表或「计算展示」指纹，恢复时不核对这两类东西");
  const sourceCells = prepared.sources.reduce((n, s) => n + s.rowCount * s.columnCount, 0);
  if (sourceCells > capabilities.taskRecovery.wpsResumeMaxSourceCells)
    return fail(`来源证据共 ${sourceCells} 格，超过精确恢复的 ${capabilities.taskRecovery.wpsResumeMaxSourceCells} 格限额`);
  const sources = prepared.sources.map(source => {
    const snapshot = prepared.sourceSnapshots.find(s => s.sheetName === source.sheetName && s.range === source.range);
    if (!snapshot) return null;
    return {sheetName: source.sheetName, range: source.range, rowCount: source.rowCount,
      columnCount: source.columnCount, previewFingerprint: source.previewFingerprint,
      valueFingerprint: matrixFingerprintV2(snapshot.values, snapshot.values.map(row => row.map(() => null)))};
  });
  if (sources.some(s => !s))
    return fail("来源证据缺少对应的值快照，算不出值指纹");
  return {
    context: {version: 1, hostVersion: prepared.hostVersion, sources: sources as WpsResumeContext["sources"]},
    reason: null
  };
}

export function wpsResumeContext(prepared: WpsPreparedPlan): WpsResumeContext | null {
  return wpsResumeContextOutcome(prepared).context;
}

/** Check authorization and ALL descriptors before reading any source cells. */
export function assertWpsResumeSources(application: WpsApplication, state: WpsExecutionState,
  selectedIndexes: readonly number[]): void {
  assertWpsTargetWorksheets(application,state.descriptor.targetWorksheetEvidence,state.workbookIdentity,
    state.descriptor.actions.map(a=>a.sheet),authorizeWpsSheets(application,selectedIndexes).sheets.map(s=>s.name));
  const context = state.descriptor.resumeContext;
  if (!context) throw new Error("本次执行没有可续跑的来源证据。");
  assertWpsRecoveryDescriptor(state.descriptor);
  assertWpsTargetWorksheets(application, state.descriptor.targetWorksheetEvidence, state.workbookIdentity,
    state.descriptor.actions.map(a=>a.sheet), authorizeWpsSheets(application,selectedIndexes).sheets.map(s=>s.name));
  const authorization = authorizeWpsSheets(application, selectedIndexes);
  const names = authorization.sheets.map(s => s.name).sort();
  /*
   * 三个条件必须分开说。合成一句"工作簿、宿主版本或授权已变化"时，用户无法判断该改哪一处：
   * 真机（2026-10-28）把"授权比登记多了/少了一张表"读成了"材料丢了"，于是去重开材料而不是
   * 收回勾选。判据一个字没放宽：三条仍然全部必须成立，顺序仍是身份 → 授权 → 宿主版本，
   * 任一不成立就停（fail-closed）。这里只说**哪一类**不成立，不打印路径与表名。
   */
  if (`wps-path:${String(authorization.workbookFullName).trim().toLowerCase()}` !== state.workbookIdentity)
    throw new Error("当前工作簿与原执行登记的身份不一致；请打开原工作簿后再续跑，不猜是不是同一个文件。");
  const recordedNames = [...state.authorizedSheetNames].sort();
  if (JSON.stringify(names) !== JSON.stringify(recordedNames))
    throw new Error(
      `当前授权 ${names.length} 张表，原执行登记 ${recordedNames.length} 张表，两者不是同一组；` +
        "授权范围与原执行不同，不能沿用原执行的写入边界续跑。"
    );
  const hostVersion = String(application.Version ?? "").trim();
  if (hostVersion !== context.hostVersion)
    throw new Error(
      `宿主版本已变化（登记 ${context.hostVersion || "未知"}，当前 ${hostVersion || "未知"}），不能续跑。`
    );
  if (context.version === 4) {
    // Descriptor has no result matrix. Verify inputs here; immutable package/result binding is
    // checked in prepareWpsResume before execution rights can be used.
    const evidence = context.calculatedResultEvidence!;
    const plan: AnalysisPlan = {id:"source-check",title:"source-check",summary:"",assumptions:[],warnings:[],
      sourceDependencySheets:[...new Set(evidence.sources.map(s=>s.sheetName))],
      calculatedResultEvidence:evidence,actions:[]};
    assertWpsCalculatedSources(application, plan, selectedIndexes, true);
  }
  let cells = 0;
  for (const source of context.sources) {
    const rect = parseA1Range(source.range);
    if (!names.includes(source.sheetName) || state.descriptor.actions.some(a => a.sheet === source.sheetName) ||
        rect.endRow - rect.startRow + 1 !== source.rowCount || rect.endColumn - rect.startColumn + 1 !== source.columnCount)
      throw new Error("续跑来源越界或尺寸无效。");
    cells += source.rowCount * source.columnCount;
  }
  if (cells > capabilities.taskRecovery.wpsResumeMaxSourceCells) throw new Error("续跑来源超过限额。");
  for (const source of context.sources) {
    const selected = authorization.sheets.find(s => s.name === source.sheetName)!;
    const range = rangeFor(assertWpsAuthorization(application, authorization, selected), source.range);
    if (range.MergeCells !== false || !isCompleteSourceMatrix(range.Value2, source.rowCount, source.columnCount) ||
        !isCompleteSourceMatrix(range.Formula, source.rowCount, source.columnCount)) throw new Error("续跑来源无法完整读取。");
    const current = readMatrices(range, source.rowCount, source.columnCount);
    if (current.fingerprint !== source.previewFingerprint ||
        matrixFingerprintV2(current.values, current.values.map(row => row.map(() => null))) !== source.valueFingerprint)
      throw new Error(FORMULA_SOURCE_CHANGED_MESSAGE);
  }
}

/**
 * 公式依赖表的**覆盖核对**（续跑前唯一出处，`prepareWpsResume` 与逐动作复检都读它）。
 *
 * 比 `assertWpsResumeSources` 多回答一件事：登记的矩形**还盖得住这张表吗**。
 * 指纹只比"登记时那块矩形里的值"，所以挡不住"矩形之外的一格被填上"—— 那会让
 * 有效区域变大，公式结果就可能变，而它的变化不在任何证据里。于是这里要求：
 * 现场的有效区域仍整块落在某块登记证据里。不满足就按**来源已变化**停下，
 * 不是"猜它没变"。
 *
 * 三句话分开说（与 core 一致）：没有登记证据 / 读不到现场 / 现场变了。
 */
export function assertWpsFormulaSourceCoverage(
  application: WpsApplication,
  state: WpsExecutionState,
  selectedIndexes: readonly number[],
  plan: { actions: AnalysisPlan["actions"] }
): void {
  const requirement = formulaSourceEvidenceRequirement(plan);
  if (!requirement.ok) throw new Error(`公式依赖无法核对：${requirement.reason}`);
  if (requirement.sheets.length === 0) return;
  const sources = state.descriptor.resumeContext?.sources ?? [];
  const authorization = authorizeWpsSheets(application, selectedIndexes);
  for (const name of requirement.sheets) {
    const recorded = sources
      .filter(source => source.sheetName === name)
      .map(source => parseA1Range(source.range));
    // 这块表一格证据都没有：说不清"当时是什么值"，也不拿现场的值补基线。
    if (!recorded.length) throw new Error(FORMULA_SOURCE_EVIDENCE_MISSING_MESSAGE);
    const authorized = authorization.sheets.find(sheet => sheet.name === name);
    const used = authorized ? usedSheetRect(assertWpsAuthorization(application, authorization, authorized)) : null;
    if (!used) throw new Error(FORMULA_SOURCE_UNVERIFIABLE_MESSAGE);
    if (!recorded.some(rect => rectContains(rect, used)))
      throw new Error(`${FORMULA_SOURCE_CHANGED_MESSAGE}（「${name}」的有效区域已超出登记的来源证据）`);
  }
}

/**
 * 续跑资格的有效期判定 —— **唯一**判据，前后两处条件都读它的结论。
 *
 * 两个窗口不是同一个，不能互相冒充：
 * - 有持久恢复包（`resumeExpiresAt`，服务端首次保存时算定）⇒ 按那个时间点判，
 *   与 `wpsResumeMaxAgeSeconds`（30 分钟，只是"宿主缓存还能信多久"）**无关**。
 *   把它们并列检查正是旧缺陷：7 天的材料被 30 分钟的门挡住。
 * - 只有旧宿主缓存（无 `resumeExpiresAt`）⇒ 继续按缓存期限判，兼容历史记录。
 *
 * 三条边界：
 * - `resumeExpiresAt` 存在但解析不出时间 ⇒ **拒绝**，绝不退回另一种期限去放行；
 * - `createdAt` 无效或指向未来 ⇒ 拒绝（未来时间会让任何期限都"没到"）；
 * - `now >= deadline` 即到期，与服务端 `execution_recovery.load` 的
 *   `deadline <= moment` 同一口径（恰好到期那一刻就算过期，不给 1ms 的灰区）。
 */
export type WpsResumeWindow =
  | {ok: true; persistent: boolean; deadline: number}
  | {ok: false; reason: string};

export function wpsResumeWindow(record: WpsUndoRecord | null, now = Date.now()): WpsResumeWindow {
  if (!record) return {ok: false, reason: "找不到原执行的本机恢复记录。"};
  const createdAt = Date.parse(record.createdAt);
  if (!Number.isFinite(createdAt) || createdAt > now)
    return {ok: false, reason: "本机恢复记录已过期或创建时间无效。"};
  if (record.resumeExpiresAt != null) {
    const deadline = Date.parse(record.resumeExpiresAt);
    if (!Number.isFinite(deadline))
      return {ok: false, reason: "本机恢复包的保留期限字段无效，不能续跑。"};
    if (now >= deadline) return {ok: false, reason: "本机恢复包已超过保留期。"};
    return {ok: true, persistent: true, deadline};
  }
  const deadline = createdAt + capabilities.taskRecovery.wpsResumeMaxAgeSeconds * 1000;
  if (now >= deadline) return {ok: false, reason: "本机恢复记录已过期或创建时间无效。"};
  return {ok: true, persistent: false, deadline};
}

/** Reconstruct ONLY the recorded writeValues, preserving the original undo snapshots. */
export function prepareWpsResume(application: WpsApplication, state: WpsExecutionState,
  selectedIndexes: readonly number[], now = Date.now()): {prepared: WpsPreparedPlan; record: WpsUndoRecord} {
  const record = wpsUndoRecordFor(application, state.operationId);
  if (!record) throw new Error("找不到原执行的本机恢复记录。");
  if (!record.resume) throw new Error("原执行未保留精确续跑材料；可能已完成或不是支持的可恢复计划。");
  const currentAuth=authorizeWpsSheets(application, selectedIndexes);
  assertWpsTargetWorksheets(application, state.descriptor.targetWorksheetEvidence, state.workbookIdentity,
    state.descriptor.actions.map(a=>a.sheet), currentAuth.sheets.map(s=>s.name));
  if (!sameJsonEvidence(record.targetWorksheetEvidence,state.descriptor.targetWorksheetEvidence)) throw new Error("恢复包与账本的目标身份证据不一致。");
  if (record.resume.taskId !== state.taskId) throw new Error("本机恢复记录与服务端任务身份不一致。");
  /*
   * 有效期只看一个来源：`wpsResumeWindow`。
   * 下面那条综合条件**不再**单独查 30 分钟 —— 两套条件并存时，持久材料会被更短的那个挡住。
   * 有效期内 ≠ 可以跳过核对：后面的身份、授权、来源、目标现场、计划指纹、在途动作、
   * 执行权校验一条都没少。
   */
  const window = wpsResumeWindow(record, now);
  if (!window.ok) throw new Error(window.reason);
  if (!sameJsonEvidence(record.resume.context, state.descriptor.resumeContext))
    throw new Error("本机与服务端的来源证据不一致。");
  if (!record || record.version !== 2 || !["ready", "applying", "partial_write_recoverable"].includes(record.state) ||
      !record.resume || record.resume.taskId !== state.taskId ||
      !sameJsonEvidence(record.resume.context, state.descriptor.resumeContext) ||
      state.inFlightActionIndex != null || state.requiresReconciliation ||
      !Number.isInteger(state.nextActionIndex) || state.nextActionIndex < 0 || state.nextActionIndex >= state.totalActions ||
      record.actions.length !== state.totalActions || state.descriptor.actions.length !== state.totalActions ||
      `wps-path:${record.workbookIdentity}` !== state.workbookIdentity ||
      JSON.stringify([...record.authorizedSheetNames].sort()) !== JSON.stringify([...state.authorizedSheetNames].sort()))
    throw new Error("本机续跑材料缺失、过期、被替换或仍需核对；未执行。");
  assertWpsResumeSources(application, state, selectedIndexes);
  if(record.resume.context.version===3) return rebuildNumberFormatRecovery(application,state,record,selectedIndexes);
  // Validate stored matrices and descriptors, never trust arbitrary PluginStorage action fields.
  const actions: AnalysisPlan["actions"] = record.actions.map((a, index) => {
    const d = state.descriptor.actions[index];
    if (!isResumableValueAction(a.type) || a.type !== d.type || a.actionIndex !== index || d.actionIndex !== index ||
        a.sheetName !== d.sheet || a.range !== d.range || a.rowCount !== d.rowCount || a.columnCount !== d.columnCount ||
        a.cellCount !== d.cellCount || a.beforeFingerprint !== d.previewFingerprint ||
        ![a.values, a.beforeValues, a.beforeFormulas].every(m => Array.isArray(m) && m.length === d.rowCount && m.every(row =>
          Array.isArray(row) && row.length === d.columnCount && row.every(v => v === null || typeof v === "string" || typeof v === "boolean" || (typeof v === "number" && Number.isFinite(v))))) ||
        matrixFingerprintV2(a.values, a.values) !== d.expectedFingerprint ||
        matrixFingerprintV2(a.beforeValues, a.beforeFormulas) !== d.previewFingerprint)
      throw new Error("本机动作与已登记计划不一致，拒绝续跑。");
    if (a.type === "writeFormulas") {
      /*
       * 公式动作的写后矩阵必须**仍是公式文本**。
       *
       * 记录里只剩计算值、或被人替换成常量时，算出来的数可能一模一样，但写下去已经不是
       * 用户确认过的那份计划（公式会被粘成常量，后续改来源也不会重算）。判据只认文本，
       * 见 `@excel-bro/core/formulaWriteback` 的 `formulaWriteMatrixIssue`。
       */
      const issue = formulaWriteMatrixIssue(a.values);
      if (issue)
        throw new Error(
          `本机动作的写后矩阵在第 ${issue.row + 1} 行第 ${issue.column + 1} 列不是公式文本，拒绝续跑。`
        );
      // 上面那条诊断已经保证逐格都是 `=` 开头的字符串；这里只做类型收窄，不再重复判定。
      return {type: "writeFormulas", sheet: d.sheet, range: d.range, formulas: a.values.map(row => row.map(cell => cell as string))};
    }
    return {type: "writeValues", sheet: d.sheet, range: d.range, values: a.values.map(row => [...row])};
  });
  /*
   * 公式引用的表必须仍在**本次授权**里。否则一条 `=Other!A1*2` 可以绕过
   * "来源变了就不许续跑"：来源复核只覆盖登记的 `sources`，公式文本里的依赖没人看。
   * 动态引用（INDIRECT / OFFSET）解析不出来 ⇒ 一律拒绝，不猜依赖。
   */
  const formulaCells = actions.flatMap((action) =>
    action.type === "writeFormulas" ? action.formulas : []
  );
  const references = formulaSheetReferences(formulaCells);
  if (references.dynamic) throw new Error("公式含动态引用（INDIRECT / OFFSET），无法核对依赖表，拒绝续跑。");
  const unauthorizedReferences = references.sheets.filter(name => !state.authorizedSheetNames.includes(name));
  if (unauthorizedReferences.length)
    throw new Error(
      `公式引用了本次授权之外的表：${unauthorizedReferences.join("、")}；不能沿用原写入边界续跑。`
    );
  /*
   * 公式依赖的**覆盖**也要在续跑前复核一次：指纹闸只比登记时那块矩形里的值，
   * 矩形之外的一格被填上（有效区域变大）它看不见 —— 那同样可能让公式结果变掉。
   */
  assertWpsFormulaSourceCoverage(application, state, selectedIndexes, { actions });
  const resumedPlan: AnalysisPlan = {id: record.planId, title: record.planTitle,
    summary: "继续已登记计划的剩余动作", assumptions: [], warnings: [], acceptanceCriteria: [], actions,
    ...(record.resume.context.version===4 ? {calculatedResultEvidence:record.resume.context.calculatedResultEvidence} : {}),
    sourceDependencySheets: [...new Set(record.resume.context.version===4
      ? record.resume.context.calculatedResultEvidence!.sources.map(s=>s.sheetName)
      : record.resume.context.sources.map(s => s.sheetName))]};
  // Reattest only after durable record/ledger identity, context, geometry and
  // every expected value fingerprint above have matched. JSON alone cannot do this.
  if (record.resume.context.version===4) assertWpsCalculatedSources(application,resumedPlan,selectedIndexes);
  const prepared = prepareWpsPlan(application, selectedIndexes, record.resume.context.version===2
    ? stampLiteralPlanOrigin(resumedPlan,"literal_range_edit") : resumedPlan);
  for (const [index, action] of prepared.actions.entries()) {
    const descriptor = state.descriptor.actions[index];
    assertPendingFingerprint(action.sheetName,action.range,
      index < state.nextActionIndex ? descriptor.expectedFingerprint : descriptor.previewFingerprint,action.previewFingerprint);
  }
  // Rebuild trusted geometry/index from today's authorization, keep original rollback contents.
  const restored: WpsUndoRecord = {...record, actions: prepared.actions.map((action, index) => ({...action,
    beforeValues: record.actions[index].beforeValues.map(row => [...row]),
    beforeFormulas: record.actions[index].beforeFormulas.map(row => [...row]),
    beforeFingerprint: state.descriptor.actions[index].previewFingerprint,
    afterFingerprint: index < state.nextActionIndex ? state.descriptor.actions[index].expectedFingerprint! : null,
    appliedRows: index < state.nextActionIndex ? action.rowCount : 0}))};
  return {prepared, record: restored};
}

/** Completed native writes with a lost final receipt: reconstruct review, never execute. */
export function prepareWpsCompletedReview(application: WpsApplication, state: WpsExecutionState,
  indexes: readonly number[]): {prepared: WpsPreparedPlan; record: WpsUndoRecord} {
  assertWpsRecoveryDescriptor(state.descriptor);
  const record = wpsUndoRecordFor(application, state.operationId);
  const authorization = authorizeWpsSheets(application, indexes);
  if (!record || record.state !== "verified" || state.nextActionIndex !== state.totalActions ||
      state.inFlightActionIndex != null || state.requiresReconciliation ||
      `wps-path:${record.workbookIdentity}` !== state.workbookIdentity ||
      `wps-path:${String(authorization.workbookFullName).trim().toLowerCase()}` !== state.workbookIdentity ||
      !sameJsonEvidence([...record.authorizedSheetNames].sort(), [...state.authorizedSheetNames].sort()) ||
      !sameJsonEvidence(authorization.sheets.map(s => s.name).sort(), [...state.authorizedSheetNames].sort()) ||
      record.actions.length !== state.totalActions || state.descriptor.actions.length !== state.totalActions)
    throw new Error("完成记录、当前授权或工作簿不匹配，不能接入审阅。");
  assertWpsTargetWorksheets(application,state.descriptor.targetWorksheetEvidence,state.workbookIdentity,
    state.descriptor.actions.map(a=>a.sheet),authorization.sheets.map(s=>s.name));
  if(!sameJsonEvidence(record.targetWorksheetEvidence,state.descriptor.targetWorksheetEvidence)) throw new Error("恢复包与账本的目标身份证据不一致。");
  if(record.resume?.context.version===3) {
    const rebuilt=rebuildNumberFormatRecovery(application,state,record,indexes);
    adoptWpsUndoRecord(application,rebuilt.record);
    return rebuilt;
  }
  const actions: AnalysisPlan["actions"] = record.actions.map((a, index) => {
    const d = state.descriptor.actions[index];
    if (!isResumableValueAction(a.type) || a.type !== d.type || a.actionIndex !== index || d.actionIndex !== index ||
        a.sheetName !== d.sheet || a.range !== d.range || a.rowCount !== d.rowCount || a.columnCount !== d.columnCount ||
        ![a.values, a.beforeValues, a.beforeFormulas].every(m => Array.isArray(m) && m.length === d.rowCount &&
          m.every(row => Array.isArray(row) && row.length === d.columnCount)) ||
        matrixFingerprintV2(a.values, a.values) !== d.expectedFingerprint ||
        matrixFingerprintV2(a.beforeValues, a.beforeFormulas) !== d.previewFingerprint)
      throw new Error("完成记录与原计划不一致，不能接入审阅。");
    if (a.type === "writeFormulas") {
      // 与续跑同一条口径：完成记录里的写后矩阵必须仍是公式文本，不能被值矩阵顶替。
      const issue = formulaWriteMatrixIssue(a.values);
      if (issue)
        throw new Error(
          `完成记录的写后矩阵在第 ${issue.row + 1} 行第 ${issue.column + 1} 列不是公式文本，不能接入审阅。`
        );
      // 同上：`formulaWriteMatrixIssue` 已保证逐格是公式文本。
      return {type: "writeFormulas", sheet: d.sheet, range: d.range, formulas: a.values.map(row => row.map(cell => cell as string))};
    }
    return {type: "writeValues", sheet: d.sheet, range: d.range, values: a.values};
  });
  if (inspectWpsUndoRecord(application, state.operationId).kind !== "completed")
    throw new Error("已完成目标发生变化，不能接入审阅。");
  return {record, prepared: prepareWpsPlan(application, indexes, {id: record.planId,
    title: record.planTitle, summary: "补记完成回执后审阅原执行结果", assumptions: [], warnings: [], actions})};
}

function randomId(): string {
  return globalThis.crypto?.randomUUID?.() ?? `wps-${Date.now()}-${Math.random().toString(16).slice(2)}`;
}

function readRecords(application: WpsApplication): WpsUndoRecord[] {
  const raw = application.PluginStorage.getItem(STORAGE_KEY);
  if (!raw) return [];
  try {
    const value = typeof raw === "string" ? JSON.parse(raw) : raw;
    return Array.isArray(value) ? value as WpsUndoRecord[] : [];
  } catch {
    return [];
  }
}

function writeRecords(application: WpsApplication, records: WpsUndoRecord[]): void {
  application.PluginStorage.setItem(STORAGE_KEY, JSON.stringify(records.slice(0, capabilities.undo.maxEntries)));
}

function upsertRecord(application: WpsApplication, record: WpsUndoRecord): void {
  const records = readRecords(application).filter((item) => item.executionId !== record.executionId);
  writeRecords(application, [record, ...records]);
}

function getStoredSheet(
  application: WpsApplication,
  record: WpsUndoRecord,
  action: StoredAction
): WpsWorksheet {
  const workbook = wpsReadWorkbook(application);
  const fullName = String(workbook?.FullName ?? "").trim().toLowerCase();
  if (!workbook || fullName !== record.workbookIdentity) throw new Error("当前工作簿与恢复点不一致，已停止操作。");
  const targets=assertWpsTargetWorksheets(application, record.targetWorksheetEvidence, `wps-path:${record.workbookIdentity}`,
    record.actions.map(a=>a.sheetName),record.authorizedSheetNames);
  const sheet=targets.find(s=>s.name===action.sheetName)!.sheet;
  return sheet;
}

function setRangeValues(range: WpsRange, values: CellValue[][]): void {
  writeWpsMatrix(range, values);
}

function setRangeFormulas(range: WpsRange, formulas: CellValue[][]): void {
  writeWpsMatrix(range, formulas, "Formula");
}

/* ------------------------------------------------------------------------- *
 * 格式动作：执行 / 回读判定 / 撤销恢复（Task #53）
 * ------------------------------------------------------------------------- */

/** 把格式动作写到整块区域（逐格写字体/对齐/换行；resizeRange 逐行写行高）。 */
export function applyFormatAction(
  range: WpsRange,
  action: FormatActionFields
): void {
  if (action.type === "setBorders") { applyWpsBorders(range, action); return; }
  if (action.type === "setFill" || action.type === "setNumberFormat") {
    for (let r = 0; r < (range.Rows?.Count ?? 0); r += 1) {
      for (let c = 0; c < (range.Columns?.Count ?? 0); c += 1) {
        const cell = range.Item ? range.Item(r + 1, c + 1) : range;
        if (action.type === "setNumberFormat") {
          countHostWrite(true);
          cell.NumberFormat = action.formatCode;
        } else {
          if (!cell.Interior) throw new Error("WPS 未提供可恢复的填充接口。");
          countHostWrite(true);
          cell.Interior.Color = wpsOleColorFromHex(action.color);
          countHostWrite(true);
          cell.Interior.Pattern = 1;
        }
      }
    }
    return;
  }
  if (action.type === "setFont") {
    for (let r = 0; r < (range.Rows?.Count ?? 0); r += 1) {
      for (let c = 0; c < (range.Columns?.Count ?? 0); c += 1) {
        const cell = range.Item ? range.Item(r + 1, c + 1) : range;
        const font = cell.Font;
        if (!font) continue;
        if (action.bold != null) { countHostWrite(true); font.Bold = action.bold; }
        if (action.italic != null) { countHostWrite(true); font.Italic = action.italic; }
        if (action.name != null) { countHostWrite(true); font.Name = action.name; }
        if (action.size != null) { countHostWrite(true); font.Size = action.size; }
        if (action.color != null) { countHostWrite(true); font.Color = wpsColorFromHex(action.color); }
      }
    }
    return;
  }
  if (action.type === "setAlignment") {
    for (let r = 0; r < (range.Rows?.Count ?? 0); r += 1) {
      for (let c = 0; c < (range.Columns?.Count ?? 0); c += 1) {
        const cell = range.Item ? range.Item(r + 1, c + 1) : range;
        if (action.horizontal != null) { countHostWrite(true); cell.HorizontalAlignment = wpsHorizontalAlignment(action.horizontal); }
        if (action.vertical != null) { countHostWrite(true); cell.VerticalAlignment = wpsVerticalAlignment(action.vertical); }
        if (action.wrapText != null) { countHostWrite(true); cell.WrapText = action.wrapText; }
      }
    }
    return;
  }
  // resizeRange：只开放 rowHeight（columnWidth 已在属性级守卫拒绝）。
  if (action.rowHeight != null) {
    for (let r = 0; r < (range.Rows?.Count ?? 0); r += 1) {
      const cell = range.Item ? range.Item(r + 1, 1) : range;
      countHostWrite(true);
      cell.RowHeight = action.rowHeight;
    }
  }
}

/**
 * 提取格式动作**实际改动**的属性名（非 null 字段）—— 撤销时只恢复这些属性，
 * 从而**保留用户对其他属性的后续修改**（Task #53 阻断点 2：属性级恢复）。
 *
 * 这也是**可恢复属性白名单**的唯一来源：恢复账本（`wpsExecutionLedger`）投影出的
 * `formatFields` 就是它，服务端按同一份名单校验。多一份平行名单就会漂移。
 */
export function declaredFormatFields(action: FormatActionFields): WpsFormatField[] {
  const fields: WpsFormatField[] = [];
  if (action.type === "setBorders") return action.sides.map(side=>borderField(side as CellBorderSide));
  if (action.type === "setFill") return ["fillColor", "fillPattern"];
  if (action.type === "setNumberFormat") return ["numberFormat"];
  if (action.type === "setFont") {
    if (action.bold != null) fields.push("bold");
    if (action.italic != null) fields.push("italic");
    if (action.name != null) fields.push("name");
    if (action.size != null) fields.push("size");
    if (action.color != null) fields.push("color");
  } else if (action.type === "setAlignment") {
    if (action.horizontal != null) fields.push("horizontalAlignment");
    if (action.vertical != null) fields.push("verticalAlignment");
    if (action.wrapText != null) fields.push("wrapText");
  } else if (action.type === "resizeRange") {
    if (action.rowHeight != null) fields.push("rowHeight");
  }
  return fields;
}

/* ------------------------------------------------------------------------- *
 * 格式动作的**状态证据指纹**（恢复账本用；Task #61/#62）
 * ------------------------------------------------------------------------- */

/** 格式属性的规范化取值：布尔 / 数字 / 字符串 / null。**不含任何单元格内容**。 */
type WpsFormatScalar = boolean | number | string | null;

function formatFingerprintOf(payload: unknown[]): string {
  const text = JSON.stringify(payload);
  let hash = 0x811c9dc5;
  for (let index = 0; index < text.length; index += 1) {
    hash ^= text.charCodeAt(index);
    hash = Math.imul(hash, 0x01000193);
  }
  return `f1:${text.length}:${(hash >>> 0).toString(16).padStart(8, "0")}`;
}

/**
 * 一份格式快照在**已声明属性**上的确定性指纹（`f1:` 前缀）。
 *
 * 为什么不能沿用值矩阵指纹：格式动作**不改值**，`matrixFingerprintV2` 在写前与写后
 * 完全一样，对"到底改没改到"没有区分力；而恢复判定必须能区分
 * **写前 / 写后 / 都不是（= 被外部改过）**三种现场。
 *
 * 这里只取 `fields` 覆盖到的属性，逐格（行高逐行）取值后用**同一个**序列化口径出
 * 哈希，所以同一份属性声明在三种现场上给出三个可区分的结果。指纹**不是加密**，
 * 也不承诺抵御低熵枚举 —— 与 `matrixFingerprintV2` 同一条口径。
 *
 * 出站的只有这个哈希：快照本身含逐格属性值，属于本机现场，不上传、不落账本。
 */
export function wpsFormatEvidenceFingerprint(
  type: string,
  fields: readonly WpsFormatField[],
  snapshot: WpsFormatSnapshot
): string {
  if (type === "setFill" && snapshot.cells.some(row => row.some(cell => cell.fillPatternColor == null))) {
    throw new Error("WPS 无法完整采集填充图案颜色，未执行不可恢复的操作。");
  }
  const payload: unknown[] = [type, [...fields]];
  for (const field of fields) {
    if (field === "rowHeight") {
      payload.push(snapshot.rowHeights.map((height) => height));
      continue;
    }
    const matrix = snapshot.cells.map(row => row.map(cell => cell[field]));
    if (matrix.some(row => row.some(value => value == null))) {
      throw new Error(`WPS 无法完整采集格式属性「${field}」，未执行不可恢复的操作。`);
    }
    payload.push(matrix);
  }
  return formatFingerprintOf(payload);
}

/** `wpsFormatEvidenceFingerprint` 的动作重载（声明字段由 `declaredFormatFields` 给出）。 */
export function formatEvidenceFingerprint(
  action: FormatActionFields,
  snapshot: WpsFormatSnapshot
): string {
  return wpsFormatEvidenceFingerprint(action.type, declaredFormatFields(action), snapshot);
}

/** 声明属性在**执行后**的取值。`applyFormatAction` 把声明值写到区域内的每一格/每一行。 */
function formatTargetValue(action: FormatActionFields, field: WpsFormatField): WpsFormatScalar {
  if ((BORDER_FIELDS as readonly string[]).includes(field)) return action.type === "setBorders" ? borderTarget(action) : null;
  switch (field) {
    case "borderTop": case "borderBottom": case "borderLeft": case "borderRight": return null;
    case "fillColor": return action.type === "setFill" ? wpsOleColorFromHex(action.color) : null;
    case "fillPattern": return action.type === "setFill" ? 1 : null;
    case "fillPatternColor": return null;
    case "numberFormat": return action.type === "setNumberFormat" ? action.formatCode : null;
    case "rowHeight":
      return action.type === "resizeRange" ? action.rowHeight ?? null : null;
    case "bold":
      return action.type === "setFont" ? action.bold ?? null : null;
    case "italic":
      return action.type === "setFont" ? action.italic ?? null : null;
    case "name":
      return action.type === "setFont" ? action.name ?? null : null;
    case "size":
      return action.type === "setFont" ? action.size ?? null : null;
    case "color":
      return action.type === "setFont" && action.color != null ? wpsColorFromHex(action.color) : null;
    case "verticalAlignment": return action.type === "setAlignment" && action.vertical != null ? wpsVerticalAlignment(action.vertical) : null;
    case "horizontalAlignment":
      return action.type === "setAlignment" && action.horizontal != null
        ? wpsHorizontalAlignment(action.horizontal)
        : null;
    case "wrapText":
      return action.type === "setAlignment" ? action.wrapText ?? null : null;
  }
}

/**
 * 写后**目标**指纹：由"动作声明的属性 + 目标值 + 区域形状"唯一决定，与任何单元格内容无关。
 *
 * 之所以能在**登记那一刻**就把它算出来：`applyFormatAction` 会把声明值写到区域内
 * 每一格（行高写到每一行），所以目标现场的声明属性取值是常量。这里显式构造同一形状
 * 的取值，再用与回读侧**同一个**序列化口径出哈希 —— 两边共用一套归一化，才不会出现
 * "回读判定通过、指纹却对不上"的自相矛盾。
 */
export function formatExpectedFingerprint(
  action: FormatActionFields,
  rowCount: number,
  columnCount: number
): string {
  const fields = declaredFormatFields(action);
  const payload: unknown[] = [action.type, [...fields]];
  for (const field of fields) {
    const value = formatTargetValue(action, field);
    payload.push(
      field === "rowHeight"
        ? Array.from({ length: rowCount }, () => value)
        : Array.from({ length: rowCount }, () => Array.from({ length: columnCount }, () => value))
    );
  }
  return formatFingerprintOf(payload);
}

/**
 * 一个格式动作在**执行那一刻**的写前格式快照 = 预览快照 + 同一份计划里更早的、
 * 区域真正相交的格式动作的**声明值**。
 *
 * 为什么必须有这一步：同区域多个格式动作按顺序执行时，后一个动作的"写前"是前一个
 * 动作执行后的状态。拿**预览时的原始快照**当基准，会同时坏掉两件事：
 * 1. 写前复核会把一条完全正常的链路误报成"格式在预览后发生变化"；
 * 2. 账本会登记一个**永远达不到**的 `previewFingerprint`，服务端随后以
 *    "动作证据与登记的写前状态不一致"拒掉写前检查点，恢复链整条断在登记上。
 *
 * 合成是**属性级**的：只看前序动作**声明过**的属性，且只落在两个矩形真正相交的
 * 格/行上 —— 与 `applyFormatAction` 的实际写入范围逐格一致，也就是"属性级恢复"
 * 的同一套语义。前序动作没声明的属性一律不动（保持预览快照里的原值）。
 *
 * 纯函数、只读：不碰宿主，也不重新读一次宿主（快照是本机现场，一律不出站）。
 * 没有任何格式快照时返回 `null`（调用方据此拒绝登记，而不是拿空快照冒充）。
 */
export function composedFormatSnapshot(
  actions: readonly WpsPreparedAction[],
  index: number
): WpsFormatSnapshot | null {
  const target = actions[index];
  if (!target?.formatSnapshot) return null;
  const fields = declaredFormatFields(asFormatFields(target));
  const composed: WpsFormatSnapshot = {
    cells: target.formatSnapshot.cells.map((row) => row.map((cell) => ({ ...cell }))),
    rowHeights: [...target.formatSnapshot.rowHeights],
    captured: target.formatSnapshot.captured
  };
  for (let earlier = 0; earlier < index; earlier += 1) {
    const source = actions[earlier];
    if (!source || !isFormatActionType(source.type)) continue;
    if (source.sheetName !== target.sheetName) continue;
    /*
     * 影响范围按**字段粒度**判：
     * - 行高是**行级**属性，只要行相交就算（A2:A3 与 C3:C4 在第 3 行上确实互相影响，
     *   哪怕列完全不相交）；
     * - 其余属性落在格上，必须矩形真正相交。
     * 拿"矩形相交"一刀切会把行高的整行连带影响漏掉。
     */
    const rowsIntersect =
      source.rect.startRow <= target.rect.endRow && target.rect.startRow <= source.rect.endRow;
    if (!rowsIntersect) continue;
    const cellsIntersect =
      source.rect.startColumn <= target.rect.endColumn && target.rect.startColumn <= source.rect.endColumn;
    const sourceFields = declaredFormatFields(asFormatFields(source));
    const firstRow = Math.max(source.rect.startRow, target.rect.startRow);
    const lastRow = Math.min(source.rect.endRow, target.rect.endRow);
    const firstColumn = Math.max(source.rect.startColumn, target.rect.startColumn);
    const lastColumn = Math.min(source.rect.endColumn, target.rect.endColumn);
    for (const field of fields) {
      if (!sourceFields.includes(field)) continue;
      const value = formatTargetValue(asFormatFields(source), field);
      if (field === "rowHeight") {
        // 行高是**行级**属性：相交的整行都归前序动作。
        for (let row = firstRow; row <= lastRow; row += 1) {
          composed.rowHeights[row - target.rect.startRow] = value as number | null;
        }
        continue;
      }
      if (!cellsIntersect) continue;
      for (let row = firstRow; row <= lastRow; row += 1) {
        for (let column = firstColumn; column <= lastColumn; column += 1) {
          const cell = composed.cells[row - target.rect.startRow]?.[column - target.rect.startColumn];
          if (cell) (cell as Record<string, WpsFormatScalar>)[field] = value;
        }
      }
    }
  }
  return composed;
}

/** 逐格比对「声明属性都改到目标值」。任一格不符即 false。 */
function declaredFieldsMatch(action: FormatActionFields, cells: WpsFormatSnapshot["cells"]): boolean {
  for (let r = 0; r < cells.length; r += 1) {
    for (let c = 0; c < cells[r].length; c += 1) {
      const cell = cells[r][c];
      if (action.type === "setBorders" && action.sides.some(side=>cell[borderField(side as CellBorderSide)] !== borderTarget(action))) return false;
      if (action.type === "setFill" && (cell.fillColor !== wpsOleColorFromHex(action.color) || cell.fillPattern !== 1)) return false;
      if (action.type === "setNumberFormat" && cell.numberFormat !== action.formatCode) return false;
      if (action.type === "setFont") {
        if (action.bold != null && cell.bold !== action.bold) return false;
        if (action.italic != null && cell.italic !== action.italic) return false;
        if (action.name != null && cell.name !== action.name) return false;
        if (action.size != null && cell.size !== action.size) return false;
        if (action.color != null && cell.color !== wpsColorFromHex(action.color)) return false;
      } else if (action.type === "setAlignment") {
        if (action.horizontal != null && cell.horizontalAlignment !== wpsHorizontalAlignment(action.horizontal)) return false;
        if (action.vertical != null && cell.verticalAlignment !== wpsVerticalAlignment(action.vertical)) return false;
        if (action.wrapText != null && cell.wrapText !== action.wrapText) return false;
      }
    }
  }
  if (action.type === "resizeRange" && action.rowHeight != null) {
    // 行高在 rowHeights 里单独比（cells 里不含 rowHeight）。
    return true;
  }
  return true;
}

/**
 * 执行后回读判定：逐格/逐行核对「声明属性都改到了目标值，**未声明属性保持写前值**」。
 * 任一不符即 `false`（= 回读不一致）。这里要**全字段**比对 —— 保证格式动作精确只改
 * 它声明的那几个属性，没有连带改动别的属性。
 */
export function formatActionApplied(
  action: FormatActionFields,
  before: WpsFormatSnapshot,
  after: WpsFormatSnapshot
): boolean {
  // 声明属性必须都改到目标值。
  if (!declaredFieldsMatch(action, after.cells)) return false;
  // 未声明的属性必须保持写前值（确保没有连带改动）—— 覆盖**所有**字段，
  // 不只 bold/italic（阻断点 2：检查范围必须等于恢复范围）。
  const declared = new Set<WpsFormatField>(declaredFormatFields(action));
  for (let r = 0; r < after.cells.length; r += 1) {
    for (let c = 0; c < after.cells[r].length; c += 1) {
      const beforeCell = before.cells[r][c];
      const afterCell = after.cells[r][c];
      for (const field of [...BORDER_FIELDS, "fillColor", "fillPattern", "fillPatternColor", "numberFormat", "verticalAlignment"] as const) {
        if (!declared.has(field) && afterCell[field] !== beforeCell[field]) return false;
      }
      if (!declared.has("bold") && afterCell.bold !== beforeCell.bold) return false;
      if (!declared.has("italic") && afterCell.italic !== beforeCell.italic) return false;
      if (!declared.has("name") && afterCell.name !== beforeCell.name) return false;
      if (!declared.has("size") && afterCell.size !== beforeCell.size) return false;
      if (!declared.has("color") && afterCell.color !== beforeCell.color) return false;
      if (!declared.has("horizontalAlignment") && afterCell.horizontalAlignment !== beforeCell.horizontalAlignment) return false;
      if (!declared.has("wrapText") && afterCell.wrapText !== beforeCell.wrapText) return false;
    }
  }
  if (action.type === "resizeRange" && action.rowHeight != null) {
    for (let r = 0; r < after.rowHeights.length; r += 1) {
      if (after.rowHeights[r] !== action.rowHeight) return false;
    }
  } else {
    // 非行高动作：行高必须保持写前值（未声明）。
    for (let r = 0; r < after.rowHeights.length; r += 1) {
      if (after.rowHeights[r] !== before.rowHeights[r]) return false;
    }
  }
  return true;
}

/**
 * 撤销冲突检测：当前现场是否**仍是「执行后」状态**（只比对声明属性）。
 *
 * 与 `formatActionApplied` 不同：撤销只恢复声明属性，用户对其他属性的后续修改
 * 不该被覆盖、也不该触发冲突 —— 所以这里**只**看"声明属性是否仍等于执行后的目标值"。
 * 声明属性被用户改掉 ⇒ 恢复会覆盖用户的这部分修改 ⇒ 返回 false（拒绝自动覆盖）。
 */
function formatActionStillApplied(
  action: FormatActionFields,
  current: WpsFormatSnapshot
): boolean {
  if (!declaredFieldsMatch(action, current.cells)) return false;
  if (action.type === "resizeRange" && action.rowHeight != null) {
    for (let r = 0; r < current.rowHeights.length; r += 1) {
      if (current.rowHeights[r] !== action.rowHeight) return false;
    }
  }
  return true;
}

/**
 * 撤销冲突检测（Task #53 收口）：按**最终恢复影响范围**比对 —— 本动作声明过的
 * 属性，现场是否仍等于"**整份计划执行后的最终格式**"。
 *
 * 为什么不是"本动作声明的目标值"（`formatActionStillApplied`）：同属性后续覆盖
 * （如字号先 12→14 再 14→16）时，第一步声明的 14 早已被第二步覆盖成 16，按目标值
 * 判会把正常的组合误报成"又被修改"。最终状态才是计划整体产出的样子，现场与它
 * 不一致才说明有**外部改动**。
 *
 * 只比对声明字段：用户对其他属性的后续修改不参与判定（撤销也不会恢复它们）。
 */
function formatActionUnchangedSinceFinal(
  action: FormatActionFields,
  finalSnapshot: WpsFormatSnapshot,
  current: WpsFormatSnapshot
): boolean {
  const declared = new Set<WpsFormatField>(declaredFormatFields(action));
  for (let r = 0; r < current.cells.length; r += 1) {
    for (let c = 0; c < current.cells[r].length; c += 1) {
      const finalCell = finalSnapshot.cells[r]?.[c];
      if (!finalCell) return false;
      const currentCell = current.cells[r][c];
      for (const field of [...BORDER_FIELDS, "fillColor", "fillPattern", "fillPatternColor", "numberFormat", "verticalAlignment"] as const) {
        if (declared.has(field) && (currentCell[field] == null || currentCell[field] !== finalCell[field])) return false;
      }
      if (declared.has("bold") && currentCell.bold !== finalCell.bold) return false;
      if (declared.has("italic") && currentCell.italic !== finalCell.italic) return false;
      if (declared.has("name") && currentCell.name !== finalCell.name) return false;
      if (declared.has("size") && currentCell.size !== finalCell.size) return false;
      if (declared.has("color") && currentCell.color !== finalCell.color) return false;
      if (declared.has("horizontalAlignment") && currentCell.horizontalAlignment !== finalCell.horizontalAlignment) return false;
      if (declared.has("wrapText") && currentCell.wrapText !== finalCell.wrapText) return false;
    }
  }
  if (declared.has("rowHeight")) {
    for (let r = 0; r < current.rowHeights.length; r += 1) {
      if (current.rowHeights[r] !== finalSnapshot.rowHeights[r]) return false;
    }
  }
  return true;
}

/**
 * 撤销冲突检测的统一入口：有最终快照就按最终状态比；历史/部分写入记录缺最终快照时
 * 退回"声明目标值"旧口径（尽力而为，不静默放行到覆盖用户改动）。
 */
function formatActionSafeToUndo(
  action: FormatActionFields,
  afterFinal: WpsFormatSnapshot | undefined,
  current: WpsFormatSnapshot
): boolean {
  return afterFinal
    ? formatActionUnchangedSinceFinal(action, afterFinal, current)
    : formatActionStillApplied(action, current);
}

/**
 * 恢复后核对：本次恢复的属性是否回到写前值（只比对声明字段）。
 *
 * 属性级恢复只动声明字段，所以恢复成功 = "声明字段逐格/逐行回到写前快照"。
 * 用户对其他属性的修改仍在现场，不参与这里判定。
 */
function formatActionRestored(
  action: FormatActionFields,
  before: WpsFormatSnapshot,
  restored: WpsFormatSnapshot,
  declared: ReadonlySet<WpsFormatField>
): boolean {
  for (let r = 0; r < restored.cells.length; r += 1) {
    for (let c = 0; c < restored.cells[r].length; c += 1) {
      const beforeCell = before.cells[r][c];
      const restoredCell = restored.cells[r][c];
      for (const field of [...BORDER_FIELDS, "fillColor", "fillPattern", "fillPatternColor", "numberFormat", "verticalAlignment"] as const) {
        if (declared.has(field) && (restoredCell[field] == null || restoredCell[field] !== beforeCell[field])) return false;
      }
      if (declared.has("bold") && restoredCell.bold !== beforeCell.bold) return false;
      if (declared.has("italic") && restoredCell.italic !== beforeCell.italic) return false;
      if (declared.has("name") && restoredCell.name !== beforeCell.name) return false;
      if (declared.has("size") && restoredCell.size !== beforeCell.size) return false;
      if (declared.has("color") && restoredCell.color !== beforeCell.color) return false;
      if (declared.has("horizontalAlignment") && restoredCell.horizontalAlignment !== beforeCell.horizontalAlignment) return false;
      if (declared.has("wrapText") && restoredCell.wrapText !== beforeCell.wrapText) return false;
    }
  }
  if (action.type === "resizeRange" && action.rowHeight != null) {
    for (let r = 0; r < restored.rowHeights.length; r += 1) {
      if (restored.rowHeights[r] !== before.rowHeights[r]) return false;
    }
  }
  return true;
}

function restorationMatrix(action: StoredAction): CellValue[][] {
  return action.beforeValues.map((row, rowIndex) =>
    row.map((value, columnIndex) => {
      const formula = action.beforeFormulas[rowIndex]?.[columnIndex];
      return typeof formula === "string" && formula.startsWith("=") ? formula : value;
    })
  );
}

function yieldControl(): Promise<void> {
  return new Promise((resolve) => window.setTimeout(resolve, 0));
}

/**
 * 动作级检查点 —— 交给调用方（面板）提交到服务端持久账本。
 *
 * **只含指纹与动作元数据，不含单元格值矩阵**：`beforeFingerprint`/`afterFingerprint`
 * 是服务端恢复时比对现场的证据，重放矩阵既不必要也不允许出站。恢复时用指纹判断
 * "现场是写前、写后还是两者都不是"，而不是把值矩阵存进账本。
 */
export type WpsActionCheckpoint = {
  actionIndex: number;
  sheetName: string;
  range: string;
  type: "writeValues" | "writeFormulas" | "clearRange" | "setFont" | "setAlignment" | "resizeRange" | "setFill" | "setNumberFormat" | "setBorders" | "sortRange";
  beforeFingerprint: string;
  afterFingerprint: string | null;
};

export type WpsActionCheckpointHook = (
  phase: "before" | "after",
  checkpoint: WpsActionCheckpoint
) => Promise<void>;

export function assertWpsPlanSourceCurrent(application: WpsApplication, prepared: WpsPreparedPlan): void {
    if (prepared.plan.calculatedResultEvidence) assertWpsCalculatedSources(application,prepared.plan,prepared.authorization.sheets.map(s=>s.index));
    const anchor = planSourceAnchor(prepared.plan);
    // Literal/local plans have their own preflight and per-range source checks.
    // SDK fixed values must never borrow an unrelated local source snapshot.
    if (!prepared.sourceAnchorRequired && !anchor) return;
    const independentSourceReview = !prepared.sourceAnchorRequired && prepared.sources.some((source) => !source.coverageOnly);
    const authorizedSheets = prepared.authorization.sheets.map((sheet) => sheet.name);
    const liveFingerprint = anchor && anchorSheetsWithin(anchor, authorizedSheets) && planSourceComparisonNeeded({
      plan: prepared.plan,
      anchor,
      independentSourceReview
    })
      ? wpsAuthorizedSourceFingerprint(
          application,
          // Fingerprints are ordered; authorization membership was checked above.
          anchor.sheets.map((name) => prepared.authorization.sheets.find((sheet) =>
            name.toLocaleLowerCase() === sheet.name.toLocaleLowerCase()
          )!.index)
        )
      : null;
    const verdict = judgePlanSourceGate({
      plan: prepared.plan,
      anchor,
      authorizedSheets: prepared.authorization.sheets.map((sheet) => sheet.name),
      liveFingerprint,
      independentSourceReview
    });
    const message = planSourceGateMessage(verdict);
    if (message) throw new Error(message);
}

/** Capture immutable pre-write material without setters or ledger progress. */
export function prepareWpsExecutionRecord(application: WpsApplication, prepared: WpsPreparedPlan, executionId:string, taskId:string):WpsUndoRecord {
  const storedActions: StoredAction[] = prepared.actions.map((action) => {
    const authorized = prepared.authorization.sheets.find((sheet) => sheet.index === action.sheetIndex);
    if (!authorized) throw new Error(`工作表「${action.sheetName}」已不在授权范围内。`);
    const sheet = assertWpsAuthorization(application, prepared.authorization, authorized);
    const range = rangeFor(sheet, action.range);
    if (sheet.ProtectContents !== false) throw new Error(`工作表「${action.sheetName}」已被保护，未执行写入。`);
    if (range.MergeCells !== false) throw new Error(`区域「${action.sheetName}!${action.range}」的合并状态已变化，未执行写入。`);

    // 格式动作：`beforeFormatSnapshot` 在执行循环里**现场采集**（见下），
    // 因为同区域多个格式动作按顺序执行时，后一个动作的"写前格式"是前一个动作
    // 执行后的状态，不能在开头统一采集。
    if (isFormatActionType(action.type)) {
      const formatResume = numberFormatResumeEligible(prepared) && action.type==="setNumberFormat";
      const content = formatResume ? readNumberFormatContent(range) : null;
      if(formatResume && content?.fingerprint!==action.previewFingerprint) throw new Error("数字格式目标内容在登记后发生变化或无法完整读取，未写入。");
      return {
        ...action,
        ...(formatResume ? {numberFormatRecovery:{formatCode:(asFormatFields(action) as Extract<FormatActionFields,{type:"setNumberFormat"}>).formatCode,
          beforeFormat:action.formatSnapshot!.cells[0][0].numberFormat!,contentFingerprint:content!.fingerprint}} : {}),
        beforeValues: content?.values ?? action.beforeValues,
        beforeFormulas: content?.formulas ?? action.beforeValues,
        beforeFingerprint: formatResume ? formatEvidenceFingerprint(asFormatFields(action),action.formatSnapshot!) : action.previewFingerprint,
        afterFingerprint: null,
        appliedRows: 0,
        beforeFormatSnapshot: formatResume ? action.formatSnapshot : undefined
      };
    }

    if (range.Formula === undefined) throw new Error(`区域「${action.sheetName}!${action.range}」无法保存恢复快照。`);
    const before = readMatrices(range, action.rowCount, action.columnCount);
    if (before.fingerprint !== action.previewFingerprint) {
      throw new Error(`区域「${action.sheetName}!${action.range}」在预览后发生变化，请重新预览并确认。`);
    }
    return {
      ...action,
      beforeValues: before.values,
      beforeFormulas: before.formulas,
      beforeFingerprint: before.fingerprint,
      afterFingerprint: null,
      appliedRows: 0
    };
  });
  const context = wpsResumeContext(prepared);
  const record: WpsUndoRecord = {
    ...(context && taskId ? {resume: {taskId: taskId, context}} : {}),
    version: 2,
    targetWorksheetEvidence: prepared.targetWorksheetEvidence,
    executionId: executionId,
    planId: prepared.plan.id,
    planTitle: prepared.plan.title,
    createdAt: new Date().toISOString(),
    workbookIdentity: prepared.workbookIdentity,
    authorizedSheetNames: prepared.authorization.sheets.map((sheet) => sheet.name),
    state: "ready",
    actions: storedActions,
    error: null
  };
  return record;
}

export async function executeWpsPlan(
  application: WpsApplication,
  prepared: WpsPreparedPlan,
  onProgress?: (progress: WpsExecutionProgress) => void,
  /**
   * 双栏变更对照只走回调交出去，**不写进 `WpsUndoRecord`** —— record 会落 PluginStorage，
   * 而 UI 变更对照对象只保留在内存；原始写前快照已由既有撤销记录保存在本机。
   *
   * 一并回传 `executionId`：失败路径同样会回调一次（失败后必须先给对照，再由用户决定
   * 撤销还是重做），那时调用方拿不到 record。
   */
  onChangeReview?: (reviews: RangeChangeReview[], executionId: string) => void,
  /**
   * 动作级持久检查点。写前/写后各触发一次，供调用方提交服务端账本（CAP-03）。
   * 回调抛错会**中止后续写入** —— 拿不到持久动作回执就不继续写，宁可不写也不留
   * "写了一半却没有恢复证据"的现场。
   */
  onActionCheckpoint?: WpsActionCheckpointHook,
  /**
   * 覆盖默认随机生成的 `executionId`。CAP-03 用它把 PluginStorage 恢复点与服务端
   * 账本的 `operationId` 对齐，使撤销、核对、续跑都指向同一份执行身份。
   */
  executionIdOverride?: string,
  recovery?: {
    taskId?: string;
    resume?: {record: WpsUndoRecord; startActionIndex: number; check(): void};
    /**
     * 首次宿主写入**之前**把不可变恢复材料落盘（A1-GATE 之后的本机持久化）。
     *
     * 只要这次执行带 `resume`（即可精确续跑），它就是**必须**的：没有它，
     * 完整退出宿主后既核不了"第几步写过"也续不了剩余动作。缺失或抛错一律中止，
     * 绝不允许"只存内存也继续写"。
     */
    persistMaterial?: (record: WpsUndoRecord) => Promise<unknown>;
  },
  /**
   * 宿主观测（A1-E3）：每个动作**真的向宿主发起了几次写调用**、结果如何、回读过没过。
   *
   * 只在动作窗口内计数（`wpsHostWriteCounter`），所以审阅副本、撤销、清标记这些
   * 辅助写不会被算成"计划写调用"。回调抛错不影响执行 —— 这是统计，不是判据。
   */
  onHostWrite?: (entry: HostWriteAudit) => void
): Promise<WpsUndoRecord> {
  if (!capabilities.wpsWrite.enabled) throw new Error("WPS 写入功能当前已由能力开关关闭。");
  const hostVersion = String(application.Version ?? "").trim();
  if (hostVersion !== prepared.hostVersion || wpsApplicationWriteVersionStatus(application) === "blocked") {
    throw new Error("WPS 宿主版本已变化或不在当前写入范围，未执行写入。");
  }
  assertWpsPreparedPlanUnchanged(prepared);
  assertWpsTargetWorksheets(application, prepared.targetWorksheetEvidence, `wps-path:${prepared.workbookIdentity}`,
    prepared.actions.map(a=>a.sheetName),prepared.authorization.sheets.map(s=>s.name));
  if(recovery?.resume && !sameJsonEvidence(recovery.resume.record.targetWorksheetEvidence,prepared.targetWorksheetEvidence)) throw new Error("续跑目标身份证据不一致。");
  prepared.plan.actions.forEach((action) => {
    if (!supportedAction(action)) throw new Error(`WPS 当前不执行「${action.type}」。`);
    assertAllowedAction(action);
  });
  const workbook = wpsReadWorkbook(application);
  if (!workbook || workbook.ReadOnly !== false) throw new Error("当前 WPS 工作簿已不再处于可编辑状态。");
  const assertSourcesCurrent = () => {
  for (const source of prepared.sources) {
    /*
     * 只为恢复而采的基线（`coverageOnly`）不参与执行闸：公式写下去是文本，宿主按
     * 那一刻的源值自己算；预览之后源值变了，正常执行本来就该用新值。那份基线仍然
     * 会进续跑材料（`wpsResumeContext` 映射全部 `sources`），由续跑侧比对。
     */
    if (source.coverageOnly) continue;
    const authorized = prepared.authorization.sheets.find((sheet) => sheet.index === source.sheetIndex);
    if (!authorized || authorized.name !== source.sheetName) {
      throw new Error(`源工作表「${source.sheetName}」不在预览时的授权范围，请重新预览。`);
    }
    const sheet = assertWpsAuthorization(application, prepared.authorization, authorized);
    const sourceRange = rangeFor(sheet, source.range);
    if (sourceRange.MergeCells !== false || !isCompleteSourceMatrix(sourceRange.Value2, source.rowCount, source.columnCount)
      || !isCompleteSourceMatrix(sourceRange.Formula, source.rowCount, source.columnCount)) {
      throw new Error(`源区域「${source.sheetName}!${source.range}」无法完整重读，未执行写入。`);
    }
    const current = readMatrices(sourceRange, source.rowCount, source.columnCount);
    if (current.fingerprint !== source.previewFingerprint) {
      throw new Error(`源区域「${source.sheetName}!${source.range}」在预览后发生变化，请重新预览并确认。`);
    }
    if (source.presentationFingerprint !== undefined && JSON.stringify(computationPresentation(
      rangeFor(sheet, source.range), source.rowCount, source.columnCount)) !== source.presentationFingerprint) {
      throw new Error(`计算来源「${source.sheetName}!${source.range}」的数字格式或显示文本已变化，请重新计算。`);
    }
  }
  };
  /*
   * **写前来源复核（计划级）**：这份计划里的固定值，是对哪一版源算出来的。
   *
   * 逐区域的 `assertSourcesCurrent()` 只覆盖"本计划自己读过哪些源区域"
   * （`prepared.sources`）—— 由服务端编译的计划一个都没有（它读的是隔离容器里
   * 的数据），于是那一层对"模型算完之后源表被改"完全无感。计划级锚点补这一层：
   * 锚点来自本轮桥绑定（模型读到的那一版），现场现算一次再比。
   *
   * 判据与 Excel 端**同一份**（`@excel-bro/core/planSourceAnchor` 的
   * `judgePlanSourceGate`）。三条边界：
   * - 执行时求值（排序/格式等）没有固定值 ⇒ 不需要锚点；
   * - 本地计算 / `copyRange` / `computeValues` 已在准备阶段把源读成具体值并逐区域
   *   登记 `prepared.sources` ⇒ 非 SDK 固定值通道用独立来源复核；
   * - SDK / 结果引用计划**有固定值就必须有锚点**，不能借其他动作的快照豁免：
   *   缺锚点、锚点不完整、覆盖范围与授权不一致
   *   一律拒绝。以前这里 `if (!anchor) return` 直接放行，等于"没有记录"就当作
   *   "没变化"。
   */
  assertWpsPlanSourceCurrent(application, prepared);
  assertSourcesCurrent();
  onProgress?.({
    stage: "snapshot",
    message: "正在保存执行前恢复点…",
    actionCount: prepared.actions.length,
    cellCount: prepared.totalCells
  });
  recovery?.resume?.check();
  const record = recovery?.resume?.record ?? prepareWpsExecutionRecord(application,prepared,executionIdOverride ?? randomId(),recovery?.taskId ?? "");
  upsertRecord(application, record);

  // A durable checkpoint awaits the local server. Recheck sources after that await,
  // immediately before the first host write; preparation-time evidence alone is stale.
  const attemptedActions = new Set<number>();
  let interruptedHostWrite = false;
  let interruptedValueAction: number | null = null;
  const assertPriorWritesCurrent = () => {
    for (const prior of record.actions) {
      if (prior.appliedRows === 0) continue;
      const priorSheet = getStoredSheet(application, record, prior);
      const priorRange = rangeFor(priorSheet, prior.range);
      const matches = isFormatActionType(prior.type)
        ? formatActionSafeToUndo(asFormatFields(prior), prior.afterFormatSnapshot, captureWpsFormatSnapshot(priorRange, prior.rowCount, prior.columnCount))
        : readMatrices(priorRange, prior.rowCount, prior.columnCount).fingerprint === prior.afterFingerprint;
      if (!matches) throw new Error("等待期间已执行区域发生外部变化，已停止后续动作并保留恢复点。");
    }
  };
  const refreshAppliedFormatEvidence = () => {
    for (const prior of record.actions) {
      if (!isFormatActionType(prior.type) || prior.appliedRows === 0) continue;
      const priorSheet = getStoredSheet(application, record, prior);
      const snapshot = captureWpsFormatSnapshot(rangeFor(priorSheet, prior.range), prior.rowCount, prior.columnCount);
      if (!snapshot.captured) throw new Error("已执行格式的回读依据不完整，已停止后续动作。");
      formatEvidenceFingerprint(asFormatFields(prior), snapshot);
      prior.afterFormatSnapshot = snapshot;
    }
  };
  let firstWriteChecked = false;
  let copyCompleted = recovery?.resume?.startActionIndex ?? 0;
  const beforeFirstMutation = () => {
    assertWpsCopyTargets(application,prepared.plan,prepared.authorization.sheets.map(s=>s.index),copyCompleted);
    assertWpsTargetWorksheets(application,record.targetWorksheetEvidence,`wps-path:${record.workbookIdentity}`,
      record.actions.map(a=>a.sheetName),prepared.authorization.sheets.map(s=>s.name));
    if (prepared.plan.calculatedResultEvidence) assertWpsCalculatedSources(application,prepared.plan,prepared.authorization.sheets.map(s=>s.index));
    recovery?.resume?.check();
    assertNumberFormatContents(application,record);
    if (firstWriteChecked) return;
    assertSourcesCurrent();
    firstWriteChecked = true;
  };
  // 回读矩阵按 actionIndex 存，只活在这次调用的闭包里。
  const afterByIndex = new Map<number, WpsActionAfter>();
  const matchByIndex = new Map<number, boolean>();
  /*
   * 动作级宿主观测账目。只在动作窗口内累加（`wpsHostWriteCounter` 的作用域），
   * 成功时记 `written`，失败时按"窗口内有没有调用过写 API"分成
   * `failed_before_write` / `failed_after_write` —— 认领后写前失败不许算成已写入。
   */
  let currentAudit: {
    actionIndex: number;
    actionType: string;
    calls: number;
    mutating: number;
  } | null = null;
  const emitHostWrite = (entry: HostWriteAudit) => {
    try {
      onHostWrite?.(entry);
    } catch {
      // 观测失败不改执行结果：这是统计，不是判据。
    }
  };
  const absorbHostWrites = (totals: { calls: number; mutating: number }) => {
    if (!currentAudit) return;
    currentAudit.calls += totals.calls;
    currentAudit.mutating += totals.mutating;
  };
  const emitReviews = () => {
    onChangeReview?.(
      record.actions.map((action) =>
        wpsActionChangeReview(
          action,
          afterByIndex.get(action.actionIndex) ?? null,
          matchByIndex.get(action.actionIndex) ?? null
        )
      ),
      record.executionId
    );
  };

  try {
    /*
     * 写前落盘：恢复包必须在第一次动原表之前就原子落到本机数据目录，并完成读回校验。
     * 失败即中止（落到下面的 catch 归一为"未写入"）—— 一次"写了一半却没有材料"的
     * 执行比不写更糟：用户会照着界面去手动改原表，把真正的现场彻底搞乱。
     */
    if (record.resume && !recovery?.resume) {
      // 只在新执行时落盘：续跑时包已经在盘上（正是刚才读出来构建这份记录的），
      // 重写会把 `expiresAt` 顺带刷新一次 —— 那等于"每次继续都偷偷延长保留期"。
      if (!recovery?.persistMaterial)
        throw new Error("这次执行需要先保存本机恢复包，但未提供持久化通道；未执行写入。");
      await recovery.persistMaterial(record);
    }
    record.state = "applying";
    upsertRecord(application, record);
    for (const [position, action] of record.actions.entries()) {
      if (position < (recovery?.resume?.startActionIndex ?? 0)) continue;
      recovery?.resume?.check();
      copyCompleted=position;
      if(prepared.plan.calculatedResultEvidence?.copyTargets) {
        assertWpsTargetWorksheets(application,prepared.targetWorksheetEvidence,`wps-path:${record.workbookIdentity}`,prepared.actions.map(a=>a.sheetName),prepared.authorization.sheets.map(s=>s.name));
        assertWpsCopyTargets(application,prepared.plan,prepared.authorization.sheets.map(s=>s.index),position);
      }
      currentAudit = {
        actionIndex: action.actionIndex,
        actionType: action.type,
        calls: 0,
        mutating: 0
      };
      let sheet = getStoredSheet(application, record, action);

      // 格式动作：执行前现场采集逐格/逐行格式快照（撤销依据 + 回读基线）。
      // 同区域多个格式动作按顺序执行，后一个动作的"写前格式"是前一个执行后的状态，
      // 必须在**这里**（本动作执行前）采集，不能在开头统一采集。
      if (isFormatActionType(action.type)) {
        const formatAction = asFormatFields(action);
        let formatRange = rangeFor(sheet, action.range);
        const beforeFormat = captureWpsFormatSnapshot(formatRange, action.rowCount, action.columnCount);
        if (!beforeFormat.captured) {
          throw new Error(`区域「${action.sheetName}!${action.range}」的格式无法完整逐格采集，未执行写入。`);
        }
        action.beforeFormatSnapshot = beforeFormat;
        /*
         * 写前**格式证据**：与预览时登记的必须是同一份。
         *
         * 值动作在下面用 `current.fingerprint !== action.beforeFingerprint` 复核"确认后没被改过"；
         * 格式动作的值不会变，那种复核对格式改动**没有区分力**，所以这里改用格式指纹复核 ——
         * 少了这一步，"预览后有人改了格式"会一路走到写入。
         *
         * 基准取**合成后的**写前快照（前序同区域格式动作的声明值已叠加）：直接拿预览
         * 原始快照比，会把"同区域按序叠加"这条正常链路误报成外部修改。
         */
        const beforeFingerprint = formatEvidenceFingerprint(formatAction, beforeFormat);
        const expectedBefore = composedFormatSnapshot(record.actions, position);
        if (expectedBefore) {
          const previewFingerprint = formatEvidenceFingerprint(formatAction, expectedBefore);
          if (beforeFingerprint !== previewFingerprint) {
            throw new Error(`区域「${action.sheetName}!${action.range}」的格式在预览后发生变化，请重新预览并确认。`);
          }
        }
        if (onActionCheckpoint) {
          await onActionCheckpoint("before", {
            actionIndex: action.actionIndex,
            sheetName: action.sheetName,
            range: action.range,
            type: action.type as WpsActionCheckpoint["type"],
            beforeFingerprint,
            afterFingerprint: null
          });
        }
        onProgress?.({
          stage: "writing",
          message: `正在写入格式「${action.sheetName}!${action.range}」…`,
          actionIndex: action.actionIndex,
          actionType: action.type,
          sheetName: action.sheetName,
          range: action.range,
          actionCount: record.actions.length,
          cellCount: action.cellCount
        });
        beforeFirstMutation();
        sheet = getStoredSheet(application, record, action);
        formatRange = rangeFor(sheet, action.range);
        if (wpsReadWorkbook(application)?.ReadOnly !== false || sheet.ProtectContents !== false || formatRange.MergeCells !== false
          || formatEvidenceFingerprint(formatAction, captureWpsFormatSnapshot(formatRange, action.rowCount, action.columnCount)) !== beforeFingerprint) {
          throw new Error("检查期间目标状态或格式发生变化，未执行本动作。");
        }
        assertPriorWritesCurrent();
        attemptedActions.add(action.actionIndex);
        // Persist the before snapshot before entering a setter; it may modify a cell and then throw.
        action.appliedRows = action.rowCount;
        upsertRecord(application, record);
        interruptedHostWrite = true;
        const formatScope = beginHostWriteScope();
        try {
          applyFormatAction(formatRange, formatAction);
        } finally {
          absorbHostWrites(endHostWriteScope(formatScope));
        }
        refreshAppliedFormatEvidence();
        interruptedHostWrite = false;
        // 回读格式快照，比对目标属性是否改到、未声明属性是否保持写前值。
        const afterFormat = captureWpsFormatSnapshot(formatRange, action.rowCount, action.columnCount);
        const afterFingerprint = formatEvidenceFingerprint(formatAction, afterFormat);
        action.afterFingerprint = afterFingerprint;
        const matched = afterFormat.captured && formatActionApplied(
          formatAction,
          beforeFormat,
          afterFormat
        );
        matchByIndex.set(action.actionIndex, matched);
        if (!matched) {
          throw new Error(`区域「${action.sheetName}!${action.range}」的格式回读结果与计划不一致。`);
        }
        /*
         * 回读指纹必须**精确等于**登记时算出的目标指纹。两条判据读的是同一份声明，
         * 但一条走现场取值、一条走声明取值；任何一边的归一化漂移都会在这里暴露，
         * 而不是变成"账本里存着一个永远达不到的目标指纹"。
         */
        if (afterFingerprint !== formatExpectedFingerprint(formatAction, action.rowCount, action.columnCount)) {
          throw new Error(`区域「${action.sheetName}!${action.range}」的格式写后证据与登记的目标指纹不一致。`);
        }
        if (onActionCheckpoint) {
          await onActionCheckpoint("after", {
            actionIndex: action.actionIndex,
            sheetName: action.sheetName,
            range: action.range,
            type: action.type as WpsActionCheckpoint["type"],
            beforeFingerprint,
            afterFingerprint
          });
        }
        upsertRecord(application, record);
        if (currentAudit) {
          emitHostWrite({
            actionIndex: currentAudit.actionIndex,
            actionType: currentAudit.actionType,
            hostWriteCalls: currentAudit.calls,
            mutatingCalls: currentAudit.mutating,
            outcome: "written",
            readback: "verified"
          });
          currentAudit = null;
        }
        await yieldControl();
        continue;
      }

      const current = readMatrices(rangeFor(sheet, action.range), action.rowCount, action.columnCount);
      assertPendingFingerprint(action.sheetName,action.range,action.beforeFingerprint,current.fingerprint);
      // 动作写前检查点：把写前指纹登记到服务端账本，之后才允许动这块区域。
      if (onActionCheckpoint) {
        await onActionCheckpoint("before", {
          actionIndex: action.actionIndex,
          sheetName: action.sheetName,
          range: action.range,
          type: action.type,
          beforeFingerprint: action.beforeFingerprint,
          afterFingerprint: null
        });
      }
      beforeFirstMutation();
      sheet = getStoredSheet(application, record, action);
      const checkedRange = rangeFor(sheet, action.range);
      if (wpsReadWorkbook(application)?.ReadOnly !== false || sheet.ProtectContents !== false || checkedRange.MergeCells !== false
        || !isCompleteSourceMatrix(checkedRange.Formula, action.rowCount, action.columnCount)
        || readMatrices(checkedRange, action.rowCount, action.columnCount).fingerprint !== action.beforeFingerprint) {
        throw new Error("检查期间目标状态或内容发生变化，未执行本动作。");
      }
      assertPriorWritesCurrent();
      for (let offset = 0; offset < action.rowCount; offset += capabilities.wpsWrite.chunkRows) {
        const rows = Math.min(capabilities.wpsWrite.chunkRows, action.rowCount - offset);
        onProgress?.({
          stage: "writing",
          message: `正在写入「${action.sheetName}!${rangeAddress(action.rect, offset, rows)}」…`,
          actionIndex: action.actionIndex,
          actionType: action.type,
          sheetName: action.sheetName,
          range: action.range,
          completedRows: offset,
          totalRows: action.rowCount,
          actionCount: record.actions.length,
          cellCount: action.cellCount
        });
        recovery?.resume?.check();
        // yieldControl lets another editor change later chunks. Verify again at every setter.
        assertPendingFingerprint(action.sheetName,action.range,offset===0?action.beforeFingerprint:action.afterFingerprint,
          readMatrices(rangeFor(sheet,action.range),action.rowCount,action.columnCount).fingerprint);
        const chunk = rangeFor(sheet, rangeAddress(action.rect, offset, rows));
        const chunkValues = action.values.slice(offset, offset + rows);
        attemptedActions.add(action.actionIndex);
        action.appliedRows = offset + rows;
        upsertRecord(application, record);
        interruptedValueAction = action.actionIndex;
        const chunkScope = beginHostWriteScope();
        try {
          if (action.type === "writeFormulas") setRangeFormulas(chunk, chunkValues);
          else setRangeValues(chunk, chunkValues);
        } finally {
          absorbHostWrites(endHostWriteScope(chunkScope));
        }
        const afterChunk = readMatrices(rangeFor(sheet, action.range), action.rowCount, action.columnCount);
        action.afterFingerprint = afterChunk.fingerprint;
        interruptedValueAction = null;
        // 这一读本来就有（分块进度 + 指纹），矩阵随即丢弃；这里顺手留一份，
        // 分块中途失败时它就是最后一块真实的现场。不新增任何宿主调用。
        afterByIndex.set(action.actionIndex, {
          values: afterChunk.values,
          formulas: afterChunk.formulas,
          valuesCaptured: afterChunk.valuesCaptured
        });
        upsertRecord(application, record);
        onProgress?.({
          stage: "writing",
          message: `已写入「${action.sheetName}!${rangeAddress(action.rect, offset, rows)}」`,
          actionIndex: action.actionIndex,
          actionType: action.type,
          sheetName: action.sheetName,
          range: action.range,
          completedRows: action.appliedRows,
          totalRows: action.rowCount,
          actionCount: record.actions.length,
          cellCount: action.cellCount
        });
        await yieldControl();
      }
      onProgress?.({
        stage: "verifying",
        message: `正在回读核对「${action.sheetName}!${action.range}」…`,
        actionIndex: action.actionIndex,
        actionType: action.type,
        sheetName: action.sheetName,
        range: action.range,
        actionCount: record.actions.length,
        cellCount: action.cellCount
      });
      const after = readMatrices(rangeFor(sheet, action.range), action.rowCount, action.columnCount);
      action.afterFingerprint = after.fingerprint;
      afterByIndex.set(action.actionIndex, {
        values: after.values,
        formulas: after.formulas,
        valuesCaptured: after.valuesCaptured
      });
      const observed = action.type === "writeFormulas" ? after.formulas : after.values;
      const matched = matricesEqual(observed, action.values);
      matchByIndex.set(action.actionIndex, matched);
      if (!matched) {
        throw new Error(`区域「${action.sheetName}!${action.range}」回读结果与计划不一致。`);
      }
      // 动作写后检查点：回读一致后才提交完成回执，账本据此推进 nextActionIndex。
      if (onActionCheckpoint) {
        await onActionCheckpoint("after", {
          actionIndex: action.actionIndex,
          sheetName: action.sheetName,
          range: action.range,
          type: action.type,
          beforeFingerprint: action.beforeFingerprint,
          afterFingerprint: action.afterFingerprint
        });
      }
      upsertRecord(application, record);
      if (currentAudit) {
        emitHostWrite({
          actionIndex: currentAudit.actionIndex,
          actionType: currentAudit.actionType,
          hostWriteCalls: currentAudit.calls,
          mutatingCalls: currentAudit.mutating,
          outcome: "written",
          readback: "verified"
        });
        currentAudit = null;
      }
    }
    assertWpsTargetWorksheets(application,record.targetWorksheetEvidence,`wps-path:${record.workbookIdentity}`,
      record.actions.map(a=>a.sheetName),record.authorizedSheetNames);
    // 整份计划全部执行完后再采集格式动作的**最终**格式快照（每个格式动作按其区域）。
    // 撤销冲突检测按最终状态比 —— 同属性后续覆盖时，中间态代表不了计划产出。
    for (const action of record.actions) {
      if (!isFormatActionType(action.type) || action.appliedRows === 0) continue;
      try {
        const sheet = getStoredSheet(application, record, action);
        const finalFormat = captureWpsFormatSnapshot(rangeFor(sheet, action.range), action.rowCount, action.columnCount);
        if (finalFormat.captured) action.afterFormatSnapshot = finalFormat;
      } catch {
        // 读不到就不强求：撤销时退回"声明目标值"旧口径（见 `formatActionSafeToUndo`）。
      }
    }
    record.state = "verified";
    delete record.resume;
    upsertRecord(application, record);
    emitReviews();
    return record;
  } catch (error) {
    if (currentAudit) {
      emitHostWrite({
        actionIndex: currentAudit.actionIndex,
        actionType: currentAudit.actionType,
        hostWriteCalls: currentAudit.calls,
        mutatingCalls: currentAudit.mutating,
        outcome: currentAudit.calls > 0 ? "failed_after_write" : "failed_before_write",
        readback: "not_applicable",
        errorCode: "WPS_ACTION_FAILED"
      });
      currentAudit = null;
    }
    for (const action of record.actions) {
      // A failed pre-write check is not proof that this execution changed the sheet.
      if (!attemptedActions.has(action.actionIndex)) continue;
      try {
        const sheet = getStoredSheet(application, record, action);
        if (isFormatActionType(action.type)) {
          if (!interruptedHostWrite && action.afterFormatSnapshot) continue;
          const partialFormat = captureWpsFormatSnapshot(rangeFor(sheet, action.range), action.rowCount, action.columnCount);
          if (partialFormat.captured && action.beforeFormatSnapshot) {
            const changed = formatEvidenceFingerprint(asFormatFields(action), partialFormat) !== formatEvidenceFingerprint(asFormatFields(action), action.beforeFormatSnapshot);
            action.appliedRows = changed ? action.rowCount : 0;
            if (changed) action.afterFormatSnapshot = partialFormat;
          }
          continue;
        }
        if (action.afterFingerprint && interruptedValueAction !== action.actionIndex) continue;
        const current = readMatrices(rangeFor(sheet, action.range), action.rowCount, action.columnCount);
        if (current.fingerprint === action.beforeFingerprint) action.appliedRows = 0;
        // 只为"已经写过但没留下回读矩阵"的动作补一份现场（例如第一块写入就抛错）。
        // 没写过的动作不补：它的"修改后"就该是未采集，不能拿"跟修改前一样"糊过去。
        if (action.appliedRows > 0 && !afterByIndex.has(action.actionIndex)) {
          afterByIndex.set(action.actionIndex, {
            values: current.values,
            formulas: current.formulas,
            valuesCaptured: current.valuesCaptured
          });
        }
        if (current.fingerprint !== action.beforeFingerprint) {
          action.appliedRows = action.rowCount;
          action.afterFingerprint = current.fingerprint;
        }

      } catch {
        // Keep the durable before-snapshot even when the host can no longer be inspected.
      }
    }
    record.state = record.actions.some((action) => action.appliedRows > 0)
      ? "partial_write_recoverable"
      : "restored";
    record.error = error instanceof Error ? error.message : "WPS 写入失败。";
    upsertRecord(application, record);
    // §6.5：失败后先给实际变更对照（哪些步写了、哪些没写），再让用户决定撤销还是重做。
    emitReviews();
    throw error;
  }
}

export function latestWpsUndo(application: WpsApplication): WpsUndoRecord | null {
  const workbook = wpsReadWorkbook(application);
  const identity = String(workbook?.FullName ?? "").trim().toLowerCase();
  return readRecords(application).find((record) =>
    record.workbookIdentity === identity &&
    (record.state === "verified" || record.state === "partial_write_recoverable" || record.state === "undo_conflict")
  ) ?? null;
}

/**
 * 按 `executionId` 读**原始**记录 —— **不**过滤可撤销性。
 *
 * 判断"这次写入到底有没有发生"时不能只看 `latestWpsUndo`：它只返回当前**还能撤销**
 * 的那一条，会漏掉 `restored`（执行器已把区域放回写前）与 `ready`/`applying` 等中间态。
 * 核对写前/写后状态需要看到记录的真实 state，所以单独开这个读口。
 *
 * 读不到时返回 `null`；**调用方不得把 `null` 解读成"没写过"** ——
 * 存储被清空、键损坏、宿主拒绝读取都会得到 `null`，那时只能说"未知"。
 */
export function wpsUndoRecordFor(
  application: WpsApplication,
  executionId: string
): WpsUndoRecord | null {
  return readRecords(application).find((record) => record.executionId === executionId) ?? null;
}

/**
 * 把一份**从持久恢复包水合出来**的记录写回宿主缓存。
 *
 * 存在的唯一理由是"完整退出宿主后 `PluginStorage` 里没有记录"：既有的
 * `prepareWpsResume` / `prepareWpsCompletedReview` / `inspectWpsUndoRecord` /
 * `undoWpsExecution` 都读这份缓存，水合之后它们原样工作 —— 不另写一套"从包里读"
 * 的并行判据（两套判据必然漂移）。
 *
 * `createdAt` 必须保持**原始执行时间**；这里不刷新它，也不延长任何有效期。
 */
export function adoptWpsUndoRecord(application: WpsApplication, record: WpsUndoRecord): void {
  // 水合不是一次新执行：更新已有记录不得移到栈顶，补回缺失记录按原执行时间插入。
  const records = readRecords(application);
  const existing = records.findIndex(item => item.executionId === record.executionId);
  if (existing >= 0) {
    records[existing] = record;
  } else {
    const createdAt = Date.parse(record.createdAt);
    const older = records.findIndex(item => Date.parse(item.createdAt) < createdAt);
    records.splice(older >= 0 ? older : records.length, 0, record);
  }
  writeRecords(application, records);
}

/**
 * 一次写入尝试的**只读**核对结果。
 *
 * `conflict` 同时覆盖"被人工改过"和"只写了一部分"：两者的下一步都是"先核对、
 * 不覆盖"，`detail` 里说清是哪一种。
 */
export type WpsUndoInspection =
  | { kind: "completed" }
  | { kind: "not_started" }
  | { kind: "conflict"; detail: string; targets?: Array<{sheet:string;range:string}> }
  | { kind: "unknown"; detail: string };

/**
 * 只读核对：现场到底是"已写完"、"仍是写前"还是"两者都不是"。
 *
 * **不写任何单元格**，也不改恢复记录 —— 只读目标区域并与记录里的写前/写后指纹比。
 * `undoWpsExecution` 也会做同样的比对，但它比对通过之后就开始写回；核对阶段
 * 需要的是"先看清楚再决定"，所以单独开这个只读入口。
 *
 * 判据只认正面证据：
 * - 每个**报过写入**的动作都与 `afterFingerprint` 一致 → 已完成；
 * - 都与 `beforeFingerprint` 一致 → 确实没开始；
 * - 混合、或与两者都不一致 → 冲突（需要人工看）；
 * - 没有动作报过写入、记录缺失、读取抛错 → **未知**（不得当成"没写过"）。
 */
export function inspectWpsUndoRecord(
  application: WpsApplication,
  executionId: string
): WpsUndoInspection {
  return inspectWpsRecord(application, executionId, false);
}

/** Review accepts an already verified execution's current result, not evidence of a write event. */
export function inspectWpsConfirmedResult(application: WpsApplication, executionId: string): WpsUndoInspection {
  return inspectWpsRecord(application, executionId, true);
}

function inspectWpsRecord(application: WpsApplication, executionId: string, confirming: boolean): WpsUndoInspection {
  const record = readRecords(application).find((item) => item.executionId === executionId);
  if (!record) {
    return { kind: "unknown", detail: "找不到这次执行的恢复记录。" };
  }
  try {assertWpsTargetWorksheets(application,record.targetWorksheetEvidence,`wps-path:${record.workbookIdentity}`,
    record.actions.map(a=>a.sheetName),record.authorizedSheetNames);} catch(error) {
    return {kind:"unknown",detail:error instanceof Error?error.message:"目标身份证据无法核实。"};
  }
  const applicable = record.actions.filter((action) => action.appliedRows > 0);
  if (confirming && (record.state !== 'verified' || record.actions.length === 0 ||
      record.actions.some(action => action.appliedRows !== action.rowCount))) {
    return { kind: 'unknown', detail: '本次执行尚无全部动作完成并回读通过的记录，不能确认结果。' };
  }
  if (applicable.length === 0) {
    // 一个动作都没报过写入：执行器若明确说区域已回到写前，才敢说"未开始"。
    if (record.state === "restored") return { kind: "not_started" };
    return { kind: "unknown", detail: "执行记录里没有任何已写入的动作，无法判断现场。" };
  }
  let atAfter = 0;
  let atBefore = 0;
  for (const action of applicable) {
    const sheet = getStoredSheet(application, record, action);

    // 格式动作：核对当前格式快照是"写后"还是"写前"。
    if (isFormatActionType(action.type)) {
      let currentFormat: WpsFormatSnapshot;
      try {
        currentFormat = captureWpsFormatSnapshot(rangeFor(sheet, action.range), action.rowCount, action.columnCount);
      } catch (error) {
        return { kind: "unknown", detail: error instanceof Error ? error.message : "读取格式现场失败。" };
      }
      if (!currentFormat.captured) {
        return { kind: "unknown", detail: `区域「${action.sheetName}!${action.range}」的格式无法逐格采集。` };
      }
      const atAfterState = formatActionSafeToUndo(
        asFormatFields(action),
        action.afterFormatSnapshot,
        currentFormat
      );
      if (atAfterState) {
        atAfter += 1;
        continue;
      }
      if (sameWpsFormatSnapshot(currentFormat, action.beforeFormatSnapshot!)) {
        atBefore += 1;
        continue;
      }
      return {
        kind: "conflict",
        detail: `区域「${action.sheetName}!${action.range}」的格式与写前、写后都不一致。`
      };
    }

    /*
     * 公式动作：按**公式文本**判三态（写前 / 写后 / 判不出来）。
     *
     * 为什么不只比整块指纹：写前与写后的公式文本**可能本来就一样**（把 `=A1` 再写成 `=A1`），
     * 这时指纹相同并不能证明"写过了"。同一个指纹既可能是写前也可能是写后，按"已完成"
     * 直接放行撤销，会把一次没发生过的写入当成已发生。共享判据见
     * `@excel-bro/core/formulaWriteback`（`formulaMatrixSite` / `formulaResumeGate`）。
     */
    if (action.type === "writeFormulas") {
      let current: ReturnType<typeof readMatrices>;
      try {
        current = readMatrices(rangeFor(sheet, action.range), action.rowCount, action.columnCount, record.version);
      } catch (error) {
        return {kind: "unknown", detail: error instanceof Error ? error.message : "读取原表现场失败。"};
      }
      const site = formulaMatrixSite(
        toChangeFormulas(action.beforeFormulas),
        toChangeFormulas(action.values),
        toChangeFormulas(current.formulas)
      );
      const gate = formulaResumeGate(site);
      // Same before/after formulas are acceptable only for a verified result. Every cell
      // must still match the expected formula; indeterminate mixed with before is not enough.
      if (confirming && site.kind === 'indeterminate' && site.cells.length > 0 &&
          site.cells.every(row => row.every(cell => cell === 'written' || cell === 'indeterminate'))) {
        atAfter += 1;
        continue;
      }
      // `write` = 现场仍是写前（这个动作没落地）；`skip` = 现场已是写后（已落地，跳过不重写）。
      if (gate === "write") { atBefore += 1; continue; }
      if (gate === "skip") { atAfter += 1; continue; }
      if (site.kind === "partial")
        return {
          kind: "conflict", targets:[{sheet:action.sheetName,range:action.range}],
          detail: `区域「${action.sheetName}!${action.range}」只写了一部分公式，与写前、写后都不一致。`
        };
      if (confirming && site.kind !== "indeterminate") return {kind:"conflict", targets:[{sheet:action.sheetName,range:action.range}],detail:`区域「${action.sheetName}!${action.range}」公式已变化。`};
      return {
        kind: "unknown",
        detail: site.kind === "indeterminate"
          ? `区域「${action.sheetName}!${action.range}」写前写后的公式文本相同，仅凭现场无法判断是否写过。`
          : `区域「${action.sheetName}!${action.range}」的公式与写前、写后都不一致。`
      };
    }

    let fingerprint: string;
    try {
      const current = readMatrices(
        rangeFor(sheet, action.range),
        action.rowCount,
        action.columnCount,
        record.version
      );
      fingerprint = current.fingerprint;
    } catch (error) {
      return {
        kind: "unknown",
        detail: error instanceof Error ? error.message : "读取原表现场失败。"
      };
    }
    if (action.afterFingerprint && fingerprint === action.afterFingerprint) {
      atAfter += 1;
      continue;
    }
    if (fingerprint === action.beforeFingerprint) {
      atBefore += 1;
      continue;
    }
    return {
      kind: "conflict", targets:[{sheet:action.sheetName,range:action.range}],
      detail: `区域「${action.sheetName}!${action.range}」与写前、写后都不一致。`
    };
  }
  if (atAfter === applicable.length) return { kind: "completed" };
  if (atBefore === applicable.length) return { kind: "not_started" };
  return {
    kind: "conflict",
    detail: "一部分区域与写后一致、一部分仍是写前，属于只写了一部分的现场。"
  };
}

/**
 * 撤销**没有**把所有应恢复的目标带回执行前。
 *
 * 单独一种错误，因为它与"条件不满足、一格都没动"是两件事：这里的现场是**部分恢复**，
 * 恢复资料必须保留（续跑/重试都还要用它），界面也必须说清是哪几块没回去，
 * 不许再出现一句笼统的"已撤销并回读确认恢复成功"。
 */
export class WpsUndoResidualError extends Error {
  readonly regions: string[];
  readonly unreadable: string[];
  constructor(regions: string[], unreadable: string[]) {
    super([
      regions.length ? `撤销没有把「${regions.join("、")}」恢复到执行前` : "",
      unreadable.length ? `「${unreadable.join("、")}」无法回读核对` : ""
    ].filter(Boolean).join("；") + "；恢复资料已保留，可以重试。");
    this.name = "WpsUndoResidualError";
    this.regions = regions;
    this.unreadable = unreadable;
  }
}

export async function undoWpsExecution(  application: WpsApplication,
  executionId: string,
  onProgress?: (progress: WpsExecutionProgress) => void
): Promise<WpsUndoRecord> {
  const record = readRecords(application).find((item) => item.executionId === executionId);
  if (!record) throw new Error("找不到这次 WPS 执行的恢复点。");
  assertWpsTargetWorksheets(application,record.targetWorksheetEvidence,`wps-path:${record.workbookIdentity}`,
    record.actions.map(a=>a.sheetName),record.authorizedSheetNames);
  if (!["verified", "partial_write_recoverable", "undo_conflict"].includes(record.state)) {
    throw new Error("这个恢复点当前不可撤销。");
  }
  const workbook = wpsReadWorkbook(application);
  if (!workbook || workbook.ReadOnly !== false) throw new Error("当前 WPS 工作簿不可编辑，无法撤销。");
  for (const action of record.actions) {
    if (action.appliedRows === 0) continue;
    const sheet = getStoredSheet(application, record, action);
    if (sheet.ProtectContents !== false) throw new Error(`工作表「${action.sheetName}」已被保护，无法撤销。`);
    const target = rangeFor(sheet, action.range);
    if (target.MergeCells !== false) throw new Error(`区域「${action.sheetName}!${action.range}」的合并状态已变化，无法撤销。`);
    // 格式动作：撤销前核对当前格式快照是否仍是"执行后"状态（未被人改）。
    if (isFormatActionType(action.type)) {
      const currentFormat = captureWpsFormatSnapshot(target, action.rowCount, action.columnCount);
      if (!currentFormat.captured) {
        record.state = "undo_conflict";
        record.error = `区域「${action.sheetName}!${action.range}」的格式无法逐格采集，不能自动覆盖。`;
        upsertRecord(application, record);
        throw new Error(record.error);
      }
      const expectedAfter = formatActionSafeToUndo(
        asFormatFields(action),
        action.afterFormatSnapshot,
        currentFormat
      );
      if (!expectedAfter) {
        record.state = "undo_conflict";
        record.error = `区域「${action.sheetName}!${action.range}」的格式在执行后又被修改，不能自动覆盖。`;
        upsertRecord(application, record);
        throw new Error(record.error);
      }
      continue;
    }
    const current = readMatrices(target, action.rowCount, action.columnCount, record.version);
    if (record.version === 1 && (
      hasAmbiguousLogicalCell(action.beforeValues, action.beforeFormulas) ||
      hasAmbiguousLogicalCell(current.values, current.formulas)
    )) {
      record.state = "undo_conflict";
      record.error = `旧版恢复点无法区分区域「${action.sheetName}!${action.range}」的空字符串与空单元格，已保留恢复资料并拒绝自动覆盖。`;
      upsertRecord(application, record);
      throw new Error(record.error);
    }
    if (!action.afterFingerprint || current.fingerprint !== action.afterFingerprint) {
      record.state = "undo_conflict";
      record.error = `区域「${action.sheetName}!${action.range}」在执行后又被修改，不能自动覆盖。`;
      upsertRecord(application, record);
      throw new ReviewTargetConflictError([{sheet:action.sheetName,range:action.range}],record.error);
    }
  }
  record.state = "undoing";
  record.error = null;
  upsertRecord(application, record);
  for (const action of [...record.actions].reverse()) {
    if (action.appliedRows === 0) continue;
    onProgress?.({
      stage: "undoing",
      message: `正在恢复「${action.sheetName}!${action.range}」…`,
      actionIndex: action.actionIndex,
      actionType: action.type,
      sheetName: action.sheetName,
      range: action.range,
      actionCount: record.actions.length,
      cellCount: action.cellCount
    });
    const sheet = getStoredSheet(application, record, action);
    // 格式动作：恢复逐格/逐行格式快照，然后回读核对是否回到写前。
    if (isFormatActionType(action.type)) {
      const formatTarget = rangeFor(sheet, action.range);
      const formatFields = asFormatFields(action);
      // 属性级恢复：只恢复本次动作实际改动过的属性，保留用户对其他属性的后续修改。
      restoreWpsFormatSnapshot(formatTarget, action.beforeFormatSnapshot!, declaredFormatFields(formatFields));
      const restoredFormat = captureWpsFormatSnapshot(formatTarget, action.rowCount, action.columnCount);
      // 恢复后核对只比对「本次恢复的属性」是否回到写前值（不是整块全字段），
      // 因为用户对其他属性的修改本来就该被保留、不该拿来判定恢复失败。
      const declared = new Set<WpsFormatField>(declaredFormatFields(formatFields));
      const restoredOk = restoredFormat.captured && formatActionRestored(
        formatFields,
        action.beforeFormatSnapshot!,
        restoredFormat,
        declared
      );
      if (!restoredOk) {
        record.state = "undo_conflict";
        record.error = `区域「${action.sheetName}!${action.range}」的格式恢复后校验失败。`;
        upsertRecord(application, record);
        throw new Error(record.error);
      }
      await yieldControl();
      continue;
    }
    setRangeFormulas(rangeFor(sheet, action.range), restorationMatrix(action));
    const restored = readMatrices(rangeFor(sheet, action.range), action.rowCount, action.columnCount, record.version);
    if (restored.fingerprint !== action.beforeFingerprint) {
      record.state = "undo_conflict";
      record.error = `区域「${action.sheetName}!${action.range}」恢复后校验失败。`;
      upsertRecord(application, record);
      throw new Error(record.error);
    }
    await yieldControl();
  }
  /*
   * 收尾：把**全部**应恢复目标再读一遍，而不是只看刚刚写回去的那几格（2026-11-02 真机）。
   *
   * 真机上出现过"结果1!B2 已空、结果2!B2 仍是 8"，而这次撤销只恢复了一个动作 ——
   * 因为另一个动作在记录里是 `appliedRows === 0`，两处 `continue` 都跳过了它。
   * 逐动作回读只能证明"我做过的都对了"，证明不了"没有漏"。所以这里按
   * `wpsUndoReadbackTargets`（所有值动作，与 `appliedRows` 无关）逐块核对：
   * 任何一块没回到写前，就**不能说**撤销成功，也不能置终态、回收材料。
   *
   * 宁可报"这次没能全部恢复"并留下材料让人重试，也不替用户断言一个没被证明的"已恢复"。
   */
  const residual: string[] = [];
  const unreadable: string[] = [];
  for (const action of wpsUndoReadbackTargets(record.actions)) {
    try {
      const sheet = getStoredSheet(application, record, action);
      const current = readMatrices(
        rangeFor(sheet, action.range),
        action.rowCount,
        action.columnCount,
        record.version
      );
      if (current.fingerprint !== action.beforeFingerprint)
        residual.push(`${action.sheetName}!${action.range}`);
    } catch {
      // 读不出来 ≠ 已恢复：不猜。
      unreadable.push(`${action.sheetName}!${action.range}`);
    }
  }
  if (residual.length || unreadable.length) {
    const parts = [
      residual.length ? `「${residual.join("、")}」没有回到执行前` : "",
      unreadable.length ? `「${unreadable.join("、")}」无法回读核对` : ""
    ].filter(Boolean);
    record.state = "undo_conflict";
    record.error = `撤销未完成：${parts.join("；")}；恢复资料已保留，可以重试。`;
    upsertRecord(application, record);
    throw new WpsUndoResidualError(residual, unreadable);
  }
  record.state = "restored";
  upsertRecord(application, record);
  return record;
}
