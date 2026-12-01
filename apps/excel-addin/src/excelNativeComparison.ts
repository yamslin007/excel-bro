import {queueFormatPhase, sampleFormatPhase, formatPhaseMarker, recordFormatPhaseFailure} from './excelFormatPhaseTrace';
import { valueCopyReviewGeometry } from './excelValueCopyPlan';
import { saveReviewBefore, loadReviewBefore, deleteReviewBefore } from './utils/reviewBeforeStore';
import capabilities from "../../../config/capabilities.json";
import type { AnalysisPlan, CellValue, ExcelAction } from "./contracts";
import { assertRectangularValues, parseExplicitA1Rect, writeMatrixShapeIssue } from "./planCore";
import { assertSafeFormula } from "./formulaSafety";
import { currentOfficeWorkbookIdentity,
  DIRECT_FORMAT_LOAD_OPTIONS, directFormatFieldValue } from "./excel";
import { excelFormatActionFields } from "./excelFormatCapability";
import { nativeColumnName } from "./nativeReviewFile";
import { buildBeforeReviewWorkbook, type ReviewCopyMark } from "./manualReviewFile";
import { reviewMarkStyleForPlan } from '@excel-bro/core/reviewMarkStyle';
import { captureLocalExcelSavedFormat, prepareLocalExcelWindows, arrangeLocalExcelWindows, closeLocalExcelWindows, setLocalExcelCopyViewing, selectLocalExcelCopySheet } from "./excelWindowLayout";
import { reviewViewport } from './reviewViewport';
import {ExcelSavedFormatError, savedFormatComparisonNotice} from './excelSavedFormatFailure';
import type { ReviewCopyCloseOutcome, ReviewCopyContentVerdict } from "@excel-bro/core/reviewCopyLifecycle";
import { describeCopyDiscardSafety } from "@excel-bro/core/reviewCopyLifecycle";

type RegionAction = Extract<ExcelAction, { type: "writeValues" | "writeFormulas" | "clearRange" }>;
/** Format actions that can be represented in a before-result comparison. */
export type NativeReviewFormatAction = Extract<
  ExcelAction,
  { type: "setFill" | "setFont" | "setBorders" | "setAlignment" | "setNumberFormat" | "resizeRange" }
>;
type PlanAction = RegionAction | NativeReviewFormatAction;
const NATIVE_FORMAT_ACTION_TYPES = new Set<string>([
  "setFill",
  "setFont",
  "setBorders",
  "setAlignment",
  "setNumberFormat",
  "resizeRange"
]);
export function isNativeReviewFormatAction(action: ExcelAction): action is NativeReviewFormatAction {
  return NATIVE_FORMAT_ACTION_TYPES.has(action.type);
}
export type SheetSnapshot = {
  id: string; name: string; address: string;
  comparisonScope?: string;
  /** Focus is the changed area, independent of the complete captured canvas. */
  focusAddress?: string;
  mergedAreas?: string[];
  valueTypes?: string[][];
  capturedFormulas?: CellValue[][];
  startRow: number; startColumn: number;
  values: CellValue[][]; formulas: CellValue[][]; numberFormat: string[][];
  properties: Excel.CellProperties[][];
  formulaCells: string[];
  rowHeights: number[]; columnWidths: number[];
  /** Optional on before-images created before worksheet defaults were captured. */
  layout?: {
    normalFont?: { name: string; size: number; bold: boolean; italic: boolean };
    standardHeight: number;
    standardWidth: number;
    standardColumnPoints?: number;
    standardRows: boolean[];
    standardColumns: boolean[];
    /** Exact saved OOXML height and automatic/custom state, never inferred from screen pixels. */
    savedRows?: Array<{height:number;customHeight:boolean;hidden:boolean}>;
  };
};
/** 副本某动作范围的**执行后状态**：值/公式 + 该动作实际修改属性的逐格直接格式。 */
type ActionSnapshot = {
  values: CellValue[][];
  formulas: CellValue[][];
  /** 仅格式动作有：逐格"直接格式"在受影响属性上的取值（未直接设置 = null）。 */
  format?: Array<Array<unknown[]>>;
  rowHeights?: number[];
  columnWidths?: number[];
  numberFormat?: string[][];
};
export type ExcelNativeComparison = {
  beforeSheets?: SheetSnapshot[];
  suspended?: boolean;
  recoveryCopyPath?: string | null;
  mode?: "native" | "manual";
  windowLayout?: "arranged" | "manual" | "service_outdated";
  synchronousScrolling?: "enabled" | "different_instance" | "unavailable";
  plan: AnalysisPlan; authorization: readonly string[]; workbookIdentity: string;
  original: SheetSnapshot; originalWindowName: string;
  comparisonNotice?: string;
  exitNotice?: string;
  comparisonScope?: string;
  comparisonLayoutHelp?: string;
  closeFailure?: string;
  copyWindowName: string; copySheetName: string; copySheetId: string;
  copyEvidence: string; actionEvidence: string; changedCells: number;
  /**
   * 副本里**格式动作范围**的逐格直接格式摘要（无格式动作时为空串）。
   *
   * 与 `copyEvidence`（值/公式/数字格式）互补：`copyEvidence` 看不见"副本里的格式被改过"，
   * 而用户审阅格式动作时看的正是格式。缺失（旧会话） ⇒ 跳过这项比对。
   */
  copyFormatEvidence?: string;
};
const error = (message: string) => new Error(message);
// Copy fidelity is not write/undo safety. Only this explicit capability failure
// may degrade optional comparison; authorization and host failures still propagate.
class ComparisonUnavailableError extends Error {}
export type ExcelBeforeResult = SheetSnapshot | { sheets: SheetSnapshot[]; comparisonScope?: string } | {
  comparisonUnavailable: string; comparisonDiagnostic?: string;
  comparisonFailure?:import('./contracts').ExcelSavedReviewFormatFailure
};
export const EXCEL_BEFORE_COMPARISON_UNAVAILABLE =
  '执行前完整快照不可用，无法打开双视图。你仍可在原表审阅结果。';

export async function loadVerifiedExcelBeforeResult(identity:string, executionId:string, plan:AnalysisPlan,
  authorization:readonly string[]):Promise<ExcelBeforeResult|null> {
  if (currentOfficeWorkbookIdentity() !== identity) return null;
  // Action checkpoints support undo. Only the first-write canvas records the unchanged cells.
  const before=await loadReviewBefore<ExcelBeforeResult>('office',identity,executionId,authorization,plan.id);
  if(!before || 'comparisonUnavailable' in before || currentOfficeWorkbookIdentity()!==identity)return null;
  const snapshots='sheets' in before?before.sheets:[before];
  const expected=[...new Set(plan.actions.map(a=>a.sheet))].sort();
  if(JSON.stringify(snapshots.map(s=>s.name).sort())!==JSON.stringify(expected))return null;
  try {
    return await Excel.run(async context=>{
      const targets=snapshots.map(s=>context.workbook.worksheets.getItemOrNullObject(s.name));
      targets.forEach(t=>t.load('id,name,isNullObject')); await context.sync();
      if(currentOfficeWorkbookIdentity()!==identity || targets.some((t,i)=>t.isNullObject||t.id!==snapshots[i].id||t.name!==snapshots[i].name))return null;
      return before;
    });
  }catch{return null;}
}
const LIMITS = capabilities.excelNativeComparison;
const CONTENT_COMPARISON_SCOPE = '双视图保留执行前的单元格内容、行高、边框和对齐；填充与字色未能核实，改用默认显示。';

export function nativeComparisonPlanIssue(plan: AnalysisPlan, authorization: readonly string[]): string | null {
  if (authorization.length !== 1 || !authorization[0] || !plan.actions.length) return "原生并排审阅目前只支持单张已授权工作表。";
  if (plan.sourceFingerprintSheets?.some(name => name !== authorization[0])) return "计划来源超出当前单表授权，不能生成副本。";
  let cells = 0;
  const rectangles: { rect: NonNullable<ReturnType<typeof parseExplicitA1Rect>>; isFormat: boolean }[] = [];
  for (const action of plan.actions) {
    if (action.sheet !== authorization[0]) return "计划包含其他工作表，不能扩大授权生成副本。";
    const isFormat = isNativeReviewFormatAction(action);
    if (!isFormat && !["writeValues", "writeFormulas", "clearRange"].includes(action.type)) return "此计划含尚不支持原生副本审阅的动作；未写入原表。";
    const a = action as PlanAction;
    const rect = parseExplicitA1Rect(a.range);
    if (!rect) return "原生审阅需要明确的 A1 矩形区域。";
    if (rectangles.some(({ rect: other, isFormat: otherFormat }) =>
      !(isFormat && otherFormat) && rect.startRow <= other.endRow && rect.endRow >= other.startRow &&
      rect.startColumn <= other.endColumn && rect.endColumn >= other.startColumn)) return "计划含重叠写入区域，请先整理为互不重叠的动作。";
    rectangles.push({ rect, isFormat });
    cells += rect.rows * rect.columns;
    if (cells > LIMITS.maxCells) return "计划写入范围超过原生审阅限额。";
    if (!isFormat) {
      const region = a as RegionAction;
      if (region.type === "clearRange" && region.applyTo !== "contents") return "原生审阅只支持清空内容，不支持清除格式。";
      if (region.type === "writeValues" || region.type === "writeFormulas") {
        if (region.type === "writeFormulas" && region.formulaR1C1) return "原生审阅尚不支持 R1C1 铺满公式。";
        const matrix = region.type === "writeValues" ? region.values : region.formulas;
        if (!matrix) return "计划缺少完整写入矩阵。";
        try { assertRectangularValues(matrix); } catch { return "计划写入矩阵不是规则二维数组。"; }
        const issue = writeMatrixShapeIssue(region.range, matrix, rect);
        if (issue) return issue;
        for (const value of matrix.flat()) {
          if (region.type === "writeValues" && typeof value === "string" && /^[=+\-@]/.test(value)) return "写值计划包含可能被解释为公式的文本，请重新生成安全计划。";
          if (region.type === "writeFormulas" && typeof value === "string") {
            if (!value.startsWith("=")) return "公式计划必须提供真实公式，不混入普通文本。";
            try { assertLocalFormula(value); } catch { return "公式含外部、跨表或不安全引用，不能在隔离副本试算。"; }
          }
          if (region.type === "writeFormulas" && typeof value !== "string") return "公式矩阵只能含公式文本。";
        }
      }
    } else if (excelFormatActionFields(action).length === 0) {
      // 空格式动作（一个属性都没给）= 什么也不做。计划校验已有这条规矩，这里复述一次：
      // 副本审阅不能为一个"看起来成功、实际没改"的动作开放写回。
      return "格式动作没有指定任何要修改的属性，请重新生成计划。";
    }
  }
  return null;
}
function assertLocalFormula(formula: string): void {
  assertSafeFormula(formula, "副本公式");
  // This initial adapter has no other sheets, workbook names or table names.
  // Reject qualified/structured/indirect references instead of importing unauthorized dependencies.
  const body = formula.replace(/"(?:[^"]|"")*"/g, '""');
  if (/[!\[\]]/.test(body) || /\b(?:INDIRECT|OFFSET)\s*\(/i.test(body)) throw new ComparisonUnavailableError("副本公式需要未复制的引用，不能隔离试算。");
}
function exactAddress(range: Excel.Range): string {
  return `${nativeColumnName(range.columnIndex + 1)}${range.rowIndex + 1}:${nativeColumnName(range.columnIndex + range.columnCount)}${range.rowIndex + range.rowCount}`;
}
/**
 * **执行边界**：与"能不能用副本比对"无关的硬边界。
 *
 * 存在理由（2026-10-30 真机）：计划到达后要不要**自动执行一次**，曾经由
 * `resultReviewPlanIssue` 决定 —— 于是任何一个"副本比对做不了"的形状（多张写入
 * 目标表、跨表公式、重叠区域…）都会掉进"给用户画一个「执行到 Excel」按钮"的分支。
 * 用户的授权明明已经给了，却还要再点一下，而且那一下是**绕过审阅**的执行。
 *
 * 副本比对是**审阅的辅助**，不是执行的许可：比对做不了就如实降级成"本次没有副本
 * 可对比"，而不是把自动执行收回去。真正让计划不许执行的只有授权边界：
 * 写入目标与声明来源必须落在本次已确认的范围里（执行器与来源复核在写前还会再核一次，
 * 这里只是不把明显越界的计划送进执行）。
 */
export function planExecutionBoundaryIssue(plan: AnalysisPlan, authorization: readonly string[]): string | null {
  if (!plan.actions.length) return null;
  if (plan.actions.some(action => !authorization.includes(action.sheet))) {
    return '计划写入目标超出本次授权，未执行。';
  }
  if (plan.sourceFingerprintSheets?.some(name => !authorization.includes(name)) ||
      plan.sourceDependencySheets?.some(name => !authorization.includes(name))) {
    return '计划来源超出本次授权，未执行。';
  }
  return null;
}

/** A read-only pre-write image for optional comparison after execution. */
export function resultReviewPlanIssue(plan: AnalysisPlan, authorization: readonly string[]): string | null {
  const targets = [...new Set(plan.actions.map(action => action.sheet))];
  const boundary = planExecutionBoundaryIssue(plan, authorization);
  if (boundary) return boundary;
  if (!targets.length || targets.some(name => !name)) return '没有可对比的写入目标表。';
  try {
    const geometry = valueCopyReviewGeometry(plan, authorization);
    // BEFORE copies contain cached values; formulas are never trial-executed here.
    for (const sheet of targets) {
      const actions = geometry.actions.filter(action => action.sheet === sheet).map(action =>
        action.type === 'writeFormulas' ? {type:'clearRange' as const, sheet, range:action.range, applyTo:'contents' as const} : action);
      const issue = nativeComparisonPlanIssue({...geometry, actions, sourceFingerprintSheets:[sheet]}, [sheet]);
      if (issue) return issue;
    }
    return null;
  } catch (reason) { return reason instanceof Error ? reason.message : '复制范围无法验证，未执行。'; }
}

export function excelBeforeComparisonSheets(before: ExcelBeforeResult): string[] {
  return 'comparisonUnavailable' in before ? [] : 'sheets' in before ? before.sheets.map(sheet => sheet.name) : [before.name];
}

export async function captureExcelBeforeResult(plan: AnalysisPlan, authorization: readonly string[], allowLive = true): Promise<ExcelBeforeResult> {
  const issue = resultReviewPlanIssue(plan, authorization);
  if (issue) throw error(issue);
  const names = [...new Set(plan.actions.map(action => action.sheet))];
  if (names.length > 1) {
    const sheets: SheetSnapshot[] = [];
    for (const name of names) {
      const before = await captureExcelBeforeResult({...plan, actions:plan.actions.filter(action => action.sheet === name)}, authorization, false);
      if ('comparisonUnavailable' in before) return before;
      if ('sheets' in before) throw error('执行前快照分组错误。');
      sheets.push(before);
    }
    return {sheets, comparisonScope:sheets.find(sheet => sheet.comparisonScope)?.comparisonScope};
  }
  formatPhaseMarker('before-capture', plan.id);
  await sampleFormatPhase('capture-entry-before-used-range');
  let rects = valueCopyReviewGeometry(plan, authorization).actions.map(action => parseExplicitA1Rect('range' in action ? action.range : '')!);
  const focusAddress = `${nativeColumnName(rects[0].startColumn)}${rects[0].startRow}`;
  const identity = currentOfficeWorkbookIdentity();
  return Excel.run(async context => {
    const sheet = context.workbook.worksheets.getItem(plan.actions[0].sheet);
    const used = sheet.getUsedRangeOrNullObject();
    used.load('isNullObject,rowIndex,columnIndex,rowCount,columnCount');
    const recordUsed = queueFormatPhase(context, 'capture-used-range');
    await context.sync(); recordUsed();
    const usedAddress = used.isNullObject ? null : exactAddress(used);
    if (usedAddress) rects.push(parseExplicitA1Rect(usedAddress)!);
  const startRow = Math.min(...rects.map(r => r.startRow)), endRow = Math.max(...rects.map(r => r.endRow));
  const startColumn = Math.min(...rects.map(r => r.startColumn)), endColumn = Math.max(...rects.map(r => r.endColumn));
  const height = endRow - startRow + 1, width = endColumn - startColumn + 1;
  if (height * width > LIMITS.maxCells) return { comparisonUnavailable: '本次修改区域跨度超过双视图快照限额；请在主表审阅结果。' };
    // Capture the whole authorized target's used canvas before any write, including unchanged context.
    rects = [parseExplicitA1Rect(`${nativeColumnName(startColumn)}${startRow}:${nativeColumnName(endColumn)}${endRow}`)!];
    sheet.load('id,name,standardHeight,standardWidth'); sheet.protection.load('protected');
    const styles = context.workbook.styles;
    const normal = styles && Office.context.requirements.isSetSupported('ExcelApi','1.14')
      ? styles.getItemOrNullObject('Normal') : undefined;
    normal?.load('font/name,font/size,font/bold,font/italic');
    const readCanvas = () => rects.map(rect => {
      const range = sheet.getRange(`${nativeColumnName(rect.startColumn)}${rect.startRow}:${nativeColumnName(rect.endColumn)}${rect.endRow}`);
      range.load('values,valueTypes,formulas,numberFormat');
      const properties = range.getCellProperties({ format: DIRECT_FORMAT_LOAD_OPTIONS });
      const rows = Array.from({ length: rect.rows }, (_, i) => range.getRow(i).format);
      const columns = Array.from({ length: rect.columns }, (_, i) => range.getColumn(i).format);
      rows.forEach(row => row.load('rowHeight,useStandardHeight'));
      columns.forEach(column => column.load('columnWidth,useStandardWidth'));
      return { range, properties, rows, columns, rect };
    });
    const reads = readCanvas();
    const merges = reads[0].range.getMergedAreasOrNullObject();
    merges.load('isNullObject');
    const recordCanvas = queueFormatPhase(context, 'capture-values-direct-format-dimensions-merge-batch');
    await context.sync(); recordCanvas();
    const mergedAreas: string[] = [];
    if (!merges.isNullObject) {
      merges.areas.load('items/rowIndex,items/columnIndex,items/rowCount,items/columnCount');
      const recordMerges = queueFormatPhase(context, 'capture-merged-areas');
      await context.sync(); recordMerges();
      for (const area of merges.areas.items) mergedAreas.push(exactAddress(area));
    }
    if (sheet.protection.protected) throw error('原表已保护，不能执行。');
    const values: CellValue[][] = Array.from({ length: height }, () => Array(width).fill(''));
    const valueTypes: string[][] = Array.from({ length: height }, () => Array(width).fill('Empty'));
    const capturedFormulas: CellValue[][] = Array.from({ length: height }, () => Array(width).fill(null));
    const numberFormat: string[][] = Array.from({ length: height }, () => Array(width).fill('General'));
    const properties: Excel.CellProperties[][] = Array.from({ length: height }, () => Array.from({ length: width }, () => ({})));
    const rowHeights = Array(height).fill(15), columnWidths = Array(width).fill(8.43);
    for (const read of reads) {
      if (read.range.values.length !== read.rect.rows || read.properties.value.length !== read.rect.rows) throw error('执行前快照读取不完整。');
      for (let r = 0; r < read.rect.rows; r++) {
        if (read.range.values[r]?.length !== read.rect.columns || read.properties.value[r]?.length !== read.rect.columns) throw error('执行前快照读取不完整。');
        if (read.range.valueTypes?.[r]?.length !== read.rect.columns || read.range.formulas?.[r]?.length !== read.rect.columns)
          return {comparisonUnavailable:'执行前单元格类型证据不完整，不能准确重建空白；请在主表审阅结果。'};
        const row = read.rect.startRow - startRow + r;
        rowHeights[row] = read.rows[r].rowHeight;
        for (let c = 0; c < read.rect.columns; c++) {
          const column = read.rect.startColumn - startColumn + c;
          valueTypes[row][column] = read.range.valueTypes[r][c];
          if (!['Empty','String','Integer','Double','Boolean','Error'].includes(valueTypes[row][column]))
            return {comparisonUnavailable:'此表含当前无法准确复制的单元格数据类型；请在主表审阅结果。'};
          capturedFormulas[row][column] = read.range.formulas[r][c];
          values[row][column] = read.range.valueTypes[r][c] === 'Empty' ? null : read.range.values[r][c];
          numberFormat[row][column] = read.range.numberFormat[r][c];
          properties[row][column] = read.properties.value[r][c];
          columnWidths[column] = read.columns[c].columnWidth;
        }
      }
    }
    const font = normal && !normal.isNullObject ? normal.font : undefined;
    const standardColumn = reads[0].columns.find(column => column.useStandardWidth && column.columnWidth > 0);
    const layout: SheetSnapshot['layout'] = {
      normalFont: font?.name && font.size > 0 ? { name: font.name, size: font.size, bold: font.bold, italic: font.italic } : undefined,
      standardHeight: sheet.standardHeight, standardWidth: sheet.standardWidth,
      standardColumnPoints: standardColumn?.columnWidth,
      standardRows: reads[0].rows.map(row => row.useStandardHeight === true),
      standardColumns: reads[0].columns.map(column => column.useStandardWidth === true)
    };
    let comparisonScope: string | undefined;
    if (String(Office.context.platform) === 'PC') {
      const {id, name} = sheet;
      // The live witness only answers "filled or not" per cell, so it costs one
      // host call per cell whether the plan touches one cell or a block.
      const liveEligible = allowLive && height * width <= LIMITS.maxLivePatternCells;
      const canvasSignature = ([read]: typeof reads) => JSON.stringify([
        sheet.standardHeight, sheet.standardWidth, sheet.protection.protected,
        normal?.isNullObject ? null : normal?.font,
        read.range.values, read.range.valueTypes, read.range.formulas, read.range.numberFormat,
        read.properties.value, read.rows.map(row => [row.rowHeight, row.useStandardHeight]),
        read.columns.map(column => [column.columnWidth, column.useStandardWidth]),
      ]);
      try {
        if (!identity || currentOfficeWorkbookIdentity() !== identity) throw error('工作簿身份未核实。');
        formatPhaseMarker('native-saved-format-request');
        await sampleFormatPhase('before-native-first-format-capture');
        let originalCanvas: string | undefined;
        let saved: Awaited<ReturnType<typeof captureLocalExcelSavedFormat>> | undefined;
        try {
          saved = await captureLocalExcelSavedFormat(identity, name, startRow, startColumn, height, width);
        } catch (reason) {
          if (!(reason instanceof ExcelSavedFormatError) || reason.failure.code !== 'FORMAT_SOURCE_NOT_SAVED') throw reason;
          recordFormatPhaseFailure(reason.failure);
          originalCanvas = canvasSignature(reads);
          // The workbook on disk has nothing to say about an unsaved edit. Ask
          // the host what is on screen instead of quietly repainting the copy:
          // the fills the user just applied are still there to be read.
          if (liveEligible) {
            try {
              saved = await captureLocalExcelSavedFormat(identity, name, startRow, startColumn, height, width, true);
            } catch (liveError) {
              if (!(liveError instanceof ExcelSavedFormatError) || liveError.failure.code !== 'FORMAT_UNAVAILABLE') throw liveError;
            }
          }
        }
        formatPhaseMarker('native-saved-format-returned');
        const current = context.workbook.worksheets.getItemOrNullObject(id);
        current.load('id,name,isNullObject');
        if (originalCanvas !== undefined) {
          sheet.load('standardHeight,standardWidth'); sheet.protection.load('protected');
          normal?.load('font/name,font/size,font/bold,font/italic');
          const checkedCanvas = readCanvas();
          const checkedUsed = sheet.getUsedRangeOrNullObject();
          checkedUsed.load('isNullObject,rowIndex,columnIndex,rowCount,columnCount');
          const checkedMerges = checkedCanvas[0].range.getMergedAreasOrNullObject();
          checkedMerges.load('isNullObject');
          await context.sync();
          const checkedAreas: string[] = [];
          if (!checkedMerges.isNullObject) {
            checkedMerges.areas.load('items/rowIndex,items/columnIndex,items/rowCount,items/columnCount');
            await context.sync();
            for (const area of checkedMerges.areas.items) checkedAreas.push(exactAddress(area));
          }
          if ((checkedUsed.isNullObject ? null : exactAddress(checkedUsed)) !== usedAddress ||
              JSON.stringify(checkedAreas.sort()) !== JSON.stringify([...mergedAreas].sort()) ||
              canvasSignature(checkedCanvas) !== originalCanvas) {
            return {comparisonUnavailable:'执行前内容或工作表结构在读取期间发生变化，本次无法显示可靠的执行前副本。'};
          }
          // A custom row height is a legitimate answer, not staleness: the host
          // read is bracketed by the canvas signature above and by the server's
          // own saved-state-after re-check. Only a fill we cannot paint drops
          // the evidence — a Solid cell without a colour would export flat white.
          const unverifiedFill = saved?.fills.some((row, r) => row.some((fill, c) =>
            fill.pattern === 'Unsupported' ||
            (fill.pattern === 'Solid' && !/^#[0-9a-f]{6}$/i.test(properties[r][c].format?.fill?.color ?? ''))));
          if (unverifiedFill) saved = undefined;
        } else {
          await context.sync();
        }
        if (current.isNullObject || current.id !== id || current.name !== name || currentOfficeWorkbookIdentity() !== identity)
          throw error('执行前表身份已变化。');
        if (saved) {
          if (saved.fills.some(row => row.some(fill => fill.pattern === 'Unsupported'))) throw error('暂不支持此填充样式。');
          layout.savedRows = saved.rows;
          saved.fills.forEach((row,r) => row.forEach((fill,c) => {
            const format = properties[r][c].format ??= {};
            format.fill = {...format.fill, pattern:fill.pattern as Excel.FillPattern};
          }));
        } else {
          comparisonScope = CONTENT_COMPARISON_SCOPE;
          for (const row of properties) for (const cell of row) {
            if (!cell.format) continue;
            delete cell.format.fill;
            // 底色回默认白之后，前景色就没有对比可依了：原本白字压深底的表头会变成
            // 白底白字 —— 用户看到的是「文字消失了」，而内容其实都在。填充既然没核实，
            // 字色就一起回默认，宁可颜色不像，也不能让字看不见。
            // 行高、边框、对齐是刚从这个窗口读回来并复核过的，照旧保留：把已经核实的
            // 东西也一起抹掉，用户看到的才是「格式不统一」。
            if (cell.format.font) delete cell.format.font.color;
          }
        }
      } catch (reason) {
        formatPhaseMarker('native-saved-format-failed');
        if (reason instanceof ExcelSavedFormatError) {
          recordFormatPhaseFailure(reason.failure);
          return {...savedFormatComparisonNotice(reason.failure), comparisonFailure:reason.failure};
        }
        return {comparisonUnavailable:'本次未能核实执行前副本。请查看原表中的审阅结果。'};
      }
    }
    // No formulas are exported: cached values cannot acquire new dependencies or recalculate.
    return JSON.parse(JSON.stringify({ id: sheet.id, name: sheet.name, comparisonScope,
      address: `${nativeColumnName(startColumn)}${startRow}:${nativeColumnName(endColumn)}${endRow}`, focusAddress,
      startRow, startColumn, values, valueTypes, capturedFormulas, formulas: values, formulaCells: [], numberFormat, properties, rowHeights, columnWidths, mergedAreas, layout
    })) as SheetSnapshot;
  });
}

// Before hiding chat we need the owned, selected pair. Verify grid dimensions
// after hide in compactOfficeReviewPane, or immediately if chat must stay open.
function selectArrangedPair(session: ExcelNativeComparison, sync: ExcelNativeComparison['synchronousScrolling']) {
  const sheet = session.original;
  const keepPane = sync !== 'enabled' || !!session.comparisonNotice;
  return selectLocalExcelCopySheet(session.workbookIdentity, sheet.name, session.copySheetName,
    keepPane ? reviewViewport(sheet.focusAddress ?? sheet.address.split(':')[0]) : undefined);
}

/** 副本上要标出的「本次变更区域」：与右侧原表读同一份判据，只是把规则写进副本文件。 */
export function beforeCopyMarks(actions: readonly ExcelAction[]): ReviewCopyMark[] {
  const regions = actions.filter((action): action is typeof action & { sheet: string; range: string } =>
    'range' in action && typeof action.range === 'string' && typeof action.sheet === 'string');
  const marks: ReviewCopyMark[] = [];
  for (const [key, style] of reviewMarkStyleForPlan(regions)) {
    if (style === 'none') continue;
    const [sheet, range] = key.split('\u0000');
    marks.push({ sheet, range, style });
  }
  return marks;
}

/** Open the saved BEFORE image, never re-run the plan to manufacture a comparison. */
export async function showExcelBeforeResult(original: ExcelBeforeResult, identity: string, plan: AnalysisPlan,
  authorization: readonly string[], sheetName?: string): Promise<ExcelNativeComparison> {
  if (currentOfficeWorkbookIdentity() !== identity) throw error('原工作簿已变化，未打开对比副本。');
  if ('comparisonUnavailable' in original) throw error(original.comparisonUnavailable);
  const beforeSheets = 'sheets' in original ? original.sheets : [original];
  if (beforeSheets.some(sheet => !authorization.includes(sheet.name))) throw error('对比快照包含未授权工作表。');
  const names = excelBeforeComparisonSheets(original);
  const selected = sheetName ?? names[0];
  if (!names.includes(selected) || !authorization.includes(selected)) throw error('对比工作表不属于本次授权快照。');
  if ('sheets' in original) original = original.sheets.find(sheet => sheet.name === selected)!;
  if (original.name !== selected) throw error('对比工作表与执行前快照不一致。');
  // 标记要覆盖**所有**工作表（副本里每张表都有一份执行前镜像，切表时不再重建），
  // 所以两份都从这份完整计划算出来，绝不从下面过滤后的那份算。
  const comparisonActions = plan.actions;
  const copyMarks = beforeCopyMarks(comparisonActions);
  plan = {...plan, actions: comparisonActions.filter(action => action.sheet === selected)};

  // The native bridge identifies the original by workbook AND active worksheet.
  // A multi-sheet task may finish on another tab; compare the chosen target, not
  // whatever tab happened to be visible. Navigation never writes workbook data.
  const snapshot = original;
  await Excel.run(async context => {
    const sheet = context.workbook.worksheets.getItem(selected);
    sheet.load('id,name');
    await context.sync();
    if (currentOfficeWorkbookIdentity() !== identity || sheet.name !== selected ||
        (snapshot.id && sheet.id !== snapshot.id)) throw error('原工作表已变化，未打开对比副本。');
    sheet.activate();
    sheet.getRange(snapshot.focusAddress ?? snapshot.address.split(':')[0]).select();
    await context.sync();
  });
  if (currentOfficeWorkbookIdentity() !== identity) throw error('原工作簿已变化，未打开对比副本。');
  const copySheetName = `EB_${crypto.randomUUID().replace(/-/g, '').slice(0, 20)}`;
  // Keep the user's worksheet name visible; the bridge claims a hidden workbook-level nonce.
  const artifact = buildBeforeReviewWorkbook(beforeSheets, LIMITS.maxCells, LIMITS.maxBytes, copySheetName, selected, copyMarks);
  let ticket: Awaited<ReturnType<typeof prepareLocalExcelWindows>> | null = null;
  let comparisonLayoutHelp: string | undefined;
  const layoutFailure = (reason: unknown) => `执行前副本已打开，但未能自动并排：${reason instanceof Error ? reason.message : '本机窗口排列不可用'}。可手动排列窗口；确认变更和放弃变更仍可使用。`;
  try { ticket = await prepareLocalExcelWindows(identity, original.name, copySheetName); }
  catch (reason) { comparisonLayoutHelp = layoutFailure(reason); }
  if (currentOfficeWorkbookIdentity() !== identity) throw error('原工作簿已变化，未打开对比副本。');
  await Excel.createWorkbook(artifact.base64);
  const session: ExcelNativeComparison = { mode: 'manual', plan, authorization: [...authorization], workbookIdentity: identity,
    original, beforeSheets, originalWindowName: '', copyWindowName: '', copySheetName, copySheetId: '',
    copyEvidence: '', actionEvidence: '', changedCells: 0, windowLayout: 'manual', suspended: false,
    comparisonScope: beforeSheets.find(sheet => sheet.comparisonScope)?.comparisonScope ??
      '执行前单元格值、基础格式与合并区域的静态快照；公式采用执行前的值，不重新计算，不包含图表及条件格式等对象。', comparisonLayoutHelp };
  if (beforeSheets.some(sheet=>!sheet.valueTypes && !sheet.comparisonScope)) session.comparisonNotice =
    '旧执行前快照缺少单元格类型证据，空白语义无法完整核实；未从执行后现场补造历史。';
  if (ticket) {
    try {
      const layout = await arrangeLocalExcelWindows(ticket);
      await selectArrangedPair(session, layout.synchronousScrolling);
      session.windowLayout = 'arranged'; session.synchronousScrolling = layout.synchronousScrolling;
      if (layout.synchronousScrolling !== 'enabled') session.comparisonLayoutHelp = '两侧已定位，Excel 未确认同步滚动。';
    } catch (reason) { session.comparisonLayoutHelp = layoutFailure(reason); }
  }
  return session;
}
async function windows(context: Excel.RequestContext): Promise<Excel.Window[]> {
  const collection = context.workbook.application.windows;
  collection.load("items/name"); await context.sync(); return collection.items;
}
async function copyWindow(context: Excel.RequestContext, session: ExcelNativeComparison): Promise<Excel.Window> {
  const found = (await windows(context)).filter(window => window.name === session.copyWindowName);
  if (found.length !== 1) throw error("无法确认审阅副本窗口仍存在，不能写回原表。");
  const sheet = found[0].activeWorksheet; sheet.load("id,name"); await context.sync();
  if (sheet.id !== session.copySheetId || sheet.name !== session.copySheetName) throw error("副本身份或活动表已变化，不能写回原表。");
  return found[0];
}
async function actionEvidence(context: Excel.RequestContext, sheet: Excel.Worksheet, plan: AnalysisPlan): Promise<ActionSnapshot[]> {
  const actions = plan.actions as PlanAction[];
  const ranges = actions.map(action => sheet.getRange(action.range));
  ranges.forEach(range => range.load("values,formulas")); await context.sync();
  // 格式动作额外读**逐格直接格式**（与执行器同口径，不用显示值）：1.9 起可用，
  // 因此这条证据在批量许可永久版（≤1.17）上同样成立。
  const formatReads = actions.map((action, index) =>
    isNativeReviewFormatAction(action)
      ? ranges[index].getCellProperties({ format: DIRECT_FORMAT_LOAD_OPTIONS })
      : null
  );
  const dimensionReads = actions.map((action, index) => {
    const rect = parseExplicitA1Rect(action.range)!;
    // Review compares effective sizes, including inherited standard dimensions.
    const rows = action.type === "resizeRange" && action.rowHeight != null
      ? Array.from({ length: rect.rows }, (_, r) => ranges[index].getRow(r).format) : null;
    const columns = action.type === "resizeRange" && action.columnWidth != null
      ? Array.from({ length: rect.columns }, (_, c) => ranges[index].getColumn(c).format) : null;
    rows?.forEach(format => format.load("rowHeight"));
    columns?.forEach(format => format.load("columnWidth"));
    return { rows, columns };
  });
  actions.forEach((action, index) => {
    if (action.type === "setNumberFormat") ranges[index].load("numberFormat");
  });
  await context.sync();
  return actions.map((action, index) => {
    const snapshot: ActionSnapshot = {
      values: ranges[index].values as CellValue[][],
      formulas: ranges[index].formulas as CellValue[][]
    };
    const read = formatReads[index];
    if (read) {
      const fields = excelFormatActionFields(action);
      snapshot.format = (read.value as Excel.CellProperties[][]).map(row =>
        row.map(cell =>
          fields.map(field => directFormatFieldValue(cell?.format, field))
        )
      );
    }
    const dimensions = dimensionReads[index];
    const rect = parseExplicitA1Rect(action.range)!;
    if (dimensions.rows) {
      snapshot.rowHeights = dimensions.rows.map(row => row.rowHeight);
      if (snapshot.rowHeights.length !== rect.rows || snapshot.rowHeights.some(value => !Number.isFinite(value))) {
        throw error("无法完整回读副本行高证据，未开放写回原表。");
      }
    }
    if (dimensions.columns) {
      snapshot.columnWidths = dimensions.columns.map(column => column.columnWidth);
      if (snapshot.columnWidths.length !== rect.columns || snapshot.columnWidths.some(value => !Number.isFinite(value))) {
        throw error("无法完整回读副本列宽证据，未开放写回原表。");
      }
    }
    if (action.type === "setNumberFormat") snapshot.numberFormat = ranges[index].numberFormat;
    return snapshot;
  });
}
async function evidence(context: Excel.RequestContext, sheet: Excel.Worksheet): Promise<string> {
  const range = sheet.getUsedRangeOrNullObject(); range.load("isNullObject,rowIndex,columnIndex,rowCount,columnCount"); await context.sync();
  if (range.isNullObject || range.rowCount * range.columnCount > LIMITS.maxCells) throw error("副本范围已变化，请重新预览。");
  range.load("values,formulas,numberFormat"); await context.sync();
  return JSON.stringify({ address: exactAddress(range), values: range.values, formulas: range.formulas, numberFormat: range.numberFormat });
}

/** 逐格直接格式的摘要（副本审阅期间用于发现"被改过"，不参与写回判据）。 */
async function formatEvidenceDigest(
  context: Excel.RequestContext,
  sheet: Excel.Worksheet,
  plan: AnalysisPlan
): Promise<string> {
  const actions = (plan.actions as PlanAction[]).filter(isNativeReviewFormatAction);
  if (actions.length === 0) return "";
  const snapshots = await actionEvidence(context, sheet, { ...plan, actions });
  return JSON.stringify(snapshots.map(({ format, rowHeights, columnWidths, numberFormat }) =>
    ({ format, rowHeights, columnWidths, numberFormat })));
}
export async function suspendExcelBeforeComparison(session: ExcelNativeComparison): Promise<string | null> {
  const result = await setLocalExcelCopyViewing(session.workbookIdentity, session.original.name, session.copySheetName, false);
  session.exitNotice = 'restoration' in result && result.restoration
    ? '已返回原审阅，执行前副本已最小化。缺少原窗位置记录，保留当前窗口大小和位置。' : undefined;
  session.suspended = true;
  return null;
}
export async function saveExcelComparisonCopies(identity: string, executionId: string, copies: Array<[string, ExcelNativeComparison]>): Promise<void> {
  if (!copies.length) { await deleteReviewBefore('office-copies', identity, executionId).catch(() => undefined); return; }
  if (!await saveReviewBefore('office-copies', identity, executionId, [], copies))
    for (const [, copy] of copies) {
      const warning = '副本已保留，但本机未能持久保存窗口记录；刷新前请先完成审阅，避免遗留窗口。';
      if (!copy.comparisonNotice?.includes(warning)) copy.comparisonNotice = [copy.comparisonNotice, warning].filter(Boolean).join(' ');
    }
}
export async function loadExcelComparisonCopies(identity: string, executionId: string): Promise<Array<[string, ExcelNativeComparison]>> {
  const copies = await loadReviewBefore<Array<[string, ExcelNativeComparison]>>('office-copies', identity, executionId, []) ?? [];
  return copies.filter(([name, copy]) => copy.workbookIdentity === identity &&
    (copy.beforeSheets
      ? copy.beforeSheets.some(sheet => sheet.name === name.replace(/^__legacy__:\d+:/, '')) &&
        copy.beforeSheets.some(sheet => sheet.name === copy.original.name) &&
        copy.beforeSheets.every(sheet => copy.authorization.includes(sheet.name))
      : copy.original.name === name.replace(/^__legacy__:\d+:/, '')) && /^EB_[a-f0-9]{20}$/.test(copy.copySheetName))
    .map(([name, copy]) => [name, {...copy, suspended: true}]);
}
export async function activateExcelBeforeComparison(session: ExcelNativeComparison): Promise<void> {
  if (!session.suspended) return;
  if (currentOfficeWorkbookIdentity() !== session.workbookIdentity) throw error('原工作簿已变化，副本保留。');
  await Excel.run(async context => {
    const sheet = context.workbook.worksheets.getItem(session.original.name);
    sheet.load('id'); await context.sync();
    if (session.original.id && sheet.id !== session.original.id) throw error('原工作表已变化，副本保留。');
    sheet.activate(); await context.sync();
  });
  const result = await setLocalExcelCopyViewing(session.workbookIdentity, session.original.name, session.copySheetName, true);
  if (result.status !== 'arranged') throw error('未能重新排列副本。');
  await selectArrangedPair(session, result.synchronousScrolling);
  session.windowLayout = 'arranged';
  session.synchronousScrolling = result.synchronousScrolling;
  session.comparisonLayoutHelp = result.synchronousScrolling === 'enabled' ? undefined : '两侧已定位，Excel 未确认同步滚动。';
  session.suspended = false;
}
/** Navigate the retained workbook, without creating, suspending or arranging windows. */
export async function switchExcelBeforeComparison(session: ExcelNativeComparison, name: string): Promise<boolean> {
  if (!session.beforeSheets) return false;
  const target = session.beforeSheets.find(sheet => sheet.name === name);
  if (!target || !session.authorization.includes(name)) throw error('对比目标不属于本次授权快照。');
  if (currentOfficeWorkbookIdentity() !== session.workbookIdentity) throw error('原工作簿已变化，副本保留。');
  await Excel.run(async context => {
    const sheet = context.workbook.worksheets.getItem(name);
    sheet.load('id'); await context.sync();
    if (target.id && sheet.id !== target.id) throw error('原工作表身份已变化，未切换比对。');
    sheet.activate(); await context.sync();
  });
  await selectLocalExcelCopySheet(session.workbookIdentity, name, session.copySheetName,
    session.suspended ? undefined : reviewViewport(target.focusAddress ?? target.address.split(':')[0]));
  session.original = target;
  await activateExcelBeforeComparison(session);
  return true;
}
export async function closeCompatReviewCopy(session: ExcelNativeComparison): Promise<ReviewCopyCloseOutcome> {
  session.closeFailure = undefined;
  try {
    // Closing the owned workbook must not navigate either workbook's active tab.
    if (currentOfficeWorkbookIdentity() !== session.workbookIdentity) return 'identity_lost';
    const result = await closeLocalExcelWindows(session.workbookIdentity, session.original.name, session.copySheetName);
    session.recoveryCopyPath = result.recoveryCopyPath;
    // Only claim a close when the receipt also says the copy is gone (the bridge polled
    // for the window to disappear; a still-visible window is `close_unconfirmed`).
    if (result.status === "closed" || result.status === "already_closed") return result.copyClosed ? result.status : "failed";
    return result.status;
  } catch (reason) {
    session.closeFailure = reason instanceof Error ? reason.message : String(reason);
    // 服务过旧或不可达：没有可核实的答复，一律降级为手动关闭，绝不宣称已关闭。
    return "unsupported";
  }
}

/** Close status is separate from writeback status. Native copies retain their content guard. */
export async function closeExcelNativeComparison(session: ExcelNativeComparison): Promise<ReviewCopyCloseOutcome> {
  if (session.mode === "manual") {
    return closeCompatReviewCopy(session);
  }
  /*
   * 第三项判断：**关掉之前**必须先证明"副本里没有额外的人工修改"。
   *
   * 副本身份可信（copyWindowName/copySheetId/copySheetName）与"没被另存"都成立时，
   * 用户仍然可以在并排审阅期间往副本里敲字 —— `Window.close()` 不会替我们判断这件事，
   * 所以不能拿前两项顶替。用独立一轮读取：**读不到 ⇒ `unknown`**，绝不当作"没改过"。
   * 只有逐格读回与本次写入后的证据完全一致，才允许继续关闭。
   */
  const content: ReviewCopyContentVerdict | null = await Excel.run(async (context): Promise<ReviewCopyContentVerdict | null> => {
    if (!(await windows(context)).some(window => window.name === session.copyWindowName)) return null;
    try {
      const copy = await copyWindow(context, session);
      const unchanged = (await evidence(context, copy.activeWorksheet) === session.copyEvidence) &&
        (!session.copyFormatEvidence ||
          (await formatEvidenceDigest(context, copy.activeWorksheet, session.plan)) === session.copyFormatEvidence);
      return unchanged ? "unchanged" : "changed";
    } catch { return "unknown"; }
  });
  if (content === null) return "already_closed";
  const blocked = describeCopyDiscardSafety(content);
  if (blocked) return blocked;
  return Excel.run(async context => {
    const copy = await copyWindow(context, session);
    const result = copy.close(); await context.sync();
    /*
     * `Window.close()` 返回 false 是**歧义**信号（被取消 / 被推迟 / 被拒），
     * 而且我们**没有**对话框证据 —— 所以只说"关闭尚未确认"，不推断宿主在问是否保存。
     */
    return result.value ? "closed" : "close_unconfirmed";
  });
}
