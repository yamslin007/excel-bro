import {readWpsWholeSheetInput} from "./wpsWholeSheetInput";
import {sameJsonEvidence} from "@excel-bro/core/jsonEvidence";
import { calculatedEvidenceIssue, calculatedEvidenceShape, calculatedInputFingerprint, CalculatedSourceChanged } from "@excel-bro/core/calculatedResultEvidence";
import { normalizeCellValue } from "@excel-bro/core/pythonPrepare";
import type { AnalysisPlan } from "../../excel-addin/src/contracts";
import { parseExplicitA1Rect } from "../../excel-addin/src/planCore";
import type { WpsApplication } from "./wpsHost";
import { authorizeWpsSheets, assertWpsAuthorization, normalizeWpsMatrix, normalizeWpsStringMatrix } from "./wpsWorkbookReader";
import capabilities from "../../../config/capabilities.json";
import {isCompleteSourceMatrix} from "./wpsComputedPlan";

/** Same normalization as prepare_python_data, on exactly its explicit input rectangles. No setter. */
export function assertWpsCalculatedSources(application: WpsApplication, plan: AnalysisPlan, indexes: readonly number[], sourceOnly = false): void {
  const auth = authorizeWpsSheets(application, indexes);
  const names = auth.sheets.map(s => s.name);
  const issue = sourceOnly
    ? (!calculatedEvidenceShape(plan.calculatedResultEvidence) || plan.calculatedResultEvidence.sources.some(s=>!names.includes(s.sheetName)) ? "计算来源材料无效或授权已改变。" : null)
    : calculatedEvidenceIssue(plan, names);
  if (issue) throw new Error(issue);
  let count = 0;
  for (const source of plan.calculatedResultEvidence!.sources) {
    const rect = parseExplicitA1Rect(source.range);
    if (!rect) throw new Error("计算来源区域无效，不能继续旧任务。");
    const rows = rect.endRow - rect.startRow + 1, columns = rect.endColumn - rect.startColumn + 1;
    count += rows * columns;
    if (count > capabilities.taskRecovery.wpsResumeMaxSourceCells) throw new Error("计算来源超过恢复核对限额，不能继续旧任务。");
    if(source.readEvidence) {
      const current=readWpsWholeSheetInput(application,indexes,source.sheetName,source.readEvidence.kind==="fixed-range"?source.range:undefined);
      if(!sameJsonEvidence(current.readEvidence,source.readEvidence)||calculatedInputFingerprint(current.values)!==source.valueFingerprint) throw new CalculatedSourceChanged();
      continue;
    }
    const selected = auth.sheets.find(s => s.name === source.sheetName)!;
    const range = assertWpsAuthorization(application, auth, selected).Range?.(source.range);
    if (!range || range.MergeCells !== false || !isCompleteSourceMatrix(range.Value2,rows,columns)) throw new Error("计算来源无法完整读取，不能继续旧任务。");
    const values = normalizeWpsMatrix(range.Value2, rows, columns);
    const texts = normalizeWpsStringMatrix(range.Text, rows, columns);
    const formats = normalizeWpsStringMatrix(range.NumberFormat, rows, columns, "General");
    const normalized = values.map((row, r) => row.map((value, c) => normalizeCellValue(value, texts[r][c], formats[r][c])));
    if (calculatedInputFingerprint(normalized) !== source.valueFingerprint) throw new CalculatedSourceChanged();
  }
}


/** Includes skipped original targets. Reads formulas so equal-valued edits cannot hide a formula. */
export function assertWpsCopyTargets(application:WpsApplication,plan:AnalysisPlan,indexes:readonly number[],completed:number):void {
 const auth=authorizeWpsSheets(application,indexes);
 for(const target of plan.calculatedResultEvidence?.copyTargets ?? []) {
  const selected=auth.sheets.find(s=>s.name===target.sheetName);
  if(!selected)throw new Error("原目标不在当前授权中。");
  const sheet=assertWpsAuthorization(application,auth,selected), range=sheet.Range?.(target.range);
  if(!range)throw new Error("原目标无法读取。");
  const values=normalizeWpsMatrix(range.Formula,1,1);
  const index=plan.actions.findIndex(a=>a.sheet===target.sheetName && "range" in a && a.range===target.range);
  const a=plan.actions[index];
  const expected=index>=0&&index<completed&&a.type==="writeValues"?calculatedInputFingerprint(a.values):target.valueFingerprint;
  if(calculatedInputFingerprint(values)!==expected)throw new Error(`原目标「${target.sheetName}!${target.range}」已改变，未继续写入。`);
 }
}
