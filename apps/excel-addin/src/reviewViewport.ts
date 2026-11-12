import capabilities from '../../../config/capabilities.json';
import { parseExplicitA1Rect } from './planCore';
import type { ExcelReviewViewport } from './contracts';

/** Selection and scroll origin have different jobs. Keep nearby context, not the whole used canvas. */
export function reviewViewport(focusAddress: string): ExcelReviewViewport {
  const focus = parseExplicitA1Rect(focusAddress);
  if (!focus || focus.rows !== 1 || focus.columns !== 1) throw new Error('对比定位需要单个明确单元格。');
  return {focusRow:focus.startRow, focusColumn:focus.startColumn,
    topRow:Math.max(1, focus.startRow-capabilities.excelNativeComparison.contextRows),
    leftColumn:Math.max(1, focus.startColumn-capabilities.excelNativeComparison.contextColumns)};
}
