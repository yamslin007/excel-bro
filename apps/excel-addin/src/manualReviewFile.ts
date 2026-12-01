import type { SheetSnapshot } from "./excelNativeComparison";
import { nativeColumnName, nativeReviewWorkbookPackage, nativeReviewXml as xml } from "./nativeReviewFile";
import { parseExplicitA1Rect } from "./planCore";
import { reviewViewport } from './reviewViewport';
import { REVIEW_MARK_COLORS, type ReviewMarkStyle } from '@excel-bro/core/reviewMarkStyle';

const NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const color = (value?: string) => value && /^#[0-9a-f]{6}$/i.test(value) ? `FF${value.slice(1).toUpperCase()}` : undefined;
/**
 * 副本上的「本次变更区域」标记。
 *
 * 右侧原表由 `resultReviewMarkers` 用条件格式标出变更区，可左侧「修改前」什么都没有 ——
 * 双视图里只能从右边看出改了哪里，对照时反而不方便。副本是一个**一次性文件**，
 * 标记直接写进它的 sheet XML（同样是条件格式，不是单元格填充），随文件一起消失。
 *
 * `style` 与右侧读同一份判据（`reviewMarkStyleForPlan`），不许在这里另做判断。
 */
export type ReviewCopyMark = { sheet: string; range: string; style: Exclude<ReviewMarkStyle, 'none'> };

function attribute(name: string, value: string | number | boolean | undefined): string {
  return value == null ? "" : ` ${name}="${xml(String(typeof value === 'boolean' ? Number(value) : value))}"`;
}

type ReviewLayout = NonNullable<SheetSnapshot['layout']>;
type CellBorders = NonNullable<Excel.CellPropertiesFormat['borders']>;

function borderStyle(border: CellBorders['bottom']): string | undefined {
  switch (border?.style) {
    case 'Continuous': return {Hairline:'hair',Thin:'thin',Medium:'medium',Thick:'thick'}[border.weight ?? 'Thin'];
    case 'Dash': return border.weight === 'Medium' ? 'mediumDashed' : 'dashed';
    case 'DashDot': return border.weight === 'Medium' ? 'mediumDashDot' : 'dashDot';
    case 'DashDotDot': return border.weight === 'Medium' ? 'mediumDashDotDot' : 'dashDotDot';
    case 'Dot': return 'dotted';
    case 'Double': return 'double';
    case 'SlantDashDot': return 'slantDashDot';
  }
}

function maximumDigitPixels(layout: ReviewLayout | undefined) {
  const font = layout?.normalFont;
  if (!layout || !font) return 7; // Legacy package uses Calibri 11 as Normal.
  if (layout.standardColumnPoints && layout.standardWidth >= 1) {
    const pixels = Math.round(layout.standardColumnPoints * 96 / 72);
    const digit = Math.round((pixels - 5) / layout.standardWidth);
    if (digit > 0) return digit;
  }
  // A sheet can have only custom-width columns. Measure the Normal style in
  // CSS pixels (96 dpi), independent of task pane scale and workbook zoom.
  const canvas = typeof document !== 'undefined' ? document.createElement('canvas').getContext('2d') : null;
  if (!canvas) return 7;
  canvas.font = `${font.italic ? 'italic ' : ''}${font.bold ? 'bold ' : ''}${font.size}pt ${JSON.stringify(font.name)}`;
  return Math.max(1, ...Array.from('0123456789', digit => Math.round(canvas.measureText(digit).width)));
}

function columnFileWidth(points: number, digitPixels: number) {
  // Range width already includes the padding. OOXML stores the padded width in 1/256 characters.
  return Math.min(255, Math.floor(Math.round(points * 96 / 72) * 256 / digitPixels) / 256);
}

function styleTable(normalFont?: ReviewLayout['normalFont']) {
  const normal = normalFont ?? {name:'Calibri', size:11, bold:false, italic:false};
  const fonts = [`<font><sz val="${normal.size}"/><name val="${xml(normal.name)}"/>${normal.bold ? '<b/>' : ''}${normal.italic ? '<i/>' : ''}</font>`];
  const fills = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>'];
  const borders = ['<border><left/><right/><top/><bottom/><diagonal/></border>'];
  const formats: string[] = [], xfs = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'];
  const add = (items: string[], entry: string) => { const old = items.indexOf(entry); if (old >= 0) return old; items.push(entry); return items.length - 1; };
  function index(properties: Excel.CellProperties | undefined, numberFormat: string,
    above?: CellBorders['bottom'], left?: CellBorders['right']): number {
    const f = properties?.format ?? {}, font = f.font ?? {};
    const underline = ({Single:'single',Double:'double',SingleAccountant:'singleAccounting',DoubleAccountant:'doubleAccounting'} as Record<string,string>)[font.underline ?? 'None'];
    const size = Number.isFinite(font.size) && font.size! > 0 ? font.size : normal.size;
    const fontId = add(fonts, `<font><sz val="${size}"/><name val="${xml(font.name ?? normal.name)}"/>${(font.bold ?? normal.bold) ? '<b/>' : ''}${(font.italic ?? normal.italic) ? '<i/>' : ''}${color(font.color) ? `<color rgb="${color(font.color)}"/>` : ''}${underline ? `<u val="${underline}"/>` : ''}</font>`);
    // A white color alone is not proof of solid white (Excel can return white for None).
    // Retain legacy non-white snapshots; Windows captures require a saved pattern witness.
    const capturedColor = color(f.fill?.color);
    const rgb = f.fill?.pattern === 'Solid' ||
      (f.fill?.pattern == null && capturedColor !== 'FFFFFFFF') ? capturedColor : undefined;
    const fillId = rgb ? add(fills, `<fill><patternFill patternType="solid"><fgColor rgb="${rgb}"/><bgColor indexed="64"/></patternFill></fill>`) : 0;
    const borderXml = (['left','right','top','bottom'] as const).map(side => {
      const edge = f.borders?.[side];
      const style = borderStyle(edge), rgb = color(edge?.color);
      // Excel can report the same visible boundary on both adjoining cells.
      const opposite = side === 'top' ? above : side === 'left' ? left : undefined;
      if (!style || (style === borderStyle(opposite) && rgb === color(opposite?.color)
        && (edge?.tintAndShade ?? 0) === (opposite?.tintAndShade ?? 0))) return `<${side}/>`;
      return `<${side} style="${style}">${rgb ? `<color rgb="${rgb}"/>` : ''}</${side}>`;
    }).join('');
    const borderId = add(borders, `<border>${borderXml}<diagonal/></border>`);
    const numFmtId = !numberFormat || numberFormat === 'General' ? 0 : 164 + add(formats, numberFormat);
    const horizontal = ({ General:'general', Left:'left', Center:'center', Right:'right', Fill:'fill', Justify:'justify', CenterAcrossSelection:'centerContinuous', Distributed:'distributed' } as Record<string,string>)[f.horizontalAlignment ?? 'General'];
    const vertical = ({ Top:'top', Center:'center', Bottom:'bottom', Justify:'justify', Distributed:'distributed' } as Record<string,string>)[f.verticalAlignment ?? 'Bottom'];
    const rotation = f.textOrientation === undefined ? undefined : f.textOrientation < 0 ? 90 - f.textOrientation : f.textOrientation;
    const alignment = `<alignment${attribute('horizontal',horizontal)}${attribute('vertical',vertical)}${attribute('wrapText',f.wrapText)}${attribute('indent',f.indentLevel)}${attribute('shrinkToFit',f.shrinkToFit)}${attribute('textRotation',rotation)}/>`;
    return add(xfs, `<xf numFmtId="${numFmtId}" fontId="${fontId}" fillId="${fillId}" borderId="${borderId}" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyNumberFormat="1">${alignment}</xf>`);
  }
  const dxfs: string[] = [];
  /**
   * 审阅标记的 `dxf`（条件格式格式块）。只放这次样式真正用到的部分：
   * `setFill` 区域不许再叠底色（否则盖掉业务填充），只画边框；反之只画底色。
   *
   * 配色非法时返回 -1，调用方跳过该标记 —— 一个只影响观感的配色错误不该
   * 让整个双视图打不开，但也绝不写出一份 Excel 认不了的包。
   */
  function dxf(style: Exclude<ReviewMarkStyle, 'none'>): number {
    const fillRgb = color(REVIEW_MARK_COLORS.fill), borderRgb = color(REVIEW_MARK_COLORS.border);
    if (!fillRgb || !borderRgb) return -1;
    const fill = style === 'border-only' ? ''
      : `<fill><patternFill><bgColor rgb="${fillRgb}"/></patternFill></fill>`;
    const border = style === 'fill-only' ? ''
      : `<border>${(['left','right','top','bottom'] as const).map(side =>
        `<${side} style="thin"><color rgb="${borderRgb}"/></${side}>`).join('')}<diagonal/></border>`;
    return add(dxfs, `<dxf>${fill}${border}</dxf>`);
  }
  return { index, dxf, xml: () => `<styleSheet xmlns="${NS}"><numFmts count="${formats.length}">${formats.map((f,i) => `<numFmt numFmtId="${164+i}" formatCode="${xml(f)}"/>`).join('')}</numFmts><fonts count="${fonts.length}">${fonts.join('')}</fonts><fills count="${fills.length}">${fills.join('')}</fills><borders count="${borders.length}">${borders.join('')}</borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="${xfs.length}">${xfs.join('')}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>${dxfs.length ? `<dxfs count="${dxfs.length}">${dxfs.join('')}</dxfs>` : ''}</styleSheet>` };
}

/** One immutable before-workbook for the whole execution; all formulas use captured values. */
export function buildBeforeReviewWorkbook(sources: SheetSnapshot[], maxCells: number, maxBytes: number,
  reviewCopyId: string, selected: string, marks: readonly ReviewCopyMark[] = []) {
  if (sources.reduce((sum, s) => sum + s.values.reduce((n, row) => n + row.length, 0), 0) > maxCells)
    throw new Error('执行前比对工作簿超过本机范围限额。');
  const styles = styleTable(sources.find(source => source.layout?.normalFont)?.layout?.normalFont);
  const sheets = sources.map(source => ({name: source.name,
    xml: beforeReviewSheetXml(source, maxCells, styles, marks.filter(mark => mark.sheet === source.name))}));
  const activeTab = sources.findIndex(s => s.name === selected);
  if (activeTab < 0) throw new Error('对比目标不在执行前快照内。');
  return {base64: nativeReviewWorkbookPackage(sheets, maxBytes, styles.xml(), reviewCopyId, activeTab)};
}
export function beforeReviewSheetXml(source: SheetSnapshot, maxCells: number,
  styles: ReturnType<typeof styleTable>, marks: readonly ReviewCopyMark[] = []): string {
  const { startRow: firstRow, endRow: lastRow, startColumn: firstColumn, endColumn: lastColumn } =
    parseExplicitA1Rect(source.address)!;
  if ((lastRow-firstRow+1)*(lastColumn-firstColumn+1) > maxCells) throw new Error('审阅副本超过本机范围限额。');
  const standardRows = source.layout?.standardRows ?? [];
  const savedRows = source.layout?.savedRows ?? [];
  const standardColumns = source.layout?.standardColumns ?? [];
  // Merged ranges have their own edge ownership. Keep the host's captured
  // borders on and around them instead of folding them across a merge.
  const merged = (source.mergedAreas ?? []).filter(area => parseExplicitA1Rect(area));
  const mergedCells = new Set<number>();
  const stride = lastColumn - firstColumn + 1;
  for (const address of merged) {
    const rect = parseExplicitA1Rect(address)!;
    for (let row = Math.max(firstRow,rect.startRow); row <= Math.min(lastRow,rect.endRow); row++)
      for (let column = Math.max(firstColumn,rect.startColumn); column <= Math.min(lastColumn,rect.endColumn); column++)
        mergedCells.add((row-firstRow)*stride + column-firstColumn);
  }
  let rows = '';
  for (let row=firstRow; row<=lastRow; row++) {
    let cells = '';
    for (let column=firstColumn; column<=lastColumn; column++) {
      const address = `${nativeColumnName(column)}${row}`, r = row-source.startRow, c = column-source.startColumn;
      const value = source.values[r]?.[c] ?? null;
      const properties = source.properties[r]?.[c];
      const numberFormat = source.numberFormat[r]?.[c] ?? 'General';
      const position = (row-firstRow)*stride + column-firstColumn;
      const foldEdges = !mergedCells.has(position);
      const above = foldEdges && !mergedCells.has(position-stride) && source.rowHeights[r-1] > 0 ? source.properties[r-1]?.[c]?.format?.borders?.bottom : undefined;
      const left = foldEdges && !mergedCells.has(position-1) && source.columnWidths[c-1] > 0 ? source.properties[r]?.[c-1]?.format?.borders?.right : undefined;
      const style = styles.index(properties, numberFormat, above, left);
      const head = `<c r="${address}" s="${style}"`;
      if (value === null) cells += `${head}/>`;
      else if (source.valueTypes?.[r]?.[c] === 'Error') cells += `${head} t="e"><v>${xml(String(value))}</v></c>`;
      else if (typeof value === 'number') {
        if (!Number.isFinite(value)) throw new Error('副本包含非有限数值。');
        cells += `${head}><v>${value}</v></c>`;
      } else if (typeof value === 'boolean') cells += `${head} t="b"><v>${Number(value)}</v></c>`;
      else cells += `${head} t="inlineStr"><is><t xml:space="preserve">${xml(value)}</t></is></c>`;
    }
    const height = source.rowHeights[row-source.startRow];
    // For a standard row let Excel lay it out using the captured fonts. Its
    // measured screen height can be rounded differently from its saved height.
    const inherited = standardRows[row-source.startRow] && height > 0;
    const saved = savedRows[row-source.startRow];
    const rowSize = saved ? attribute('ht', saved.height) + attribute('customHeight', saved.customHeight ? true : undefined) + attribute('hidden', saved.hidden ? true : undefined) : Number.isFinite(height) && height >= 0 && !inherited
      ? attribute('ht', height) + attribute('customHeight', true) + attribute('hidden', height === 0 ? true : undefined) : '';
    rows += `<row r="${row}"${rowSize}>${cells}</row>`;
  }
  const digitPixels = maximumDigitPixels(source.layout);
  const defaultPoints = source.layout?.standardColumnPoints;
  const defaultWidth = defaultPoints && defaultPoints > 0 ? columnFileWidth(defaultPoints, digitPixels) : undefined;
  const columns = source.columnWidths.map((width,c) => {
    if (!Number.isFinite(width) || width < 0 || (standardColumns[c] && width === defaultPoints)) return '';
    return `<col min="${source.startColumn+c}" max="${source.startColumn+c}" width="${columnFileWidth(width,digitPixels)}" customWidth="1"${width===0?' hidden="1"':''}/>`;
  }).join('');
  const topLeft = `${nativeColumnName(firstColumn)}${firstRow}`;
  const focus = source.focusAddress && parseExplicitA1Rect(source.focusAddress) ? source.focusAddress : topLeft;
  const viewport = reviewViewport(focus);
  const viewOrigin = `${nativeColumnName(viewport.leftColumn)}${viewport.topRow}`;
  const merges = merged.length ? `<mergeCells count="${merged.length}">${merged.map(area => `<mergeCell ref="${xml(area)}"/>`).join('')}</mergeCells>` : '';
  const defaultHeight = source.layout?.standardHeight;
  const dimensions = `<sheetFormatPr defaultRowHeight="${defaultHeight && defaultHeight > 0 ? defaultHeight : 15}"${attribute('defaultColWidth', defaultWidth)}/>`;
  /*
   * 变更区域标记：与右侧原表同一种「条件格式 + 独立 dxf」，覆盖在副本上，
   * 不改任何单元格的 `s`（所以副本记录的执行前格式证据不受影响）。
   *
   * 区域读不懂（不是明确 A1）就跳过：宁可这块不标，也不能写出一份
   * Excel 打不开的副本 —— 打不开的副本会让人以为"执行前根本没数据"。
   */
  let priority = 0;
  const formatting = marks.map(mark => {
    if (!parseExplicitA1Rect(mark.range)) return '';
    const id = styles.dxf(mark.style);
    if (id < 0) return '';
    priority += 1;
    return `<conditionalFormatting sqref="${xml(mark.range)}"><cfRule type="expression" dxfId="${id}" priority="${priority}"><formula>TRUE</formula></cfRule></conditionalFormatting>`;
  }).join('');
  return `<worksheet xmlns="${NS}"><dimension ref="${topLeft}:${nativeColumnName(lastColumn)}${lastRow}"/><sheetViews><sheetView workbookViewId="0" topLeftCell="${viewOrigin}"><selection activeCell="${focus}" sqref="${focus}"/></sheetView></sheetViews>${dimensions}${columns ? `<cols>${columns}</cols>` : ''}<sheetData>${rows}</sheetData>${merges}${formatting}</worksheet>`;
}
