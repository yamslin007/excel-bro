import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import type { AnalysisPlan, CellValue } from "./contracts";
import { beforeCopyMarks, captureExcelBeforeResult, showExcelBeforeResult, switchExcelBeforeComparison, closeCompatReviewCopy, closeExcelNativeComparison, nativeComparisonPlanIssue, type ExcelNativeComparison } from "./excelNativeComparison";
import { nativeColumnName } from "./nativeReviewFile";
import { parseExplicitA1Rect } from "./planCore";
import { readSeedEntries as unzipSeed } from "./nativeReviewTestHelpers";
import { currentOfficeWorkbookIdentity } from "./excel";
import {ExcelSavedFormatError} from './excelSavedFormatFailure';
import {ExcelReviewLayoutError} from './excelReviewLayoutFailure';
import {compactOfficeReviewPane} from './compactReviewPane';

const layout = vi.hoisted(() => ({saved:vi.fn(), prepare: vi.fn(), arrange: vi.fn(), close: vi.fn(), select: vi.fn(), viewing: vi.fn()}));
vi.mock('./excelWindowLayout', () => ({captureLocalExcelSavedFormat:layout.saved, prepareLocalExcelWindows: layout.prepare, arrangeLocalExcelWindows: layout.arrange, closeLocalExcelWindows: layout.close,
  localWindowsPath: () => 'e:/original.xlsx', selectLocalExcelCopySheet: layout.select, setLocalExcelCopyViewing: layout.viewing}));
beforeEach(() => { layout.prepare.mockReset().mockRejectedValue(new Error('unavailable')); layout.arrange.mockReset().mockResolvedValue({status:'arranged',layoutVersion:3,copySide:'left',originalSide:'right',synchronousScrolling:'enabled'});
  layout.close.mockReset().mockResolvedValue({status:'closed', layoutVersion:4, copyClosed:true, recoveryCopyPath:'E:/recovery/review-copy.xlsx'}); });

const plan = (actions: AnalysisPlan["actions"] = [{ type: "writeValues", sheet: "Ledger", range: "C2:C3", values: [["LOCAL_PRIVATE_SENTINEL"], ["done"]] }]): AnalysisPlan => ({ id: "p", title: "Update", summary: "Update", assumptions: [], warnings: [], actions });


const load = () => undefined;
function host() {
  const writes: string[] = [], colors: string[] = [], windows: any[] = [];
  function sheet(name: string, id: string, initial: CellValue[][]) {
    const cells = new Map<string, { value: CellValue; formula: CellValue; format: string; props: any }>();
    const put = (r: number, c: number, value: CellValue, formula: CellValue = value) => cells.set(`${r},${c}`, { value, formula, format: "General", props: {} });
    initial.forEach((row, r) => row.forEach((value, c) => put(r + 1, c + 1, value)));
    const s: any = { name, id, load, standardHeight:16, standardWidth:8.43, protection: { protected: false, load }, calculate: vi.fn(),
      tables: { getCount: () => ({ value: 0 }) }, charts: { getCount: () => ({ value: 0 }) },
      shapes: { getCount: () => ({ value: 0 }) }, pivotTables: { getCount: () => ({ value: 0 }) }, names: { getCount: () => ({ value: 0 }) } };
    const cell = (r: number, c: number) => cells.get(`${r},${c}`) ?? { value: "", formula: "", format: "General", props: {} };
    function range(address: string): any {
      const rect = parseExplicitA1Rect(address)!;
      const matrix = (field: "value" | "formula" | "format" | "props") => Array.from({ length: rect.rows }, (_, r) => Array.from({ length: rect.columns }, (_, c) => cell(rect.startRow + r, rect.startColumn + c)[field]));
      const write = (values: CellValue[][], formulas: boolean) => {
        writes.push(`${id}:${address}`);
        values.forEach((row, r) => row.forEach((value, c) => {
          const cr = rect.startRow + r, cc = rect.startColumn + c;
          const calculated = formulas && typeof value === "string" && /^=B\d+\+1$/.test(value) ? Number(cell(cr, 2).value) + 1 : value;
          put(cr, cc, calculated, value);
        }));
      };
      const rangeFormat = { load, rowHeight: 16, columnWidth: rect.startColumn === 1 ? 54 : 60,
        useStandardHeight:true, useStandardWidth:rect.startColumn === 1, horizontalAlignment: "General", verticalAlignment: "Bottom", wrapText: false, indentLevel: 0,
        font: { load, bold: false, color: "#000000", name: "Arial", size: 11, italic: false, underline: "None" },
        borders: { getItem: () => ({ load, style: "None", color: "#000000", weight: "Thin" }) },
        fill: { get color() { return "#FFFFFF"; }, set color(value: string) { colors.push(`${id}:${address}:${value}`); } } };
      return { load, isNullObject: false, rowIndex: rect.startRow - 1, columnIndex: rect.startColumn - 1, rowCount: rect.rows, columnCount: rect.columns,
        get values() { return matrix("value"); }, set values(value) { write(value, false); },
        get valueTypes() { return Array.from({length:rect.rows},(_,r)=>Array.from({length:rect.columns},(_,c)=>{
          const value=cells.get(`${rect.startRow+r},${rect.startColumn+c}`)?.value;
          return value==null?'Empty':typeof value==='number'?'Double':typeof value==='boolean'?'Boolean':'String';
        })); },
        get formulas() { return matrix("formula"); }, set formulas(value) { write(value, true); },
        get numberFormat() { return matrix("format"); }, set numberFormat(value) { value.forEach((row: string[], r: number) => row.forEach((v, c) => { const old = cell(rect.startRow + r, rect.startColumn + c); cells.set(`${rect.startRow + r},${rect.startColumn + c}`, { ...old, format: v }); })); },
        /*
         * 下面两个访问器（DisplayText 与按行列取区域）是为了让**产品自己的来源指纹
         * 读取器**（`captureWorkbookSourceFingerprint`）能在这个替身宿主上真读到东西：
         * 计划上的锚点必须是真读出来的，不是测试自己凑的一个字符串。
         */
        get text() { return matrix("value").map(row => row.map(value => String(value ?? ""))); },
        format: rangeFormat,
        clear() { write(Array.from({ length: rect.rows }, () => Array(rect.columns).fill("")), false); },
        conditionalFormats: { getCount: () => ({ value: 0 }) },
        getMergedAreasOrNullObject: () => ({ isNullObject: true, load }),
        getSpecialCellsOrNullObject(type: string) {
          const items = type === "Formulas" ? [...cells.entries()].filter(([, value]) => typeof value.formula === "string" && value.formula.startsWith("=") && value.formula !== value.value).map(([key]) => {
            const [r, c] = key.split(",").map(Number); return { rowIndex: r - 1, columnIndex: c - 1, rowCount: 1, columnCount: 1 };
          }) : [];
          return { isNullObject: items.length === 0, load, areas: { items, load } };
        },
        getCellProperties: () => ({ value: matrix("props") }),
        getDisplayedCellProperties: () => ({
          value: Array.from({ length: rect.rows }, () =>
            Array.from({ length: rect.columns }, () => ({
              format: {
                fill: { pattern: "None" },
                font: { name: "Arial", size: 11, bold: false, italic: false, color: "#000000", underline: "None" },
                horizontalAlignment: "General",
                verticalAlignment: "Bottom",
                wrapText: false,
                indentLevel: 0,
                borders: {
                  top: { style: "None", color: "#000000", weight: "Thin" },
                  bottom: { style: "None", color: "#000000", weight: "Thin" },
                  left: { style: "None", color: "#000000", weight: "Thin" },
                  right: { style: "None", color: "#000000", weight: "Thin" }
                }
              }
            }))
          )
        }),
        setCellProperties(value: any[][]) { value.forEach((row, r) => row.forEach((v, c) => { const old = cell(rect.startRow + r, rect.startColumn + c); cells.set(`${rect.startRow + r},${rect.startColumn + c}`, { ...old, props: v }); })); },
        getRowProperties: () => ({ value: Array.from({ length: rect.rows }, () => ({ format: { rowHeight: 16 } })) }),
        getColumnProperties: () => ({ value: Array.from({ length: rect.columns }, () => ({ format: { columnWidth: 60 } })) }),
        setRowProperties: () => undefined,
        setColumnProperties: () => undefined,
        getRow: (r: number) => range(`${nativeColumnName(rect.startColumn)}${rect.startRow + r}:${nativeColumnName(rect.endColumn)}${rect.startRow + r}`),
        getColumn: (c: number) => range(`${nativeColumnName(rect.startColumn + c)}${rect.startRow}:${nativeColumnName(rect.startColumn + c)}${rect.endRow}`)
      };
    }
    s.getRange = range;
    s.getRangeByIndexes = (row: number, column: number, rows: number, columns: number) =>
      range(`${nativeColumnName(column + 1)}${row + 1}:${nativeColumnName(column + columns)}${row + rows}`);
    s.getUsedRangeOrNullObject = () => {
      const coords = [...cells.keys()].map(key => key.split(",").map(Number));
      return range(`A1:${nativeColumnName(Math.max(...coords.map(p => p[1])))}${Math.max(...coords.map(p => p[0]))}`);
    };
    return s;
  }
  const original = sheet("Ledger", "original", [["Key", "Input", "Result"], ["a", 7, 99], ["b", 9, ""]]);
  const left: any = { name: "Original.xlsx", activeWorksheet: original, load, activate: vi.fn(), close: vi.fn(() => ({ value: false })) };
  windows.push(left);
  const collection = { load, items: windows, compareCurrentSideBySideWith: vi.fn(), resetPositionsSideBySide: vi.fn() };
  const getItem = (name: string) => { if (name !== "Ledger") throw new Error("UNAUTHORIZED_READ"); return original; };
  const context = { sync: vi.fn(async () => undefined), workbook: { worksheets: { load, items: [original], getItem, getItemOrNullObject: getItem },
    styles: { getItemOrNullObject: vi.fn(() => ({ load, isNullObject:false, font:{name:'Carlito',size:11,bold:false,italic:false} })) },
    tables: { load, items: [] }, pivotTables: { load, items: [] }, names: { getCount: () => ({ value: 0 }), load, items: [] }, application: { windows: collection, activeWindow: left } } };
  const createWorkbook = vi.fn(async (base64: string) => {
    const files = unzipSeed(base64), name = files["xl/workbook.xml"].match(/sheet name="([^"]+)"/)![1];
    const copied = sheet(name, "copy", original.getRange("A1:C3").values);
    windows.push({ name: "Book1", activeWorksheet: copied, load, activate: vi.fn(), close: vi.fn(() => { windows.splice(1, 1); return { value: true }; }) });
  });
  vi.stubGlobal("Office", { context: { document: { url: "file:///E:/Original.xlsx" }, requirements: { isSetSupported: vi.fn(() => true) } } });
  vi.stubGlobal("Excel", { run: async (job: any) => job(context), createWorkbook, ClearApplyTo: { contents: "Contents" }, SpecialCellType: { formulas: "Formulas", dataValidations: "DataValidations" }, BorderIndex: { edgeTop: "EdgeTop", edgeBottom: "EdgeBottom", edgeLeft: "EdgeLeft", edgeRight: "EdgeRight", insideHorizontal: "InsideHorizontal", insideVertical: "InsideVertical" } });
  return { writes, colors, original, windows, collection, context, createWorkbook };
}
afterEach(() => vi.unstubAllGlobals());
describe("native authorized copy", () => {
  it.each([false, true])('keeps the original canvas after the unsaved-format refusal (concurrent edit: %s)', async changed => {
    const h=host(); (Office.context as any).platform='PC';
    const getRange = h.original.getRange;
    h.original.getRange = (address: string) => ({...getRange(address), select: vi.fn()});
    h.original.activate = vi.fn();
    h.context.workbook.worksheets.getItemOrNullObject = () => h.original;
    layout.saved.mockReset().mockImplementationOnce(async () => {
      if (changed) h.original.getRange = (address: string) => {
        const range = getRange(address);
        return {...range, values: range.values.map((row: CellValue[]) => row.map(() => 777))};
      };
      throw new ExcelSavedFormatError({code:'FORMAT_SOURCE_NOT_SAVED', diagnostic:null});
    }).mockRejectedValueOnce(new ExcelSavedFormatError({code:'FORMAT_UNAVAILABLE', diagnostic:null}));
    const before=await captureExcelBeforeResult(plan(),['Ledger']);
    if (changed) {
      expect(before).toHaveProperty('comparisonUnavailable', expect.stringContaining('发生变化'));
      expect(h.createWorkbook).not.toHaveBeenCalled();
    } else {
      expect(before).toHaveProperty('comparisonScope', expect.stringContaining('填充与字色'));
      await showExcelBeforeResult(before,currentOfficeWorkbookIdentity()!,plan(),['Ledger']);
      const copy = unzipSeed(h.createWorkbook.mock.calls[0][0])['xl/worksheets/sheet1.xml'];
      expect(copy).toMatch(/<c r="C2"[^>]*><v>99<\/v><\/c>/);
      expect(copy).toContain('Input');
    }
    // 一次问磁盘、一次问宿主：未保存时两条都要问，不能拿"没保存"当"没有格式"。
    expect(layout.saved).toHaveBeenCalledTimes(2);
    expect(h.writes).toEqual([]);expect(h.colors).toEqual([]);
  });
  it('keeps white-on-dark header text readable when the fills cannot be verified', async () => {
    // 实机症状：左侧副本第 1 行看起来「文字消失」。底色按默认白、字色却保留白，
    // 就成了白底白字 —— 内容一直在，只是看不见。内容口径下字色必须回默认。
    const h = host(); (Office.context as any).platform='PC';
    const white = {format: {font: {name: 'Arial', size: 11, bold: true, color: '#FFFFFF'}}};
    h.original.getRange('A1:C1').setCellProperties([[white, white, white]]);
    const getRange = h.original.getRange;
    // 表头行是用户拖高过的：降级时这 30 磅是刚读回来并复核过的证据，不该跟着丢。
    h.original.getRange = (address: string) => {
      const base = getRange(address);
      return {...base, select: vi.fn(), getRow: (index: number) => {
        const row = base.getRow(index);
        if (index === 0) { row.format.rowHeight = 30; row.format.useStandardHeight = false; }
        return row;
      }};
    };
    h.original.activate = vi.fn();
    h.context.workbook.worksheets.getItemOrNullObject = () => h.original;
    layout.saved.mockReset().mockRejectedValueOnce(new ExcelSavedFormatError({code:'FORMAT_SOURCE_NOT_SAVED', diagnostic:null}))
      .mockRejectedValueOnce(new ExcelSavedFormatError({code:'FORMAT_UNAVAILABLE', diagnostic:null}));
    const before = await captureExcelBeforeResult(plan(),['Ledger']);
    const scope = (before as {comparisonScope?: string}).comparisonScope ?? '';
    // 只说真丢了什么：行高是从这个窗口读回来并复核过的，不能再谎称它也丢了。
    expect(scope).toContain('填充与字色未能核实');
    expect(scope).toContain('行高');
    expect(scope).not.toContain('行高未能核实');
    const captured = before as Extract<typeof before, {values: CellValue[][]}>;
    expect(captured.properties[0][0].format?.font?.color).toBeUndefined();
    await showExcelBeforeResult(before, currentOfficeWorkbookIdentity()!, plan(), ['Ledger']);
    const files = unzipSeed(h.createWorkbook.mock.calls[0][0]);
    // 表头内容还在（不是没复制），但样式里不该再有白字。
    expect(files['xl/worksheets/sheet1.xml']).toContain('Key');
    expect(files['xl/styles.xml']).not.toContain('FFFFFFFF');
    expect(files['xl/worksheets/sheet1.xml']).toContain('ht="30"');
  });
  it('refuses a fill it cannot paint rather than exporting it as flat white', async () => {
    // 宿主说"这格有底色"却报不出颜色：照抄就会得到一个纯白格子，比降级更失真。
    const h = host(); (Office.context as any).platform='PC';
    const getRange = h.original.getRange;
    h.original.getRange = (address: string) => ({...getRange(address), select: vi.fn()});
    h.original.activate = vi.fn();
    h.context.workbook.worksheets.getItemOrNullObject = () => h.original;
    const blank = [{pattern: 'None'}, {pattern: 'None'}, {pattern: 'None'}];
    layout.saved.mockReset().mockRejectedValueOnce(new ExcelSavedFormatError({code:'FORMAT_SOURCE_NOT_SAVED', diagnostic:null}))
      .mockResolvedValueOnce({version: 1 as const,
        rows: Array.from({length: 3}, () => ({height: 16, customHeight: false, hidden: false})),
        fills: [[{pattern: 'Solid'}, {pattern: 'Solid'}, {pattern: 'Solid'}], blank, blank]});
    const before = await captureExcelBeforeResult(plan(),['Ledger']);
    expect((before as {comparisonScope?: string}).comparisonScope).toContain('填充与字色未能核实');
    expect((before as Extract<typeof before, {values: CellValue[][]}>).properties[0][0].format?.fill).toBeUndefined();
  });
  it('keeps the unsaved header fills, font colours and row heights the host still shows', async () => {
    // 实机症状：改完表头没保存就让 AI 改另一格，左侧副本整片掉色、行高也回去了。
    // 未保存只说明磁盘上没有证据，不说明窗口里没有格式。
    const h = host(); (Office.context as any).platform='PC';
    const header = [
      {format: {font: {name: 'Arial', size: 12, bold: true, color: '#FFFFFF'}, fill: {color: '#1F3864'}}}, // 深底白字
      {format: {font: {name: 'Arial', size: 12, bold: true, color: '#000000'}, fill: {color: '#FFFFFF'}}}, // 纯白填充
      {format: {font: {name: 'Arial', size: 12, bold: true, color: '#000000'}}},                          // 完全无填充
    ];
    h.original.getRange('A1:C1').setCellProperties([header]);
    const getRange = h.original.getRange;
    h.original.getRange = (address: string) => ({...getRange(address), select: vi.fn()});
    h.original.activate = vi.fn();
    h.context.workbook.worksheets.getItemOrNullObject = () => h.original;
    const blank = [{pattern: 'None'}, {pattern: 'None'}, {pattern: 'None'}];
    layout.saved.mockReset().mockRejectedValueOnce(new ExcelSavedFormatError({code:'FORMAT_SOURCE_NOT_SAVED', diagnostic:null}))
      .mockResolvedValueOnce({version: 1 as const,
        rows: [{height: 30, customHeight: true, hidden: false},
               {height: 16, customHeight: false, hidden: false},
               {height: 16, customHeight: false, hidden: false}],
        fills: [[{pattern: 'Solid'}, {pattern: 'Solid'}, {pattern: 'None'}], blank, blank]});
    const before = await captureExcelBeforeResult(plan(),['Ledger']);
    // 证据齐了就不该再挂一句"降级"提示。
    expect(before).not.toHaveProperty('comparisonScope');
    const captured = before as Extract<typeof before, {values: CellValue[][]}>;
    // 深底与纯白都是 Solid，无填充是 None：这一对不许合并。
    expect(captured.properties[0][0].format?.fill?.pattern).toBe('Solid');
    expect(captured.properties[0][1].format?.fill?.pattern).toBe('Solid');
    expect(captured.properties[0][2].format?.fill?.pattern).toBe('None');
    expect(captured.properties[0][0].format?.font?.color).toBe('#FFFFFF');
    expect(captured.layout?.savedRows?.[0]).toEqual({height: 30, customHeight: true, hidden: false});
    await showExcelBeforeResult(before, currentOfficeWorkbookIdentity()!, plan(), ['Ledger']);
    const files = unzipSeed(h.createWorkbook.mock.calls[0][0]);
    expect(files['xl/worksheets/sheet1.xml']).toContain('ht="30"');
    expect(files['xl/styles.xml']).toContain('FF1F3864');
    expect(files['xl/styles.xml']).toContain('FFFFFFFF');
  });
  it('marks the changed region on the before copy so the left pane also shows where the change is', async () => {
    // 实机：右侧 E2 有浅黄标记，左侧同一格空白 —— 双视图只能从右边看出改了哪里。
    const h = host(); (Office.context as any).platform = 'PC';
    const getRange = h.original.getRange;
    h.original.getRange = (address: string) => ({...getRange(address), select: vi.fn()});
    h.original.activate = vi.fn();
    h.context.workbook.worksheets.getItemOrNullObject = () => h.original;
    layout.saved.mockReset().mockRejectedValueOnce(new ExcelSavedFormatError({code:'FORMAT_SOURCE_NOT_SAVED', diagnostic:null}))
      .mockRejectedValueOnce(new ExcelSavedFormatError({code:'FORMAT_UNAVAILABLE', diagnostic:null}));
    const write = plan([{type:'writeValues', sheet:'Ledger', range:'C2:C3', values:[['LOCAL_PRIVATE_SENTINEL'],['done']]}]);
    const before = await captureExcelBeforeResult(write, ['Ledger']);
    await showExcelBeforeResult(before, currentOfficeWorkbookIdentity()!, write, ['Ledger']);
    const files = unzipSeed(h.createWorkbook.mock.calls[0][0]);
    // 标记写在副本自己的 sheet XML 上：条件格式（删规则即消失），不是单元格填充。
    expect(files['xl/worksheets/sheet1.xml']).toContain('<conditionalFormatting sqref="C2:C3">');
    expect(files['xl/styles.xml']).toContain('FFFFF3B0');
    expect(files['xl/styles.xml']).toContain('FFB8860B');
    // 副本内容没被动：还是执行前那一份。
    expect(files['xl/worksheets/sheet1.xml']).toMatch(/<c r="C2"[^>]*><v>99<\/v><\/c>/);
  });
  it('collects the mark regions from the whole plan, not only the sheet being compared', () => {
    // 副本一次建好、切表不重建，所以只算当前这张表就会让别的表的变更区在左侧"消失"。
    expect(beforeCopyMarks([
      {type:'writeValues', sheet:'Ledger', range:'C2', values:[[1]]},
      {type:'writeValues', sheet:'Summary', range:'D9', values:[[2]]},
      {type:'writeValues', sheet:'Summary', range:'D9', values:[[3]]},
    ])).toEqual([
      {sheet:'Ledger', range:'C2', style:'fill+border'},
      {sheet:'Summary', range:'D9', style:'fill+border'},
    ]);
  });
  it('captures exact saved format on Windows before any setter, with identity rechecked', async () => {
    const h=host(); (Office.context as any).platform='PC';
    h.context.workbook.worksheets.getItemOrNullObject=(id:string)=>{expect(id).toBe('original');return h.original;};
    layout.saved.mockResolvedValue({version:1,rows:[{height:17.65,customHeight:false,hidden:false},...Array(2).fill({height:16,customHeight:false,hidden:false})],
      fills:Array.from({length:3},()=>Array.from({length:3},()=>({pattern:'None'})))});
    const before=await captureExcelBeforeResult(plan(),['Ledger']);
    if ('sheets' in before || 'comparisonUnavailable' in before) throw new Error('missing exact format');
    expect(before.layout?.savedRows?.[0]).toEqual({height:17.65,customHeight:false,hidden:false});
    expect(before.properties[0][0].format?.fill?.pattern).toBe('None');
    expect(layout.saved).toHaveBeenCalledWith(currentOfficeWorkbookIdentity(),'Ledger',1,1,3,3);
    expect(h.writes).toEqual([]);expect(h.colors).toEqual([]);
  });
  it.each([false, true])('uses a bounded live snapshot for one unsaved literal edit (concurrent edit: %s)', async changed => {
    const h = host();
    (Office.context as any).platform = 'PC';
    h.original.activate = vi.fn();
    h.context.workbook.worksheets.getItemOrNullObject = () => h.original;
    const write = plan([{type:'writeValues', sheet:'Ledger', range:'C1', values:[[123]]}]);
    const getRange = h.original.getRange;
    const initial = (address:string) => {
      const range = getRange(address);
      return {...range, select:vi.fn(), getCellProperties: () => ({
        value: range.getCellProperties().value.map((row:Excel.CellProperties[]) => row.map(cell =>
          ({...cell, format:{...cell.format, fill:{...cell.format?.fill, color:'#FFFFFF'}}}))),
      })};
    };
    h.original.getRange = initial;
    layout.saved.mockReset().mockRejectedValueOnce(new ExcelSavedFormatError({code:'FORMAT_SOURCE_NOT_SAVED', diagnostic:null}))
      .mockImplementationOnce(async () => {
        if (changed) h.original.getRange = (address:string) => {
          const range = initial(address);
          return {...range, select:vi.fn(), values: range.values.map((row:CellValue[]) => row.map(() => 777))};
        };
        return {version:1, rows:Array.from({length:3}, () => ({height:16,customHeight:false,hidden:false})),
          fills:Array.from({length:3}, () => [{pattern:'None'},{pattern:'Solid'},{pattern:'None'}])};
      });
    const before = await captureExcelBeforeResult(write, ['Ledger']);
    expect(layout.saved).toHaveBeenLastCalledWith(currentOfficeWorkbookIdentity(), 'Ledger', 1, 1, 3, 3, true);
    expect(h.writes).toEqual([]);
    if (changed) {
      expect(before).toHaveProperty('comparisonUnavailable');
      expect(h.createWorkbook).not.toHaveBeenCalled();
      return;
    }
    if ('sheets' in before || 'comparisonUnavailable' in before) throw new Error('missing live snapshot');
    expect(before.layout?.savedRows?.[0]).toEqual({height:16,customHeight:false,hidden:false});
    expect(before.properties[0][1].format?.fill?.pattern).toBe('Solid');
    await showExcelBeforeResult(before, currentOfficeWorkbookIdentity()!, write, ['Ledger']);
    expect(h.createWorkbook).toHaveBeenCalledOnce();
  });
  it.each(['not saved','unsupported fill','sheet replaced'])('does not manufacture a format-faithful copy when %s',async reason=>{
    const h=host(); (Office.context as any).platform='PC';
    h.context.workbook.worksheets.getItemOrNullObject=()=>reason==='sheet replaced'?{...h.original,id:'replacement'}:h.original;
    layout.saved.mockReset();
    if (reason==='not saved') layout.saved.mockRejectedValue(new Error('FORMAT_SOURCE_NOT_SAVED'));
    else layout.saved.mockResolvedValue({version:1,rows:[],fills:[[{pattern:reason==='unsupported fill'?'Unsupported':'None'}]]});
    expect(await captureExcelBeforeResult(plan(),['Ledger'])).toHaveProperty('comparisonUnavailable');
    expect(h.writes).toEqual([]);expect(h.colors).toEqual([]);
  });
  it('captures missing cells as real blanks while keeping existing cached values and type evidence', async()=>{
    const h=host();
    const before=await captureExcelBeforeResult(plan([{type:'writeValues',sheet:'Ledger',range:'F5',values:[[12]]}]),['Ledger']);
    if ('sheets' in before || 'comparisonUnavailable' in before) throw new Error('missing before canvas');
    expect(before.values[4][5]).toBeNull();
    expect(before.values[1][2]).toBe(99);
    expect(before.values[2][2]).toBe('');
    expect(before.valueTypes?.[2][2]).toBe('String');
    expect(before.valueTypes?.[4][5]).toBe('Empty');
    expect(before.layout).toEqual({
      normalFont:{name:'Carlito',size:11,bold:false,italic:false}, standardHeight:16, standardWidth:8.43,
      standardColumnPoints:54, standardRows:Array(5).fill(true), standardColumns:[true,false,false,false,false,false]
    });
    expect(h.context.workbook.styles.getItemOrNullObject).toHaveBeenCalledWith('Normal');
    expect(h.writes).toEqual([]);
  });
});

describe("native plan boundaries", () => {
  it("does not widen authorization or accept overlapping actions, mismatched shapes or dangerous/dependent formulas", () => {
    expect(nativeComparisonPlanIssue(plan(), ["Ledger"])).toBeNull();
    expect(nativeComparisonPlanIssue(plan(), ["Ledger", "Other"])).not.toBeNull();
    expect(nativeComparisonPlanIssue(plan(), ["Other"])).not.toBeNull();
    expect(nativeComparisonPlanIssue(plan([plan().actions[0], plan().actions[0]]), ["Ledger"])).toContain("重叠");
    expect(nativeComparisonPlanIssue(plan([{ type: "writeValues", sheet: "Ledger", range: "C2:C3", values: [[1]] }]), ["Ledger"])).not.toBeNull();
    for (const formula of ['=WEBSERVICE("https://example.invalid")', '=Other!A1', '=INDIRECT("A1")', '=SUM(Table1[Amount])', 'text']) {
      expect(nativeComparisonPlanIssue(plan([{ type: "writeFormulas", sheet: "Ledger", range: "C2", formulas: [[formula]] }]), ["Ledger"])).not.toBeNull();
    }
  });
});


describe('executed-result comparison navigation', () => {
  it("maps the local bridge's close receipt onto the shared outcome without ever faking a close", async () => {
    const h = host();
    h.original.activate = vi.fn();
    const getRange = h.original.getRange;
    h.original.getRange = (address: string) => ({...getRange(address), select: vi.fn()});
    const before = await captureExcelBeforeResult(plan(), ['Ledger']);
    const session = await showExcelBeforeResult(before, (await currentOfficeWorkbookIdentity())!, plan(), ['Ledger']);
    for (const [status, copyClosed, expected] of [
      ['closed', true, 'closed'],
      ['already_closed', true, 'already_closed'],
      ['close_unconfirmed', false, 'close_unconfirmed'],
      ['user_saved', false, 'user_saved'],
      ['identity_lost', false, 'identity_lost'],
      ['ambiguous', false, 'ambiguous'],
      ['unsupported', false, 'unsupported'],
      ['failed', false, 'failed'],
      // 自相矛盾的收据（说关掉了但 copyClosed=false）一律按失败处理，绝不宣称已关闭。
      ['closed', false, 'failed'],
      ['already_closed', false, 'failed']
    ] as const) {
      layout.close.mockResolvedValueOnce({ status, layoutVersion: 4, recoveryCopyPath: "E:/recovery/review-copy.xlsx", copyClosed });
      expect(await closeCompatReviewCopy(session)).toBe(expected);
    }
    // 桥不可达 / 服务过旧 ⇒ 没有可核实的答复，降级为手动关闭。
    layout.close.mockRejectedValueOnce(new Error('offline'));
    expect(await closeCompatReviewCopy(session)).toBe('unsupported');
    expect(h.writes).toEqual([]);   // 关不掉副本不改写原表，也不产生任何原表写入
    layout.close.mockResolvedValueOnce({ status: 'closed', layoutVersion: 4, recoveryCopyPath: 'E:/recovery/review-copy.xlsx', copyClosed: true });
    const callsBefore = layout.close.mock.calls.length;
    expect(await closeExcelNativeComparison(session)).toBe('closed');
    expect(layout.close.mock.calls.length).toBe(callsBefore + 1);

  });
  it("副本被人工修改后结束审阅 ⇒ 不关副本、报 extra_edits，修改不被静默丢弃", async () => {
    const h = host();
    h.original.activate = vi.fn();
    const getRange = h.original.getRange;
    h.original.getRange = (address: string) => ({...getRange(address), select: vi.fn()});
    const snapshot = await captureExcelBeforeResult(plan(), ["Ledger"]);
    const opened = await showExcelBeforeResult(snapshot, (await currentOfficeWorkbookIdentity())!, plan(), ["Ledger"]);
    const window = h.windows[1];
    const copy = window.activeWorksheet;
    const initial = copy.getUsedRangeOrNullObject();
    const retained: ExcelNativeComparison = {
      ...opened,
      mode: undefined,
      copyWindowName: window.name,
      copySheetName: copy.name,
      copySheetId: copy.id,
      copyEvidence: JSON.stringify({
        address: "A1:C3",
        values: initial.values,
        formulas: initial.formulas,
        numberFormat: initial.numberFormat
      })
    };
    copy.getRange("C2").values = [["manual edit"]];
    expect(await closeExcelNativeComparison(retained)).toBe("extra_edits");
    expect(window.close).not.toHaveBeenCalled();
    expect(h.original.getRange("C2").values).toEqual([[99]]);
    copy.getRange("C2").values = [[99]];
    expect(await closeExcelNativeComparison(retained)).toBe("closed");
  });

  it.each([true, false])('checks final geometry only with chat hidden, including re-entry (viewport accepted: %s)', async accepted => {
    const h = host();
    h.original.activate = vi.fn();
    const getRange = h.original.getRange;
    h.original.getRange = (address: string) => ({...getRange(address), select: vi.fn()});
    const before = await captureExcelBeforeResult(plan(), ['Ledger']);
    layout.prepare.mockResolvedValue({token:'ticket',layoutVersion:3});
    const events: string[] = [];
    let hidden = false;
    Object.assign(Office, {addin: {
      hide: async () => { events.push('hide'); hidden = true; },
      showAsTaskpane: async () => { events.push('show'); hidden = false; }
    }});
    layout.select.mockReset().mockImplementation(async (_identity, _sheet, _nonce, viewport) => {
      events.push(viewport ? 'viewport' : 'pair');
      if (viewport && (!hidden || !accepted)) throw new Error('视野未核实');
      return {status:'selected'};
    });
    vi.stubGlobal('fetch', vi.fn(async (url: string) => {
      const action = url.split('/').pop()!;
      events.push(action);
      return new Response(JSON.stringify({protocolVersion:1,session:'12345678-1234-1234-1234-123456789abc',
        state:action === 'close' ? 'closed' : 'ready'}));
    }));
    const identity = currentOfficeWorkbookIdentity()!;
    const session = await showExcelBeforeResult(before, identity, plan(), ['Ledger']);
    expect(session.comparisonLayoutHelp).toBeUndefined();
    const mount = () => compactOfficeReviewPane(vi.fn(), session, vi.fn());
    // 窗格必须在挂条之前就收起：停靠着挂条会让 XLDESK 只剩「窗口宽 − 窗格宽」，
    // 条放不下退出按钮（真机 STRIP_BUTTON_CLIPPED）。因此 `hide` 排在 `open` 之前，
    // 而 `runNativeReviewStrip` 自己那次 hide 已经是空操作（不会重复收起）。
    if (accepted) {
      const restore = await mount();
      expect(typeof restore).toBe('function');
      if (typeof restore === 'function') await restore();
      expect(events).toEqual(['pair','hide','open','state','viewport','close','show']);
      events.length = 0;
      session.suspended = true;
      layout.viewing.mockResolvedValueOnce({status:'arranged',synchronousScrolling:'enabled'});
      await switchExcelBeforeComparison(session, 'Ledger');
      const restoreAgain = await mount();
      expect(typeof restoreAgain).toBe('function');
      if (typeof restoreAgain === 'function') await restoreAgain();
      expect(events).toEqual(['pair','pair','hide','open','state','viewport','close','show']);
    } else {
      // 收起之后仍然核不出视野 —— 不是「窗格没收起」这条原因了。
      await expect(mount()).rejects.toMatchObject({message: '收起聊天窗格后，无法核实两侧目标区域。',
        diagnostic: '收起聊天后复核双侧视野，LAYOUT_VIEWPORT_UNVERIFIED'});
      expect(events).toEqual(['pair','hide','open','state','viewport','close','show']);
    }
    expect(h.createWorkbook).toHaveBeenCalledTimes(1);
    expect(layout.close).not.toHaveBeenCalled();
    expect(h.writes).toEqual([]);
    layout.select.mockReset().mockResolvedValue({status:'selected'});
  });
  it('retains the opened before copy and safe diagnostic when pair selection fails, without business writes', async () => {
    const h = host();
    h.original.activate = vi.fn(() => { h.windows[0].activeWorksheet = h.original; });
    const getRange = h.original.getRange;
    h.original.getRange = (address: string) => ({...getRange(address), select: vi.fn()});
    const before = await captureExcelBeforeResult(plan(), ['Ledger']);
    layout.prepare.mockResolvedValue({token:'ticket',layoutVersion:3});
    const failure = new ExcelReviewLayoutError({code:'LAYOUT_WINDOW_CHANGED',diagnostic:{
      requestId:'12345678-1234-1234-1234-123456789abc',stage:'owner-recheck',
      exceptionType:'com_error',errorCode:null,hresult:-2147418111}});
    layout.select.mockReset().mockRejectedValueOnce(failure);
    h.writes.length = 0;
    const session = await showExcelBeforeResult(before, currentOfficeWorkbookIdentity()!, plan(), ['Ledger']);
    expect(session.comparisonLayoutHelp).toContain('LAYOUT_WINDOW_CHANGED');
    expect(session.comparisonLayoutHelp).toContain('owner-recheck');
    expect(session.comparisonLayoutHelp).toContain('12345678-1234-1234-1234-123456789abc');
    expect(h.createWorkbook).toHaveBeenCalledOnce();
    expect(layout.select).toHaveBeenCalledOnce();
    expect(layout.close).not.toHaveBeenCalled();
    expect(h.writes).toEqual([]);
    layout.select.mockReset().mockResolvedValue({status:'selected'});
  });
  it('activates the selected original before layout, and opens its saved BEFORE values without rewriting', async () => {
    const h = host();
    const before = await captureExcelBeforeResult(plan(), ['Ledger']);
    if ('comparisonUnavailable' in before || 'sheets' in before) throw new Error('Expected sheet snapshot');
    // The task completed while another worksheet is visible; the original is now different.
    h.original.getRange('C2:C3').values = [[12345], [67890]];
    h.writes.length = 0;
    h.windows[0].activeWorksheet = {name:'Another target'};
    const order: string[] = [];
    h.original.activate = vi.fn(() => { h.windows[0].activeWorksheet = h.original; order.push('activate'); });
    const getRange = h.original.getRange;
    h.original.getRange = (address: string) => ({...getRange(address), select: () => order.push(`select:${address}`)});
    layout.prepare.mockImplementation(async () => {
      expect(h.windows[0].activeWorksheet.name).toBe('Ledger');
      order.push('prepare'); return {token:'ticket'};
    });
    h.createWorkbook.mockImplementation(async () => { order.push('open'); });
    const other = {...before, id:'other', name:'Other', values:[[4321], [4321]]};
    const session = await showExcelBeforeResult({sheets:[other,before]}, currentOfficeWorkbookIdentity()!,
      plan(), ['Ledger','Other'], 'Ledger');
    expect(order).toEqual(['activate','select:C2','prepare','open']);
    expect(session.original).toEqual(before);
    expect(session.comparisonNotice).toBeUndefined();
    expect(session.comparisonScope).toContain('不包含图表及条件格式');
    expect(session.windowLayout).toBe('arranged');
    const files = unzipSeed(h.createWorkbook.mock.calls[0][0]);
    expect(files['xl/workbook.xml']).toContain('name="Other"');
    expect(files['xl/workbook.xml']).toContain('activeTab="1"');
    const xml = files['xl/worksheets/sheet2.xml'];
    expect(xml).toContain('<v>99</v>');
    expect(xml).not.toContain('12345');
    expect(xml).not.toContain('4321');
    expect(xml).not.toContain('LOCAL_PRIVATE_SENTINEL');
    expect(xml).toContain('selection activeCell="C2" sqref="C2"');
    expect(h.writes).toEqual([]);
    layout.select.mockReset().mockResolvedValue({status:'selected'});
    layout.viewing.mockReset().mockResolvedValue({status:'arranged'});
    await switchExcelBeforeComparison(session, 'Ledger');
    expect(layout.select).toHaveBeenCalledWith(currentOfficeWorkbookIdentity(), 'Ledger', session.copySheetName,
      {focusRow:2,focusColumn:3,topRow:1,leftColumn:1});
    expect(layout.viewing).not.toHaveBeenCalled();
    expect(layout.arrange).toHaveBeenCalledTimes(1);
    expect(h.createWorkbook).toHaveBeenCalledTimes(1);
    session.suspended = true;
    await switchExcelBeforeComparison(session, 'Ledger');
    expect(layout.viewing).toHaveBeenCalledTimes(1);
    expect(h.createWorkbook).toHaveBeenCalledTimes(1);
    await expect(switchExcelBeforeComparison(session, 'Unauthorized')).rejects.toThrow('授权');
    const navigationCount = order.length;
    layout.close.mockResolvedValueOnce({status:'closed', layoutVersion:4, copyClosed:true});
    expect(await closeCompatReviewCopy(session)).toBe('closed');
    expect(order).toHaveLength(navigationCount); // Closing must not activate the saved original tab.

  });
  it('refuses a replaced same-named sheet before navigation or copy creation', async () => {
    const h = host();
    const before = await captureExcelBeforeResult(plan(), ['Ledger']);
    h.original.id = 'replacement';
    h.original.activate = vi.fn();
    await expect(showExcelBeforeResult(before, currentOfficeWorkbookIdentity()!, plan(), ['Ledger']))
      .rejects.toThrow('原工作表已变化');
    expect(h.original.activate).not.toHaveBeenCalled();
    expect(h.createWorkbook).not.toHaveBeenCalled();
    expect(layout.prepare).not.toHaveBeenCalled();
    expect(h.writes).toEqual([]);
  });
});
