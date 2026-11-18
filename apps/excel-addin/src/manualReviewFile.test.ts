// @vitest-environment jsdom
import { describe, expect, it } from 'vitest';
import type { AnalysisPlan } from './contracts';
import type { SheetSnapshot } from './excelNativeComparison';
import { buildManualReviewFile, buildBeforeReviewWorkbook } from './manualReviewFile';
import { readSeedEntries } from './nativeReviewTestHelpers';
import golden from './testdata/review-context-before.json';
import {writeFileSync} from 'node:fs';
import {join} from 'node:path';

const source = (): SheetSnapshot => ({id:'original',name:'Ledger',address:'B5:D6',startRow:5,startColumn:2,
  values:[['LOCAL_PRIVATE_SENTINEL',7,8],['=LITERAL',9,99]],formulas:[['LOCAL_PRIVATE_SENTINEL',7,'=C5+1'],['=LITERAL',9,99]],
  formulaCells:['D5'],numberFormat:[['General','0.00','0.00'],['@','General','General']],
  properties:[[{format:{font:{name:'Arial',bold:true,size:12},fill:{color:'#FFF000'},wrapText:true,borders:{bottom:{style:'Continuous',weight:'Medium',color:'#000000'}}}},{},{}],[{},{},{}]],
  rowHeights:[24,30],columnWidths:[60,90,120]});
const p = (actions: AnalysisPlan['actions']): AnalysisPlan => ({id:'plan',title:'Review',summary:'Review',assumptions:[],warnings:[],actions});
function read(plan: AnalysisPlan, snapshot=source()) {
  const output = buildManualReviewFile('EB_Review',snapshot,plan,20000,8388608);
  const files = readSeedEntries(output.base64), parser = new DOMParser();
  const sheet = parser.parseFromString(files['xl/worksheets/sheet1.xml'],'application/xml');
  const styles = parser.parseFromString(files['xl/styles.xml'],'application/xml');
  expect(sheet.querySelector('parsererror')).toBeNull(); expect(styles.querySelector('parsererror')).toBeNull();
  return {output,files,sheet,styles};
}
describe('compatibility OOXML projection', () => {
  it('keeps exact saved automatic height instead of persisting the rounded host measurement', () => {
    const snapshot = source(); snapshot.rowHeights = [17.75,30];
    snapshot.layout = {standardHeight:13.5,standardWidth:9,standardColumns:[],standardRows:[false,false],
      savedRows:[{height:17.65,customHeight:false,hidden:false},{height:30,customHeight:true,hidden:false}]};
    const {sheet} = read(p([]),snapshot);
    expect(sheet.querySelector('row[r="5"]')?.getAttribute('ht')).toBe('17.65');
    expect(sheet.querySelector('row[r="5"]')?.hasAttribute('customHeight')).toBe(false);
    expect(sheet.querySelector('row[r="6"]')?.getAttribute('customHeight')).toBe('1');
    const resized = read(p([{type:'resizeRange',sheet:'Ledger',range:'B5',rowHeight:25}]),snapshot).sheet;
    expect(resized.querySelector('row[r="5"]')?.getAttribute('ht')).toBe('25');
    expect(resized.querySelector('row[r="5"]')?.getAttribute('customHeight')).toBe('1');
  });
  it('does not infer solid white from a color without a fill-pattern witness', () => {
    const snapshot = source(); snapshot.properties[0][0] = {format:{fill:{color:'#FFFFFF'}}};
    const {styles,sheet} = read(p([]),snapshot);
    const index = Number(sheet.querySelector('c[r="B5"]')?.getAttribute('s'));
    expect(styles.querySelector('cellXfs')!.children[index].getAttribute('fillId')).toBe('0');
    snapshot.properties[0][0] = {format:{fill:{color:'#FFFFFF',pattern:'Solid'}}};
    const explicit = read(p([]),snapshot);
    const explicitIndex = Number(explicit.sheet.querySelector('c[r="B5"]')?.getAttribute('s'));
    expect(explicit.styles.querySelector('cellXfs')!.children[explicitIndex].getAttribute('fillId')).not.toBe('0');
  });
  it('keeps the Normal font, measured column widths and inherited row heights on the before sheet', () => {
    const snapshot = source();
    snapshot.layout = {normalFont:{name:'Carlito',size:11,bold:false,italic:false}, standardHeight:13.5,
      standardWidth:8.43, standardColumnPoints:54, standardColumns:[true,false,false], standardRows:[true,false]};
    snapshot.columnWidths = [54,138,72];
    snapshot.rowHeights = [13.5,14];
    const files = readSeedEntries(buildBeforeReviewWorkbook([snapshot],p([]),20000,8388608,'EB_'+'d'.repeat(20),'Ledger').base64);
    const parser = new DOMParser();
    const sheet = parser.parseFromString(files['xl/worksheets/sheet1.xml'],'application/xml');
    const styles = parser.parseFromString(files['xl/styles.xml'],'application/xml');
    expect(styles.querySelector('fonts > font > name')?.getAttribute('val')).toBe('Carlito');
    expect(sheet.querySelector('sheetFormatPr')?.getAttribute('defaultRowHeight')).toBe('13.5');
    expect(sheet.querySelector('sheetFormatPr')?.getAttribute('defaultColWidth')).toBe('9');
    expect(sheet.querySelector('col[min="2"]')).toBeNull();
    expect(sheet.querySelector('col[min="3"]')?.getAttribute('width')).toBe('23');
    expect(sheet.querySelector('col[min="4"]')?.getAttribute('width')).toBe('12');
    expect(sheet.querySelector('row[r="5"]')?.hasAttribute('customHeight')).toBe(false);
    expect(sheet.querySelector('row[r="6"]')?.getAttribute('ht')).toBe('14');
    expect(sheet.querySelector('row[r="6"]')?.getAttribute('customHeight')).toBe('1');
  });
  it('distinguishes no fill from white and emits a shared edge once without erasing single or different edges', () => {
    const snapshot = source();
    const double = {style:'Double',color:'#336699'} as const;
    const thin = {style:'Continuous',weight:'Thin',color:'#336699'} as const;
    snapshot.properties = [
      [{format:{fill:{pattern:'None',color:'#FFFFFF'},borders:{bottom:double}}}, {}, {format:{borders:{bottom:double}}}],
      [{format:{fill:{pattern:'Solid',color:'#FFFFFF'},borders:{top:double}}}, {format:{borders:{top:thin}}}, {format:{borders:{top:thin}}}]
    ];
    const files = readSeedEntries(buildBeforeReviewWorkbook([snapshot],p([]),20000,8388608,'EB_'+'d'.repeat(20),'Ledger').base64);
    const parser = new DOMParser();
    const sheet = parser.parseFromString(files['xl/worksheets/sheet1.xml'],'application/xml');
    const styles = parser.parseFromString(files['xl/styles.xml'],'application/xml');
    function cellStyle(address: string, section: 'fills' | 'borders', id: 'fillId' | 'borderId') {
      const index = Number(sheet.querySelector(`c[r="${address}"]`)!.getAttribute('s'));
      const xf = styles.querySelector('cellXfs')!.children[index];
      return styles.querySelector(section)!.children[Number(xf.getAttribute(id))];
    }
    expect(cellStyle('B5','fills','fillId').querySelector('patternFill')?.getAttribute('patternType')).toBe('none');
    expect(cellStyle('B6','fills','fillId').querySelector('fgColor')?.getAttribute('rgb')).toBe('FFFFFFFF');
    expect(cellStyle('B5','borders','borderId').querySelector('bottom')?.getAttribute('style')).toBe('double');
    expect(cellStyle('B6','borders','borderId').querySelector('top')?.hasAttribute('style')).toBe(false);
    for (const address of ['C6','D6'])
      expect(cellStyle(address,'borders','borderId').querySelector('top')?.getAttribute('style')).toBe('thin');
  });
  it('reconstructs an independently authored contextual XLSX with no live formulas or changed original content',()=>{
    const snapshot=golden.snapshot as SheetSnapshot;
    const result=buildBeforeReviewWorkbook([snapshot],p([]),20000,8388608,'EB_'+'c'.repeat(20),'上下文');
    const files=readSeedEntries(result.base64);
    const sheet=new DOMParser().parseFromString(files['xl/worksheets/sheet1.xml'],'application/xml');
    expect(sheet.querySelector('sheetView')?.getAttribute('topLeftCell')).toBe('K37');
    expect(sheet.querySelector('selection')?.getAttribute('activeCell')).toBe('M40');
    expect(sheet.querySelector('c[r="A1"] t')?.textContent).toBe('Context ledger before execution');
    expect(sheet.querySelector('c[r="K37"] t')?.textContent).toBe('Local context before change');
    expect(sheet.querySelector('mergeCell')?.getAttribute('ref')).toBe('K37:N37');
    expect(sheet.querySelector('c[r="M39"] v')?.textContent).toBe('10');
    expect(sheet.querySelectorAll('f')).toHaveLength(0);
    for(const address of ['J40','M40','K41']) {
      expect(sheet.querySelector(`c[r="${address}"] is`)).toBeNull();
      expect(sheet.querySelector(`c[r="${address}"] v`)).toBeNull();
    }
    expect(sheet.querySelector('c[r="L41"] v')?.textContent).toBe('0');
    if(process.env.EB_REVIEW_COPY_EVIDENCE_DIR)
      writeFileSync(join(process.env.EB_REVIEW_COPY_EVIDENCE_DIR,'context-generated-copy.xlsx'),Buffer.from(result.base64,'base64'));
  });
  it('keeps the B2 selection separate from the A1 viewport and preserves real blanks, empty strings and zero', () => {
    const snapshot = {...source(), name:'结果3', address:'A1:C2', startRow:1,startColumn:1,focusAddress:'B2',
      values:[['target-3','',0],[null,null,null]], formulas:[['target-3','',0],[null,null,null]],formulaCells:[]};
    const {sheet}=read(p([]),snapshot);
    expect(sheet.querySelector('sheetView')?.getAttribute('topLeftCell')).toBe('A1');
    expect(sheet.querySelector('selection')?.getAttribute('activeCell')).toBe('B2');
    expect(sheet.querySelector('c[r="B2"] is')).toBeNull();
    expect(sheet.querySelector('c[r="B2"] v')).toBeNull();
    expect(sheet.querySelector('c[r="B1"]')?.getAttribute('t')).toBe('inlineStr');
    expect(sheet.querySelector('c[r="C1"] v')?.textContent).toBe('0');
  });
  it('packs three named before-sheets into one workbook with shared styles and no live formulas', () => {
    const snapshots = ['结果1','结果2','结果3'].map((name, i) => ({...source(), name,
      values: [[`before-${i}`, 7, 8], ['=literal', 9, 99]]}));
    const result = buildBeforeReviewWorkbook(snapshots, p([]), 20000, 8388608, 'EB_' + 'b'.repeat(20), '结果3');
    const files = readSeedEntries(result.base64), parser = new DOMParser();
    const book = parser.parseFromString(files['xl/workbook.xml'], 'application/xml');
    expect([...book.querySelectorAll('sheet')].map(s => s.getAttribute('name'))).toEqual(['结果1','结果2','结果3']);
    expect(book.querySelector('workbookView')?.getAttribute('activeTab')).toBe('2');
    expect(book.querySelectorAll('definedName')).toHaveLength(1);
    for (let i = 0; i < 3; i++) {
      const sheet = parser.parseFromString(files[`xl/worksheets/sheet${i+1}.xml`], 'application/xml');
      expect(sheet.querySelector('parsererror')).toBeNull();
      expect(sheet.querySelector('c[r="B5"] t')?.textContent).toBe(`before-${i}`);
      expect(sheet.querySelectorAll('f')).toHaveLength(0);
      expect(sheet.querySelector('c[r="B6"] t')?.textContent).toBe('=literal');
    }
    expect(() => buildBeforeReviewWorkbook(snapshots, p([]), 10, 8388608, 'EB_'+'b'.repeat(20), '结果1')).toThrow('限额');
  });
  it.each(['结果1', '结果2', '结果3', '结果 & 对照'])('keeps the visible sheet name %s and hides the ownership nonce', name => {
    const nonce = 'EB_' + 'a'.repeat(20);
    const result = buildManualReviewFile(name, {...source(), name}, p([]), 20000, 8388608, nonce);
    const files = readSeedEntries(result.base64);
    const workbook = new DOMParser().parseFromString(files['xl/workbook.xml'], 'application/xml');
    expect(workbook.querySelector('parsererror')).toBeNull();
    expect(workbook.querySelector('sheet')?.getAttribute('name')).toBe(name);
    expect(workbook.querySelectorAll('sheet')).toHaveLength(1);
    expect(workbook.querySelector('definedName')?.getAttribute('name')).toBe('_EB_ReviewCopyId');
    expect(workbook.querySelector('definedName')?.getAttribute('hidden')).toBe('1');
    expect(workbook.querySelector('definedName')?.textContent).toBe(`"${nonce}"`);
  });
  it('keeps real formulas as formulas, constants as constants and requests actual Excel recalculation without fake cached values', () => {
    const {files,sheet,output}=read(p([{type:'writeFormulas',sheet:'Ledger',range:'D6',formulas:[['=C6+1']]}]));
    expect(JSON.stringify(source())).toContain('LOCAL_PRIVATE_SENTINEL');
    expect(sheet.querySelector('c[r="B5"] t')?.textContent).toBe('LOCAL_PRIVATE_SENTINEL');
    expect(sheet.querySelector('c[r="B6"]')?.getAttribute('t')).toBe('inlineStr');
    expect(sheet.querySelector('c[r="B6"] f')).toBeNull();
    expect(sheet.querySelector('c[r="D5"] f')?.textContent).toBe('C5+1');
    expect(sheet.querySelector('c[r="D6"] f')?.textContent).toBe('C6+1');
    expect(sheet.querySelector('c[r="D6"] v')).toBeNull();
    expect(files['xl/workbook.xml']).toContain('fullCalcOnLoad="1"');
    expect(files['[Content_Types].xml']).toContain('/xl/styles.xml');
    expect(files['xl/_rels/workbook.xml.rels']).toContain('Target="styles.xml"');
    expect(output.markedCells).toBe(1);
  });
  it('preserves number formats, font, borders, wrap and row heights; only projected target cells receive the green marker', () => {
    const {sheet,styles}=read(p([{type:'writeValues',sheet:'Ledger',range:'D6',values:[['done']]}]));
    expect(sheet.querySelector('row[r="5"]')?.getAttribute('ht')).toBe('24');
    expect(sheet.querySelector('col[min="3"]')?.getAttribute('width')).toBeTruthy();
    expect(styles.querySelector('numFmt')?.getAttribute('formatCode')).toBe('0.00');
    expect(styles.querySelector('font b')).toBeTruthy();
    expect(styles.querySelector('font name[val="Arial"]')).toBeTruthy();
    expect(styles.querySelector('bottom[style="medium"]')).toBeTruthy();
    const fill = (address:string) => {
      const xf = styles.querySelector('cellXfs')!.children[Number(sheet.querySelector(`c[r="${address}"]`)!.getAttribute('s'))];
      return styles.querySelector('fills')!.children[Number(xf.getAttribute('fillId'))].querySelector('fgColor')?.getAttribute('rgb');
    };
    expect(fill('B5')).toBe('FFFFF000'); expect(fill('D6')).toBe('FFE3F1E8');
    expect(fill('C6')).not.toBe('FFE3F1E8');
  });
  it('clearing a formula truly removes it, writes outside the used range retain absolute addresses, and the original snapshot is untouched', () => {
    const snapshot = source(), before = JSON.stringify(snapshot);
    const {sheet,output}=read(p([{type:'clearRange',sheet:'Ledger',range:'D5',applyTo:'contents'},
      {type:'writeValues',sheet:'Ledger',range:'F8',values:[['<&"']]}]),snapshot);
    expect(sheet.querySelector('c[r="D5"] f')).toBeNull(); expect(sheet.querySelector('c[r="D5"] v')).toBeNull();
    expect(sheet.querySelector('c[r="F8"] t')?.textContent).toBe('<&"');
    expect(output.markedCells).toBe(2); expect(JSON.stringify(snapshot)).toBe(before);
  });
  it('does not mark identical constant writes, and rejects excessive merged range or bytes before opening', () => {
    const snapshot=source(), plan=p([{type:'writeValues',sheet:'Ledger',range:'C5',values:[[7]]}]);
    expect(read(plan).output.markedCells).toBe(0);
    expect(()=>buildManualReviewFile('EB_Review',snapshot,plan,5,8388608)).toThrow('限额');
    expect(()=>buildManualReviewFile('EB_Review',snapshot,plan,20000,10)).toThrow('限额');
  });
});
// 格式动作在兼容副本里的**投影**：这是批量许可永久版（ExcelApi ≤ 1.17，无原生并排窗口）
// 实际走的路径 —— 用户在打开的副本里必须先看到"加粗/居中/行高"会变成什么样。
describe('compatibility OOXML projection · format actions', () => {
  /** 某格地址对应的 cellXfs 条目（样式投影的落点）。 */
  function xfFor(sheet: Document, styles: Document, address: string): Element {
    const index = Number(sheet.querySelector(`c[r="${address}"]`)!.getAttribute('s'));
    return styles.querySelector('cellXfs')!.children[index];
  }
  it('setFont{bold} 投影成该格字体的 <b/>，且只有该格被标绿', () => {
    const {sheet,styles,output}=read(p([{type:'setFont',sheet:'Ledger',range:'D6',bold:true}]));
    const fontId = xfFor(sheet, styles, 'D6').getAttribute('fontId')!;
    expect(styles.querySelectorAll('fonts')[0].children[Number(fontId)].querySelector('b')).toBeTruthy();
    // 未受影响的格不该被标绿。
    const neighbour = xfFor(sheet, styles, 'C6').getAttribute('fillId')!;
    expect(styles.querySelectorAll('fills')[0].children[Number(neighbour)].querySelector('fgColor')?.getAttribute('rgb')).not.toBe('FFE3F1E8');
    expect(output.markedCells).toBe(1);
  });
  it('setAlignment{horizontal:center} 投影成 alignment horizontal="center"', () => {
    const {sheet,styles}=read(p([{type:'setAlignment',sheet:'Ledger',range:'D6',horizontal:'center'}]));
    expect(xfFor(sheet, styles, 'D6').querySelector('alignment')?.getAttribute('horizontal')).toBe('center');
  });
  function readSnapshot(plan: AnalysisPlan, snapshot: SheetSnapshot) {
    const output = buildManualReviewFile('EB_Review', snapshot, plan, 20000, 8388608);
    const files = readSeedEntries(output.base64), parser = new DOMParser();
    const sheet = parser.parseFromString(files['xl/worksheets/sheet1.xml'], 'application/xml');
    const styles = parser.parseFromString(files['xl/styles.xml'], 'application/xml');
    expect(sheet.querySelector('parsererror')).toBeNull();
    return { output, files, sheet, styles };
  }
  it('setFill 如实保留动作颜色，改动标记不得覆盖审阅结果', () => {
    // 已是同色（Solid + #FF0000）：投影结果与执行前一致 ⇒ 不标记，填充色如实渲染成动作色。
    const same = source();
    same.properties[1][2] = { format: { fill: { pattern: 'Solid', color: '#FF0000' } } };
    const unchanged = readSnapshot(p([{ type: 'setFill', sheet: 'Ledger', range: 'D6', color: '#FF0000' }]), same);
    const sameFillId = xfFor(unchanged.sheet, unchanged.styles, 'D6').getAttribute('fillId')!;
    expect(
      unchanged.styles.querySelectorAll('fills')[0].children[Number(sameFillId)].querySelector('fgColor')?.getAttribute('rgb')
    ).toBe('FFFF0000');
    expect(unchanged.output.markedCells).toBe(0);

    // 新着色仍计入变化，但必须显示计划颜色。
    const fresh = readSnapshot(p([{ type: 'setFill', sheet: 'Ledger', range: 'D6', color: '#FF0000' }]), source());
    const freshFillId = xfFor(fresh.sheet, fresh.styles, 'D6').getAttribute('fillId')!;
    expect(
      fresh.styles.querySelectorAll('fills')[0].children[Number(freshFillId)].querySelector('fgColor')?.getAttribute('rgb')
    ).toBe('FFFF0000');
    expect(fresh.output.markedCells).toBe(1);
  });
  it('setNumberFormat 投影成 numFmt 格式码', () => {
    const { files } = read(p([{ type: 'setNumberFormat', sheet: 'Ledger', range: 'D6', formatCode: '0.000' }]));
    expect(files['xl/styles.xml']).toContain('formatCode="0.000"');
  });
  it('resizeRange 投影成行高/列宽，且不把任何单元格算作"格式改动"', () => {
    const {sheet,output}=read(p([{type:'resizeRange',sheet:'Ledger',range:'D6',rowHeight:40,columnWidth:25}]));
    expect(sheet.querySelector('row[r="6"]')?.getAttribute('ht')).toBe('40');
    expect(sheet.querySelector('col[min="4"]')?.getAttribute('customWidth')).toBe('1');
    // 行高/列宽是行级/列级属性，不是逐格格式改动。
    expect(output.markedCells).toBe(0);
  });
  it('投影结果与执行前一致时不标记（幂等格式动作不制造假改动）', () => {
    // B5 执行前已经是 bold:true，再 setFont{bold:true} 不产生实际变化。
    const {output}=read(p([{type:'setFont',sheet:'Ledger',range:'B5',bold:true}]));
    expect(output.markedCells).toBe(0);
  });
});
