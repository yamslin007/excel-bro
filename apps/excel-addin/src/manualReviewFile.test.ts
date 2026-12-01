// @vitest-environment jsdom
import { describe, expect, it } from 'vitest';
import type { SheetSnapshot } from './excelNativeComparison';
import { buildBeforeReviewWorkbook } from './manualReviewFile';
import { readSeedEntries } from './nativeReviewTestHelpers';
import golden from './testdata/review-context-before.json';
import {writeFileSync} from 'node:fs';
import {join} from 'node:path';

const source = (): SheetSnapshot => ({id:'original',name:'Ledger',address:'B5:D6',startRow:5,startColumn:2,
  values:[['LOCAL_PRIVATE_SENTINEL',7,8],['=LITERAL',9,99]],formulas:[['LOCAL_PRIVATE_SENTINEL',7,'=C5+1'],['=LITERAL',9,99]],
  formulaCells:['D5'],numberFormat:[['General','0.00','0.00'],['@','General','General']],
  properties:[[{format:{font:{name:'Arial',bold:true,size:12},fill:{color:'#FFF000'},wrapText:true,borders:{bottom:{style:'Continuous',weight:'Medium',color:'#000000'}}}},{},{}],[{},{},{}]],
  rowHeights:[24,30],columnWidths:[60,90,120]});
function read(snapshot: SheetSnapshot) {
  const output = buildBeforeReviewWorkbook([snapshot], 20000, 8388608, 'EB_'+'a'.repeat(20), snapshot.name);
  const files = readSeedEntries(output.base64), parser = new DOMParser();
  const sheet = parser.parseFromString(files['xl/worksheets/sheet1.xml'],'application/xml');
  const styles = parser.parseFromString(files['xl/styles.xml'],'application/xml');
  expect(sheet.querySelector('parsererror')).toBeNull(); expect(styles.querySelector('parsererror')).toBeNull();
  return {output,files,sheet,styles};
}
describe('execution-before OOXML workbook', () => {
  it('keeps exact saved automatic height instead of persisting the rounded host measurement', () => {
    const snapshot = source(); snapshot.rowHeights = [17.75,30];
    snapshot.layout = {standardHeight:13.5,standardWidth:9,standardColumns:[],standardRows:[false,false],
      savedRows:[{height:17.65,customHeight:false,hidden:false},{height:30,customHeight:true,hidden:false}]};
    const {sheet} = read(snapshot);
    expect(sheet.querySelector('row[r="5"]')?.getAttribute('ht')).toBe('17.65');
    expect(sheet.querySelector('row[r="5"]')?.hasAttribute('customHeight')).toBe(false);
    expect(sheet.querySelector('row[r="6"]')?.getAttribute('customHeight')).toBe('1');
  });
  it('does not infer solid white from a color without a fill-pattern witness', () => {
    const snapshot = source(); snapshot.properties[0][0] = {format:{fill:{color:'#FFFFFF'}}};
    const {styles,sheet} = read(snapshot);
    const index = Number(sheet.querySelector('c[r="B5"]')?.getAttribute('s'));
    expect(styles.querySelector('cellXfs')!.children[index].getAttribute('fillId')).toBe('0');
    snapshot.properties[0][0] = {format:{fill:{color:'#FFFFFF',pattern:'Solid'}}};
    const explicit = read(snapshot);
    const explicitIndex = Number(explicit.sheet.querySelector('c[r="B5"]')?.getAttribute('s'));
    expect(explicit.styles.querySelector('cellXfs')!.children[explicitIndex].getAttribute('fillId')).not.toBe('0');
  });
  it('keeps the Normal font, measured column widths and inherited row heights on the before sheet', () => {
    const snapshot = source();
    snapshot.layout = {normalFont:{name:'Carlito',size:11,bold:false,italic:false}, standardHeight:13.5,
      standardWidth:8.43, standardColumnPoints:54, standardColumns:[true,false,false], standardRows:[true,false]};
    snapshot.columnWidths = [54,138,72];
    snapshot.rowHeights = [13.5,14];
    const files = readSeedEntries(buildBeforeReviewWorkbook([snapshot],20000,8388608,'EB_'+'d'.repeat(20),'Ledger').base64);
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
    const files = readSeedEntries(buildBeforeReviewWorkbook([snapshot],20000,8388608,'EB_'+'d'.repeat(20),'Ledger').base64);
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
    const result=buildBeforeReviewWorkbook([snapshot],20000,8388608,'EB_'+'c'.repeat(20),'上下文');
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
    const {sheet}=read(snapshot);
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
    const result = buildBeforeReviewWorkbook(snapshots, 20000, 8388608, 'EB_' + 'b'.repeat(20), '结果3');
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
    expect(() => buildBeforeReviewWorkbook(snapshots, 10, 8388608, 'EB_'+'b'.repeat(20), '结果1')).toThrow('限额');
  });
  it.each(['结果1', '结果2', '结果3', '结果 & 对照'])('keeps the visible sheet name %s and hides the ownership nonce', name => {
    const nonce = 'EB_' + 'a'.repeat(20);
    const result = buildBeforeReviewWorkbook([{...source(), name}], 20000, 8388608, nonce, name);
    const files = readSeedEntries(result.base64);
    const workbook = new DOMParser().parseFromString(files['xl/workbook.xml'], 'application/xml');
    expect(workbook.querySelector('parsererror')).toBeNull();
    expect(workbook.querySelector('sheet')?.getAttribute('name')).toBe(name);
    expect(workbook.querySelectorAll('sheet')).toHaveLength(1);
    expect(workbook.querySelector('definedName')?.getAttribute('name')).toBe('_EB_ReviewCopyId');
    expect(workbook.querySelector('definedName')?.getAttribute('hidden')).toBe('1');
    expect(workbook.querySelector('definedName')?.textContent).toBe(`"${nonce}"`);
  });
  it('rejects excessive bounds, bytes, and invalid cell values before opening', () => {
    const nonce = 'EB_' + 'a'.repeat(20);
    const build = (snapshot: SheetSnapshot, maxBytes = 8388608) =>
      buildBeforeReviewWorkbook([snapshot], 6, maxBytes, nonce, snapshot.name);
    expect(() => build({...source(), address: 'B5:E6'})).toThrow('限额');
    expect(() => build(source(), 10)).toThrow('限额');
    const snapshot = source();
    snapshot.values[0][0] = Infinity;
    expect(() => build(snapshot)).toThrow('非有限');
    snapshot.values[0][0] = String.fromCharCode(1);
    expect(() => build(snapshot)).toThrow('控制字符');
  });

  describe('change-region marks on the before copy', () => {
    const nonce = 'EB_' + 'a'.repeat(20);
    const buildRaw = (marks: Parameters<typeof buildBeforeReviewWorkbook>[5]) =>
      buildBeforeReviewWorkbook([source()], 20000, 8388608, nonce, 'Ledger', marks);
    const build = (marks: Parameters<typeof buildBeforeReviewWorkbook>[5]) => readSeedEntries(buildRaw(marks).base64);
    const sheetOf = (files: Record<string, string>) =>
      new DOMParser().parseFromString(files['xl/worksheets/sheet1.xml'], 'application/xml');
    const stylesOf = (files: Record<string, string>) =>
      new DOMParser().parseFromString(files['xl/styles.xml'], 'application/xml');
    const dxfOf = (files: Record<string, string>, id: string) =>
      stylesOf(files).querySelectorAll('dxfs > dxf')[Number(id)];

    it('marks the changed region as conditional formatting, not as cell fill', () => {
      const plain = sheetOf(build([]));
      const marked = buildRaw([{sheet: 'Ledger', range: 'D6', style: 'fill+border'}]);
      const files = readSeedEntries(marked.base64);
      const sheet = sheetOf(files);
      if (process.env.EB_REVIEW_COPY_EVIDENCE_DIR)
        writeFileSync(join(process.env.EB_REVIEW_COPY_EVIDENCE_DIR, 'marked-copy.xlsx'), Buffer.from(marked.base64, 'base64'));
      const formatting = sheet.querySelectorAll('conditionalFormatting');
      expect(formatting).toHaveLength(1);
      expect(formatting[0]!.getAttribute('sqref')).toBe('D6');
      const rule = formatting[0]!.querySelector('cfRule')!;
      expect(rule.getAttribute('type')).toBe('expression');
      expect(rule.getAttribute('priority')).toBe('1');
      expect(rule.querySelector('formula')?.textContent).toBe('TRUE');
      // 与右侧原表同一套配色；底色画在 dxf 上，删除标记即随之消失。
      const dxf = dxfOf(files, rule.getAttribute('dxfId')!)!;
      expect(dxf.querySelector('patternFill > bgColor')?.getAttribute('rgb')).toBe('FFFFF3B0');
      for (const side of ['left', 'right', 'top', 'bottom'])
        expect(dxf.querySelector(`border > ${side}`)?.getAttribute('style')).toBe('thin');
      expect(dxf.querySelector('border > left > color')?.getAttribute('rgb')).toBe('FFB8860B');
      // 单元格自己的样式一格都没动（副本记录的执行前格式证据不受影响）。
      const cells = (root: Document) => Array.from(root.querySelectorAll('c')).map(cell => cell.getAttribute('s'));
      expect(cells(sheet)).toEqual(cells(plain));
    });

    it('paints only the border where the plan changes the fill, and gives each mark its own priority', () => {
      const files = build([{sheet: 'Ledger', range: 'C5', style: 'border-only'},
        {sheet: 'Ledger', range: 'B5:C6', style: 'fill+border'}]);
      const rules = sheetOf(files).querySelectorAll('cfRule');
      expect(Array.from(rules, rule => rule.getAttribute('priority'))).toEqual(['1', '2']);
      const borderOnly = dxfOf(files, rules[0]!.getAttribute('dxfId')!)!;
      expect(borderOnly.querySelector('patternFill')).toBeNull();
      expect(borderOnly.querySelector('border > top')).not.toBeNull();
      const withFill = dxfOf(files, rules[1]!.getAttribute('dxfId')!)!;
      expect(withFill.querySelector('patternFill > bgColor')?.getAttribute('rgb')).toBe('FFFFF3B0');
    });

    it('marks each sheet separately and never marks a region it cannot parse', () => {
      const sources: SheetSnapshot[] = [source(), {...source(), name: '明细', id: 'other'}];
      const files = readSeedEntries(buildBeforeReviewWorkbook(sources, 20000, 8388608, nonce, 'Ledger', [
        {sheet: 'Ledger', range: 'D6', style: 'fill+border'},
        {sheet: '明细', range: 'C5', style: 'fill+border'},
        {sheet: '明细', range: '整列', style: 'fill+border'}
      ]).base64);
      const first = sheetOf(files);
      const second = new DOMParser().parseFromString(files['xl/worksheets/sheet2.xml'], 'application/xml');
      expect(first.querySelectorAll('conditionalFormatting')).toHaveLength(1);
      expect(second.querySelectorAll('conditionalFormatting')).toHaveLength(1);
      expect(second.querySelector('conditionalFormatting')?.getAttribute('sqref')).toBe('C5');
      // 读不懂的区域跳过：宁可不标，也不写出一份 Excel 打不开的副本。
      expect(second.querySelectorAll('cfRule')).toHaveLength(1);
    });
  });
});
