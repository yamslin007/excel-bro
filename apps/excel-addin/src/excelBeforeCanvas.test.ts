// @vitest-environment jsdom
import {afterEach,describe,expect,it,vi} from 'vitest';
import {createOfficeTestHost,installOfficeTestHost} from './officeTestHost';
import {captureExcelBeforeResult,showExcelBeforeResult,switchExcelBeforeComparison,activateExcelBeforeComparison,suspendExcelBeforeComparison} from './excelNativeComparison';
import {currentOfficeWorkbookIdentity} from './excel';
import type {AnalysisPlan} from './contracts';
import {readSeedEntries} from './nativeReviewTestHelpers';
const bridge=vi.hoisted(()=>({prepare:vi.fn(),arrange:vi.fn(),select:vi.fn(),viewing:vi.fn()}));
vi.mock('./excelWindowLayout',()=>({prepareLocalExcelWindows:bridge.prepare,arrangeLocalExcelWindows:bridge.arrange,
  selectLocalExcelCopySheet:bridge.select,setLocalExcelCopyViewing:bridge.viewing}));
const plan=(sheet:string,range='B2'):AnalysisPlan=>({id:'canvas',title:'test',summary:'',assumptions:[],warnings:[],
  actions:[{type:'writeValues',sheet,range,values:[[15]]}]});
afterEach(()=>vi.unstubAllGlobals());
describe('before canvas through host capture and the actual multi-sheet producer',()=>{
  it('keeps three titles and true blank B2 across open, switch and resume without business setters',async()=>{
    const names=['结果1','结果2','结果3'];
    const h=createOfficeTestHost({url:'file:///E:/new-canvas.xlsx',sheets:names.map((name,i)=>({name,values:[[ `target-${i+1}` ]]}))});
    installOfficeTestHost(h);
    bridge.prepare.mockResolvedValue({token:'T'.repeat(43),layoutVersion:3});
    bridge.arrange.mockResolvedValue({status:'arranged',synchronousScrolling:'enabled'});
    bridge.select.mockResolvedValue({status:'selected'}); bridge.viewing.mockResolvedValue({status:'arranged'});
    const request={...plan('结果1'),actions:names.map(sheet=>plan(sheet).actions[0])};
    const before=await captureExcelBeforeResult(request,names);
    if(!('sheets' in before))throw Error('no before snapshots');
    expect(before.sheets.map(s=>[s.values[0][0],s.values[1][1]])).toEqual([['target-1',null],['target-2',null],['target-3',null]]);
    // Changes after the historical capture must never be used to rebuild a before image.
    h.setCell('结果3','B2',15); h.resetWrites();
    const session=await showExcelBeforeResult(before,currentOfficeWorkbookIdentity()!,request,names,'结果3');
    const entries=h.seedEntries(0);
    names.forEach((name,i)=>{
      const xml=new DOMParser().parseFromString(entries[`xl/worksheets/sheet${i+1}.xml`],'application/xml');
      expect(xml.querySelector('c[r="A1"] t')?.textContent).toBe(`target-${i+1}`);
      expect(xml.querySelector('c[r="B2"]')?.getAttribute('t')).toBeNull();
      expect(xml.querySelector('c[r="B2"] v')).toBeNull();
      expect(xml.querySelector('sheetView')?.getAttribute('topLeftCell')).toBe('A1');
    });
    await switchExcelBeforeComparison(session,'结果1'); await switchExcelBeforeComparison(session,'结果3');
    await suspendExcelBeforeComparison(session); await activateExcelBeforeComparison(session);
    expect(h.createWorkbookCalls()).toHaveLength(1); expect(h.originalWrites()).toEqual([]);
    expect(h.cell('结果3','B2')).toBe(15);
    expect(bridge.select).toHaveBeenLastCalledWith(currentOfficeWorkbookIdentity(),'结果3',session.copySheetName,
      {focusRow:2,focusColumn:2,topRow:1,leftColumn:1});
  });
  it('captures distant local context, formulas as cached values, merges, dimensions, styled blanks and zero',async()=>{
    const rows=Array.from({length:42},()=>Array<string|number|null>(14).fill(null));
    rows[0][0]='Context ledger'; rows[36][10]='Local section';rows[38][11]=5;rows[40][11]=0;
    const h=createOfficeTestHost({url:'file:///E:/rich-context.xlsx',sheets:[{name:'Context',values:rows}],mergedAddresses:['K37:N37']});
    installOfficeTestHost(h); h.setCell('Context','M39','=L39*2',{asFormula:true});
    h.setCellStyle('Context','L41',{fillColor:'#DDEEFF'}); h.setRowHeight('Context',36,24);h.setColumnWidth('Context',10,90);
    h.resetWrites();
    const before=await captureExcelBeforeResult(plan('Context','M40'),['Context']);
    if('sheets' in before || 'comparisonUnavailable' in before)throw Error('no canvas');
    expect(before.values[39][12]).toBeNull(); expect(before.values[40][11]).toBe(0);
    expect(before.capturedFormulas?.[38][12]).toBe('=L39*2'); expect(before.formulaCells).toEqual([]);
    expect(before.mergedAreas).toEqual(['K37:N37']); expect(before.rowHeights[36]).toBe(24);expect(before.columnWidths[10]).toBe(90);
    expect(h.originalWrites()).toEqual([]);
  });
});
