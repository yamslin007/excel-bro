import { describe, expect, it } from 'vitest';
import { missingQuerySources, querySourceNames, sameQueryReadTarget, verifySourceSelection } from './sourceAuthorization';
describe('structured source authorization', () => {
  const fileRef = {};
  const baseline = {fileKey:'book:1', fileRef, name:'Book', sheets:[{id:'a',name:'Source'},{id:'b',name:'Current'}], selected:['b']};
  it('keeps query targets separate from consent, without parsing prose', () => {
    expect(querySourceNames({sheets:['Source'],range:'B2:B4'}, ['Source','Current'])).toEqual(['Source']);
    expect(missingQuerySources(['Source'],['Current'])).toEqual(['Source']);
    expect(querySourceNames({range:"'Source'!B2:B4"}, ['Source'])).toEqual(['Source']);
    expect(querySourceNames({}, ['Source','Current'])).toEqual([]);
    expect(() => querySourceNames({sheets:['Other']},['Source'])).toThrow();
  });
  it('requires explicit inclusion and rejects workbook or same-name replacement', () => {
    expect(verifySourceSelection(baseline,baseline,['Source'])).toContain('尚未选择');
    expect(verifySourceSelection(baseline,{...baseline,selected:['a','b']},['Source'])).toBeNull();
    expect(verifySourceSelection(baseline,{...baseline,selected:['a'],fileRef:{}},['Source'])).toContain('工作簿');
    expect(verifySourceSelection(baseline,{...baseline,selected:['x'],sheets:[{id:'x',name:'Source'}]},['Source'])).toContain('身份');
  });
  it('does not turn two authorized sheets into two queried sheets', () => {
    const query={sheets:['Source'],range:'B2:B4'};
    expect(sameQueryReadTarget(query,{sheets:['Source'],range:'Source!B2:B4'},['Source','Current'])).toBe(true);
    expect(sameQueryReadTarget(query,{sheets:['Current'],range:'B2:B4'},['Source','Current'])).toBe(false);
    expect(sameQueryReadTarget(query,{sheets:['Source'],range:'B1:B4'},['Source','Current'])).toBe(false);
  });
});
