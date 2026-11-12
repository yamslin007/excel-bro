// @vitest-environment jsdom
import { beforeEach, expect, it, vi } from 'vitest';
import { loadWpsReadonlySelectionAudit, WpsReadonlySelectionAudit } from './wpsReadonlySelectionAudit';
const target = { taskId:'turn-original',book:'independent.xlsx',sheet:'Source',address:'B2:B4' };
beforeEach(() => localStorage.clear());
const read = () => loadWpsReadonlySelectionAudit(localStorage).selections;

it('unavailable storage is explicit, without a zero-read conclusion', () => {
  expect(loadWpsReadonlySelectionAudit()).toMatchObject({storageAvailable:false,selections:[]});
});

it('an open window is pending, never a terminal zero-read verdict', () => {
  new WpsReadonlySelectionAudit(localStorage,target);
  expect(read()[0]).toMatchObject({conclusion:'pending-no-terminal',valueAttempts:0,valueSuccesses:0,hostSetterCalls:null});
});
it('invalidation followed by rejected capture proves zero instrumented getters', () => {
  const audit=new WpsReadonlySelectionAudit(localStorage,target);
  audit.record('listeners-returned');audit.record('invalidated',{reason:'SheetBeforeDelete'});
  audit.record('capture-started');audit.record('capture-completed',{outcome:'rejected'});
  expect(read()[0]).toMatchObject({conclusion:'settled-zero-instrumented-getters',valueAttempts:0,valueSuccesses:0});
});
it('an unfinished capture remains pending even if invalidation was observed', () => {
  const audit=new WpsReadonlySelectionAudit(localStorage,target);
  audit.record('capture-started');audit.record('invalidated',{reason:'pagehide'});
  expect(read()[0]).toMatchObject({conclusion:'pending-no-terminal'});
});
it('a throwing getter is one attempt with unknown outcome, never zero or success', () => {
  const audit=new WpsReadonlySelectionAudit(localStorage,target);
  audit.record('capture-started');audit.record('getter-attempt');audit.record('capture-completed',{outcome:'rejected'});
  expect(read()[0]).toMatchObject({conclusion:'settled-getter-outcome-unknown',valueAttempts:1,valueSuccesses:0});
});
it('export is read-only, projects metadata and cannot leak arbitrary stored rows or host errors', () => {
  const audit=new WpsReadonlySelectionAudit(localStorage,target);
  audit.record('capture-started');audit.record('getter-attempt');audit.record('getter-returned');audit.record('capture-completed',{outcome:'captured'});
  const key=localStorage.key(0)!,raw=JSON.parse(localStorage.getItem(key)!);
  raw.values=[['private-cell-value']];raw.events[0].exception='private-error';raw.events[0].reason='private-error';
  localStorage.setItem(key,JSON.stringify(raw));
  const write=vi.spyOn(Storage.prototype,'setItem');
  const report=read();expect(report[0]).toMatchObject({conclusion:'settled-getters-returned',valueAttempts:1,valueSuccesses:1});
  expect(JSON.stringify(report)).not.toContain('private-');expect(write).not.toHaveBeenCalled();write.mockRestore();
});
it.each(['gap','truncated','malformed'])('%s evidence is unknown, not zero reads', mode => {
  const audit=new WpsReadonlySelectionAudit(localStorage,target);audit.record('disposed');
  const key=localStorage.key(0)!,raw=JSON.parse(localStorage.getItem(key)!);
  if(mode==='gap')raw.events[1].sequence=3;
  if(mode==='truncated')raw.truncated=true;
  if(mode==='malformed')raw.events='broken';
  localStorage.setItem(key,JSON.stringify(raw));
  expect(read()[0]).toMatchObject({valueAttempts:null,valueSuccesses:null});expect(String(read()[0].conclusion)).toContain('unknown');
});
it('separate selection windows never overwrite each other, including retries', () => {
  const a=new WpsReadonlySelectionAudit(localStorage,target),b=new WpsReadonlySelectionAudit(localStorage,target);
  a.record('capture-started');a.record('capture-completed',{outcome:'rejected'});
  b.record('capture-started');b.record('getter-attempt');b.record('getter-returned');b.record('capture-completed',{outcome:'captured'});
  expect(read()).toHaveLength(2);expect(new Set(read().map(item=>item.selection)).size).toBe(2);
  expect(read().map(item=>item.valueAttempts).sort()).toEqual([0,1]);
});
it('lost terminal persistence stays pending and export cannot resume the old read', () => {
  const storage={setItem:(key:string,value:string)=>{if(value.includes('capture-completed'))throw Error('quota');localStorage.setItem(key,value);}};
  const audit=new WpsReadonlySelectionAudit(storage,target);audit.record('capture-started');audit.record('getter-attempt');
  audit.record('getter-returned');audit.record('capture-completed',{outcome:'captured'});
  expect(read()[0]).toMatchObject({conclusion:'pending-no-terminal',valueAttempts:1,valueSuccesses:1});
});
it('bounded journal overflow is explicit unknown, never silently complete', () => {
  const audit=new WpsReadonlySelectionAudit(localStorage,target);
  for(let i=0;i<180;i++)audit.record('duplicate-click');audit.record('disposed');
  expect(read()[0]).toMatchObject({conclusion:'unknown-incomplete-evidence',valueAttempts:null});
});
