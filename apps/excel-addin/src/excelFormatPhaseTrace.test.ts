import {afterEach, describe, expect, it, vi} from 'vitest';

afterEach(() => { vi.unstubAllEnvs(); vi.unstubAllGlobals(); vi.resetModules(); });
async function fixture(enabled = true) {
  vi.stubEnv('VITE_EXCEL_FORMAT_PHASE_TRACE', enabled ? 'true' : 'false');
  let url = 'file:///independent-test.xlsx', dirty: unknown = false;
  const load = vi.fn(), sync = vi.fn(async () => {});
  const workbook = {load, get isDirty() { return dirty; }, set isDirty(_v) { throw Error('No setter allowed'); }};
  const run = vi.fn(async fn => fn({workbook, sync}));
  const storage = new Map<string,string>();
  vi.stubGlobal('Excel', {run});
  vi.stubGlobal('Office', {context: { document: {get url() {return url;}},
    requirements: {isSetSupported: vi.fn(() => true)} }});
  vi.stubGlobal('localStorage', {setItem: (k:string,v:string) => storage.set(k,v)});
  const trace = await import('./excelFormatPhaseTrace');
  const report = () => JSON.parse(storage.get(trace.FORMAT_PHASE_STORAGE)!);
  return {trace, report, workbook, sync, run, load, storage,
    setDirty: (value:unknown) => {dirty=value;}, setUrl: (value:string) => {url=value;}};
}
describe('opt-in format phase diagnostics', () => {
  it('restricts an acceptance collector to the configured independent workbook', async () => {
    const f = await fixture();
    vi.stubEnv('VITE_EXCEL_FORMAT_PHASE_BOOK', 'E:/independent-test.xlsx');
    vi.stubEnv('VITE_EXCEL_FORMAT_PHASE_COLLECTOR', 'http://127.0.0.1:8913/checkpoint');
    const fetch = vi.fn<typeof globalThis.fetch>().mockResolvedValue({} as Response); vi.stubGlobal('fetch',fetch);
    expect(await f.trace.copyFormatCheckpointReport()).toBeUndefined();
    expect(f.run).not.toHaveBeenCalled(); expect(fetch).not.toHaveBeenCalled();
    f.setUrl('file:///E:/independent-test.xlsx');
    await f.trace.copyFormatCheckpointReport();
    expect(fetch).toHaveBeenCalledTimes(1);
    const body = JSON.parse(String(fetch.mock.calls[0]?.[1]?.body));
    expect(body.isDirty).toBe(false); expect(body.workbookHash).toMatch(/^[0-9a-f]{64}$/);
    expect(body).not.toHaveProperty('identity'); expect(JSON.stringify(body)).not.toContain('independent-test');
    f.setUrl('file:///E:/old-C1.xlsx'); await f.trace.copyFormatCheckpointReport();
    expect(fetch).toHaveBeenCalledTimes(1);
  });
  it('samples before sending without starting a task and preserves the checkpoint at send', async () => {
    const f = await fixture();
    const before = JSON.parse((await f.trace.copyFormatCheckpointReport())!);
    expect(before.request).toBeNull();
    expect(before.checkpoint.observations[0].isDirty).toBe(false);
    expect(f.storage.size).toBe(0);
    f.setDirty(true); f.trace.beginFormatPhaseTrace(); await f.trace.sampleFormatPhase('send-entry');
    expect(f.report().preflight.observations[0].isDirty).toBe(false);
    expect(f.report().observations[0].isDirty).toBe(true);
    expect(JSON.stringify(before)).not.toContain('independent-test.xlsx');
    expect(f.load.mock.calls).toEqual([['isDirty'],['isDirty']]);
  });
  it('coalesces repeated copy clicks and never replaces the request failure', async () => {
    const f = await fixture(); f.trace.beginFormatPhaseTrace();
    f.trace.recordFormatPhaseFailure({code:'FORMAT_SOURCE_NOT_SAVED',diagnostic:null});
    const a=f.trace.copyFormatCheckpointReport(), b=f.trace.copyFormatCheckpointReport();
    expect(a).toBe(b); const result=JSON.parse((await a)!);
    expect(f.run).toHaveBeenCalledTimes(1);
    expect(result.request.failure.code).toBe('FORMAT_SOURCE_NOT_SAVED');
    expect(f.report().failure.code).toBe('FORMAT_SOURCE_NOT_SAVED');
  });
  it('does not export a prior book trace or revive it from storage after refresh', async () => {
    const f = await fixture(); f.trace.beginFormatPhaseTrace();
    await f.trace.copyFormatCheckpointReport(); f.setUrl('file:///other.xlsx');
    const switched=JSON.parse((await f.trace.copyFormatCheckpointReport())!);
    expect(switched.request).toBeNull(); expect(switched.checkpoint.observations).toHaveLength(1);
    vi.resetModules(); const fresh=await import('./excelFormatPhaseTrace');
    const reloaded=JSON.parse((await fresh.copyFormatCheckpointReport())!);
    expect(reloaded.request).toBeNull(); expect(reloaded.checkpoint.observations).toHaveLength(1);
  });
  it('keeps checkpoint API failures and switches unknown without reflecting exception text', async () => {
    const f = await fixture();
    f.sync.mockImplementationOnce(async()=>{f.setUrl('file:///changed.xlsx');});
    const changed=JSON.parse((await f.trace.copyFormatCheckpointReport())!);
    expect(changed.checkpoint.observations[0].isDirty).toBeNull();
    f.sync.mockRejectedValueOnce(Error('private-data'));
    const failed=(await f.trace.copyFormatCheckpointReport())!;
    expect(JSON.parse(failed).checkpoint.observations[0].status).toBe('unknown');
    expect(failed).not.toContain('private-data');
  });
  it('disabled builds add zero host reads and storage writes', async () => {
    const f = await fixture(false); f.trace.beginFormatPhaseTrace();
    expect(await f.trace.copyFormatCheckpointReport()).toBeUndefined();
    await f.trace.sampleFormatPhase('send'); f.trace.queueFormatPhase({workbook:f.workbook} as never,'batch')();
    expect(f.run).not.toHaveBeenCalled(); expect(f.load).not.toHaveBeenCalled(); expect(f.storage.size).toBe(0);
  });
  it('records the first observed dirty boundary without claiming its cause or native Saved', async () => {
    const f = await fixture(); f.trace.beginFormatPhaseTrace(); await f.trace.sampleFormatPhase('send');
    const record = f.trace.queueFormatPhase({workbook:f.workbook} as never,'capture-batch');
    expect(f.sync).toHaveBeenCalledTimes(1); // queue never flushes commands
    f.setDirty(true); record(); f.trace.formatPhaseMarker('native-saved-format-failed','plan-local');
    expect(f.report().observations.map((o:any) => [o.phase,o.isDirty])).toEqual([
      ['send',false],['capture-batch',true],['native-saved-format-failed',null]]);
    expect(f.report().planId).toBe('plan-local');
    expect(JSON.stringify(f.report())).not.toContain('independent-test.xlsx');
    expect(f.load.mock.calls).toEqual([['isDirty'],['isDirty']]);
  });
  it('keeps unsupported, failed and changed-book observations unknown', async () => {
    const f = await fixture(); f.trace.beginFormatPhaseTrace();
    Office.context.requirements.isSetSupported = () => false;
    await f.trace.sampleFormatPhase('unsupported');
    Office.context.requirements.isSetSupported = () => true;
    f.sync.mockRejectedValueOnce(Error('private path and secret must not be exported'));
    await f.trace.sampleFormatPhase('failed');
    const record = f.trace.queueFormatPhase({workbook:f.workbook} as never,'changed');
    f.setUrl('file:///another.xlsx'); record();
    expect(f.report().observations.every((o:any) => o.status === 'unknown' && o.isDirty === null)).toBe(true);
    expect(JSON.stringify(f.report())).not.toContain('secret');
  });
  it('does not mix a previous request or revive it after module reload', async () => {
    const f = await fixture(); f.trace.beginFormatPhaseTrace();
    const stale = f.trace.queueFormatPhase({workbook:f.workbook} as never,'stale');
    const oldRun = f.report().run; f.trace.beginFormatPhaseTrace(); stale();
    expect(f.report().run).not.toBe(oldRun); expect(f.report().observations).toEqual([]);
    vi.resetModules(); const fresh = await import('./excelFormatPhaseTrace');
    await fresh.sampleFormatPhase('refresh'); expect(f.run).not.toHaveBeenCalled();
  });
  it('storage failure never blocks and nonboolean is unknown', async () => {
    const f = await fixture(); f.trace.beginFormatPhaseTrace(); f.setDirty(undefined);
    await f.trace.sampleFormatPhase('missing'); expect(f.report().observations[0].status).toBe('unknown');
    vi.stubGlobal('localStorage',{setItem:()=>{throw Error('unavailable');}});
    await expect(f.trace.sampleFormatPhase('blocked-storage')).resolves.toBeUndefined();
  });
});
