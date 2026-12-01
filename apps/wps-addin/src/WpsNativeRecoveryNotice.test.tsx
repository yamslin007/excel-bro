import {act} from 'react';
import {createRoot, type Root} from 'react-dom/client';
import {afterEach,beforeEach,expect,it,vi} from 'vitest';
import responses from './testFixtures/wpsNativeRecoveryResponses.json';
import {WpsNativeRecoveryNotice} from './WpsNativeRecoveryNotice';
import {openNativeRecoveryReader,readNativeRecoveryLookup,type WpsNativeRecoveryResult} from './wpsNativeSession';

vi.mock('./wpsNativeSession',()=>({RECOVERY_REVIEW_MS:900_000,
  openNativeRecoveryReader:vi.fn(),readNativeRecoveryLookup:vi.fn()}));
(globalThis as {IS_REACT_ACT_ENVIRONMENT?:boolean}).IS_REACT_ACT_ENVIRONMENT=true;
let root:Root|undefined,container:HTMLDivElement;
beforeEach(()=>{vi.useFakeTimers();container=document.createElement('div');document.body.appendChild(container);});
afterEach(async()=>{if(root)await act(async()=>root!.unmount());root=undefined;container.remove();vi.useRealTimers();vi.clearAllMocks();});
async function show(sequence:WpsNativeRecoveryResult[]) {
  const close=vi.fn();let next=0;
  vi.mocked(readNativeRecoveryLookup).mockResolvedValue({executionId:responses.completedPending.executionId,workbookPathHash:'c'.repeat(64)});
  const read=vi.fn(async()=>sequence[Math.min(next++,sequence.length-1)]);
  vi.mocked(openNativeRecoveryReader).mockReturnValue({read,close});
  root=createRoot(container);
  await act(async()=>root!.render(<WpsNativeRecoveryNotice workbookPath="C:/Synthetic/notice.xlsx"/>));
  return {read,close};
}
const noContinue=()=>expect(container.textContent).not.toContain('继续上次任务');

it('keeps the 2/3 receipt after scope withdrawal and stops offering or polling the card',async()=>{
  const {read,close}=await show([responses.partialCardControl,{...responses.partialCardControl,state:'scope_withdrawn',resumeEntryAvailable:false}]);
  await act(async()=>{await vi.advanceTimersByTimeAsync(2700);});
  expect(container.textContent).toContain('工作表授权范围已收窄，本次续写已停止。已完成并核对 2/3 步');
  noContinue();
  expect(read).toHaveBeenCalledTimes(2);
  expect(close).toHaveBeenCalledTimes(1);
});

it('does not render the actual anonymous waiting_native fallback without executionId or progress',async()=>{
  await show([responses.anonymousWaiting]);
  expect(container.querySelector('[role="status"]')).toBeNull();noContinue();
});
it('renders the actual 3/3 completed result as pending review without a continue instruction',async()=>{
  await show([responses.completedPending]);
  expect(container.textContent).toContain('待审阅');expect(container.textContent).toContain('3 / 3');noContinue();
});
it('keeps the legitimate 2/3 card instruction for the separately labelled partial control',async()=>{
  await show([responses.partialCardControl]);
  expect(container.textContent).toContain('2 / 3');expect(container.textContent).toContain('继续上次任务');
});
it('turns a frozen task without a card into verified progress instead of a card instruction',async()=>{
  await show([responses.partialFrozenNoCard]);
  // 数字全部取自服务端那一条：2 步已核实、3 步为主、剩 1 步。
  expect(container.textContent).toContain('已写入并核对 2/3 步，剩余 1 步已暂停。你可以在原表查看已写入的 2 处修改。');
  expect(container.textContent).toContain('本次未提供可自动续写的入口');
  noContinue();
});
it('never claims a card exists when the reply omits resumeEntryAvailable',async()=>{
  await show([{...responses.partialCardControl,resumeEntryAvailable:undefined} as WpsNativeRecoveryResult]);
  expect(container.textContent).toContain('已写入并核对 2/3 步');
  noContinue();
});
it('reports an expired resume entry as stopped, keeping the verified counts',async()=>{
  await show([responses.partialEntryExpired]);
  expect(container.textContent).toContain('2 / 3');
  expect(container.textContent).toContain('本次接续入口已失效，任务已停止。请在原工作簿核对已写入的结果；不会自动重试。');
  noContinue();
});
it('withdraws the card instruction when the next lookup has no task record', async () => {
  await show([responses.partialCardControl, {state: 'unavailable', resumeEntryAvailable: false}]);
  expect(container.textContent).toContain('继续上次任务');
  await act(async () => { await vi.advanceTimersByTimeAsync(900); });
  expect(container.querySelector('[role="status"]')).toBeNull();
});
it('keeps polling the original task after a terminal reply for a different execution', async () => {
  const otherExecution = {...responses.completedPending, executionId: '00000000-0000-4000-8000-000000000002', state: 'confirmed'};
  const {read} = await show([responses.partialCardControl, otherExecution, responses.completedPending]);
  await act(async () => { await vi.advanceTimersByTimeAsync(900); });
  expect(container.querySelector('[role="status"]')).toBeNull();
  await act(async () => { await vi.advanceTimersByTimeAsync(900); });
  expect(read).toHaveBeenCalledTimes(3);
  expect(container.textContent).toContain('待审阅');
});
it('replays the two actual tail response shapes without ever showing a continue instruction',async()=>{
  const {read}=await show([responses.anonymousWaiting,responses.completedPending]);
  expect(container.querySelector('[role="status"]')).toBeNull();noContinue();
  await act(async()=>{await vi.advanceTimersByTimeAsync(900);});
  expect(read).toHaveBeenCalledTimes(2);expect(container.textContent).toContain('待审阅');noContinue();
});
it('replaces a partial-card instruction when the original task reaches the actual completed state',async()=>{
  await show([responses.partialCardControl,responses.completedPending]);
  expect(container.textContent).toContain('继续上次任务');
  await act(async()=>{await vi.advanceTimersByTimeAsync(900);});
  expect(container.textContent).toContain('3 / 3');expect(container.textContent).toContain('待审阅');noContinue();
});
