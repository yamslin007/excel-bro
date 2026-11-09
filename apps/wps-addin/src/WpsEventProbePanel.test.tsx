import {afterEach,expect,it,vi} from "vitest";
import {cleanup,fireEvent,render,screen,waitFor} from "@testing-library/react";
import {WpsEventProbePanel} from "./WpsEventProbePanel";
import {getWpsApplication} from "./wpsHost";
import {fixture} from "./wpsResume.testHost";
import {copyTextToClipboard} from "../../excel-addin/src/utils";
import {WPS_EVENT_PROBE_STORAGE,WpsReadonlyEventProbe} from "./wpsReadonlyEventProbe";
vi.mock("./wpsHost",async original=>({...await original<typeof import("./wpsHost")>(),getWpsApplication:vi.fn()}));
vi.mock("../../excel-addin/src/utils",()=>({copyTextToClipboard:vi.fn()}));
afterEach(()=>{cleanup();localStorage.removeItem(WPS_EVENT_PROBE_STORAGE);vi.restoreAllMocks();vi.clearAllMocks();vi.unstubAllGlobals();});
it("keeps the original conversation mounted when WebView has no crypto.randomUUID",()=>{
  vi.stubGlobal('crypto',{});
  render(<div><div>原对话仍保留</div><input aria-label="原草稿" defaultValue="保留草稿"/><WpsEventProbePanel disabled={false}/></div>);
  expect(screen.getByText('原对话仍保留')).not.toBeNull();
  expect((screen.getByLabelText('原草稿') as HTMLInputElement).value).toBe('保留草稿');
  expect(screen.getByText('开始事件监听（不读取）')).not.toBeNull();
  expect(getWpsApplication).not.toHaveBeenCalled();
});
it("also tolerates an absent crypto object and a throwing UUID implementation without starting the host",()=>{
  for(const crypto of [undefined,{randomUUID(){throw new Error('unavailable');}}]){
    vi.stubGlobal('crypto',crypto);const view=render(<WpsEventProbePanel disabled={false}/>);
    expect(screen.getByText('开始事件监听（不读取）')).not.toBeNull();
    expect(screen.queryByRole('alert')).toBeNull();view.unmount();
  }
  expect(getWpsApplication).not.toHaveBeenCalled();
});
it("isolates an unexpected diagnostic effect failure and keeps the surrounding draft intact",()=>{
  const consoleError=vi.spyOn(console,'error').mockImplementation(()=>{});
  vi.spyOn(WpsReadonlyEventProbe.prototype,'snapshot').mockImplementation(()=>{throw new Error('diagnostic failure');});
  render(<div><input aria-label="保留中的草稿" defaultValue="原需求"/><WpsEventProbePanel disabled={false}/></div>);
  expect(screen.getByRole('alert').textContent).toContain('原对话与任务未改变');
  expect((screen.getByLabelText('保留中的草稿') as HTMLInputElement).value).toBe('原需求');
  expect(getWpsApplication).not.toHaveBeenCalled();consoleError.mockRestore();
});
it("requires explicit independent-fixture acknowledgement and start, copies full report, reads no host cells",async()=>{
  const f=fixture(),add=vi.fn(),remove=vi.fn();
  vi.mocked(getWpsApplication).mockReturnValue(Object.assign(f.application,{ApiEvent:{AddApiEventListener:add,RemoveApiEventListener:remove}}));
  vi.mocked(copyTextToClipboard).mockResolvedValue(true);
  const range=vi.spyOn(f.application.ActiveWorkbook!.Worksheets.Item(1),"Range");
  const mounted=render(<WpsEventProbePanel disabled={false}/>);
  expect(getWpsApplication).not.toHaveBeenCalled();expect(add).not.toHaveBeenCalled();
  expect((screen.getByText("开始事件监听（不读取）") as HTMLButtonElement).disabled).toBe(true);
  fireEvent.click(screen.getByLabelText("我正在使用独立事件测试簿"));fireEvent.click(screen.getByText("开始事件监听（不读取）"));
  expect(add).toHaveBeenCalledTimes(4);
  fireEvent.click(screen.getByText("记录确认停点（不授权、不读取）"));
  const report=(screen.getByLabelText("只读授权事件报告") as HTMLTextAreaElement).value;
  expect(JSON.parse(report)).toMatchObject({continuity:"unverified",actualReadUtc:null});
  fireEvent.click(screen.getByText("复制事件报告"));await waitFor(()=>expect(copyTextToClipboard).toHaveBeenCalledWith(report));
  fireEvent(window,new Event("pagehide"));expect(JSON.parse((screen.getByLabelText("只读授权事件报告") as HTMLTextAreaElement).value).selectionInvalidated).toBe(true);
  expect(range).not.toHaveBeenCalled();expect(f.writes).toEqual([]);
  mounted.unmount();expect(remove).toHaveBeenCalledTimes(4);
});
