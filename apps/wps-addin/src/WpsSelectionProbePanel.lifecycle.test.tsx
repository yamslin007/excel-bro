import {afterEach,expect,it,vi} from "vitest";
import {act,cleanup,fireEvent,render,screen,waitFor} from "@testing-library/react";
import {WpsSelectionProbePanel} from "./WpsSelectionProbePanel";
import {getWpsApplication,type WpsApplication} from "./wpsHost";
import {copyTextToClipboard} from "../../excel-addin/src/utils";
import {WpsReadonlySelectionAudit} from './wpsReadonlySelectionAudit';
vi.mock("./wpsHost",()=>({getWpsApplication:vi.fn()}));
vi.mock("../../excel-addin/src/utils",()=>({copyTextToClipboard:vi.fn()}));
afterEach(()=>{cleanup();localStorage.clear();vi.clearAllMocks();});
it('existing copy exports current normal-panel metadata without triggering a probe or host read',async()=>{
 const host=vi.fn();vi.mocked(getWpsApplication).mockImplementation(host);
 vi.mocked(copyTextToClipboard).mockResolvedValue(true);
 const audit=new WpsReadonlySelectionAudit(localStorage,{taskId:'turn-original',book:'independent.xlsx',sheet:'Source',address:'B2:B4'});
 render(<WpsSelectionProbePanel disabled={false}/>);
 // Evidence can arrive from another adapter/pane after the export component mounted.
 audit.record('invalidated',{reason:'SheetBeforeDelete'});audit.record('disposed');
 fireEvent.click(screen.getByRole('button',{name:'复制逐次报告'}));
 await waitFor(()=>expect(copyTextToClipboard).toHaveBeenCalledTimes(1));
 const report=JSON.parse(vi.mocked(copyTextToClipboard).mock.calls[0][0]);
 expect(report.normalPanelReadAudit.selections[0]).toMatchObject({taskId:'turn-original',valueAttempts:0,valueSuccesses:0,conclusion:'settled-zero-instrumented-getters',hostSetterCalls:null});
 expect(host).not.toHaveBeenCalled();
 expect(screen.queryByText('完成本次探针读取（一次）')).toBeNull();
});
it("normal DEV panel persists the pre-read checkpoint; refresh only displays old terminal records",async()=>{
 let reads=0,calls=0;
 const callbacks=new Map<string,()=>void>();
 const application={Version:"12.0",ActiveWorkbook:{Name:"SEL5-refresh.xlsx"},
  ApiEvent:{AddApiEventListener:(name:string,cb:()=>void)=>{callbacks.set(name,cb);},RemoveApiEventListener:(name:string)=>{callbacks.delete(name);}},
  InputBox:function(this:unknown){expect(this).toBe(application);calls++;return {Address:"$B$2:$B$4",Rows:{Count:3},Columns:{Count:1},
   Parent:{Name:"综合票房",Parent:{Name:"SEL5-refresh.xlsx"}},get Value2(){reads++;return [[17.125],[-28.75],[309.5]];}};}};
 vi.mocked(getWpsApplication).mockReturnValue(application as unknown as WpsApplication);vi.mocked(copyTextToClipboard).mockResolvedValue(true);
 const view=render(<WpsSelectionProbePanel disabled={false}/>);
 fireEvent.click(screen.getByLabelText("我正在使用可丢弃的独立测试工作簿"));fireEvent.click(screen.getByText("触发选区框（InputBox Type=8）"));
 expect(screen.getByRole("status",{name:"读取前停点"})).not.toBeNull();expect(reads).toBe(0);
 fireEvent.click(screen.getByText("复制逐次报告"));await waitFor(()=>expect(copyTextToClipboard).toHaveBeenCalledTimes(1));
 const pending=JSON.parse(vi.mocked(copyTextToClipboard).mock.calls[0][0]);expect(pending.attempts[0].conclusion).toBe("unknown");
 view.unmount();render(<WpsSelectionProbePanel disabled={false}/>);
 expect(screen.queryByText("完成本次探针读取（一次）")).toBeNull();expect(reads).toBe(0);expect(calls).toBe(1);
 fireEvent.click(screen.getByText("复制逐次报告"));await waitFor(()=>expect(copyTextToClipboard).toHaveBeenCalledTimes(2));
 const after=JSON.parse(vi.mocked(copyTextToClipboard).mock.calls[1][0]);expect(after.attempts[0].conclusion).toBe("invalidated-zero-read");
 expect(after.reports[0].range.valueAttempts).toBe(0);
});
it("explicit checkpoint completion reads once; rerender/copy/double click never repeats it",()=>{
 let reads=0;const app={ActiveWorkbook:{Name:"SEL1-positive.xlsx"},ApiEvent:{AddApiEventListener:()=>{},RemoveApiEventListener:()=>{}},
  InputBox:()=>({Address:"$B$2:$B$4",Rows:{Count:3},Columns:{Count:1},Parent:{Name:"综合票房",Parent:{Name:"SEL1-positive.xlsx"}},
   get Value2(){reads++;return [[17.125],[-28.75],[309.5]];}})};
 vi.mocked(getWpsApplication).mockReturnValue(app as unknown as WpsApplication);const view=render(<WpsSelectionProbePanel disabled={false}/>);
 fireEvent.click(screen.getByLabelText("我正在使用可丢弃的独立测试工作簿"));fireEvent.click(screen.getByText("触发选区框（InputBox Type=8）"));
 const finish=screen.getByText("完成本次探针读取（一次）");fireEvent.click(finish);fireEvent.click(finish);view.rerender(<WpsSelectionProbePanel disabled={false}/>);
 expect(reads).toBe(1);expect(screen.getByText("1/1")).not.toBeNull();
});

it("copies updated terminal evidence repeatedly with a stable button and an exposed report",async()=>{
 let reads=0,calls=0;const callbacks=new Map<string,()=>void>();
 const app={ActiveWorkbook:{Name:"SEL6-replace-source-v4.xlsx"},ApiEvent:{AddApiEventListener:(n:string,cb:()=>void)=>callbacks.set(n,cb),RemoveApiEventListener:(n:string)=>callbacks.delete(n)},
 InputBox:()=>{calls++;return {Address:"$B$2:$B$4",Rows:{Count:3},Columns:{Count:1},Parent:{Name:"综合票房",Parent:{Name:"SEL6-replace-source-v4.xlsx"}},get Value2(){reads++;return [[17.125],[-28.75],[309.5]];}};}};
 vi.mocked(getWpsApplication).mockReturnValue(app as unknown as WpsApplication);vi.mocked(copyTextToClipboard).mockResolvedValue(true);
 render(<WpsSelectionProbePanel disabled={false}/>);fireEvent.click(screen.getByLabelText("我正在使用可丢弃的独立测试工作簿"));fireEvent.click(screen.getByText("触发选区框（InputBox Type=8）"));
 fireEvent.click(screen.getByRole("button",{name:"复制逐次报告"}));await waitFor(()=>expect(copyTextToClipboard).toHaveBeenCalledTimes(1));
 const button=screen.getByRole("button",{name:"复制逐次报告"}) as HTMLButtonElement;await waitFor(()=>expect(button.disabled).toBe(false));
 act(()=>callbacks.get("SheetBeforeDelete")!());fireEvent.click(button);await waitFor(()=>expect(copyTextToClipboard).toHaveBeenCalledTimes(2));
 const second=JSON.parse(vi.mocked(copyTextToClipboard).mock.calls[1][0]);expect(second.attempts[0].conclusion).toBe("invalidated-zero-read");expect(second.events.filter((e:{kind:string})=>e.kind==="started")).toHaveLength(1);
 expect(reads).toBe(0);expect(calls).toBe(1);
 const report=screen.getByRole("textbox",{name:"选区探测报告"}) as HTMLTextAreaElement;expect(report.closest('[aria-label="选区探测逐次结果"]')).toBeNull();expect(report.closest("details")?.querySelector("summary")?.textContent).toContain("原生选区返回探测");
 expect(JSON.parse(report.value).attempts[0].conclusion).toBe("invalidated-zero-read");
});
