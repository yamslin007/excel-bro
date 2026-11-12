import {afterEach,expect,it,vi} from "vitest";
import {cleanup,fireEvent,render,screen,waitFor} from "@testing-library/react";
import {fixture} from "./wpsResume.testHost";
import {probeWpsInputRead} from "./wpsInputReadDiagnostics";
import {WpsInputReadProbe} from "./WpsInputReadProbe";
import {getWpsApplication} from "./wpsHost";
import {copyTextToClipboard} from "../../excel-addin/src/utils";
vi.mock("./wpsHost",async original=>({...await original<typeof import("./wpsHost")>(),getWpsApplication:vi.fn()}));
vi.mock("../../excel-addin/src/utils",()=>({copyTextToClipboard:vi.fn()}));
afterEach(()=>{cleanup();vi.clearAllMocks();});
function sample() {const f=fixture();const s=f.application.ActiveWorkbook!.Worksheets.Item(1);s.SId="secret-stable-id";[2,3,4].forEach((r,i)=>f.cells.set(`Source!B${r}`,[17.125,-28.75,309.5][i]));return {...f,source:s};}
it("puts event entry first in a bounded, keyboard-focusable diagnostic scroller without reading the host",()=>{
 const view=render(<WpsInputReadProbe indexes={()=>[]} disabled={false}/>);
 const region=screen.getByRole("region",{name:"开发诊断滚动区",hidden:true});
 expect(region.style.maxHeight).toBe("min(32vh, 260px)");expect(region.style.overflowY).toBe("auto");
 expect(region.tabIndex).toBe(0);expect(region.firstElementChild?.querySelector('summary')?.textContent).toBe("只读授权事件实验（仅独立测试簿）");
 expect(getWpsApplication).not.toHaveBeenCalled();expect(view.container.querySelector('textarea:not([readonly])')).toBeNull();expect(view.container.querySelector('textarea[aria-label="选区探测报告"]')).not.toBeNull();
});
it("runs the real production reader but reports only scalar capability/shape facts, with zero writes",()=>{
 const f=sample();const before=[...f.cells.entries()];const report=probeWpsInputRead(f.application,[1,2],"Source","B2:B4");
 expect(report).toMatchObject({outcome:"ok",stableIdAccepted:true,rows:3,columns:1,boundsMatch:true,valuesComplete:true,productionReaderPassed:true});
 const json=JSON.stringify(report);for(const secret of ["secret-stable-id","Source","Target","private-source","17.125","28.75","309.5"])expect(json).not.toContain(secret);
 expect([...f.cells.entries()]).toEqual(before);expect(f.writes).toEqual([]);
});
it.each([undefined,0,"",NaN])("reports unusable SId %s without manufacturing identity or allowing the reader",id=>{
 const f=sample();f.source.SId=id;const report=probeWpsInputRead(f.application,[1,2],"Source","B2:B4");
 expect(report.stableIdAccepted).toBe(false);expect(report.productionReaderPassed).toBe(false);expect(f.writes).toEqual([]);
});
it("rejects unauthorized or oversized input before reading its values",()=>{
 const f=sample(),range=vi.spyOn(f.source,"Range");
 expect(probeWpsInputRead(f.application,[2],"Source","B2:B4").outcome).toBe("refused");expect(range).not.toHaveBeenCalled();
 expect(probeWpsInputRead(f.application,[1,2],"Source","A1:XFD1048576").outcome).toBe("refused");expect(range).not.toHaveBeenCalled();
});
it("identifies a host boundary/shape failure and never pads it into a successful read",()=>{
 const f=sample(),original=f.source.Range!;f.source.Range=(a,b)=>new Proxy(original(a,b),{get(r,k){return k==="Value2"?[[17.125]]:Reflect.get(r,k);}});
 expect(probeWpsInputRead(f.application,[1,2],"Source","B2:B4")).toMatchObject({boundsMatch:true,valuesComplete:false,productionReaderPassed:false,outcome:"refused"});expect(f.writes).toEqual([]);
});
it("does not expose host exception messages or turn a throwing getter into success",()=>{
 const f=sample();Object.defineProperty(f.source,"SId",{get(){throw new Error("C:/private/path secret-value");}});
 const report=probeWpsInputRead(f.application,[1,2],"Source","B2:B4");expect(report).toMatchObject({phase:"identity",outcome:"host-threw",productionReaderPassed:false});expect(JSON.stringify(report)).not.toContain("private");expect(f.writes).toEqual([]);
});
it("requires an explicit user action, then rechecks current authorization before region reads",()=>{
 const f=sample();vi.mocked(getWpsApplication).mockReturnValue(f.application);let indexes=[1,2];const range=vi.spyOn(f.source,"Range");
 render(<WpsInputReadProbe indexes={()=>indexes} disabled={false}/>);expect(range).not.toHaveBeenCalled();
 fireEvent.click(screen.getByText("加载已授权工作表"));expect(range).not.toHaveBeenCalled();
 fireEvent.change(screen.getByLabelText("诊断来源区域"),{target:{value:"B2:B4"}});indexes=[2];
 fireEvent.click(screen.getByText("生成读取诊断（只读）"));expect(range).not.toHaveBeenCalled();expect((screen.getByLabelText("读取诊断报告") as HTMLTextAreaElement).value).toContain('"outcome": "refused"');expect(f.writes).toEqual([]);
});

it("copies the complete existing report without another host read or write",async()=>{
 const f=sample();vi.mocked(getWpsApplication).mockReturnValue(f.application);vi.mocked(copyTextToClipboard).mockResolvedValue(true);
 const range=vi.fn(f.source.Range!);f.source.Range=range;render(<WpsInputReadProbe indexes={()=>[1,2]} disabled={false}/>);
 expect(screen.queryByText("复制诊断")).toBeNull();
 fireEvent.click(screen.getByText("加载已授权工作表"));fireEvent.change(screen.getByLabelText("诊断来源区域"),{target:{value:"B2:B4"}});
 fireEvent.click(screen.getByText("生成读取诊断（只读）"));
 const report=(screen.getByLabelText("读取诊断报告") as HTMLTextAreaElement).value;const reads=range.mock.calls.length;
 expect(JSON.parse(report).productionReaderPassed).toBe(true);
 fireEvent.click(screen.getByText("复制诊断"));await waitFor(()=>expect(screen.getByRole("status").textContent).toBe("已复制完整诊断"));
 expect(copyTextToClipboard).toHaveBeenCalledWith(report);expect(range.mock.calls.length).toBe(reads);expect(f.writes).toEqual([]);
});

it("reports clipboard failure honestly and selects the entire readonly fallback without scrolling",async()=>{
 const f=sample();vi.mocked(getWpsApplication).mockReturnValue(f.application);vi.mocked(copyTextToClipboard).mockResolvedValue(false);
 render(<WpsInputReadProbe indexes={()=>[1,2]} disabled={false}/>);fireEvent.click(screen.getByText("加载已授权工作表"));
 fireEvent.change(screen.getByLabelText("诊断来源区域"),{target:{value:"B2:B4"}});fireEvent.click(screen.getByText("生成读取诊断（只读）"));
 fireEvent.click(screen.getByText("复制诊断"));await waitFor(()=>expect(screen.getByRole("status").textContent).toContain("复制未成功"));
 const report=screen.getByLabelText("读取诊断报告") as HTMLTextAreaElement;fireEvent.focus(report);
 expect(report.readOnly).toBe(true);expect(report.selectionStart).toBe(0);expect(report.selectionEnd).toBe(report.value.length);expect(f.writes).toEqual([]);
});

it("captures two explicitly selected sheets only on click, and copies identity observations without another read",async()=>{
 const f=sample();vi.mocked(getWpsApplication).mockReturnValue(f.application);vi.mocked(copyTextToClipboard).mockResolvedValue(true);
 const range=vi.fn(f.source.Range!);f.source.Range=range;render(<WpsInputReadProbe indexes={()=>[1,2]} disabled={false}/>);
 expect(range).not.toHaveBeenCalled();fireEvent.click(screen.getByText("加载已授权工作表"));
 fireEvent.change(screen.getByLabelText("诊断来源区域"),{target:{value:"B2:B4"}});
 fireEvent.change(screen.getByLabelText("诊断目标工作表"),{target:{value:"Target"}});
 fireEvent.click(screen.getByText("生成双表身份报告（只读）"));
 const report=(screen.getByLabelText("读取诊断报告") as HTMLTextAreaElement).value;
 expect(JSON.parse(report)).toMatchObject({purpose:"observation-only-not-recovery-evidence",outcome:"observed"});
 expect(JSON.parse(report).sheets.map((s:{name:string})=>s.name)).toEqual(["Source","Target"]);
 const reads=range.mock.calls.length;fireEvent.click(screen.getByText("复制诊断"));
 await waitFor(()=>expect(copyTextToClipboard).toHaveBeenCalledWith(report));expect(range.mock.calls.length).toBe(reads);expect(f.writes).toEqual([]);
});

it("runs the session-reference diagnostic without needing an area, querying values, or changing consent",async()=>{
 const f=sample();vi.mocked(getWpsApplication).mockReturnValue(f.application);vi.mocked(copyTextToClipboard).mockResolvedValue(true);
 const range=vi.spyOn(f.source,'Range');const indexes=vi.fn(()=>[1]);
 render(<WpsInputReadProbe indexes={indexes} disabled={false}/>);
 expect(range).not.toHaveBeenCalled();
 fireEvent.click(screen.getByText('生成会话身份诊断（仅元数据）'));
 const report=(screen.getByLabelText('读取诊断报告') as HTMLTextAreaElement).value;
 expect(JSON.parse(report)).toMatchObject({probeVersion:'session-reference-20261109-v1',purpose:'observation-only-not-authorization'});
 expect(JSON.parse(report).sheets.map((s:{index:number})=>s.index)).toEqual([1]);
 expect(range).not.toHaveBeenCalled();expect(f.writes).toEqual([]);
 fireEvent.click(screen.getByText('复制诊断'));await waitFor(()=>expect(copyTextToClipboard).toHaveBeenCalledWith(report));
 expect(range).not.toHaveBeenCalled();expect(f.writes).toEqual([]);
});
