import {useState} from "react";
import {WpsEventProbePanel} from "./WpsEventProbePanel";
import {WpsSelectionProbePanel} from "./WpsSelectionProbePanel";
import {getWpsApplication} from "./wpsHost";
import {authorizeWpsSheets} from "./wpsWorkbookReader";
import {probeWpsInputRead} from "./wpsInputReadDiagnostics";
import {copyTextToClipboard} from "../../excel-addin/src/utils";
import {probeWpsDesktopIdentity, WPS_IDENTITY_PROBE_VERSION, probeWpsSessionReferences, WPS_SESSION_PROBE_VERSION} from "./wpsDesktopIdentityProbe";

/** DEV-only caller. Explicit input, current authorization and no automatic reads on mount. */
export function WpsInputReadProbe({indexes,disabled}:{indexes:()=>readonly number[];disabled:boolean}) {
 const [names,setNames]=useState<string[]>([]),[sheet,setSheet]=useState(""),[address,setAddress]=useState(""),[report,setReport]=useState("");
 const [target,setTarget]=useState("");
 const [copyState,setCopyState]=useState<"idle"|"copying"|"copied"|"failed">("idle");
 function showReport(text:string) {setReport(text);setCopyState("idle");}
 async function copyReport() {
  if(!report||copyState==="copying")return;
  setCopyState("copying");
  const copied=await copyTextToClipboard(report);
  setCopyState(copied?"copied":"failed");
 }
 return <details><summary>来源读取诊断（开发专用，只读）</summary>
  <div role="region" aria-label="开发诊断滚动区" tabIndex={0}
   style={{maxHeight:"min(32vh, 260px)",minHeight:0,overflowY:"auto",overflowX:"hidden",overscrollBehavior:"contain",boxSizing:"border-box",paddingRight:6}}>
  <WpsEventProbePanel disabled={disabled}/>
  <WpsSelectionProbePanel disabled={disabled}/>
  <p>只检查当前已授权工作表的指定区域；不写单元格、不推进执行、不显示原始值。</p>
  <button type="button" disabled={disabled} onClick={()=>{try {const n=authorizeWpsSheets(getWpsApplication(),indexes()).sheets.map(s=>s.name);setNames(n);setSheet(n.includes(sheet)?sheet:n[0]??"");}catch {setNames([]);setSheet("");showReport("当前授权无法核实，未读取区域。");}}}>加载已授权工作表</button>
  <label>来源工作表<select aria-label="诊断来源工作表" value={sheet} onChange={e=>setSheet(e.target.value)}>{names.map(n=><option key={n} value={n}>{n}</option>)}</select></label>
  <label>区域<input aria-label="诊断来源区域" placeholder="输入单个矩形区域地址" value={address} onChange={e=>setAddress(e.target.value)}/></label>
  <button type="button" disabled={disabled||!sheet||!address.trim()} onClick={()=>{try {showReport(JSON.stringify(probeWpsInputRead(getWpsApplication(),indexes(),sheet,address.trim()),null,2));}catch {showReport("宿主无法核实，未写入。");}}}>生成读取诊断（只读）</button>
  <p>{WPS_SESSION_PROBE_VERSION} · 仅比较已授权表的对象引用和身份字段可用性，不读取单元格值。</p>
  <button type="button" disabled={disabled} onClick={()=>{try{showReport(JSON.stringify(probeWpsSessionReferences(getWpsApplication(),indexes()),null,2));}catch{showReport("会话身份诊断无法读取宿主，未读取区域。");}}}>生成会话身份诊断（仅元数据）</button>
  <details><summary>桌面身份实验（仅独立测试簿）</summary>
   <p>{WPS_IDENTITY_PROBE_VERSION} · 只观察 SId / CodeName，不将观察结果用于授权或恢复。不含单元格值；表名及身份字段会出现在报告中。</p>
   <label>目标工作表<select aria-label="诊断目标工作表" value={target} onChange={e=>setTarget(e.target.value)}><option value="">选择另一张已授权表</option>{names.filter(n=>n!==sheet).map(n=><option key={n} value={n}>{n}</option>)}</select></label>
   <button type="button" disabled={disabled||!sheet||!target||sheet===target||!address.trim()} onClick={()=>{
    try {showReport(JSON.stringify(probeWpsDesktopIdentity(getWpsApplication(),indexes(),[sheet,target],address.trim()),null,2));}
    catch {showReport("宿主无法核实，未写入。");}
   }}>生成双表身份报告（只读）</button>
  </details>
  {report&&<div>
   <button type="button" disabled={copyState==="copying"} onClick={()=>void copyReport()}>复制诊断</button>
   <span role="status">{copyState==="copied"?"已复制完整诊断":copyState==="failed"?"复制未成功；点击下方报告可全选，再复制。":copyState==="copying"?"正在复制…":""}</span>
   <textarea aria-label="读取诊断报告" readOnly value={report} rows={6} onFocus={event=>event.currentTarget.select()}
    style={{display:"block",boxSizing:"border-box",width:"100%",minWidth:0,maxHeight:160,overflow:"auto",resize:"none",whiteSpace:"pre-wrap",overflowWrap:"anywhere",userSelect:"text"}}/>
  </div>}
  </div>
 </details>;
}
