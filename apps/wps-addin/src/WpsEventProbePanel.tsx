import {Component, useEffect, useRef, useState, type ReactNode} from "react";
import {getWpsApplication} from "./wpsHost";
import {WpsReadonlyEventProbe as Observer, WPS_EVENT_PROBE_VERSION, type WpsProbeApiEvents} from "./wpsReadonlyEventProbe";
import {copyTextToClipboard} from "../../excel-addin/src/utils";

let diagnosticPageSequence=0;
function diagnosticPageTag() {
  // A local log label only, never a consent/identity/token or recovery receipt.
  try {const uuid=globalThis.crypto?.randomUUID?.();if(uuid)return uuid;} catch { /* Legacy WebView. */ }
  return `diagnostic-${Date.now()}-${++diagnosticPageSequence}-${Math.floor(Math.random()*0x100000000).toString(16)}`;
}
class ProbeBoundary extends Component<{children:ReactNode},{failed:boolean}> {
  state={failed:false};
  static getDerivedStateFromError(){return {failed:true};}
  render(){return this.state.failed?<p role="alert">事件诊断暂不可用；原对话与任务未改变，未启动读取。</p>:this.props.children;}
}
/** A diagnostic failure must never unmount the original conversation/input. */
export function WpsEventProbePanel(props:{disabled:boolean}) {
  return <ProbeBoundary><WpsEventProbeBody {...props}/></ProbeBoundary>;
}
/** Mounted only within the existing DEV probe. No production task or authorization callbacks. */
function WpsEventProbeBody({disabled}:{disabled:boolean}) {
  const ref=useRef<Observer|null>(null);
  const [report,setReport]=useState("");
  const [showReport,setShowReport]=useState(false);
  const [independent,setIndependent]=useState(false), [copied,setCopied]=useState(false);
  useEffect(()=>{
    let storage: Storage|undefined;
    try {storage=window.localStorage;} catch { /* The report exposes persistence failure. */ }
    const observer=new Observer({page:diagnosticPageTag(),storage,changed:()=>{
      if(ref.current){setReport(JSON.stringify(ref.current.snapshot(),null,2));setCopied(false);}
    }});
    ref.current=observer;
    setReport(JSON.stringify(observer.snapshot(),null,2));
    const invalidate=()=>observer.invalidate();
    const visibility=()=>{if(document.visibilityState==="hidden")observer.invalidate();};
    window.addEventListener("beforeunload",invalidate);window.addEventListener("pagehide",invalidate);
    document.addEventListener("visibilitychange",visibility);
    return ()=>{window.removeEventListener("beforeunload",invalidate);window.removeEventListener("pagehide",invalidate);
      document.removeEventListener("visibilitychange",visibility);ref.current=null;observer.stop();};
  },[]);
  function start(){
    setShowReport(true);
    try {ref.current?.start(getWpsApplication() as ReturnType<typeof getWpsApplication>&{ApiEvent?:WpsProbeApiEvents});}
    catch {ref.current?.invalidate();}
  }
  return <details><summary>只读授权事件实验（仅独立测试簿）</summary>
    <p>{WPS_EVENT_PROBE_VERSION} · 仅观察事件；注册返回不代表监听连续、未收到事件不代表身份相同。此阶段不查询、不授权、不接续旧任务。</p>
    <label><input type="checkbox" checked={independent} onChange={e=>setIndependent(e.target.checked)}/>我正在使用独立事件测试簿</label>
    <button type="button" disabled={disabled||!independent} onClick={start}>开始事件监听（不读取）</button>
    <button type="button" disabled={disabled||!independent} onClick={()=>{setShowReport(true);ref.current?.markConfirmation();}}>记录确认停点（不授权、不读取）</button>
    <button type="button" onClick={()=>{setShowReport(true);ref.current?.stop();}}>停止事件监听</button>
    <button type="button" onClick={()=>setShowReport(true)}>查看事件报告</button>
    <button type="button" disabled={!report} onClick={async()=>{setCopied(await copyTextToClipboard(report));}}>复制事件报告</button>
    <span aria-live="polite">{copied?"已复制完整事件报告":""}</span>
    {showReport&&<textarea aria-label="只读授权事件报告" readOnly value={report} rows={6} onFocus={e=>e.currentTarget.select()}
      style={{display:"block",width:"100%",boxSizing:"border-box",maxHeight:180,overflow:"auto",resize:"none"}}/>}
  </details>;
}
