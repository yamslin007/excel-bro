import assert from "node:assert/strict";
import {spawn} from "node:child_process";
import {existsSync,mkdirSync,writeFileSync,readFileSync} from "node:fs";
import net from "node:net";
import path from "node:path";
import {build} from "esbuild";
const root=path.resolve(import.meta.dirname,"..");
const probeDir=path.join(root,"outputs/probe");mkdirSync(probeDir,{recursive:true});
function findBrowser() {
  const candidates = [
    process.env.PROBE_BROWSER,
    "C:/Program Files/Google/Chrome/Application/chrome.exe",
    "C:/Program Files (x86)/Google/Chrome/Application/chrome.exe",
    "C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe",
    "C:/Program Files/Microsoft/Edge/Application/msedge.exe"
  ].filter(Boolean);
  const found = candidates.find((candidate) => existsSync(candidate));
  assert.ok(found, "找不到 Chromium 内核浏览器：用 PROBE_BROWSER=<可执行文件> 指定");
  return found;
}

function freePort() {
  return new Promise((resolve, reject) => {
    const server = net.createServer();
    server.on("error", reject);
    server.listen(0, "127.0.0.1", () => {
      const { port } = server.address();
      server.close(() => resolve(port));
    });
  });
}

async function connectCdp(port) {
  const deadline = Date.now() + 25_000;
  let targets = [];
  while (Date.now() < deadline) {
    try {
      targets = await (await fetch(`http://127.0.0.1:${port}/json/list`)).json();
      if (targets.some((target) => target.type === "page")) break;
    } catch {
      // 浏览器还没起来：继续等
    }
    await new Promise((resolve) => setTimeout(resolve, 200));
  }
  const page = targets.find((target) => target.type === "page");
  assert.ok(page?.webSocketDebuggerUrl, "浏览器没有可用的页面目标");
  const socket = new WebSocket(page.webSocketDebuggerUrl);
  await new Promise((resolve, reject) => {
    socket.addEventListener("open", resolve, { once: true });
    socket.addEventListener("error", () => reject(new Error("CDP 连接失败")), { once: true });
  });
  let nextId = 0;
  const waiting = new Map();
  socket.addEventListener("message", (event) => {
    const message = JSON.parse(event.data);
    const settle = waiting.get(message.id);
    if (settle) {
      waiting.delete(message.id);
      settle(message);
    }
  });
  const send = (method, params = {}) =>
    new Promise((resolve) => {
      const id = (nextId += 1);
      waiting.set(id, resolve);
      socket.send(JSON.stringify({ id, method, params }));
    });
  const evaluate = async (expression) => {
    const reply = await send("Runtime.evaluate", {
      expression,
      returnByValue: true,
      awaitPromise: true
    });
    assert.equal(reply.result?.exceptionDetails, undefined,
      `页面脚本抛错：${reply.result?.exceptionDetails?.text ?? "unknown"}`);
    return reply.result?.result?.value;
  };
  return { send, evaluate, close: () => socket.close() };
}


const bundled=await build({stdin:{contents:`
import React from 'react';import {createRoot} from 'react-dom/client';
import {WpsInputReadProbe} from './WpsInputReadProbe';
Object.defineProperty(globalThis.crypto,'randomUUID',{value:undefined,configurable:true});
createRoot(document.getElementById('root')).render(<main className="chat-shell" style={{height:'100vh',display:'grid',gridTemplateRows:'40px minmax(0,1fr) auto'}}>
<header>Excel Bro 开发诊断布局</header><div className="message-stream">独立布局夹具，无原生宿主</div>
<footer className="composer"><div className="composer-dock"><div className="scope-entry-row">新对话 · 数据范围</div><div className="composer-input-region"><div style={{height:120}}>普通输入区</div></div></div>
<WpsInputReadProbe indexes={()=>[]} disabled={false}/><details><summary>恢复验收（开发专用）</summary></details></footer></main>);
`,loader:'tsx',resolveDir:path.join(root,'apps/wps-addin/src'),sourcefile:'event-probe-layout.tsx'},
 bundle:true,write:false,format:'iife',jsx:'automatic',define:{'process.env.NODE_ENV':'"production"'}});
const css=['apps/excel-addin/src/styles.css','apps/wps-addin/src/styles.css','apps/excel-addin/src/chatScrollbars.css','apps/excel-addin/src/appearance.css','apps/excel-addin/src/conversation.css'].map(p=>readFileSync(path.join(root,p),'utf8')).join('\n');
const html=path.join(probeDir,'wps-event-diagnostic-layout.html');
writeFileSync(html,`<!doctype html><html><meta charset="utf-8"><style>${css}html,body{margin:0;height:100%;overflow:hidden}*{scroll-behavior:auto!important}</style><div id="root"></div><script>${bundled.outputFiles[0].text.replaceAll('</script','<\\/script')}</script></html>`);
const port=await freePort();const child=spawn(findBrowser(),['--headless=new','--disable-gpu','--no-first-run','--no-default-browser-check',`--remote-debugging-port=${port}`,`--user-data-dir=${path.join(probeDir,'profile-wps-event-diagnostic')}`,'about:blank'],{windowsHide:true,stdio:'ignore'});
let client;const results=[];
try{client=await connectCdp(port);
for(const width of [320,400,754]){const height=640;await client.send('Emulation.setDeviceMetricsOverride',{width,height,deviceScaleFactor:1,mobile:false});
await client.send('Page.navigate',{url:'file:///'+html.replaceAll('\\','/')});
for(let n=0;n<100;n++){if(await client.evaluate(`Boolean(document.querySelector('[aria-label="开发诊断滚动区"]'))`))break;await new Promise(r=>setTimeout(r,50));}
const before=await client.evaluate(`(()=>{const region=document.querySelector('[aria-label="开发诊断滚动区"]');region.parentElement.open=true;region.firstElementChild.open=true;
const buttons=[...region.querySelectorAll('button')];buttons.find(b=>b.textContent.includes('记录确认停点')).disabled=false;buttons.find(b=>b.textContent.includes('记录确认停点')).click();
return new Promise(resolve=>setTimeout(()=>{const r=region.getBoundingClientRect();resolve({top:r.top,bottom:r.bottom,left:r.left,right:r.right,height:r.height,scrollHeight:region.scrollHeight,clientHeight:region.clientHeight,overflow:getComputedStyle(region).overflowY,scrollTop:region.scrollTop});},80));})()`);
assert.ok(before.top>=0&&before.bottom<=height+1,`${width}: diagnostic body clipped ${JSON.stringify(before)}`);
assert.ok(before.left>=0&&before.right<=width+1,`${width}: horizontal clipping`);assert.equal(before.overflow,'auto');assert.ok(before.scrollHeight>before.clientHeight,`${width}: must overflow`);
await client.send('Input.dispatchMouseEvent',{type:'mouseWheel',x:width/2,y:(before.top+before.bottom)/2,deltaY:160,deltaX:0});await new Promise(r=>setTimeout(r,120));
const after=await client.evaluate(`(()=>{const r=document.querySelector('[aria-label="开发诊断滚动区"]');return {scrollTop:r.scrollTop};})()`);assert.ok(after.scrollTop>0,`${width}: wheel did not scroll`);
await client.evaluate(`document.querySelector('[aria-label="开发诊断滚动区"]').scrollTop=0`);
const shot=await client.send('Page.captureScreenshot',{format:'png'});writeFileSync(path.join(probeDir,`wps-event-diagnostic-${width}.png`),Buffer.from(shot.result.data,'base64'));
results.push({width,height,visible:true,wheelScrollTop:after.scrollTop,region:before});}
}finally{client?.close();child.kill();}
writeFileSync(path.join(probeDir,'wps-event-diagnostic-layout.json'),JSON.stringify(results,null,2));console.log(JSON.stringify(results));
