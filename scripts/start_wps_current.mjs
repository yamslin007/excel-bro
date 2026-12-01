/** One WPS candidate, one frontend, one backend. Never launches or registers WPS. */
import fs from 'node:fs';
import path from 'node:path';
import net from 'node:net';
import http from 'node:http';
import {execFileSync,spawn} from 'node:child_process';
import {fileURLToPath} from 'node:url';

const repo=path.resolve(path.dirname(fileURLToPath(import.meta.url)),'..');
const checkOnly=process.argv.slice(2).includes('--check');
if(process.argv.slice(2).some(arg=>arg!=='--check'))throw new Error('Only --check is supported.');
const current=JSON.parse(fs.readFileSync(path.join(repo,'config/wps-current-runtime.json'),'utf8'));
const manifest=JSON.parse(fs.readFileSync(path.join(repo,current.manifest),'utf8'));
const python=path.join(repo,'.venv/Scripts/python.exe');
const bootstrap=path.join(repo,'scripts/wps_current_backend.py');
const source=path.resolve(repo,current.candidateRoot);
let backend, frontend, shuttingDown=false;

function occupied(port) {
  return new Promise((resolve,reject)=>{
    const socket=net.createConnection({host:'127.0.0.1',port});
    socket.once('connect',()=>{socket.destroy();resolve(true);});
    socket.once('error',error=>error.code==='ECONNREFUSED'?resolve(false):reject(error));
    socket.setTimeout(2000,()=>socket.destroy(new Error(`Port ${port}: check timed out.`)));
  });
}
function healthy() {
  return new Promise(resolve=>{
    const request=http.get('http://127.0.0.1:8765/health',response=>{
      let body='';response.setEncoding('utf8');
      response.on('data',chunk=>{body+=chunk;});
      response.on('error',()=>resolve(false));
      response.on('end',()=>{try{resolve(response.statusCode===200&&JSON.parse(body).status==='ok');}catch{resolve(false);}});
    });
    request.setTimeout(2000,()=>request.destroy());
    request.on('error',()=>resolve(false));
  });
}
async function stop(code) {
  if(shuttingDown)return;
  shuttingDown=true;
  await frontend?.close();
  if(backend && backend.exitCode===null) {
    // Only the child tree created by this launcher; never target ports or other instances.
    await new Promise(resolve=>{
      const killer=spawn('taskkill.exe',['/PID',String(backend.pid),'/T','/F'],{windowsHide:true,stdio:'ignore'});
      killer.once('error',resolve);killer.once('exit',resolve);
    });
  }
  process.exitCode=code;
}
async function main() {
  if(process.platform!=='win32')throw new Error('This retained WPS runtime requires Windows.');
  for(const required of [python,bootstrap,path.join(source,'server/app/main.py'),
    path.join(source,'apps/wps-addin/index.html'),path.join(repo,current.stateRecord)])
    if(!fs.existsSync(required))throw new Error(`Missing: ${required}`);
  const caps=JSON.parse(fs.readFileSync(path.join(source,'config/capabilities.json'),'utf8'));
  if(!caps.devServers.wpsPortCandidates.includes(3988))throw new Error('WPS port is not allowed by this candidate.');
  if(!fs.readFileSync(path.join(source,'server/app/main.py'),'utf8').includes('app.include_router(create_wps_native_session_router(WPS_DEV_ORIGINS))'))
    throw new Error('Candidate does not include the native-session router.');
  for(const port of [8765,3988,8781,8782,8783,8784])
    if(await occupied(port))throw new Error(`端口 ${port} 已有服务；本命令未启动第二套，也未停止现有进程。`);
  console.log(`当前唯一候选：${manifest.treeSha256}`);
  if(checkOnly){
    execFileSync(python,[bootstrap,'--check'],{cwd:repo,stdio:'inherit',windowsHide:true});
    console.log('启动配置检查通过；未启动任何服务。');return;
  }
  // Reserve the frontend first. A port race cannot leave an orphan backend.
  const {createServer}=await import('vite');
  process.env.EB_WPS_DEV_PORT='3988';
  frontend=await createServer({root:path.join(source,'apps/wps-addin'),base:'/instance-v2/',
    cacheDir:path.join(repo,'outputs/wps-current-runtime/vite-cache'),
    define:{'import.meta.env.VITE_API_BASE_URL':JSON.stringify('http://127.0.0.1:8765'),
      'import.meta.env.VITE_WPS_NATIVE_SESSION_URL':JSON.stringify('ws://127.0.0.1:8765/api/wps/native-session')},
    plugins:[{name:'wps-current-runtime-observation',configureServer(server){
      const directory=path.join(repo,'outputs/wps-current-runtime');
      fs.mkdirSync(directory,{recursive:true});
      server.middlewares.use((request,response,next)=>{
        const pathname=(request.url??'').split('?')[0];
        if(pathname==='/__eb_runtime'){
          response.setHeader('Content-Type','application/json');response.setHeader('Cache-Control','no-store');
          response.end(JSON.stringify({treeSha256:manifest.treeSha256,nativeSessionPort:8765}));return;
        }
        if(pathname.endsWith('/wpsNativeSession.ts')||pathname.endsWith('/index.html'))
          fs.appendFileSync(path.join(directory,'frontend-loads.ndjson'),JSON.stringify({utc:new Date().toISOString(),path:pathname,treeSha256:manifest.treeSha256})+'\n');
        next();
      });
    }}],
    optimizeDeps:{noDiscovery:true,include:['react','react-dom','react-dom/client','react/jsx-runtime','react/jsx-dev-runtime']},
    server:{host:'127.0.0.1',port:3988,strictPort:true,hmr:false,open:false}});
  await frontend.listen();
  backend=spawn(python,[bootstrap],{cwd:repo,windowsHide:true,stdio:'inherit'});
  backend.once('error',error=>{console.error(error.message);void stop(1);});
  backend.once('exit',code=>{if(!shuttingDown){console.error('WPS 后端已退出。');void stop(code||1);}});
  for(const signal of ['SIGINT','SIGTERM'])process.once(signal,()=>{void stop(0);});
  const deadline=Date.now()+60000;
  while(!shuttingDown && Date.now()<deadline) {
    if(await healthy()) {
      console.log('WPS 已就绪：前端3988，业务及原生会话后端8765。');
      console.log('保留此窗口；Ctrl+C 停止本命令启动的服务。不会自动打开/刷新工作簿或重发任务。');
      return;
    }
    await new Promise(resolve=>setTimeout(resolve,500));
  }
  if(!shuttingDown)throw new Error('后端启动超时，正在停止本次启动的服务。');
}
main().catch(async error=>{console.error(error.message);await stop(1);});
