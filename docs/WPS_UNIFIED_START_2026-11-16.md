# WPS 当前版本统一启动

在仓库根目录运行：

```powershell
npm run start:wps
```

只启动一套：前端 `http://127.0.0.1:3988/instance-v2/`，后端 `http://127.0.0.1:8765`。业务API与原生会话WebSocket共用后端8765。前后端均从 `config/wps-current-runtime.json` 指向的同一冻结候选及清单加载；更新候选只更新这一处入口，不再开历史服务。main.py已包含原生会话路由，无需再开8781—8784。本命令不启动Excel前端或历史前端路由。

当前日常选择使用 v4 原生接续卡。首次准备或升级时，在仓库根目录的 x64 MSVC 开发者 PowerShell 运行 `./native/wps-recovery-card/build.ps1`。`--check` 校验 XLL 文件、实现版本与 SHA-256；正常启动时后端在服务就绪前执行相同校验。`/api/wps/runtime-info` 应返回 `recoveryCardVersion: 4`。

启动器先检查候选清单、必要文件和端口，已有服务占用任一相关端口就停止启动，不换端口、不杀进程、不再开第二套。启动成功后保留终端，Ctrl+C停止本命令创建的前后端。后端异常退出时前端一并关闭；清理仅针对本命令持有的子进程树。

沿用原8765服务记录的数据目录与SDK状态目录，直接引用，不复制凭据或账本。普通加载项ID、地址、信任、白名单、注册键均不修改；不自动启动WPS、不刷新窗格、不读取或写入工作簿、不重发请求。服务重启不恢复旧原生会话授权，跨重开身份/恢复保护保持。

仅检查，不启动：

```powershell
npm run start:wps -- --check
```

原始启动器验证范围为语法、配置/端口预检与路由静态核对。随后用户已启动并授权继续定位；运行版本可分别从前端 `/__eb_runtime`、后端 `/api/wps/runtime-info` 只读核对。`outputs/wps-current-runtime/backend.log` 记录脱敏会话、命令与首个拒绝分支，前端模块实际请求记在同目录 `frontend-loads.ndjson`。观测不授权读写，不重试任务，不恢复旧会话。实机结果单列归档，不由健康接口推断业务通过。
