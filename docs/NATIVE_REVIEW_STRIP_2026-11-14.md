# Windows 原生双视图条

## 2026-11-15 WPS 后续路线

WPS 按用户后续要求改为普通面板右上角固定退出：对比时收起聊天，保持同一任务挂载，已在独立新簿通过首屏、左窗单击、同副本重入后右窗单击三项。该路线不要求 `ExcelBro.ReviewStrip.Connect`，仍由原生会话桥保护授权对象与真实执行前副本；不代表原生窄条安装或草图顶部标签条已通过。退出后副本和待审阅保留。详见 [结论与证据](WPS_PANEL_COMPARISON_2026-11-15.md)。Excel 沿用下文已有实机通过结论，未重测。下文 WPS SId/组件阻断保留其历史范围。

## 2026-11-14 本批实际状态

当前证据目录为 `outputs/eb-loader-fix-20261114/evidence/`。保留原普通 Excel Bro ID，清单 1.0.0.3 在新 Excel 进程中以 UseDirectDebugger=0、UseWebDebugger=0 安装成功，并从普通功能区重开。`office-manifest3-install.log` 记录实际安装版本，`manifest3-normal-ribbon-reopen.jpg` 记录正常面板。此前调试启动的成功不计为普通加载修复证据。没有新增诊断加载项、清网页存储或修改信任设置。

原生组件 1.0.0.2 已替换下文的 CTP 实现：在已复核的 EXCEL7/XLDESK 容器内预留一行子控件，将网格视口向下缩小，不覆盖单元格；父窗口 DPI 上下文创建控件，未知布局拒绝，退出恢复视口。高度配置 24pt，固定 CLSID/ProgID 不变。`native-tests.log` 覆盖真实 Win32 子窗口预留、重排、恢复及拒绝布局零移动；它不构成宿主单击通过证据。组件 SHA256 见 `native-dll.json`。

Excel 新簿 `BAR-EXCEL-20261114.xlsx` 保存后前端 isDirty=false（10:24:26.914Z）、原生 Saved=true（10:24:26.965181Z）。原请求“在c1填入1”只发一次，首次格式捕获及首次写入前仍各观测到净态，`bar-excel-checkpoints.ndjson` 保留逐字段时间；marker 的 isDirty=null 为未观测。首次 source-format 返回 200，本次未复现 FORMAT_SOURCE_NOT_SAVED。C1=1 回读后未补保存，当前待审阅保留。

本次正常审阅进入双视图的 native strip/open 返回 ready/200。首屏两侧分别见 `excel-firstscreen-left.jpg`、`excel-firstscreen-right.jpg`：公式栏下有一行标识，右上角单一按钮，C1 修改前空白、修改后为 1，聊天已隐藏。Excel 首次可见、左窗起点单击返回、同副本重入后右窗起点单击返回均通过。左窗跨窗一击由用户直接操作并报告，现场返回截图及 exit_requested/closed 日志对应；右窗显式激活并核实 foregroundHwnd 后仅发一次工具点击，返回同一 C1 待审阅，副本 HWND 保持。见 `excel-click-acceptance.json`、`excel-left-click-return.jpg`、`excel-right-click-return.jpg` 及 `exit-acceptance-events.log`。WPS 不能以测得原生容器代替正常面板验收。FF10、旧 E4、旧 C1 和旧 WPS 不保存、不重发。

补录：`excel-firstscreen-pair.jpg` 为原始捕获中同时可见的两侧画面，未合成；`bar-scroll-viewport.ndjson` 记录左侧滚动后两侧 ScrollRow 同为 10，恢复后同为 1。WPS 本轮新簿通过正常面板单发相同 C1 请求，并确认仅当前 StripTest 范围；计划校验后提示“WPS 未提供目标工作表稳定 SId，不能创建可恢复执行；原表未修改”。首个阻断发生在写前身份保护，未进入双视图，三项按钮指标均未验，见 `wps-first-blocker-SId.jpg`。没有绕过身份保护、写 C1 或重发。

## 以下为前批历史记录

## 保留普通入口继续实施

最新实机状态：独立新 Excel 进程已观测到原生组件 implementation=1.0.0.1、protocol=1、factory=true，但尚未挂载窄条。普通 Excel Bro 在无旧 Excel 进程、无旧加载项嵌入的新簿中仍启动失败，尚未发送新业务请求；三项按钮指标均未验。目录禁用开关未勾选，不能把通用“添加或启用加载项目录”提示当作根因。清单兼容试改无效后，已恢复原保留入口路径、原源码清单内容，不新增 ID、不清缓存或改信任设置。新进程版本、失败截图及下一步见[最新记录](../outputs/a1-native-run-20261114-paired-sampling/evidence/frame-fix/CURRENT_RESULT.md)。下文的旧进程热更新未生效和最初同步阻断均为此前阶段记录，不能代替这次结果。

本轮另建新簿补采样：保留同一普通加载项，前端 `VITE_EXCEL_FORMAT_PHASE_TRACE=true` 配合 `VITE_EXCEL_FORMAT_PHASE_BOOK` 限定唯一独立测试簿。只有它显示只读采样按钮，并在发送、选表确认、计划接续、执行准备、首次原生格式请求及首次动作写入前采样。可选的固定 loopback 验收收集器 `http://127.0.0.1:8913/checkpoint` 仅收时间、阶段、布尔值与该簿路径哈希，不收路径、计划文本或数据行；原生 `Saved` 由收集器另行绑定该唯一新簿读取，两个读数各记真实时间，不能当作同时读取。未观测字段仍未知。正式执行与恢复协议不变；关闭 HMR 后切换测试服务，避免旧 C1/WPS 页自动刷新。

用户清理诊断加载项后，明确要求只用保留的普通 Excel Bro 继续，不再新增诊断 ID。后续更新使用原 ID `9c758d40-c2b8-42d8-a6bc-735bd5c4f34c`、3000 前端和 8765 后端；原登记及清单不新增、不替换，前后端按新冻结源码部署，沿用原账本。新测试簿不嵌入已移除的诊断入口，不打开 FF10 或旧 E4 簿。

实机后续已到达 native strip/open，但 409 的内层原因为 `STRIP_PAIR_NOT_LEFT_RIGHT`，并非工厂缺失：同进程组件 Connect=true、ProtocolVersion=1、FactoryReady=true。本轮 C1 原簿和副本的 DWM 可见框为 [0,0,1440,1704]、[1440,0,2880,1704]，而 PMv2 GetWindowRect 包含隐藏边框，外框相互重叠 22 像素。原生 UI 1.0.0.1 改用同一物理坐标的 DWM 可见框；仍拒绝实际可见重叠、空框或上下分离。共享组件同时适用于两端，未以此解除 WPS SId 限制。固定类与加载项登记只支持显式验证旧 CodeBase 的原位升级，不新增 CLSID/ProgID。当前 Excel 重新连接后仍返回旧几何错误、读不到新实现版本，修正版尚未在该进程证实生效；保留全部旧现场，需独立新 Excel 进程实机挂载后才能确认。证据 `outputs/a1-native-run-20261114-paired-sampling/evidence/native-frame-rects.json`、`component-mount-error.json`、`test-native-frame-fix.log`。

本机注册的 IDTExtensibility2 类型库声明为 dual interface，OnConnection/OnDisconnection 位于 IDispatch 后的槽 7/8；原生组件原先误写成 dispatch-only，且 Application/AddInInst 缺少 IDispatch 参数封送。现已修正，并用真实 COM vtable 调用合成宿主的连接/断开回调验证，先红后绿。控件回归仍不能替代真实 Excel/WPS 的挂载及一击退出证据。原生退出端点只记录固定动作及安全状态/错误码，避免首次挂载失败只留下通用 HTTP 409。

用户已选择新增 Windows 原生 UI 组件按草图实施。旧 `b26e743c…bd2623e` 冻结候选及现有现场不修改。当前是内部开发实现，尚无两端正常面板一击退出的实机通过结论。

## 实现与边界

`native/review-strip/ReviewStrip.cs` 是按需加载的 .NET Framework COM 加载项，使用 Office `ICustomTaskPaneConsumer/ICTPFactory` 创建两个顶部停靠窗格。副本窗只显示“修改前 · 执行前副本”，原簿窗显示“修改后 · 原工作簿”和唯一文字退出按钮。宿主预留窗格空间，不写入行、单元格、形状，不用覆盖表格的全局浮层。宿主自带窗格标题栏及最小高度是否能满足“一行窄条”仍须原生测量，不以控件离线预览代替。

原生组件只接受两侧 COM Window 引用、随机 UI 会话、配置的高度和租期。组件核对本进程窗口、同一 Application、原簿/副本元数据未变、左副本/右原簿位置，以及按钮未被裁切。没有窗口/文件打开关闭、保存、数据读取、单元格写入、脚本或命令执行入口。按钮的 WM_MOUSEACTIVATE 返回 MA_ACTIVATE，保留激活点击；真实宿主是否传递第一次点击仍须分别从左、右窗实测。

组件仅记录 `exit_requested`；共享前端控制器轮询一次性 UI 租约后调用原审阅退出。退出仍由已有的身份核对及副本停放逻辑执行，不确认、不放弃、不再次执行 AnalysisPlan，不删除副本。超时、窗口变化或接口缺失时恢复原审阅面板。两端均删除旧居中退出页及功能区重复退出入口。

## 两端能力表

本轮 C1 单次原请求原生补证在 `outputs/a1-native-run-20261114-paired-sampling/`：Excel 在保存后、发送前、计划执行准备、首次原生格式请求及首次动作写入前均观测到对应前端 isDirty=false/原生 Saved=true，首次格式请求 200，本次未复现 FORMAT_SOURCE_NOT_SAVED。C1 写入并回读后可打开执行前副本，但返回“Excel 未确认同步滚动”，控制器在此保留聊天、没有调用 review-strip/open；故窄条及两侧一击退出均未验。WPS 新簿经普通面板单次 C1 请求与当前单表范围继续后，提示目标表稳定 SId 缺失，未进入可恢复写入和双视图，三项未验。WPS 本轮运行中的完整前端加载版本未完全核实，不将该阻断冒充新条能力验收。此前误按 E4 请求的另一本新簿仅作参考，排除出 C1 结论；未向任一本测试簿发送第二次原请求。

| 项目 | Excel | WPS |
| --- | --- | --- |
| UI 语义、一次性退出、面板恢复 | 已实现共享控制器 | 已实现共享控制器 |
| 本机组件适配 | 已实现，既有窗口桥复核唯一原簿和 v2 nonce 副本后调用 | 已实现可选 COMAddIns/窗口引用适配，缺能力明确拒绝 |
| 原生顶部挂载及一行高度 | 实机待验；有正式 Office COM 接口依据 | 宿主接口能力未核实；不能据类型声明视为已提供 |
| 左修改前、右修改后 | 原生组件核对窗口位置；实机待验 | 若宿主仅暴露同一个主 HWND 或不提供工厂，则明确阻断；未验 |
| 一击返回、同副本重入、滚动 | 实机待验 | 实机待验，先解决宿主前置能力及正常面板写入保护 |
| 文件夹、Mac、网页版 | 不加载此 Windows 组件，既有边界保持 | 不加载此 Windows 组件，既有边界保持 |

WPS 这一路径的“适配代码已实现”不能替代接口可用或用户能力完成；未提供 `COMAddIns`、`ICustomTaskPaneConsumer`、独立窗口身份时，本版不能提供草图能力，也不放宽稳定工作表身份、写入或恢复保护。

## 新增协议

TS `NativeReviewStripSession` 与 Python 同名 DTO 对齐。Excel 本机 `/api/office/review-strip/open` 仅接受原有路径哈希、工作表哈希和 v2 副本 nonce；`state/close` 仅接受随机会话。全部复用精确 loopback、Excel Origin 和 JSON 限制。会话绑定 Origin、窗口 PID/HWND 及哈希，客户端不能指定句柄、路径、URL、脚本或计划。变更标签页不改变窗口所有权；替换副本、跨来源、跨进程、过期或重复认领均停止。参数集中在 `config/capabilities.json/nativeReviewStrip`。

WPS 仅由当前窗格、当前审阅及其唯一原簿/副本窗口向同一个固定组件发 UI 调用，无新的服务器执行端点。

## 开发与安装

构建依赖本机 .NET Framework 4 编译器及 Office 15 主互操作程序集。`build.ps1` 嵌入所需互操作接口，不新增运行时 Office PIA 文件分发。

```powershell
powershell -NoProfile -File native/review-strip/test.ps1
powershell -NoProfile -File native/review-strip/register.ps1 -AssemblyPath <固定候选目录>/ExcelBro.ReviewStrip.dll -HostKind Excel
powershell -NoProfile -File native/review-strip/register.ps1 -AssemblyPath <同一固定候选目录>/ExcelBro.ReviewStrip.dll -HostKind Wps
```

注册脚本只登记当前用户固定 ProgID/CLSID，LoadBehavior=0 按需加载，不重启、连接或刷新现有宿主，不修改 Office/WPS 信任设置。发现别的组件路径拥有同一类时停止。WPS 的加载项注册位置是否被当前发行版识别仍须单列验证。当前通用安装包尚未自动部署此组件，不得把常规安装完成视为本功能就绪；本次走隔离内部候选手动注册。

更新已有本项目组件可显式传 `-UpgradeFromAssemblyPath <已核实的旧 DLL>`；必须与现有 CodeBase 精确匹配、程序集名正确，默认仍拒绝替换其他安装。应先保存登记备份。已加载的 .NET 组件不保证在同一宿主进程热更新，不能以新磁盘文件或登记代替实际实现版本/行为证据。

新簿路径、离线日志及原生结果统一保存在 `outputs/a1-native-run-20261114-dualview-strip/`。既有不用 computer use 的约束保持，正常面板的用户点击或本轮另行授权的实机操作完成前，三项按钮指标均记未验。不得重用 FF10、旧 E4 簿或 WPS 旧窗口。

## 接口依据

- [Office 顶部停靠枚举](https://learn.microsoft.com/en-us/office/vba/api/office.msoctpdockposition)。
- [ICustomTaskPaneConsumer 工厂回调](https://learn.microsoft.com/en-us/office/vba/api/office.icustomtaskpaneconsumer.ctpfactoryavailable)。
- [CustomTaskPane 属性和生命周期](https://learn.microsoft.com/en-us/dotnet/api/microsoft.office.core._customtaskpane?view=office-pia)。

这些 Office 文档不能作为 WPS 已支持该 COM 接口的证据。
