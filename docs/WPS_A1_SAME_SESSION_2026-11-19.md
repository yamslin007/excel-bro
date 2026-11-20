# WPS A1 同一打开会话续写设计与三表取证

**用户已选定同一打开簿内由 ET 原生任务卡接手。** 2026-11-20版本3在12号独立新簿完成正常面板实机：工具只发送一次，真实断页；后台遮挡跨旧120秒，切回原簿后用户物理单击继续，前两格不重复、只补第三格，原任务回到三表待审阅。原生单击收到一次，未经后端注入。日常部署仍未切换，跨重开恢复继续关闭。[12号完整证据](../outputs/wps-a1-recovery-card-20261119/PANEL-12-RESULT-20261120.md)

## ET 原生任务卡候选

2026-11-20 版本3修复10号真实任务的后台遮挡计时：120秒改为按钮实际可操作累计预算；另设600秒总等待上限，与原会话寿命取较早到期，均不可续租。前台须为原文档根窗口或卡本身，按钮中心和两角物理命中其标准按钮才累计，UI线程停顿不冒充操作时间。仅原生意图可续写，所有原对象和恢复材料保护不变。前端原审阅凭据覆盖最长等待+审阅900秒，有限摘要960秒回收。版本3使用新固定目录，不替换06/10已加载组件。12号正常面板真实按钮接续通过。11号用全局Python启动导致SDK缺失，规划前拒绝、零写入，不重发11号；后续服务已改用项目`.venv`。双端构建、双端全量及项目环境后端全量、编译均通过，初次全局Python的SDK失败记录保留。[最终回归清单](../outputs/wps-a1-card-visibility-20261120/checks-v3-final.json)

2026-11-20 追加回证：用户确认修复版只读09卡片可见并已物理单击一次，原生组件12:42:40记录到唯一动作、业务写入0。09的桌面可见及按钮到达已验，真实计划的人工接续和原审阅仍待独立任务验收。[09用户回证](../outputs/wps-a1-card-visibility-20261120/STATUS.md#09-修复版用户确认)

2026-11-20：06 普通面板唯一请求完成 B2、E7 各一次写入和回读，第二格后真实断页。用户明确反馈当时桌面没有看到继续按钮；任务最终 unavailable、2/3、writeCalls=2，H12仍90，对照999。窗口捕获不等于用户桌面可见。独立只读08随后取得用户桌面截图和用户物理单击回证，固定组件仅收到一次动作，零业务写入。实测另复现了窗口初始高度不足导致卡片创建失败，版本2已改为按所在显示器工作区约束完整卡片，真实ET09在初始20物理像素高度阶段创建成功，正常与最大化时物理命中正确。09人工回证仍待完成；06历史漏显的机制仍未确定，完整任务人工接续与原审阅未验。[06真实断页](../outputs/wps-a1-recovery-card-20261119/PANEL-06-RESULT-20261120.md) · [桌面与修正证据](../outputs/wps-a1-card-visibility-20261120/STATUS.md)

- 固定 XLL 自己创建原 ET 文档右侧的原生任务卡。它显示正在打开的工作簿名称、原计划目标和已核实步数，只有「继续上次任务」一个操作。组件不接收脚本、数据内容或网页报的句柄，无工作簿写入或审阅处置接口。与原 STA 的固定消息用进程、加载路径、模块版本及仅后端/原生组件持有的一次性随机值核对。
- 真断页先撤销旧连接。仅在已开始的多表提交、不存在未核实的在途 setter、仍有未写步骤，且原文档、原窗、原对象、原副本和完整计划复核成立时保留 STA。等待受累计可操作120秒、总等待600秒及原会话寿命共同约束。只有原生卡的单次动作能触发原 STA 重新复核并更新代次、执行剩余步骤。到期无动作或下面的任何身份校验失败均停写。原生引用和恢复点继续只留在原 STA 内存。
- 同一原 WebView 容器的真实文档重载可在独立的顶层 `sessionStorage` 留住一次性原审阅凭据，公开 `localStorage` 只有有限状态查询标识。接回时按原选表范围和同一原簿/原窗复核，再返回原计划、原快照、实际回读，由正常审阅控制器处理确认、放弃和副本，已经核实的计划不会重新发送。新的独立窗格无该顶层会话凭据，公开查询仅返回状态和计数。审阅接回有效期 300 秒，随后清理原生对象和凭据。有限状态摘要最多保留 960 秒。[两窗格隔离和原文档销毁取证](../outputs/wps-a1-webview-reload-20261119/results.ndjson)
- 只允许隔离验证主动打开 `EXCEL_BRO_WPS_RECOVERY_CARD=1`。默认关闭。在 VS x64 开发终端运行 `pwsh -NoProfile -File native/wps-recovery-card/build.ps1` 生成固定构建，后端在原 ET 需要卡片时校验实际加载版本。未切换日常前端或后端。

02 号普通面板从固定三张授权表的新簿发起一次真实任务。B2、E7 实际读回 24、135 后销毁原 WebView 文档，产生不同的新文档号并关闭旧连接。新页面看到 2 / 3，ET 卡同时出现；H12 等待至超时仍为 90，未授权对照为 999。桌面工具可以读出标准按钮，但对外层 WPS 执行点击时因实际命中 ET 进程而拒绝；等待人工前本轮超时。缺少点击后的 H12 续写和同次审阅实机证据。02 已关闭，夹具磁盘基线与登记摘要一致。[正常面板时序](../outputs/wps-a1-recovery-card-20261119/panel-timeline.ndjson) · [页面销毁与重载](../outputs/wps-a1-recovery-card-20261119/panel-documents.ndjson) · [原生卡](../outputs/wps-a1-recovery-card-20261119/native-card-two-of-three.png) · [退出读数及清理](../outputs/wps-a1-recovery-card-20261119/panel-02-book.log)

较早隔离服务启动时，旧 A0 窗格自动连到 3991 产生只读请求。发现后停机并加完整路径入口守卫及后端原生路径守卫。旧窗格未发送业务计划或写入；02 的正常运行记录仅为允许的新簿。首次新簿的意图请求被 SDK 临时目录配置拒绝，原值与磁盘摘要一致，02 使用仓库外临时目录。[自动只读请求](../outputs/wps-a1-recovery-card-20261119/panel-backend-final.log) · [首簿清理](../outputs/wps-a1-recovery-card-20261119/panel-book.log)

高 DPI 版随后通过独立 Win32 驱动。实际 192 DPI 下，文件名、2 / 3、目标及按钮的文字均落在各自控件范围内；系统可以读到标准按钮角色、名称和默认操作，卡片聚焦后空格只触发一次。该独立窗口未连接 WPS。前端定向替身证明新页面凭据能接回原审阅号和真实快照结构，无重新 prepare/commit，后端既有定向 53 项通过。待用户打开 03 新簿、就绪后再开始下一次 ET 实点验证。[原生驱动](../outputs/wps-a1-recovery-card-20261119/native-driver-bounds.log) · [前端接回回归](../outputs/wps-a1-recovery-card-20261119/wps-tests-rehydration.log) · [后端定向](../outputs/wps-a1-recovery-card-20261119/backend-directed-final.log)

### 03-ISOLATED 人工与 04-DRIVER 实机驱动

- **03-ISOLATED 人工单击未验。** 用户打开的 03 号簿处于 ET 17760 的共享实例，共五簿，其中另三簿可见。原窗口与旧窗格保留。按同一基线新建 03-ISOLATED，独立 ET 49232，普通面板只提交一次，断页前 B2、E7 各读回一次，第三格仍为 90。截图显示原工作簿右上角有 2 / 3、三格目标以及可用的「继续上次任务」按钮，文件名最后字符略被裁切。自动化已激活独立外层窗口后才送出请求，截图采于通知之前。未测到通知后用户桌面前台或系统鼠标输入，无法区分用户未点和点击未被组件接收。原生卡自身的期限约两分钟，唯一终止记录 `SESSION_RECOVERY_CARD_EXPIRED`，该窗口未继续。关闭前复核 24、135、90 和未授权对照 999，测试簿磁盘摘要与登记一致。[共享实例只读证据](../outputs/wps-a1-recovery-card-20261119/panel-03-preflight.json) · [卡片位置](../outputs/wps-a1-recovery-card-20261119/panel-03-before-click-0.jpg) · [断页及回读](../outputs/wps-a1-recovery-card-20261119/panel-03-timeline.ndjson) · [清理](../outputs/wps-a1-recovery-card-20261119/panel-03-book.log)
- **04-DRIVER 实机驱动通过。** 新 ET 47516 的普通面板提交同一三表计划一次。原页面在 E7 回读后真实销毁，新文档接回。隔离后端等固定 XLL 实际建卡且检测到卡还活着，只在采样口给出一次 `humanClick=false` 信号；随后原 STA 按真实对象只续 H12 一次并回读 99，业务写入总计三次。新连接在原 STA 完成 `attachReview`，普通面板显示「待审阅 · 3 张表」，并出现原有双视图、放弃全部变更和确认全部变更控件。通过真实普通面板放弃，原 STA 恢复三格及清理标记，终态 `discarded`，未授权对照仍为 999。本轮新增驱动只提供继续信号，人工按钮路径仍未验。[新旧页面](../outputs/wps-a1-recovery-card-20261119/panel-04-documents.ndjson) · [真实写入和驱动](../outputs/wps-a1-recovery-card-20261119/panel-04-timeline.ndjson) · [续写与恢复日志](../outputs/wps-a1-recovery-card-20261119/panel-04-backend.log) · [待审阅截图](../outputs/wps-a1-recovery-card-20261119/panel-04-same-review.jpg) · [恢复截图](../outputs/wps-a1-recovery-card-20261119/panel-04-restored.jpg) · [清理](../outputs/wps-a1-recovery-card-20261119/panel-04-book.log)
- 长文件名随后加宽并经 192 DPI 独立驱动验过完整显示、标准辅助功能角色和键盘单次动作。04 截图记录放弃成功后只读提示仍残留，已修为恢复原审阅时卸载提示、范围变化时清空旧状态。本批没有据此重启人工计时。[长文件名驱动](../outputs/wps-a1-recovery-card-20261119/native-driver-03-long-name-final.log)

### 05 人工窗口验证

用户确认看到独立簿 `A1接续验收05.xlsx` 和 Excel Bro 面板后，普通面板只发送一次三格任务。第二格 E7 读回 135 后，旧 WebView 实际断开，旧执行权撤销。确认右上原生卡出现并通知点击，截图显示 05 完整文件名、`2 / 3` 与继续按钮。原 STA 最终记录 `SESSION_RECOVERY_CARD_EXPIRED`，没有继续、第三格写入或原任务审阅接回事件。超时后原生读取为 B2=24、E7=135、H12=90、未授权 C1=999。后台没有收到动作，无法确定用户是否点击过。人工单击到原审阅仍未验。[原生卡](../outputs/wps-a1-recovery-card-20261119/panel-05-card-0.jpg) · [断页与写入时序](../outputs/wps-a1-recovery-card-20261119/panel-05-timeline.ndjson) · [超时日志](../outputs/wps-a1-recovery-card-20261119/panel-05-backend.log) · [超时后原生读数](../outputs/wps-a1-recovery-card-20261119/panel-05-after-timeout.json)

## 内部 STA 续写和宿主接口补查

- **内部 STA 已实现并在真实 ET 验证。** 当前提交共享代次检查和逐动作推进。执行者退出时，只在没有在途 setter 的已核实边界冻结。新代次须匹配原计划 ID 和游标，并核对原簿、授权表与 Range 对象、执行前副本、已写前缀及未写后缀。原 STA 串行完成认领并递增代次。若对象失效或写入结果不明，拒绝认领。现有 WebSocket 仅能使用初始代次，断开仍销毁原生会话。公开协议拒绝认领命令和自报代次。[代码](../server/app/wps_multisheet_session.py#L162) · [公开协议反例](../server/tests/test_wps_native_session_api.py)
- **真实 ET 内部调用证据。** 在同一 STA 保留原 COM 对象，测试直接模拟受信参与者生命周期。第二格读回后冻结为 `2 / 3`；同游标两个领取依次送入 STA，成功一次；旧代次提交被拒，计数保持 `2`；新代次只写 H12，最终 `24 / 135 / 99`，原生回执 `verified`，重复提交仍三次业务写入，放弃恢复三格。另一新簿在冻结后同路径重开，认领被拒，重开的目标零写入。两个隔离测试簿未从普通面板发起接手，原生回执只证明内部已具备进入待审阅的结果。[真实 ET、计数及清理](../outputs/wps-a1-owner-20261119/internal-sta-trace.ndjson)
- **NativeX 官方材料已取得。** 金山办公 Gitee 示例的公开提交 `50177d05eb3858ca49f2fbc3c08eaebbf75d1683` 提供头文件、示例源码及构建说明。`PFN_ONJSCALL` 传入插件对象、操作类别、函数和参数及结果；`GetJSRootObject()` 无调用上下文；示例 `GetIdentify()` 返回插件注册成员函数地址。公开回调没有宿主独立提供的 ET 实例、原簿或发起窗格标识。仍缺当前 Windows 版本可用、能证明实际 JS 调用窗格且绑定原簿和特定任务的宿主接口。NativeX 若提供该接口，官方加载方式需要在使用它的 Windows 用户环境登记 DLL。当前未登记 DLL，也未加载示例。[官方项目](https://gitee.com/Kingsoftoffice/wpsnativex) · [官方 ABI](../outputs/wps-a1-owner-20261119/official-nativex/jsdemo/include/help/wpsnativex_h.h#L63) · [官方 `GetIdentify` 实现](../outputs/wps-a1-owner-20261119/official-nativex/jsdemo/include/help/ptrwrap.h#L542) · [官方登记说明](https://open.wps.cn/documents/app-integration-dev/wps365/client/wpsoffice/jsapi/wps-extension-api/nativex-extension-object)
- **业务系统定向 RPC 实测。** 复用已登记的隔离入口，使用 `wpsjs` 开发包带入的 `wpsjs-rpc-sdk-new` 1.1.0。两个测试 ET 分别通过独立 COM 打开新簿。本机 relay `1.0.3` 的 `/version` 和 `/isRunning` 返回 HTTP 200；在已打开新簿的情况下，新 `WpsClient` 未绑定，报告 `Client is not running`，没有实例 ID。`StartWpsInSilentMode` 12 秒内无 SDK 回执；另一本新簿用 `InvokeAsHttp` 只发送固定只读回调，`/transferEx/runParams` 返回 HTTP 503，12 秒内无 SDK 回执。两次都未取得回调或可独立验证的窗格绑定。公开多进程 API 根据 WpsClient 生命周期取得自身 `clientId`，没有按既有 ET PID、HWND 或窗格 ID 附着的公开接口。当前只能确认 relay 可达及上述停止点，尚无可用的反向窗格认证通道。已有登记、原测试工作簿和日常进程经过清理核对，未调用单进程回退。[静默启动试验](../outputs/wps-a1-owner-20261119/rpc-trace.ndjson) · [直接调用试验](../outputs/wps-a1-owner-20261119/direct-rpc-trace.ndjson) · [官方 WpsClient 文档](https://open.wps.cn/documents/app-integration-dev/wps365/client/wpsoffice/wps-integration-mode/wps-addin-development/wps-addin-integration-business-system-development)

当前实现不向公开协议添加原生代次或认领能力。真实 ET 的现有 WebSocket 复验中，正常提交只写三格，重复提交零新增写入，放弃恢复三格。第二格回读后断开时记录 `frozen`，旧 worker 继续被撤销，第三格零写入。本轮后端定向 62 项通过。内部 STA、两个 RPC 试验及 WebSocket 的隔离 ET 已退出，3991、8930 临时服务已退出。普通窗格竞争和同任务待审阅保持未验，跨重开恢复继续关闭。当前 `et.exe` 为 x64，后续如需 NativeX，还需覆盖该宿主版本和架构的官方 ABI 与隔离用户部署验证。官方示例只记录了 Win32 构建方式。[现有协议复验](../outputs/wps-a1-owner-20261119/websocket/trace.ndjson) · [定向测试](../outputs/wps-a1-owner-20261119/pytest-final.log) · [直接 RPC 清理](../outputs/wps-a1-owner-20261119/direct-host-trace.ndjson) · [静默 RPC 清理](../outputs/wps-a1-owner-20261119/host-trace.ndjson) · [本机 ET 架构](../outputs/wps-a1-owner-20261119/et-architecture.json)

## 功能区提前绑定核对

**现有实现缺少可独立核验的功能区与原 STA 初始绑定，此路线停在首次绑定。** 已验的 WPS 功能区回调可以在同一 ET 创建实际窗格。公开 API 也支持功能区持有 `TaskPane` 对象、按 ID 获取它，再调用 `Navigate`。这些对象和导航结果属于功能区 WebView 的宿主上下文，现有原生桥无法独立取得该对象或验证 WebSocket 里的声明来自这次真实回调。早一轮只读实机中，两侧窗格均可读回同一加载项、活动工作簿和第一个窗格对象。该实机未尝试 `Navigate`，其用途来自官方接口声明。[功能区实现](../apps/wps-addin/src/ribbon.ts#L43) · [两个窗格的实机记录](../outputs/wps-a1-checkpoints-20261119/pane-trace.ndjson) · [官方 CreateTaskPane](https://open.wps.cn/documents/app-integration-dev/wps365/client/wpsoffice/jsapi/addin-api/Application/member/CreateTaskpane) · [官方 GetTaskPane](https://open.wps.cn/documents/app-integration-dev/wps365/client/wpsoffice/jsapi/addin-api/Application/obj) · [官方 Navigate](https://open.wps.cn/documents/app-integration-dev/wps365/client/wpsoffice/jsapi/addin-api/TaskPane/member/Navigate)

原任务持有的 WebSocket 能证明请求沿原连接到达。后端沿工作簿路径摘要定位唯一打开的 ET 对象，再持有原簿与所选表引用。该绑定能证明写入目标，缺少 WebSocket 对端与该 ET 的功能区回调之间的宿主验证。用原任务连接预先发出一次性凭据，仍需先验证领取者确为该 ET 的功能区。若领取时依赖功能区或新页面回报 ID、共享存储或跳转链接，就用待证明的通道建立了信任。一次性约束只能限制重放。现有固定 XLL 提供双视图指令，已试的定向 RPC 没有把请求送到已知原 ET。没有新增握手、配置或复跑。[原生对象绑定](../server/app/wps_native_session.py#L497) · [现有连接授权](../server/app/wps_native_session_api.py#L19) · [定向 RPC 结果](../outputs/wps-a1-owner-20261119/direct-rpc-trace.ndjson)

可重新评估的条件是已有可独立验证的宿主通道先把实际功能区回调绑定到原 STA 持有的 ET、打开簿、授权表及任务，再让它对自己创建或导航的目标窗格完成一次性、限定任务的接续绑定。这一条件可以由受支持的等价通道满足，无需将特定的 NativeX 窗格 ID 作为设计前提。取得接口后才安排同源旁路、错 ET、错簿、换表、错任务和重放反例，以及普通窗格接手验收。

## 宿主内原生继续控件

本轮确认一条不同的方向。由原 ET 内的固定控件接收用户的单击，网页仅展示原任务和读取结果。原 STA 仍基于保留的原工作簿、原授权表和原计划做冻结、认领与续写。原生控件也需要先证明它属于该任务的 Excel Bro 窗格。普通页面、位置与焦点没有写权。

| 分项 | 已核实与剩余条件 |
| --- | --- |
| 真实 ET 窗格归属 | 独立新簿用既有 3991 登记打开左右两个只读窗格。窗口树显示两侧 `Qt5QWindowIcon` 外层为原 `et.exe` 文档主窗的直接子窗，与 `XLDESK` 同级；`CefBrowserWindow` 属于另一 `wps.exe` 进程。右窗格导航重载后外层句柄与渲染子窗保持。右窗格边界与表格无交叠。这里验证了可用的容器形状，当前 API 仍无法由原 STA 或固定模块独立证明该 Qt 容器属于指定任务。[真实窗格树](../outputs/wps-a1-native-pane-20261119/two-panes.json) · [导航后窗格树](../outputs/wps-a1-native-pane-20261119/after-nav.json) |
| 原型和反例 | 独立编译只读 XLL 与宿主外窗口测试程序。宿主外试验验证控件在容器内、矩形避开表格，拒绝错父窗口、网格、浏览器渲染子窗及左窗格。向自建控件发送 `BM_CLICK` 和同步合成鼠标消息，接受次数 0。另一个同类同形的右窗格也能匹配现有布局条件，证明布局条件不能用于绑定任务。该原型没有执行或工作簿写入接口。[编译](../outputs/wps-a1-native-pane-20261119/compile.log) · [独立窗口反例](../outputs/wps-a1-native-pane-20261119/standalone-test.log) · [Microsoft 输入来源接口](https://learn.microsoft.com/en-us/windows/win32/api/winuser/nf-winuser-getcurrentinputmessagesource) |
| WPS 宿主内试装 | 首次审批因原生加载范围不明确而拒绝。用户补充授权后，第二本独立新簿成功通过 `RegisterXLL` 载入只读定位版，实际控件是原 ET 右侧容器的子窗口。宿主外层、渲染子窗和网格的错误挂载均拒绝；合成鼠标消息接受 0。左边新建第二个外层容器、右边仅导航重载时，右控件仍随原外层容器且矩形不交叠表格。原生控件已移除，ET 与服务退出，登记和夹具摘要一致。[真实挂载与清理](../outputs/wps-a1-native-pane-20261119/mount-pane-trace.ndjson) |
| 可访问激活 | 硬件鼠标限制只用于上一项定位探针。后续宿主外原型使用标准 `BUTTON`，已验系统可聚焦、空格键激活、错误子窗口或错误绑定拒绝、同一意图只消费一次。测试首轮比较标准按钮类名时未忽略大小写，修正探针后复跑通过。辅助功能在 WPS 内的焦点与激活均未验。原型没有对接任何 WPS 写入或审阅。[宿主外测试](../outputs/wps-a1-native-pane-20261119/accessible-test-final.log) |

**产品验收仍受阻。** 真实挂载只证实本轮夹具的已知右侧容器可用。普通产品候选需要由 ET 固定模块创建并持有专属窗格，或通过宿主支持的接口证明容器属于 Excel Bro 的原任务。真新外层的接手与现有外层导航都须经过该绑定。另一个同形容器足以通过已验证的布局检查，因而没有把它接进写入服务。产品原生审阅上下文也在原页面内存中，须由原 STA 向经验证的新页面提供真实只读回执和现有执行前副本，再用实际结果审阅入口接管；现有账本重开默认占位不带这份原生上下文。产品接手、单次续写、再次查看和确认或放弃、本轮错簿／替表／重开端到端均未验，未用脚本生成审阅状态。[现有普通窗格上下文](../apps/wps-addin/src/wpsNativeSession.ts#L64) · [现有审阅接入](../apps/wps-addin/src/WpsAgentPanel.tsx#L2913)

WPS C++ 文档提到进程内加载项可创建自定义任务窗格。尚未验证 12.1.0.29158 有可免登记使用的专属窗格工厂。若需新登记原生组件，或将继续移到原生功能区，先确认部署和交互变化。现阶段普通窗格接手保持关闭。[WPS C++ 应用集成](https://open.wps.cn/documents/app-integration-dev/wps365/client/wpsoffice/wps-integration-mode/c-app-integration-wps-guide/c-app-integration-overview)

### 独立只读窗格标记实测

在 WPS 12.1.0.29158 的新 ET 实例打开合成测试簿，复用隔离加载项创建两个实际窗格。探针只向预定的原测试连接发送内存随机标记，页面更新可见只读控件的 `aria-label`。页面回执只表示 DOM 已更新。ET 以外的观察进程从已核实的 ET 主窗口枚举两个窗格，对每侧外层、CEF 窗口和渲染子窗口分别执行按句柄限定的 UI Automation 和 MSAA 搜索。日志只保留观察计数，标记未写入日志、共享存储或工作簿。[真实 ET 观察](../outputs/wps-a1-uia-binding-20261119/results.ndjson) · [观察器](../outputs/wps-a1-uia-binding-20261119/ReadPaneMarker.cpp) · [测试页](../outputs/wps-a1-uia-binding-20261119/read-only-pane.js)

**首次绑定失败。** 两种接口调用成功，UI Automation 在每个范围内发现一个 Document，MSAA 枚举到可访问节点。普通测试控件的对照名和仅发给原连接的标记均为零匹配，重查结果相同。在本版本和当前窗格配置下，无法通过这两条通道从宿主独立认出发起页。缺失标记时无匹配，原绑定未建立，复制、重放、导航和换簿反例在该绑定方案中未验。之前在真实 ET 观察到的同容器导航与新外层窗格仍分开记录。普通面板的接手继续关闭，跨重开恢复关闭。独立 ET、只读服务已退出，测试簿和加载项登记摘要一致。[结果与清理](../outputs/wps-a1-uia-binding-20261119/results.ndjson) · [Windows UIA 按句柄取元素](https://learn.microsoft.com/en-us/windows/win32/api/uiautomationclient/nf-uiautomationclient-iuiautomation-elementfromhandle) · [Windows MSAA 对象请求](https://learn.microsoft.com/en-us/windows/desktop/winauto/wm-getobject)

### 通过原生标题或专用渲染区域绑定新窗格

- **原生标题。** 原只读窗格收到临时定位值后，经官方 `CreateTaskPane(url, title)` 创建新标准窗格。Windows 创建通知按新 ET 的 PID 限定，观测到了原文档主窗下的新容器及真实的新页面连接。候选容器、CEF 子窗及 ET 文档主窗均未通过 `WM_GETTEXT`、UIA 或 MSAA 返回可匹配标题，固定对照和随机标题的匹配数均为零。首次绑定停在标题与新容器的独立关联。首轮尝试三个窗格时第三个可见容器未出现，改用两个同时可见的同标题窗格完成反例，读取仍为零，探针拒绝。删除新窗格时观察到原生销毁，再用旧标题创建得到不同外层句柄，仍拒绝。切到另一独立簿时旧 COM 引用核对失败。删除原窗格同时观察到原容器销毁和原连接关闭。以上均为只读宿主反例，探针未给出任何可接手授权，仍缺成功绑定后的产品反例。[官方创建 API](https://open.wps.cn/documents/app-integration-dev/wps365/client/wpsoffice/jsapi/addin-api/Application/member/CreateTaskpane) · [首轮记录](../outputs/wps-a1-title-binding-20261119/results.ndjson) · [同标题、销毁、重放、换簿与清理](../outputs/wps-a1-title-binding-20261119/counterexamples.ndjson)
- **专用渲染区域。** 两页分别在各自渲染窗口画固定控制图案。`PrintWindow(PW_CLIENTONLY)` 报告成功，但两侧专用区域的采样均未匹配彩色控制格。图像限于渲染子窗内预留区域，只在内存处理，日志只有计数。固定对照失败后未发随机标记。[Windows PrintWindow](https://learn.microsoft.com/en-us/windows/win32/api/winuser/nf-winuser-printwindow) · [渲染对照与清理](../outputs/wps-a1-render-binding-20261119/results.ndjson)

**待决策的最小交互。** 固定 ET 组件创建并持有仅用于断连接手的小型原生面板，显示原任务摘要、已核实步数和一个「继续」。仅在原工作簿还打开且有可核实的冻结任务时出现。正常 Excel Bro 面板继续负责发起任务和审阅。原生组件直接握有自己创建的窗口和控件，继续的授权仍取自原 STA 已验证的工作簿、工作表、计划与检查点。成功后普通面板需要从已核验的原执行读取真实待审阅及副本信息，不能从新页面输入合成审阅。先验证本版 ET 可用的进程内原生窗格工厂和加载方式；官方概述只描述进程内加载项可扩展自定义任务窗格。若该工厂不可用，采用组件自有的非模态窗口属于另一种交互，需单独决定。本批所有隔离 ET 和服务已退出，登记、夹具摘要一致。普通窗格接手及跨重开恢复继续关闭。[官方进程内能力](https://open.wps.cn/documents/app-integration-dev/wps365/client/wpsoffice/wps-integration-mode/c-app-integration-wps-guide/c-app-integration-overview)

## 已实现与待补依赖

- 原 STA 在调用每个 setter 前标为在途，成功读回预期值之后才确认该步并前移游标。setter 后若无法核实结果，该步保持在途，原来的停止保护拒绝重提或放弃。`prepare`、`commit` 和 `inspect` 的多表回执携带 `writeProgress`，包含总步数、已核实前缀和可空的在途下标。窗格拒绝把有在途动作或前缀不完整的回执送入待审阅。仅在当次原生连接内使用，兼容旧冻结版的回执。[服务端执行](../server/app/wps_multisheet_session.py#L160) · [窗格审阅校验](../apps/wps-addin/src/wpsNativeSession.ts#L145)
- **外部 ET COM 已验**。12.1.0.29158 能解析 `Workbooks`、`ActiveWorkbook` 和 `RegisterXLL`；`GetTaskPane`、`ThisBrowser`、`GetBrowserWindow`、`BrowserGroups` 和 `CurrentWPSAddIn` 返回 `DISP_E_UNKNOWNNAME`。该结论限外部 COM。[外部 COM 探针](../outputs/wps-a1-checkpoints-20261119/trace.ndjson)
- **注册的 WPS JS 加载项已验**。复用 3991 原隔离登记，在另一个新 ET 触发真实功能区 `OnAddinLoad` 和 `OnAction`，通过 `CreateTaskPane` 打开两个同时可操作的测试窗格，宿主分配 ID `1` 和 `2`。分别单击采样时，两个 WebView 均可访问 `CurrentWPSAddIn`、`GetTaskPane`、`GetBrowserWindow`、`CreateObject`、`RegisterXLL` 和 `Run`。两个页面能看到同一加载项与同一活动簿，均可读回窗格 1，采样属性没有取得当前调用窗格的可核验 ID，两边 `ThisBrowser.Name` 也都失败。页面回传值仍只作可用性观察。产品功能区按既有逻辑复用普通窗格，试验第二窗格仅由只读探针显式创建。[注册入口和双窗格事件](../outputs/wps-a1-checkpoints-20261119/pane-trace.ndjson) · [探针源码](../outputs/wps-a1-checkpoints-20261119/pane-probe.js) · [官方 Application API](https://open.wps.cn/documents/app-integration-dev/wps365/client/wpsoffice/jsapi/addin-api/Application/obj) · [官方 TaskPane API](https://open.wps.cn/documents/app-integration-dev/wps365/client/wpsoffice/jsapi/addin-api/TaskPane/obj)
- **固定原生模块加载已验**。在同一新 ET 通过 `RegisterXLL` 从工作区读取原有固定 UI 模块，原生接收器返回 `1.0.0.6-instance-xll`。已有 VS x64 Build Tools 与 Windows SDK 能构建该组件，可在独立 ET 加载。现有 XLL 只处理固定双视图消息。WPS 文档还支持 `Run` 调用注册的 XLL 函数，说明入参对象会转为值，未给出传递真实调用窗格上下文的接口；本轮仅观察到方法存在，未新增或实调用 XLL 函数。`RegisterXLL` 可作为构建和加载入口，调用者证明仍须另验。[实例与版本](../outputs/wps-a1-checkpoints-20261119/pane-trace.ndjson) · [实例加载和构建证据](../outputs/wps-instance-loader-20261115/RESULT.md) · [官方 RegisterXLL](https://open.wps.cn/documents/app-integration-dev/wps365/client/wpsoffice/jsapi/et/Application/member/RegisterXLL) · [官方 Run](https://open.wps.cn/documents/app-integration-dev/wps365/client/wpsoffice/jsapi/et/Application/member/Run)
- **待验证的依赖**。需获取 WPS 提供的真实调用者上下文，验证其能绑定具体打开簿、原先授权表及该次任务，且凭据不能被同源其他页面复用。公开的 NativeX 方式需要用户级配置登记，尚未证实可借 `RegisterXLL` 免登记取得这项能力。获得受支持的调用者接口后，先用隔离 Windows 用户或虚机验证两个合法窗格及同源、错簿、错任务反例，再接通原 STA 原子认领和普通面板审阅。[官方 NativeX 文档](https://open.wps.cn/documents/app-integration-dev/wps365/client/wpsoffice/jsapi/wps-extension-api/nativex-extension-object)

## 新版原生检查点验收

两本独立簿验证正常完成和断开停写。完整提交和重提均返回 `3 / 3`、无在途，总业务写入 3，放弃另有恢复写入 3。第二步回读后实际断开，STA 记录 `2 / 3`、无在途，格值 `24 / 135 / 90`，第三格零写入，旧 worker 迟到提交被拒。该迟到子项发生于撤权后，尚无接手者。另两本独立簿核对同名同值副本替表、同路径实际关簿重开，两者旧连接提交分别被 `SESSION_SHEET_REPLACED`、`SESSION_BOOK_REPLACED` 拒绝，格值 `20 / 130 / 90` 且业务与恢复 setter 都为 0。使用真实 ET 协议，普通面板仅完成只读宿主接口验证。同任务接手、并发唯一认领、末格续写和整次待审阅未实现，实机未验。[完成与断开](../outputs/wps-a1-checkpoints-20261119/trace.ndjson) · [替表与重开](../outputs/wps-a1-checkpoints-20261119/identity-trace.ndjson)

后端定向 53 项、WPS 工作区定向 9 项、WPS 隔离构建与服务端编译检查通过。首次 WPS 单测从仓库根目录误跑，命中了归档副本和无 DOM 的测试配置；已从 WPS 工作区用正确配置重跑。三次隔离试验的 ET 和 `3991/8928/8929` 均已退出，五本夹具磁盘摘要一致，只读探针前后的发布登记摘要一致。日常前后端实际版本仍为 `381edc34…edcaa`。未提交或切换日常候选。[后端测试](../outputs/wps-a1-checkpoints-20261119/pytest.log) · [窗格测试](../outputs/wps-a1-checkpoints-20261119/wps-tests-workspace.log) · [构建](../outputs/wps-a1-checkpoints-20261119/wps-build.log) · [只读探针清理](../outputs/wps-a1-checkpoints-20261119/pane-trace.ndjson)

## 上一轮冻结版真实 ET 证据

Windows WPS 12.1.0.29158，COM 报告版本 12.0。隔离进程 `49008`，两个独立 `.xlsx` 顺序打开，每次仅一本原簿。真实 WebSocket 路由和 COM 适配器从冻结候选 `381edc34…edcaa` 加载并校验文件摘要。每次提交一个白名单计划，三张授权表各一格，另设未授权对照 `C1=999`。探针只记录实际读回，并在负例第二次原生读回返回后暂停同一 STA，待真实 WebSocket 关闭和撤权后再放行。测试未使用普通面板或替身 COM。[探针](../outputs/wps-a1-multisheet-progress-20261119/probe.py) · [原始事件](../outputs/wps-a1-multisheet-progress-20261119/trace.ndjson) · [原生服务日志](../outputs/wps-a1-multisheet-progress-20261119/native-service.log)

| 场景 | 核实结果 |
| --- | --- |
| 三表完成 | 共享一份真实执行前副本。`结果1!B2` 20→24、`结果2!E7` 130→135、`结果3!H12` 90→99，依次读回，累计业务 setter 1、2、3。重复 `commit` 及 `inspect` 后仍为 3，放弃恢复三格，恢复写入 3 次。未授权对照仍为 999。 |
| 第二格回读后断开 | 06:49:07.077792 UTC 原生读回 E7=135，06:49:07.079896 撤权，06:49:07.080343 提交因 `SESSION_EXPIRED` 停止。STA 记录前两步保存了内存读回，第三步无读回；实际值 `24 / 135 / 90`，累计业务 setter 2，第三格零写入，恢复写入 0。仍在 `applying`，没有完成回执或待审阅。 |

`writeCalls` 在 setter 调用前计数，两组实验均用真实格值和逐动作回读核对。现有 `inspect` 与 `commit` 走同一 STA 队列，正常可见的是命令级回执，断开后无可认领的检查点。本轮所见逐动作进度来自探针。替表、会话失效及恢复冲突的五个现有定向用例通过。初次 pytest 受 Windows 沙箱临时目录 ACL 阻断，改用独立目录复跑通过。隔离 ET、临时服务均已退出，两个测试簿的磁盘摘要保持保存基线。[定向日志](../outputs/wps-a1-multisheet-progress-20261119/targeted-final.log) · [清理证据](../outputs/wps-a1-multisheet-progress-20261119/trace.ndjson)

## 授权与最小实现

- **现成身份的适用边界**。桥的本机地址和 Origin 检查约束入口。`scope` 的路径摘要和选表只用于首次找到 COM 对象，`requestId` 用于回包和当前连接内去重。普通功能区复用 `pane.ID`。这些数据无法辨认两个有权操作同一任务的独立主体。规划 `OwnerClaim` 绑定任务与规划范围，持久执行账本的 `ownerToken` 受 `SId` 和恢复材料前置核验，两者都未绑定原生连接持有的 COM 对象。没有给第二个页面接手 COM 权限的现成可用凭据。[会话路由](../server/app/wps_native_session_api.py#L15) · [规划身份](../server/app/local_results.py#L53) · [账本领取](../server/app/task_ledger.py#L2579) · [WPS 写前核验](../apps/wps-addin/src/wpsPlanExecutor.ts#L1560) · [窗格复用](../apps/wps-addin/src/ribbon.ts#L36)
- **建议首版**。只支持同一 Windows 用户、同一打开簿、原正常面板断页后重开，并由用户在同一任务上点现有「继续」。原连接立刻失去写权。原 STA 将已授权 COM 对象、原计划和恢复点短时封存在内存，期间停止写入。先验证正常面板是否有受宿主支持的通道，可让位于同一 ET 实例的原生组件独立确认面板实例、原簿和一次性接续请求。验证成立后，由该通道为每个参与者分别签发仅限本任务、短时有效的一次性接续凭据。重复领取在原 STA 上以同一检查点和代次原子判定，只有一个接手者。第二独立普通窗格仍是产品验收前置条件；先用分别取得凭据的隔离参与者验证竞争。若拿不到可核验的宿主绑定，保留现有停写行为。
- **写入和恢复**。先沿用已支持的三表各一格。原 STA 每步保存写前快照、setter 尝试状态及成功回读，再前移游标。新代次写入前在同一 STA 上复核原簿、原表、原范围、原计划、选表授权、来源证据及前缀恢复材料；旧代次在调用 COM 前拒绝。在途动作须区分已应用、未应用与无法确认，只有证据充分时才补记或执行剩余步骤。关簿、退出 ET、丢失 STA、替表、撤销授权或到期即作废。引用、快照和接续凭据只存内存。整次审阅复用原执行前副本，确认不重写，放弃仍先检查冲突并使用已验证快照。[现有提交和恢复守卫](../server/app/wps_multisheet_session.py#L151) · [现有会话授权约定](WPS_NATIVE_SESSION_2026-11-14.md#L19)

**已选定的产品行为**。页面断开后由原 STA 短时冻结同任务授权和原生引用，同一用户在同一打开簿的普通面板点「继续」，通过宿主复核后接回。完整验收用同一份三表计划，前两步已读回，第三步只写一次；两个独立参与者同检查点仅一人成功；迟到请求、同名替表及关簿重开的目标零写入。
