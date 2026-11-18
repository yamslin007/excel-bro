# WPS 实例级原生窄条

## 当前状态

2026-11-16 用户后续发现滚动误退：1.0.0.3 UI 首屏/单击证据不覆盖滚动。后续候选 `731f43e4…004abc9` 修复轮询误用目标格可见条件及 WPS 面板对比状态未结算；新簿实测纵向同步 `1→7→13→7→1`、视野外退出和同副本重入通过，写入一次。窗口尺寸变化后的左窗重绘仍有未解决现象，不能宣称全部显示问题已完成。[滚动修复与剩余项](WPS_COMPARISON_SCROLL_FIX_2026-11-16.md)。

**最终 1.0.0.3 实机：首屏可见、左窗单击返回、右窗单击返回三项通过，当前无阻断。** 独立新簿正常面板唯一请求/写入一次，同一真实执行前副本重入，最后仍保留副本和原任务待审阅；左前右后、两侧窄条、唯一右条按钮、实际隐藏侧栏，首帧无残影。仅功能区展开态；折叠功能区和实际同步滚动手势未验（原生同步开关 true）。详见 [最终结论及证据](../outputs/wps-instance-strip-v3-20261116/RESULT.md)。以下为前两候选失败过程，不能作为最终通过证据。

Windows WPS 12.1.0.29158 已实测受支持的 `Application.RegisterXLL` 途径：指定新 ET 加载了固定原生模块并返回实际版本，另一新 ET 未自动加载；核对的 Excel/WPS 登记项和 NativeX 配置摘要不变，单元格零写入。此项不需要新 Windows 用户、安装器或全局组件登记。依据及证据见 [实例加载](../outputs/wps-instance-loader-20261115/RESULT.md)。

与 Excel 规范对齐的 WPS 专用 UI 代码已实现并通过新离线验证。**实机布局未通过**：用户亲自允许第一轮加载后，普通面板实际组件 1.0.0.1，唯一请求/写入一次、原簿 C1=1、真实执行前副本为空；进入时 `InitialPartition` 因 ET 在奇数宽度末尾留 1 像素而拒绝。首屏失败，左右单击未验，任务与副本保留。[实机首个失败](../outputs/wps-instance-strip-20261116/RESULT.md)。修复 1.0.0.2 已通过新原生测试/构建与后端 4 项定向测试；另一本新簿正在等待用户亲自处理修复入口的加载变更确认，C1 请求 0 次。[修复候选停点](../outputs/wps-instance-strip-v2-20261116/RESULT.md)。

## 结构

WPS 的两个 EXCEL7 是同一 XLDESK 的直接子窗口，外层还有不同进程的 wps.exe 窗口。WPS 原生条不沿用 Excel 的“两独立根窗”假设，而是在 ET 内核验同一个共享容器及两份保留视图，用一行的两个子控件留出位置，再把执行前副本放左、原簿放右。右条有唯一按钮，左条无按钮。侧栏实际 Visible=false 后重新核验原生条及目标可见范围。

实例模块 `native/wps-review-strip/InstanceStrip.cpp` 只导出 XLL 自动生命周期。固定 UI 协议为 56 字节、版本 1，只有 open/read/close 与 nonce/布局元数据；不读写单元格、不提供文件、网络、注册表、任意代码或任意系统命令接口。显示子控件均与目标视图在同一 ET/UI 线程，并校验 EXCEL7/XLDESK 类、直接父子关系、唯一视图对及窗口所有权标记。未知场景拒绝；失效/过期只恢复仍持有标记的原视口。

1.0.0.2 在宿主 DPI 下适配 ET 奇数宽度取整后唯一的末尾 1 像素；1.0.0.3 在实际布局变化时使用 SWP_NOCOPYBITS，并重绘保留的共享容器与子视图，消除旧标题栏残影，未改变的轮询不重复擦除或激活。接收窗口类随实现版本分别隔离，固定协议仍为 1；模块/实际版本双重核实。

`server/app/wps_instance_strip.py` 在持有授权对象的原 STA 上加载候选固定相对路径模块，验证 component.json/SHA256、ET 进程和进程内接收窗口读回版本。客户端不能传路径或 hwnd。既有 WebSocket 命令/TypeScript/Python DTO 没有扩展执行能力；componentInfo/showComparison/readComparison/hideComparison 仍为固定命令，原有 panel 命令保留兼容，但正常入口不再选择侧栏替代布局。

原白名单 AnalysisPlan 的授权、来源复核、写前快照、单次 setter、回读、放弃恢复及断连/跨重开保护不变；引用不进入持久恢复包。UI 模块没有任何工作簿写权。Excel 代码、组件和实机不改、不重测。

## 构建与验证

使用已安装的 VS x64 Build Tools 和 Windows SDK，在 vcvars64 环境运行 `native/wps-review-strip/build.ps1`。默认输出为专项目录；部署须将 XLL 与 component.json 放入冻结候选的 `native/wps-review-strip/build/`，不覆盖现有 Excel COM DLL 或 CodeBase。加载只通过本轮已核实的新 ET Application.RegisterXLL；不设置 AddIns.Installed、不改 COMAddIns 登记或信任配置。

新增原生测试覆盖共享容器、左前右后、唯一右按钮、MA_ACTIVATE 保留首次点击、奇数宽度缩放、nonce/额外字段、第三视图拒绝、过期与所有权丢失。新增后端 4 用例通过；正常面板 1 个定向用例通过（其余 298 跳过），WPS 类型检查/构建通过。它们不代替真实宿主首屏和单击验收，也不代表完整回归或 A1 放行。
