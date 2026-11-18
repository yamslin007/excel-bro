# Windows WPS 窄条组件登记定位（2026-11-15）

**后续路线更新（2026-11-15）**：用户改为先查正常面板能否独立承担退出。代码已移除普通 WPS 面板对窄条组件的调用，保留已有原生会话桥的身份与恢复保护；独立新簿已通过首屏、左窗一次退出、同副本重入后右窗一次退出，副本和待审阅保留。见 [普通面板实机记录](WPS_PANEL_COMPARISON_2026-11-15.md)。这不代表 `ExcelBro.ReviewStrip.Connect` 的登记/发现已修复；下文隔离安装要求和阻断为历史路线停点，不再是当前面板退出的前置条件。

当前安装版本：12.1.0.29158（64 位）；本轮原生 Application.Version=12.0。
冻结源码仍为 `outputs/wps-native-loop-20261114/freeze-02`，未切换候选、未修改运行时代码。

## 最新要求：先在隔离 Windows 环境验证

用户追加要求：先在隔离 Windows 用户或 VM 验证受支持安装方式；通过标准是普通面板所属实例按固定 ProgID 找到组件、连接成功并读回实际版本。未达到该标准前不发送 C1 请求，不在原用户环境继续安装试错。

2026-11-15 13:39（Asia/Singapore）只读环境盘点在第一步受阻：Hyper-V Get-VM 因当前访问权限不足无法枚举，虚拟机是否存在仍未知；System32 中未找到 Windows Sandbox 程序；未识别到可用的专用交互测试用户，也未使用 Codex 内部沙箱账号。没有安装尝试、账户变更、宿主重启、注册表或信任/白名单修改、旧现场操作。

仍缺可指定并可访问的隔离 Windows 环境及会话/管理访问，其中应有 WPS 12.1.0.29158、普通面板及固定组件部署材料。隔离环境就绪后才继续登记定位。证据与首阻：`outputs/wps-strip-isolated-20261115/environment-preflight.json`、`outputs/wps-strip-isolated-20261115/RESULT.md`。

本轮无应用代码改动；隔离组件通过标准、C1 单发闭环、双视图三项和最终放弃均未验。下文为此前用户环境中的证据，不代表隔离验证已完成。

## 续做停点

用户要求先记录问题，本次仅更新记录，不进行宿主操作或继续实验。
最新唯一绑定见 `evidence/resume-window-binding-20261115T032712Z.json`：完整文件路径为本轮 fixtures/WPS-NATIVE-LOOP-20261114.xlsx，UI wps.exe PID 23664 / 根窗口 71503854，原生 et.exe PID 40460 / EXCEL7 3149272；Saved=true，StripTest，原生实例一本簿。这些是最后观测值，续做时若窗口/进程变化须重新核实，不能按旧句柄直接操作。

执行顺序固定：先验证受支持登记与普通面板实际组件版本；就绪后只发一次「在 C1 填入 1」并记录实际写入次数、回读值；用真实执行前副本验首屏可见、左窗起点单击返回、同副本重入后右窗起点单击返回；最后放弃并核对 C1 恢复为空。当前请求=0，以上业务链与按钮均未验。

Excel 沿用已有三项实机结论，不重跑；FF10、旧 E4 和旧 WPS 保留。禁止新增诊断加载项、复制凭据、改 Excel 注册键、重启试错或修改信任/认证白名单。保留受限内存会话身份与跨重开持久身份保护的边界。

## 结论与首个阻断

当前普通 ET 实例未发现 `ExcelBro.ReviewStrip.Connect`，组件未就绪，尚未修复。
现有 `register.ps1 -HostKind Wps` 只写 `HKCU\Software\Kingsoft\Office\ET\Addins\<ProgID>`，这不是已经验证适用于当前普通 ET 模式的登记契约。

本轮只查公开资料和安装文件，不重启、不新建宿主、不更新组件集合、不连接组件，不修改注册表、信任或旧现场。
普通面板本轮 C1 请求仍为 0 次。组件就绪前不发送请求。

## 已观察的事实

1. 既有实机证据：普通面板已加载 freeze-02 源码；新簿原生 COMAddIns 只有已连接的 ExcelMaster.Agent.UI。两个注册表视图都有窄条 WPS 专属登记，LoadBehavior=0，但该 ProgID 不在实例的可用集合中。注册/磁盘版本 1.0.0.2 不能替代实际加载版本。
2. WPS 官方帮助说明的登记入口是 COM 管理器的“添加 DLL / XLAM”及随后勾选；没有在该页给出按版本区分的 Windows ET 专属注册键契约。文档链接：[COM 加载项帮助](https://help.wps.com/c/wps-sheets-editing-collaboration/2104459912305823746-wps-sheets-com-add-in-feature-usage-guide?entry=category)。
3. 官方 API 的 COMAddIns 支持 Item/Count/Update；这里没有公开 Add 或指定独立登记根的参数。链接：[COMAddIns 对象](https://open.wps.cn/documents/app-integration-dev/wps365/client/wpsoffice/jsapi/kso/COMAddIns/obj)。
4. 当前安装的 kso.dll 静态控制流：RVA 0x3e8d0 根据对象字段 +0xe0 构造登记根；模式 1 使用 Kingsoft 根与 ET 名称，其余相关分支将 ET 映射为 Excel 并使用 Microsoft/Office 根。RVA 0x1396c0 明确包含这两个根，RVA 0x46490 包含 ET → Excel 映射。RVA 0x3fec0 从内部选项 0x100004d 取得模式。**本轮没有观测该实例的内部选项值，不能把某个静态分支冒充当前实际执行路径。**
5. COM 管理器添加路径 RVA 0x4ca30 查找并在存在时调用 DllRegisterServer，随后仍会刷新、匹配现有组件及更新用户启用记录。既有 ExcelBro.ReviewStrip.dll 是托管程序集，PE 导出表为空，没有 DllRegisterServer。因此不能把手动选择这个 DLL 当成已经具备自注册能力，也不能断言它在现有登记情况下必然失败。
6. 添加后的启用链可进入 RVA 0x3b920，其中存在对所选登记根下 LoadBehavior 的写入。尚未确认实际根之前，不在 WPS UI 中试“添加/勾选”来间接更改可能的 Excel 登记键。未调用这些私有函数、未修改内部选项，未增加认证白名单。

静态分析仅从磁盘读取安装文件并解析 PE 与指令，没有加载、执行或注入被分析 DLL。
用于分析的 pefile/capstone 安装在本轮输出目录，不改变项目依赖。

## 范围与未决问题

“登记根/宿主模式不匹配”是由当前缺项和静态分支支持的候选解释，尚不是完整根因结论；不能据此宣称 WPS 不支持 COM 加载项或当前版本整体受限。

需要 WPS 对当前 Windows 12.1.0.29158 普通 ET 发行版确认：

- `Kingsoft\Office\ET\Addins` 支持哪种宿主/API 模式？普通面板所属模式能否独立使用它，是否有公开且受支持的检测方式？
- 是否有不写 `Microsoft\Office\Excel\Addins` 的受支持登记途径，适用于已注册的 .NET IDTExtensibility2 组件？
- 管理器手工添加/启用已注册托管 DLL 会修改哪些登记键？没有 DllRegisterServer 的组件应如何通过受支持安装流程加入？
- 认证/用户启用状态如何与“未进入组件集合”区分，而无需直接修改白名单或信任配置？

没有支持证据时，不切换宿主内部模式、不套用博客注册表做法、不改 Excel 注册键，也不将“反复重启后仍缺项”当成宿主限制证明。

## 两端状态

| 项目 | Excel | WPS |
|---|---|---|
| 窄条与唯一退出入口 | 沿用已有正常面板实机通过结论 | 适配代码存在，当前实例发现/加载尚未实现可用闭环 |
| 首屏、左窗单击、右窗单击 | 沿用已有三项通过，不重跑 | 三项未验，首阻为组件未被发现 |
| 本轮 C1 请求、写入、回读、放弃 | 不执行 | 请求 0 次，后续未验 |

FF10、旧 E4、旧 WPS 内容保持；本轮没有提交、部署运行时代码或重跑已有测试。

## 证据

- `outputs/wps-native-loop-20261114/evidence/restarted-native-component-20261115.json`
- `outputs/wps-native-loop-20261114/evidence/installed-registration-literals-20261115.json`（安装文件版本、SHA256 与字符串位置）
- `outputs/wps-native-loop-20261114/evidence/managed-strip-registration-metadata-20261115.json`
- `outputs/wps-native-loop-20261114/evidence/static-registration/0x3e8d0.txt`
- `outputs/wps-native-loop-20261114/evidence/static-registration/0x1396c0.txt`
- `outputs/wps-native-loop-20261114/evidence/static-registration/0x46490.txt`
- `outputs/wps-native-loop-20261114/evidence/static-registration/0x3fec0.txt`
- `outputs/wps-native-loop-20261114/evidence/static-registration/0x4ca30.txt`
- `outputs/wps-native-loop-20261114/evidence/static-registration/0x43870.txt`
- `outputs/wps-native-loop-20261114/evidence/static-registration/0x3b920.txt`
