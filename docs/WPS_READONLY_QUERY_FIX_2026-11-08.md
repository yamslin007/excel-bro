# WPS ID-7：只读查询被恢复身份误挡

## 最终本轮原生结论（14:58Z）：ID-7/ID-6 对照通过

用户已明确确认右侧Excel Bro结果区曾显示17.125、-28.75、309.5三行数值；随后新建对话切换了当前展示。只读核对原查询任务仍completed/9/5、ID-6对照仍failed/9/5；两条正式记录保留，没有以新对话覆盖查询账本。界面观察来自用户正常操作与反馈，工具没有原生GUI截图/点击证据，不宣称自行检查过历史界面。

候选cba6051966a97c90bdb64c9cd40cea86d6600eeb00c64d67236d4b249fe0dfca，在Windows WPS12.1.0.29158/xlsx正常面板：ID-7明确区域查询/本地三行结果展示通过，ID-6可恢复写入缺身份准确停止通过；0写入执行登记，原生setter次数未实证。两本实际绑定路径及保存内容/格式比较见前述证据，不将此前独立ID-7冒称新-d956簿。汇总证据outputs/a1-native-run-20261108-wps-readonly-query/evidence/20261108T145810542343Z-id7-ui-confirmation-and-pair-summary.json。

本轮修复范围已取得上述双向原生证据；额外原生聚合未做，未授权/换簿/限额/引用转写入/聚合等定向自动化证据沿用上文。Excel对应实现和定向检查/构建通过，本轮Excel原生未新增。WPS L1仍缺可靠持久工作表身份，不能从纯查询通过推导写入恢复可用；A1仍未放行，A2保持设计。以下“展示待确认”均为历史停点，现已解除。

## 14:56Z：新候选 ID-6 写入阻断原生对照通过

cba60519…9fe0dfca、同版 Windows WPS 12.1.0.29158/xlsx：本轮精确独立 ID-6-write-block-d956.xlsx 正式绑定与两表授权匹配；turn-452ae44172594f3dbd979bc69c6d4c39 为 write_preview，query_table 返回 identity_unavailable，failed/revision9/seq5，HTTP与隔离SQLite一致。用户实际提示准确指出缺持久身份、未生成计划、原需求保留，没有要求手抄数值或改公式。来源17.125/-28.75/309.5、目标-101/-202/-303，保存值/公式/类型、数字格式、已查基础格式、表序和合并与初态一致；保存字节变化不等于内容变化。0写入执行登记，原生setter次数未观测。证据145424190129Z-ID-6-write-block-native.json及145632189749Z-id6-preservation-audit.json。

与ID-7形成实际用途对照：正式read_only可完成三格本地读取，write_preview仍准确受身份闸门保护；不是放宽写入恢复条件。用户补充仅确认左侧源表B2:B4数值，尚未明确右侧结果卡是否可见，故ID-7数值展示仍待观察，不把读取链通过写成完整面板验收。聚合已有定向替身证据，本候选额外原生聚合尚未做；Excel本轮未增加原生结果。WPS L1仍宿主能力限制、A1未放行、A2设计阶段。

## cba60519 原生 ID-7：读取链通过，继续 ID-6 对照

2026-11-08 14:45–14:50Z：Windows WPS 12.1.0.29158/xlsx 正常面板原句已完成。正式任务 turn-ab489298464046d9a92b86ceb3cb3034 为 read_only、completed/revision9/lastSequence5，仅授权综合票房；真实 query_table(hasHeaders=false, range=综合票房!B2:B4) 完成后 submit_local_result。按正式任务归属取回本地结果三行 17.125、-28.75、309.5，完整未截断，B2 为第一格数据。用户回报按地址读取成功；数值结果卡是否在面板可见尚待明确观察，不以模型完成说明代替该项。

实际任务绑定的是此前独立 outputs/a1-native-run-20261108-wps-identity/fixtures/ID-7-readonly-query.xlsx，而非本轮新 -d956 副本。按真实路径采证，不冒称新副本已使用；新隔离库中的该任务与真实 HTTP 状态一致，首笔任务实际存储隔离已成立。旧目录原失败任务仍 failed/9/5，未更改。保存文件与旧失败时快照相比，全部已用维度单元格值/公式/类型/数字格式及字体、填充、边框、对齐、保护、表序与合并区域无差异。

新隔离库写入执行登记数为0；原生 setter 次数未观测，保持 null，不用登记数或最终内容推算调用次数。候选 cba6051966a97c90bdb64c9cd40cea86d6600eeb00c64d67236d4b249fe0dfca 与已核验运行模块不变，本停点仅补证据与文档，无新生产代码。证据：新运行目录 evidence/20261108T144533679224Z-id7-result-binding-audit.json、20261108T145041530807Z-id7-saved-preservation-audit.json 及保存副本。下一停点为本轮独立 ID-6-write-block-d956.xlsx 正常写入请求，复验身份拒绝与目标不变；该项尚未通过。WPS L1仍是持久身份能力限制，A1未放行、A2不启动。下文保留此前等待/失败记录。

## d956 原生新增阻断：范围确认后选择解析为空

用户在新 ID-7-readonly-query-d956.xlsx 正常入口报告：重新确认范围后出现「请先选择需要操作的工作表。」实际服务协议/模块仍匹配d956，隔离库0规划/0执行，没有新查询任务可采集；不把它记成只读查询成功或身份错误。证据outputs/a1-native-run-20261108-wps-readonly-query/evidence/20261108T141545882460Z-id7-selection-entry-blocked.json；物理setter仍未观测。

代码追踪在 WpsProbePanel 的 onAuthorizeTarget 回调复现同样阻断：从auto切到manual并提交selectedIndexes，却没有同步manualScopeMetadata。随后resolveSelectedSheetIndexes按manual检查发现基线为空/仍属于旧簿，返回[]，WpsAgentPanel在正式规划前报未选表。修复仅在既有显式授权回调中同步本次元数据基线，不制造持久ID、不扩大授权、不改变写入来源/目标核验。

新增回归先红（自动模式确认后解析期望1，实际空），修复后通过；并新增完整WpsProbePanel+真实WpsAgentPanel+查询桥用例，缺SId/CodeName且宿主包装对象每次变化时，用户确认后原句只调一次，查询三格并显示结果卡，夹具setter与写入登记调用均为0。另验后续换簿仍解析拒绝。此前只挂子面板并传selectedIndexes的测试漏了这段父面板同步。

Excel等价入口通过useScopeSelection.adoptCurrentWorkbookScope提交完整范围状态，没有WPS这份独立manualScopeMetadata；定向复跑原授权/范围与查询入口，结果见outputs/id7-scope-fix-excel-parity.log。新候选清单outputs/a1-candidate-20261108-wps-readonly-query-v2/manifest.json，原d956冻结副本、失败记录和测试簿保留，新版原生未验。A1和WPS L1结论不变。

此补丁最终回归：WPS五文件311 passed / 5原有跳过（含完整根面板、范围组件、授权和只读用途），Excel等价范围/授权/查询三文件50 passed；WPS构建含完整tsc通过。后端、协议、共享判据及Excel生产源码与d956不变，复用其131服务端、55共享、74 Excel定向及Excel构建证据，不将分组重复计数。日志outputs/id7-scope-fix-*.log与id7-scope-root-regression.log。

14:40Z：用户已切换至cba6051966a97c90bdb64c9cd40cea86d6600eeb00c64d67236d4b249fe0dfca；实际启动归属、OpenAPI、1371源码及WpsProbePanel在内七个WPS模块、readonlyQuery/sdkToolBridge两个共享模块匹配。原隔离库仍0规划/0执行，未取得实际任务隔离关联。已交接同一本独立ID-7原句重试，若需要仅走正常确认按钮，不用勾选绕路；尚未收到结果，实机不判通过。证据新目录143926/143929/144014*。

旧实机失败保留：19f5860e…a39b95ee，Windows WPS 12.1.0.29158（Application.Version=12.0）、xlsx 桌面加载项。正式 read_only 的 turn-9094091df1774259b77f2543ebad66e1 在 query_table 返回 identity_unavailable，HTTP 与隔离账本相符，未登记写入执行；实际 setter 次数未观测。原始证据 outputs/a1-native-run-20261108-wps-identity/evidence/20261108T113126000791Z-id7-native-readonly-misblocked.json 不更改。

## 根因与修复

- server/app/task_bridge.py 的 BridgeBinding.from_request 原先没有传递 planningGoal，宿主待执行调用也没有可信用途。wpsSdkBridgeHost 对命中恢复查询子集的读取统一调用 executeRecoverableQuery → readWpsWholeSheetInput → 必需 SId，导致 ID-7 虽可读值却被恢复要求误挡。
- 服务端从本次正式请求绑定用途，下发 BridgePendingCall.planningGoal。共享桥在首次轮询绑定并对后续调用核对；用途缺失保持严格路径，不一致或工具参数自报用途均不能放宽读取。
- 新 readonlyQuery 复用共享区域解析、授权目标判定和本地查询器。WPS/Office 独立只读读取器在读值前检查明确矩形与限额、读后再次检查工作簿/授权；WPS 不访问 SId/CodeName。显式 cells 模式完整保留 B2:B4，B2 为首个数据格；聚合依旧在本地，模型只见引用和结构。
- 不产生恢复来源收据，不登记写入执行。本地登记结果继承可信 OwnerClaim 的用途；read_only 拒收写入来源证据，range/cells 两种计划编译均拒绝该引用。切换到 write_preview 会使同任务旧引用失效，不能把只读材料变成历史写入基线。
- write_preview 和旧缺用途任务继续严格恢复读取，来源持久身份及执行器目标身份检查不降级。WPS L1 仍为宿主能力限制，A1 未放行、A2 保持设计。

## 定向证据

真实组件、真实桥/查询器/编译器，网络及宿主为替身：共享 55 passed；Excel 74 passed；WPS 333 passed / 5 skipped；服务端最终 131 passed（含真实 HTTP 轮询的用途字段及生命周期回归）。两端构建含完整类型检查、共享完整 tsc、Python compileall 均通过；最终命令与输出保存 outputs/id7-*.log。分组不当全项目全量，筛选单例时其他用例未运行不计产品跳过。

WPS 正常面板首例使用 ID-7 原句、三格 17.125/-28.75/309.5、SId 缺失及 CodeName 空，消费真实宿主读取回执再渲染本地结果卡；B2 首行、三值顺序和无恢复收据均断言。ID-6 原句同工作簿/两表授权/同区域的写入用途准确返回 identity_unavailable，目标保持 -101/-202/-303。夹具实际 Value2/Formula setter=0，未发写入登记请求；服务端本地引用 range/cells 写入、同任务用途改变、模型自报用途、未授权、换簿、超限和聚合均覆盖。模型运输在面板与 SDK 测试中仍是替身，不能代替真实模型规划实证。

初轮新增测试有两处夹具预期错误：超限固定码实际为 result_too_large；把 write_preview 的 SDK 终结写成 submit_local_result 会被既有写入终结规则拒绝。已修正测试，不放宽生产规则。另 query_table 多余用途参数由既有 schema 丢弃，正式用途仍只来自任务；客户端也拒绝工具参数自报。

## 新候选与原生验收

冻结清单：outputs/a1-candidate-20261108-wps-readonly-query/manifest.json。新隔离运行目录 outputs/a1-native-run-20261108-wps-readonly-query，使用新复制的 ID-7-readonly-query.xlsx、ID-6-write-block.xlsx。不覆盖旧 ID-7/ID-6、原 L1、任务或账本；旧19f服务切换由原前台终端完成，不抢端口。

本次 computer-use 再次在初始化 JavaScript 前失败：kernel31080 exited(code=1)，windows sandbox helper_unknown_error/setup refresh had errors，未控制或操作窗口。因此原生仍待新候选实际加载后，由用户正常面板操作、工具只读取证：

1. 核验新候选完整文件、启动归属与实际 OpenAPI，WPS 模块及共享用途模块逐项匹配；只有第一笔正式验收任务与隔离 SQLite/HTTP 相符后才记实际隔离成立。
2. 新 ID-7 正常面板只授权综合票房，发送旧实机原句；应展示三格值且 B2 第一项。保存，不改任何单元格。记录正式 planningGoal、实际桥事件、本地结果结构和面板可见结果；账本写入执行数与物理 setter 分开记录。
3. 新 ID-6 同条件加选目标表，发送三格静态复制原句；应准确因身份不足停止，不澄清手填值、不改成公式。保存后逐格对照目标与来源。
4. 聚合纯查询可另开新对话验只读；不得通过结果总数未变就推断来源未变。缺可验证物理调用记录时 nativeSetterCount=null，不能用最终值或登记数声称实际零 setter。

当前两端新代码只取得替身与构建证据，新候选原生 ID-7/ID-6 均待验。Excel 旧原生分项不变，本次 Excel 原生未新增。详细停点和候选 SHA 记入新运行目录；旧失败不反改为通过。

### 新运行版已加载，等待首笔 ID-7

用户切换原终端后，d956a0223b209588e1b0b21a406b7cfb06cd8d8269b865f54123e12dbfa0d64e 的完整1371源码、后端启动归属及实际OpenAPI匹配；WPS六模块和 readonlyQuery/sdkToolBridge 两个共享模块 sourcemap 均匹配。证据为新运行目录 evidence/20261108T132538453765Z-probe.json、20261108T132534651310Z-probe-modules.json、20261108T132623247671Z-shared-query-modules.json 和对应 process-ownership。

首任务前隔离SQLite为0规划/0执行，两本新簿字节与初态相同；这仍不是实际宿主任务落入隔离目录的证明。为避免同名旧簿误开，仅把本轮两本尚未使用的独立副本更名为 ID-7-readonly-query-d956.xlsx、ID-6-write-block-d956.xlsx，SHA不变，旧目录文件未变；manifest和采证脚本同步，见fixture-distinct-names.json。已交接新ID-7原句只读停点，尚未取得其结果，原生仍待验；A1和WPS L1结论不变。
