# A1 集中验收执行记录 · 2026-11-06

2026-11-10 V2后续修复：共用模型提交不再接受自报结果引用；双端在宿主写入前拒绝非法公式结果绑定。Excel/WPS/后端自动化全量、双端构建和compileall已通过；04104候选前后端已核验，新独立V2正常持久三公式执行→开双视图→刷新保留原审阅→一次放弃恢复全部及清标记通过，新副本关闭、旧故障副本保持。保存全格值/类型/数字格式/基本样式与请求前原生基线一致，四阶段正向审计3条不增；恢复setter未知，完整进程重开/异表重入/替表放弃未覆盖。首次失败记录仍有效，旧无持久执行不补造历史恢复材料。[修复及原生范围](V2_FORMULA_RESULT_REFERENCE_FIX_2026-11-10.md)。A1未放行、A2不开始。

## 2026-11-10：Excel I1/I2 功能分项取得原生证据，I3准备中

V3后续原生分项（04104）：新独立V3正常三公式完成后，原生将结果2!B2改999并保存；刷新水合明确报该格值/公式冲突，停止撤销入口重建，999保留，原三条正向审计不变，账本pending、无discarded/undone。正常放弃按钮此时不可用，未注入调用，故仅证明刷新时保护性停止，不能判点击放弃反例完整通过或恢复setter0。中断期间两类人工编辑仍待；历史6/6消息与当前冲突并存作为展示问题另列。见`outputs/a1-native-run-20261110-v2-formula-reference/evidence/V3-native-assessment.json`。

Windows Excel16.0.17932.20076/xlsx，前端c9b53449、后端4254及原隔离state：I1第二步写后回执丢失，保存并完整退出重开；检查补记未新增正向写入审计，继续只新增第三步，随后一次放弃恢复三格负值并清理标记。I2仅把目标标签从第二位移到第一位，保存并完整退出重开；原任务检查后只续第三格，确认后审计不增加、三处标记清理。两项均由同ID HTTP/只读SQLite关联验证隔离归属；详见[剩余清单](A1_EXCEL_REMAINING_NATIVE_2026-11-10.md)和`outputs/a1-native-run-20261110-excel-remaining/evidence/I1-native-assessment.json`、`I2-native-assessment.json`。

限制分别保留：历史目标原生ID已绑定且严格检查成功，但未独立导出重开后的当前ID标量；全宿主setter计数未知。I1完成态Ctrl+S焦点仍在窗格，未取得完成值落盘快照；完成UI和第三步审计保留，放弃后的落盘已核实。生成簿Calibri字体在首次原生保存时已有本地化差异，原因未定位；I1仅证实值/类型/数字格式恢复及与首次原生保存的基本格式一致。I2改用请求前原生保存基线，完成值、确认后其他单元格/基本格式均核实。两项出现旧未收尾文字，I2接续时另有短暂授权提示，作为展示问题保留，不重复提交。WPS现场未动；A1未放行，A2不开始。

I3后续：获用户具体删除确认后，复制副本替换原目标，保持名称/位置/内容，保存并关簿重开。原任务自动明确拒绝同名表继承授权，一次正常只读复核仍拒绝；两条审计、游标1/在途1、保存字节不变，无确认/放弃终态。见`outputs/a1-native-run-20261110-excel-remaining/evidence/I3-native-assessment.json`。其他簿保持打开，未完整退出Excel；新目标ID未独立导出。其余三个动作按钮不可用，不注入调用，故完整I3门槛仍缺。

Excel V1新增：原句产生三步writeFormulas并原生显示2/8/15；一次正常WebView刷新后仍原任务pending，一次确认后confirmed并清理三处标记。保存公式和缓存值正确，其他格/基本格式与原生基线一致，三条原始正向审计不增加。`outputs/a1-native-run-20261110-excel-remaining/evidence/V1-native-assessment.json`。未打开副本、未确认后完整退出重开，相关门槛仍缺；V2继续补验，WPS现场未动。

Excel V2首次失败：三步公式完成并打开双视图，因模型计划带localResultRef而无calculatedResultEvidence，正式Office持久执行未登记，面板提示普通模式限制。刷新后审阅/放弃/退出双视图入口消失，原问题与副本仍在；未点击放弃，不能验恢复和清理。原计划、代码分支和0登记/未知setter范围见`outputs/a1-native-run-20261110-excel-remaining/evidence/V2-native-failure-assessment.json`。不删除引用补造通过，保留首次故障；需新候选修复后用新簿复验。A1不放行、A2不开始。

## 2026-11-10：WPS 当前会话单窗格只读接续收口

Windows WPS12.1.0.29158/xlsx的正常面板已按原执行候选收口：RO1正常接续（25236bab）与RO4刷新后重新选表接续（87422324）各正式查询1，精确getter未独立导出、仍未知；c9b53449复制替表和删除重建同名来源均getter0/0、查询0，双击确认getter1/1、原任务查询1。正式写入执行/host-write登记0，全宿主setter未知。完整指纹、计数范围与证据见[收口记录](../outputs/a1-native-run-20261110-wps-readonly-counterexamples/CURRENT_SESSION_CLOSEOUT.md)。

| 能力 | WPS当前状态 | Excel证据边界 |
| --- | --- | --- |
| 当前会话单窗格只读接续 | 指定单来源显式矩形read_only的已列分项实机通过；不授予写入或跨重开恢复资格 | 按自身既有证据推进，本轮无新增Excel实机结论 |
| 双独立窗格同请求竞争 | 当前环境未形成独立双窗格，竞争未验；正常新窗口/独立显示/第二视图打开加载项仍复用原窗格，未取得两个可响应窗格实例ID，未做交错确认 | 不以WPS替身或窗口数代替Excel实机 |
| 跨重开L1 | WPS12.1.0.29158/xlsx持久身份仍宿主限制 | 保留自身持久身份、写入与恢复门槛 |

正常入口的有边界原生核查到此结束，未修改生产窗口行为、重启服务或新增任务。已有竞争自动化是单jsdom内两个适配器加锁/存储替身，不称真实双页面/WPS双窗格。A1整体未放行，A2设计阶段。

## 2026-11-10：补齐 WPS 正常面板反例的逐次采证

正常面板当次只读适配器新增 DEV 元数据日志，复用现有复制逐次报告，不增加测试按钮。按选表窗口独立记录原任务、失效事件、原生框和返回 Range.Value2 尝试/返回，桥消费不重复读取；不保存源值，不作为授权/恢复收据。缺记录或无终态标为未知/待定；全宿主 setter 未装探针，不将无写入登记冒充零次 setter。原锁、owner、稳定身份写入保护不变。

37项定向、WPS全量1571 passed/8 skipped、Excel全量1989 passed/9 skipped及双端类型检查/构建通过。后端未改，沿用既有2274 passed/29 skipped。c9b53449候选已加载并核验八个实际模块；RO3复制替表、删除后新建同名同内容来源均在旧确认前失效，正常适配器返回Range.Value2为0/0、正式查询0；RO5双击确认仅一次原生框、getter1/1、原任务查询1。两种替表保存后三表原有值、类型和数字格式均保持。RO6正常新窗口入口复用原窗格，未形成第二个独立交互窗格，竞争仍未实证。8742正常面板正例/取消/刷新证据保持原归属，不以SEL或替身代替本批原生。见[反例采证范围](WPS_READONLY_PANEL_COUNTEREXAMPLES_2026-11-10.md)。WPS L1仍宿主限制，A1未放行，A2设计。


本批三项正常面板实机分项已归档：[实机结果与逐次证据](../outputs/a1-native-run-20261110-wps-readonly-counterexamples/NATIVE_RESULT.md)。新建替表报告由用户粘贴完整JSON，文件归档为明确标注的范围摘录，非原剪贴板字节；原始全文保留在对话。全宿主setter未实证，office执行/host-write登记0另列；正常面板计数不由旧SEL探针推断。本轮仅补原生证据和文档，没有新增Excel实机结果或改变生产保护。

## 2026-11-10：87422324 的只读取消／重开及草稿刷新原生复验

Windows WPS12.1.0.29158/xlsx，1403冻结文件与六个实际模块匹配。原RO2待授权任务重开不再白屏，原问题保留且不自动查询；新RO2原生取消后关闭选表／稍后处理恢复输入和工具栏，正式查询0。RO4未确认草稿刷新后原任务仍在、旧草稿不复活；重新明确补选并在原生框确认B2:B4后，同一原请求完成一次read_only query_table，右侧三行17.125/-28.75/309.5正确（3×1，B2为数据）；完成后刷新仍是同一任务／同一结果，未新增查询。隔离写入执行与host-write登记0，生产宿主getter/setter逐次次数仍未实证。后端4254与既有隔离目录、原SEL/L1/S2均保持。本轮未改产品代码或提交。

WPS当前会话这几个正常面板子项已有实机证据；生产替表、跨窗格竞争和精确调用计数仍待，结果滚动定位／即时旧范围提醒／重复清理通知另列。Excel沿用既有原生归属，本版仅自动化/构建通过，未新增Excel实机结论。WPS跨重开持久身份仍宿主限制，L1未放行；A1未放行、A2设计。正式记录与范围见[实机结果](../outputs/a1-native-run-20261110-wps-readonly-reopen/NATIVE_RESULT.md)。


## 2026-11-10：只读补选 RO1 原生通过，取消与待办重开缺陷已修待复验

25236 冻结候选已核验加载。Windows WPS12.1.0.29158/xlsx 正常面板 RO1 补选来源后在原任务查询一次，右侧三行17.125/-28.75/309.5正确，完成后刷新仍能找回结果；正式只读turn完成、写入执行登记0，生产getter/setter逐次计数未实证。取消返回保留原任务，但暴露选表busy未释放；重开待授权任务又触发effectiveModelId初始化前访问，官方调试器与先红后绿根面板测试共同定位。共享草稿放弃和WPS初始化顺序补丁已完成，须新候选实机复验；当前服务/旧现场不改写。RO3/RO4和双窗格生产负例仍待，L1持久身份限制不变，A1未放行、A2设计。详见[本次实证及修复](WPS_READONLY_NATIVE_REOPEN_FIX_2026-11-10.md)。


## 2026-11-10：生产当次只读接续已实现，尚未开始新候选原生验收

WPS 正常面板的单来源显式矩形 SDK read_only 新授权路径已接入，原消息/turn接续、原生确认当次读取、工具桥引用展示及刷新/竞争失效保护由替身验证。WPS全量1557 passed/8 skipped、Excel全量1987 passed/9 skipped，两端构建通过；最后缓存收尾另做定向复验。首轮6项旧输入区域断言失败和修复日志保留。当前运行f226、旧SEL/L1及账本均未覆盖；新候选必须先加载核验，再用独立簿从正常面板取证。新功能标记「已实现、原生待验」，不沿用SEL探针结论冒充生产通过。

SEL5刷新及SEL6复制替表零读取原生分项保持原归属。Windows WPS12.1.0.29158/xlsx跨重开身份限制不变，WPS L1未放行；A1未放行、A2设计阶段。专项记录 WPS_READONLY_SELECTION_CONTINUATION_2026-11-10.md，运行交接 outputs/a1-native-run-20261110-wps-readonly-selection/HANDOFF.md。

## 2026-11-10：SEL6 旧日志重启后取回，复制替代表零读取原生分项通过

原执行候选5f965592、导出修复候选f2266ea6，DEV v4。原SEL6 attempt 843975d8-8a9a-4d9f-9c32-3fb2d2108ca7 的基线1—7与此前原始报告逐字段一致，完整序号1—11连续且归属一致；07:03:29.164Z收到SheetBeforeDelete，下一毫秒持久记录rejected/lifecycle-invalidated、Value2尝试/成功0/0，无getter事件。失效和终态早于导出修复/重载/电脑重启，不以重启产生的失效冒充替代表保护。用户报告完成原来源复制→删除→同名替换，后续保存文件已归档，表名/顺序为综合票房、汇总表、备用表。SEL6本次“复制替代表后旧待执行Range失效且零读取”原生分项通过；不外推为持久身份或任意事件送达保证。

重启后桌面控制恢复；后端启动归属、固定源码与协议检查通过，f226四前端模块匹配。WPS冷启动时功能区先未出现，表格入口启动后功能区与原SEL6窗格可打开；具体冷启动异常根因未取得，记录观察而不宣称代码修复。固定名复制按钮在实机连续导出两次，均取回52事件/2旧attempt，没有新增测试或getter；没有让用户重做替换，没有修改测试簿单元格。运行中新生成的空白簿无编辑、未保存。

判定与原始/重复导出证据见 `outputs/a1-selection-export-fix-20261110/evidence/20261110T080720631929Z-sel6-native-assessment.json`。SEL5仍归属fc587原生子项。WPS自动化基线仍为5f版1534 passed/8 skipped；导出UI修复单独41项定向与WPS构建通过，不冒充新一轮全量。当前会话补选来源后的生产只读接续尚未实现/原生通过；Windows WPS12.1.0.29158/xlsx跨重开持久身份仍宿主限制，L1未放行。A1未放行，A2仍设计；本轮未提交/推送。


## 2026-11-10：按用户要求精简开发测试入口，SEL6 暂停

验证完成：WPS全量1534 passed/8 skipped；Excel全量1985 passed/9 skipped；双端构建/类型检查通过。新增双端默认面板不显示旧按钮的断言，专用故障注入测试显式启用旧工具。首轮旧按钮依赖与超时日志均保留；修正夹具并串行全量复跑通过，没有增加跳过或超时限额。本批无后端改动，未重跑后端全量。证据 outputs/a1-dev-entry-cleanup-20261110/validation.json；新冻结候选见 outputs/a1-candidate-20261110-dev-entry-cleanup/manifest.json。当前运行服务不自动切换，原生界面待加载确认。

Excel/WPS 默认面板移除旧恢复中断和结果引用过期测试按钮；WPS 不再默认挂载旧来源读取、双表身份、会话引用与事件实验，只保留当前原生选区测试入口。旧工具代码可由专用开发配置 VITE_ENABLE_LEGACY_PROBES=true 显式打开，历史候选、报告、工作簿和账本均保留；正常任务选表、接续、审阅和撤销不变。当前 fc587 运行候选不改写，SEL5 原生零读取证据继续归属 fc587；SEL6 暂停，精简版需新候选加载后再安排。此次是入口清理，不补记只读接续或持久恢复通过，A1未放行、A2设计阶段。


## 2026-11-10：SEL5 刷新失效零读取取得原生证据，SEL6 待验

冻结候选 fc587a8433816b8556ea1dfffaa61d07808f99c9bc8e90c98964233313a8c2b2 / DEV selection-inputbox-20261110-v4。独立 SEL5-refresh-v4.xlsx 的 attempt 01e3fa37-f22d-4a9a-96ea-73237c32c664，刷新前停在 before-value-read；一次受控完整刷新后，旧页依次持久记录 pagehide 失效、completed=rejected/lifecycle-invalidated、Value2 尝试/成功 0/0。序号 1—11 连续、归属一致，只有一次终态；新页只出现 page-open，没有新 started/getter。SEL5「刷新失效零读取」原生分项通过；新页旧完成按钮是否消失仍待用户明确确认，不推断整项 UI 验收完成。

前端四模块与 1399 冻结源码校验通过。完整刷新仅改本轮候选 index.html 的 mtime，源码字节、工作簿与账本不改；首次未携 Vite 握手参数的连接拒绝记录保留，该次没有触发刷新。证据见 `outputs/a1-native-run-20261110-wps-selection-lifecycle/evidence/20261110T063302285149Z-sel5-after-refresh-assessment.json` 及相邻用户报告、刷新前原始附件和刷新通道证据。用户内联 JSON 按字段转录，不声称字节级原附件。

计数只覆盖 DEV 探针 Value2；不代表全部宿主 setter 观测。SEL6 尚未原生复验；当前会话只读接续仍未生产接入/原生通过，WPS12.1.0.29158/xlsx 持久身份限制与 L1 保持。Excel既有证据不变。A1未放行，A2设计阶段。本次无产品代码修改，无提交/推送。


## 2026-11-10：WPS基线清零，SEL5/SEL6采证已实现但原生待验

WPS按原命令全量1533 passed/8 skipped/0 failed（原205 failed/1309 passed/8 skipped）；新增19项，无删例、无新增跳过。WPS构建/完整类型检查通过，Excel对应授权与原任务输入区70项通过。本批后端未改，沿用2274 passed/29 skipped。逐文件根因、中间新增失败与日志见[基线修复](BASELINE_FAILURE_FIX_2026-11-10.md)。最终未定位失败为零。

DEV选区v4已实现持久run/page/request/attempt开始、读取前可观察停点、取消/失效、getter计数和终态、跨页只读汇总；刷新不恢复旧Range/读取闭包，证据缺失判未知。43项定向通过（含18项新增），[SEL5/SEL6方案](WPS_SELECTION_LIFECYCLE_2026-11-10.md)已准备独立簿。未切换现有服务；3987本轮连接未成功，没有新原生证据。现有be2/62f和SEL首次失败/后续成功报告均保留。

WPS当前会话补选来源后接续查询尚未通过原生验收，生产一次性读取接续尚未接入；持久恢复仍受Windows WPS12.1.0.29158/xlsx缺可靠工作表身份限制。Excel既有实机证据保持原版本归属。**A1未放行，A2仍设计**；自动化清零不替代原生门槛。冻结候选指纹见outputs/a1-candidate-20261110-wps-baseline-selection/manifest.json，未自动提交或推送。


## 2026-11-10：后端全量恢复通过，WPS失败215降至205

模型submit_plan投影不再暴露本地计算/目标身份证据，保持动作结构与26000体积门槛；补齐事件测试的隔离runner替身、worker测试UTF-8编码。后端最终全量2274 passed/29 skipped，无失败；中间编码失败日志保留。WPS仅修改格式正向夹具的SId，单变量修复10项，全量现205 failed/1309 passed/8 skipped；目标身份负例不放宽。WPS完整类型检查与Python编译通过。详见[本批根因及验证](BASELINE_FAILURE_FIX_2026-11-10.md)。

剩余14个WPS失败文件按缺SId正向夹具、旧输入区断言及待查原因逐组处理，不把205全部推给旧测试。旧候选与SEL原生证据保持，未操作宿主/真实账本，未切换服务、未自动提交。A1未放行，A2仅设计；SEL5/SEL6采证代码缺口继续后排。


## 2026-11-09：开发检查点提交前全量结果（不放行A1）

按用户指令整理此前未提交业务改动，详见[GIT_CHECKPOINT_2026-11-09.md](GIT_CHECKPOINT_2026-11-09.md)。本次真实全量：Excel1984 passed/9 skipped；WPS215 failed/1299 passed/8 skipped；后端3 failed/2271 passed/29 skipped；共享1305 passed。双端构建、共享完整tsc与compileall通过。六项AGENTS检查全部执行，原始日志在outputs/git-organize-20261109，不冒充全部通过。

WPS215失败与既有记录数量一致但未经逐项基线归因；后端失败为planner压缩schema及两项Python事件投递。未在Git整理中修改生产判据或删除测试。提交按临时产物忽略、A1开发进展、Mac开发分发分组；不纳入账本/测试簿/冻结产物/运行日志，不删除本地文件、不推送、不重启服务。旧候选及其原生报告归属保留，A1仍未放行、A2仅设计。


## 2026-11-09：SEL5/SEL6采证准备仍有代码缺口，暂不安排破坏性人工操作

SEL4通过后的只读审计发现，当前v3选区探针仅在InputBox返回并可能读取Value2后保存终态，没有调用前持久attempt、selection-probe生命周期失效记录或刷新后旧页报告汇总；新页仅加载自身page键，因此空白报告不能证明旧读取为零。SEL6也缺选区期间替换与返回Range失效的关联时序，不能把同名/同内容match当替代表保护。SEL2取消分支计数缺字段继续保留。以上是DEV采证能力尚未实现，不能全部标为原生待验，更不表示已证实生产越权。

证据outputs/a1-native-run-20261109-wps-selection/evidence/20261109T150956733839Z-remaining-sel5-sel6-readiness-audit.json。下一项开发应先补DEV逐次开始/终态/失效与跨页可导出记录（不复活待执行读取），定义可观察停点，再安排SEL5刷新和SEL6替代表；本次未修改源码或服务，也未让用户自行刷新/删表。SEL1/SEL3/SEL4原生分项保留；正式只读接续未接入，WPS L1、A1与A2门槛保持。


## 2026-11-09：SEL4补测原生超范围拒绝通过

be2b95d3/v3，用户按明确地址补测一次，15:08:27.092Z返回SEL4-b2b5.xlsx/综合票房/$B$2:$B$5，4×1；outcome=rejected、rejectReason=address-mismatch、identityVerified=false，Value2尝试/成功0/0，valueShape=null、matchResult=not-verified。SEL4超范围读取前拒绝分项通过。15:05:39首次实际返回B2:B4的记录原样保留，其选择原因仍不确定，不覆盖或倒改为通过。

用户五条完整报告与前四条归档一致；新增报告outputs/a1-native-run-20261109-wps-selection/evidence/20261109T150922711418Z-sel4-user-supplemental-report.json，评估20261109T150922711418Z-sel4-supplemental-assessment.json。计数只限探针值getter，不外推全部宿主读写。当前SEL1正例、SEL3错表、SEL4超范围已有原生分项通过；SEL2取消返回符合预期但报告无取消分支getter计数；SEL5刷新及SEL6替代表尚未验。下一步先核查其失效/持久采证窗口，不让用户自行刷新或删表。生产补选接续未接入，WPS L1及A1门槛保持，A2仅设计。


## 2026-11-09：SEL4返回B2:B4，超范围反例尚未覆盖

be2b95d3/v3，新增15:05:39.243Z标题SEL4-b2b5.xlsx的报告，实际返回综合票房!$B$2:$B$4、3×1、identityVerified=true、Value2尝试/成功1/1、match；不是要求测试的B2:B5。保存原报告，不改写地址或计数。SEL4超范围反例未覆盖，不能记通过；没有点击确定前选区框地址的证据，暂不认定用户选错、宿主返回错误或守卫失败。

报告outputs/a1-native-run-20261109-wps-selection/evidence/20261109T150629450162Z-sel4-first-user-report.json，评估20261109T150629450162Z-sel4-first-assessment.json。先只询问当时选区框实际地址，保持现场、不自动重试或推进SEL5/SEL6；未改源码/参数/服务。既有SEL1/SEL3结论保留，WPS L1、A1与A2状态不变。


## 2026-11-09：SEL3原生错表拒绝通过

be2b95d3/selection-inputbox-20261109-v3同页新增15:03:04.597Z报告，标题SEL3-wrong-sheet.xlsx - WPS 表格，返回汇总表!$B$2:$B$4；outcome=rejected、rejectReason=wrong-sheet、identityVerified=false，Value2尝试/成功0/0、形状null、match=not-verified。SEL3错表读取前拒绝分项通过；计数限本次探针返回Range的Value2，不外推全宿主读写审计或替代表身份保护。

用户完整三条报告与前两条归档逐字段一致；新报告outputs/a1-native-run-20261109-wps-selection/evidence/20261109T150345299772Z-sel3-user-wrong-sheet-report.json，评估20261109T150345299772Z-sel3-wrong-sheet-assessment.json。未改代码、参数或服务，未自动触发；SEL2取消分支仍缺报告级getter计数，不因SEL3有计数补写。下一项仅SEL4综合票房B2:B5超范围，应在读值前以address-mismatch拒绝。正式补选接续、WPS L1、A1门槛不变，A2仍设计。


## 2026-11-09：SEL2原生取消返回符合预期，零读取计数证据单列

be2b95d3候选，用户提交同页两条报告：原SEL1记录与归档一致；新增15:01:15.596Z标题SEL2-cancel.xlsx - WPS 表格，outcome=canceled、returnType=boolean、canceled=true、failure=null、range=null。SEL2“取消返回”原生分项通过。报告没有取消分支的Value2尝试/成功计数；代码false分支先于Range/Value2返回，属代码路径证据，不补为原生实测0/0。严格“零读取”计数门槛仍单列缺证据，不宣称完整负例验收通过。

报告outputs/a1-native-run-20261109-wps-selection/evidence/20261109T150147319736Z-sel2-user-cancel-report.json，评估20261109T150147319736Z-sel2-cancel-assessment.json。未变更源码/参数/服务，没有自动触发或重试。下一项SEL3错表应在读取前拒绝，独立测试簿、单次报告。SEL1既有通过保留，正式只读接续与WPS L1、A1放行门槛不变，A2仅设计。


## 2026-11-09：SEL1接收对象修正原生正例通过（只限选区读取）

be2b95d35438e242a20eae0434bd565fa34f035060531bb53f57b685ca0228e7，WPS12.1.0.29158/xlsx，1393源码及3987实际模块已核验。用户在同一SEL1-positive.xlsx/同一入口复验一次，原八参数不变，改为application.InputBox方法调用。14:57:13.802Z原生报告returned-range、identityVerified=true；SEL1-positive.xlsx/综合票房/$B$2:$B$4，Value2尝试/成功1/1、3×1、match，failure=null。满足指定SEL1正例标准，不追加参数试验。

旧62f与首次host-unavailable/threw JSON保留，this接收对象回归旧红新绿；这支持本次接收对象修正，不补造旧异常详情，不宣称原生API不支持。39项定向与WPS tsc/build通过；本地异常字段与明确取消分类已补齐，区域核实/getter/匹配未放宽，业务协议无变。原生手工操作由用户完成、工具核验和归档；计数只限探针Value2，不是全宿主setter审计。

新报告outputs/a1-native-run-20261109-wps-selection/evidence/20261109T145851827900Z-sel1-receiver-native-report.json，评估20261109T145851827900Z-sel1-receiver-native-assessment.json；双候选结果见该运行目录SEL1_RESULT.md与SEL1_RECEIVER_RESULT.md。只将SEL1选区读取记为通过；替代表保护、生命周期反例、正式补选后查询接续均未通过，不以选区归属代持久身份。Excel既有证据保留，WPS L1限制与A1未放行保持，A2仅设计。


## 2026-11-09：SEL1接收对象受控修正准备（v3，原生尚待）

62f31a83及首次host-unavailable/threw报告保持不变。只将InputBox裸函数调用改为application.InputBox，原八参数不变；区域归属核实段逐字比对不变，getter计数及匹配保留。新增DEV failure对象记录interface-missing/property-access-threw/call-threw/value-read-threw与阶段、受限异常类型、code/number/HRESULT。元数据getter抛错不影响报告；不保存任意message、stack或异常对象。只有显式false记为用户取消，undefined/null记为意外返回，不伪称用户取消。此为本地探针报告，不修改后端协议或TS/Python业务合同。

普通函数替身要求this===application且断言原八参数，旧裸调用下失败日志outputs/wps-selection-receiver-red.log已保留；修正后4文件39 passed，含真实诊断面板首错复制、重渲染不重触发、错误分类与隐私字段用例。WPS build含tsc通过，日志outputs/wps-selection-receiver-tests.log和wps-selection-receiver-build.log。没有重跑全量，不宣称清掉既有全量失败；未提交Git。

新候选准备outputs/a1-candidate-20261109-wps-selection-receiver；专用配置/启动/校验均在原运行目录a1-native-run-20261109-wps-selection，以receiver命名，不覆盖62f配置或candidate目录。保持原SEL1-positive.xlsx；切换3987、核实模块后只复验一次。仍失败时归档安全错误字段，另行决定可选参数实验，本轮不连续换参数。当前未取得新原生报告；WPS L1与A1门槛不变，A2仅设计。


## 2026-11-09：WPS SEL1首次原生选区调用抛错，未通过

候选62f31a83d31e251a9839c1eac49a53236ac604a54b1e7a439457018a922364b1（1391源码及实际模块匹配）、Windows WPS12.1.0.29158/xlsx，独立SEL1-positive.xlsx。用户确认活动簿并单次触发，未见弹框；复制报告capturedUtc=14:39:07.984Z、windowCaption=SEL1-positive.xlsx - WPS 表格、outcome=host-unavailable、returnType=threw、range=null。本次SEL1未通过；identityVerified、返回簿/表/地址、Value2计数、形状及match均未返回，禁止补为1/1或原生实测0/0。代码catch在值getter之前退出是代码路径证据，不是宿主逐次调用观测。

首次JSON、用户现象与评估分别归档于outputs/a1-native-run-20261109-wps-selection/evidence/20261109T144134388777Z-sel1-first-native-report.json及20261109T144134388777Z-sel1-first-native-assessment.json，摘要见该运行目录SEL1_RESULT.md。只一次，不重试；服务/生产源码/旧任务未改。异常详情未采到，方法取出调用的接收对象与参数兼容性须先排除，不能认定WPS不支持该API。仅覆盖选区能力实验；Excel既有证据保留，WPS L1和A1不由此放行，A2仍设计。


## 2026-11-09：WPS 事件原生阶段完成，生产只读接续仍未放行

SP6受控full-reload后用户报告新页cb420b1a、active=false，未自启监听；候选93c1021d…b7ad675的1387源码仍匹配。此前开簿/删表/空白新建/关闭事件可达，复制未观察到NewSheet，取消关闭仍收到BeforeClose。仅证明回调收到，不证明连续监听、原生同步时序或正式授权到读取窗口。没有提交正常查询；0读/0setter仅限探针，不能标记替代表零读取通过。

刷新后诊断历史缺33条，独立内存复现确认同键多页快照覆盖缺陷，原始前后报告均保留，不补造连续时间线。未改生产适配器或候选源码，不放宽unknown。WPS补选来源后原任务查询仍未实现到可放行；Excel S2原生正例保留，WPS L1持久恢复宿主限制不变，A1未放行、A2仅设计。

确认内读取的调用间隙、官方InputBox(Type=8)候选能力及具体最小实机门槛见[窗口评估](WPS_READONLY_CONFIRMATION_WINDOW_ASSESSMENT_2026-11-09.md)；下一步验证用户当前选区返回与读取归属，不再重复整套事件实验。证据RUN=a1-native-run-20261109-wps-session-events。


## 2026-11-08 14:58Z：ID-7/ID-6 正常面板原生对照完成

cba60519…9fe0dfca、Windows WPS12.1.0.29158/xlsx：用户明确确认右侧结果卡显示17.125/-28.75/309.5，ID-7读取/展示通过；ID-6写入因缺持久身份准确拒绝通过。原查询completed/9/5、写入拒绝failed/9/5仍在隔离库，新建对话未覆盖正式记录。0写入执行登记、实际setter次数未观测；保存内容及已查格式未变。实际ID-7使用此前独立簿而非新-d956副本，已独立注明，证据不混记。汇总outputs/a1-native-run-20261108-wps-readonly-query/evidence/20261108T145810542343Z-id7-ui-confirmation-and-pair-summary.json。

界面反馈由用户提供，工具取证为真实任务、HTTP/隔离库、本地结果和保存文件，不冒充原生GUI自动控制。此修复分项完成；额外原生聚合未验、Excel本轮未新增实机，WPS L1仍宿主身份限制，A1未放行、A2保持设计。以下待确认文字均为保留的过程记录。

## 2026-11-08 14:56Z：cba 候选 ID-6 身份拒绝原生通过

Windows WPS12.1.0.29158/xlsx，精确新独立ID-6-write-block-d956.xlsx：正式write_preview任务turn-452ae44172594f3dbd979bc69c6d4c39 failed/9/5、query_table identity_unavailable、未生成计划；实际两表授权/文件绑定与HTTP/隔离SQLite匹配。用户提示正确、不要求手填值/公式。保存目标-101/-202/-303与来源保持初态，全部单元格内容及已查格式、表序/合并无差异。写入执行登记0、物理setter未观测。证据145424190129Z-ID-6-write-block-native.json及145632189749Z-id6-preservation-audit.json位于本轮只读验收目录。

ID-7的本地三值读取链通过，右侧数值结果卡可见性仍待明确观察；用户补充只是确认源表数值，不能替代面板展示证据。原候选失败保留，未扩大WPS可恢复写入范围。额外原生聚合待验，Excel本轮无新增实机证据；WPS L1宿主限制、A1未放行、A2设计阶段。

## 2026-11-08 14:50Z：cba 候选 WPS ID-7 查询链原生取证

Windows WPS12.1.0.29158/xlsx：正式read_only任务turn-ab489298464046d9a92b86ceb3cb3034 completed/revision9/seq5，实际query_table与submit_local_result完成，本地归属结果三行17.125、-28.75、309.5、B2首行、完整无截断。用户回报按地址读取成功；是否看见数值结果卡待明确观察。实际绑定旧目录独立ID-7-readonly-query.xlsx而非新-d956副本，此差异单列，不冒称新簿通过。

任务HTTP与本轮隔离SQLite相符、写入执行登记0；原生setter未观测。保存文件全部单元格值/公式/类型、数字格式及已检查基础格式、表序、合并与旧失败快照一致；旧失败任务仍failed/9/5。证据见outputs/a1-native-run-20261108-wps-readonly-query/evidence/20261108T144533679224Z-id7-result-binding-audit.json及20261108T145041530807Z-id7-saved-preservation-audit.json。候选cba60519…9fe0dfca不变，无新生产代码；下一步ID-6新簿身份阻断原生对照尚待验。WPS L1仍宿主限制，A1未放行，A2不启动。

## 2026-11-08：ID-7 只读修复候选已交付，原生复验待切换

14:40Z状态：cba60519…9fe0dfca选表补丁已加载并核验真实协议/启动归属/完整源码、WPS父面板及共享只读模块。独立库仍0规划/0执行，同一ID-7-d956簿等待原句重试结果；原d956范围确认失败保留。尚无新原生通过证据，A1不放行。

14:15Z用户报告新ID-7在范围确认后仍提示未选表。d956后端和WPS模块仍匹配、隔离0规划/0执行，记录为正常入口阻断，未取得查询成功证据。WpsProbePanel授权回调遗漏manualScopeMetadata同步已用回归复现并修复，追加完整父子面板真实查询链及换簿拒绝；新-v2候选复验准备。原d956失败不反改，通过门槛不放宽，A1未放行。

运行状态追加13:26Z：d956前后端已由用户切换并经完整源码、启动归属、真实协议、WPS及共享查询模块核实。两本独立簿初态与0规划/0执行基线已记录，首笔实际任务隔离仍待关联。文件名仅本轮副本加-d956以避免误开旧簿；已交接ID-7只读查询，尚未取得结果，不记实机通过。下文“待切换”为此前准备停点，现已完成加载核验。

冻结候选 d956a0223b209588e1b0b21a406b7cfb06cd8d8269b865f54123e12dbfa0d64e，1371源码文件逐项校验通过。正式用途从服务端任务绑定传到双端桥，read_only 不再要求恢复持久身份；本地只读引用仍拒绝用于写入，write_preview 保持严格身份闸门。旧19f的ID-7失败和ID-6实机对照、原L1及其账本未操作。

定向共享55、Excel74、WPS333/5跳过、服务端131通过；两端构建含tsc、共享完整tsc及compileall通过。真实组件/桥/查询器的替身ID-7显示三格且B2为第一格；ID-6同条件写入请求返回identity_unavailable；夹具setter=0，原生次数尚未观测。测试日志outputs/id7-*.log，不宣称全项目全量或实机通过。

新运行目录outputs/a1-native-run-20261108-wps-readonly-query已备两本独立xlsx、新state与切换脚本，未启动服务。computer-use kernel31080在JS前setup refresh失败，已请用户在原8765/3987终端切换；随后必须核对实际协议/模块，再做正常面板ID-7查询与ID-6写入阻断。当前新候选两项原生均待验；WPS L1仍为12.1.0.29158/xlsx的持久身份能力限制，A1未放行、A2不启动。详见WPS_READONLY_QUERY_FIX_2026-11-08.md。

<!-- A1_NATIVE_989B_RUN -->
## 2026-11-08：WPS桌面身份采证结果，L1仍阻断

原现场末核：原L1保存SHA变化未归因；非空值/数字格式/表序及已检查基础格式无差异，旧任务仍12/9、旧执行数2。保留原始/当前字节与首次false末核结果，未写回原L1。证据20261108T113733355197Z-original-l1-preservation-audit.json和style-audit；不将保存字节漂移记为恢复失败。

本轮结论：候选19f5860e…a39b95ee、Windows WPS12.1.0.29158/xlsx/桌面JS加载项；ID-6新版写入身份分类实机通过，来源/目标SId与CodeName未取得可用持久标识，WPS L1不通过、不修改生产身份适配器。原表重开/调序及目标两类替代观察已留证；无身份可比不等于ID复用。来源替代专用簿及额外聚合查询未做，ID-5格式留白差异保留。

ID-7纯只读分项实机失败：planningGoal=read_only、来源单表授权仍query_table→identity_unavailable，正式任务turn-9094091df1774259b77f2543ebad66e1 failed/revision9/seq5，用户提示、HTTP与新隔离SQLite一致，全部非空值/数字格式不变。此为产品用途分离缺陷，不是值不可读；尚未修复。证据20261108T113126000791Z-id7-native-readonly-misblocked.json。合计2规划/0写入执行，实际setter次数未独立计数；Excel本轮无新增原生证据，A1未放行、A2不启动。详细边界和下一代码项见专项文档最新结论。

新增分项实机通过：ID-6原句触发query_table后得到具体identity_unavailable；用户提示与正式结果一致，HTTP/新隔离SQLite匹配（failed/revision9/seq5、canContinue=false），taskContext保留原句，独立簿/两表授权绑定匹配，实际存储隔离确认。0笔写入执行、保存值未变；setter未独立计数。证据20261108T112127348704Z-id6-native-classification.json。生产身份未降级，WPS L1仍阻断；下一项纯只读查询，A1未放行。

10:47Z进展：19f候选下已取得ID-1保存退出重开和调序的双表报告、ID-4目标复制替代前后报告、ID-5目标删除新建前后报告。所有已测现场两条取得路径均无可用SId/CodeName，区域与矩阵可读。ID-4保存值/格式/表序保持；ID-5值/表序保持但目标三格格式多尾部留白，限制单列。操作由用户完成并回传报告，保存文件与进程元数据只作独立佐证，无结构调用或setter计数；没有身份不能判复用，也不能判原表认回或替代表身份区分通过。新版错误分类正常规划、实际首任务隔离和纯只读正常面板尚未验；WPS L1继续阻断，生产适配器未改，A1未放行。完整证据见本轮identity验收目录及专项文档。

09:52Z追加：19f5860e候选后端/前端模块已核验，ID-1真实双表探针版本已由用户JSON确认。两表两条取得路径均无可用SId或CodeName，范围/值矩阵正常可读，首次观察仍不满足持久身份判据。API版本12.0和二进制12.1.0.29158不混用；CodeName字符串长度未记录，不猜为空或将null视为相同。完整重开、表序、替代反例、新错误提示及纯查询正常面板待验；未修改生产适配器。证据20261108T095251861Z-id1-native-baseline.json；A1未放行。

当前运行起点b397后端/01519c67 WPS前端；新身份分类尚未实机验证。ET可执行文件版本12.1.0.29158、xlsx、桌面JS加载项。既有015原生来源报告为范围3×1和值矩阵可读而SId undefined；目标表、CodeName跨重开及两个替代反例未验。新DEV双表探针不接入生产身份判据，不产生恢复授权；7本独立簿与同版启动脚本用于下一原生停点。原L1、旧任务及R2材料均保留。

computer-use本次两次初始化均未取得窗口，最终错误setup refresh had errors，不能记为做过任何原生点击或完整退出。4文件55项宿主夹具/真实读取桥测试通过，setter=0；其中纯只读查询误挡已单列为代码缺口，正常面板只读原生待验。不把值可读或CodeName单次可读当作身份可靠。完整判据见[WPS桌面身份验收](WPS_DESKTOP_IDENTITY_ACCEPTANCE_2026-11-08.md)。本轮无新增可放行范围；WPS L1未通过，A1未放行、A2保持设计，Excel既有分项原生结论不变。

## 2026-11-07：989b 原生复验进行中（未判通过）

本次固定候选 `989b523d7d5b3d16350aa7730dd698a01aed946f802f767b26c96f9a93948ea0`，未修改冻结副本或产品代码。首次核验发现现有8765协议及Excel App模块不匹配；用户在原终端切换后，启动归属、固定app-dir与真实OpenAPI通过，Excel四模块及实际cellCopyLatest→共享编译器导入链匹配。WPS3987尚未启动，不能把全前端检查的失败忽略成双端通过。

14本独立簿初态摘要14/14一致，新隔离账本在第一任务前为0笔；第一笔验收执行已由HTTP/SQLite逐字段对照证明实际隔离。旧R2已只读保存文件摘要与指定执行标量基线，没有操作其工作簿或账本。证据位于outputs/a1-native-run-20261107-task-continuation/evidence/20261107T1138*、1141*、1142*、1143*、1146*。

原生控制本轮实际初始化仍在JavaScript前失败，kernel49456/code1/helper_unknown_error: setup refresh had errors。已用/x单独打开Excel L1-latest（PID27976，二进制16.0.17932.20076），用户正常窗格操作、工具只读取证；用户已报告第二步中断并保存；只读核验目标三格落盘符合预期，父执行execution-a46f96c4-7f53-442e-9360-b5b81c8f61c8为needs_reconciliation/revision5/游标1/在途1，三条独立writeValues与可信逐格映射、原消息归属、目标稳定身份齐全。当前等待仅改来源B2并保存、完整退出测试实例；L1仍未完成。WPS运行二进制12.1.0.29158（非Mac），本轮L1未开始。完整退出重开、父子执行关系、三停点、实际setter次数均尚未验，不用旧候选或替身结果顶替。实时停点见同目录progress.json。

A1仍未放行；此次没有新增可放行范围，A2保持设计。后续先完成Excel L1，再切换并独立验WPS；只有相应L1满足门槛后才推进L2与已写部分原生反例。

第一停点证据：20261107T115020825875Z-collect.json、20261107T115147564355Z-excel-l1-interrupted-summary.json；两条原始审计不冒充setter次数，实际写入次数继续标未实证。完整JSON打印曾被自动审核拒绝，未执行；后续仅在本地比较并返回必要元数据/布尔摘要。

第二停点前提检查：PID27976已完整退出；保存文件的变化落在来源B3而非要求的B2，目标、revision5/游标1/在途1及原审计均不变。该文件已按实际保存字节归档，不判产品失败、不据此继续；已/x重开校正实例PID38400，等待恢复B3原值/格式并仅改B2后保存退出。冻结版hostWriteCalls是sync口径，mutatingCalls成功报告为固定1，故本轮真实setter次数仍未实证。

校正后数值前提已通过：仅来源B2数值按要求更新，B3/B4原数值及目标现场不变；B3数字格式从0.0000变为0.0000_空格，是人工显示留白变化，单列保留，不混入数值来源指纹。该记录不冒充“仅B2且全格式字节相同”的严格场景。校正实例PID38400已完整退出，再/x重开PID28688，等待原对话内只点一次检查并保存。依据：20261107T120725823717Z-collect.json、20261107T120940297992Z-excel-l1-source-values-approved.json、excel-l1-formal-reopen.json。此前严格比较失败记录保留，不静默改成通过。

正式检查停点已采集：用户报告已保存；目标值匹配中断后预期，来源值匹配要求，父执行仍revision5/游标1/在途1，无后继，原始审计不变。已归档保存簿和材料摘要。用户尚未提供来源变化提示原文，因此界面可见性独立待确认；不能仅据文件/账本不变宣布来源拒绝的UI验收通过。已请用户仅在来源提示和最新数据按钮实际可见时点击一次接续，并保存停在撤销之前。证据20261107T122102829432Z-collect.json、20261107T122131216752Z-excel-l1-source-blocked-summary.json。

### 最新停点：接续已核实，撤销因请求缺字段失败（989b 不判 L1 通过）

Excel用户已确认来源提示可见、按最新数据接续后仍在原对话并保存。只读证据122818/122856确认：唯一后继 execution-ccd9b349-6828-4f0d-893a-5795fd922176，与父 execution-a46f96c4-7f53-442e-9360-b5b81c8f61c8 同任务/消息/授权/稳定目标身份；后继计划仅两个单格writeValues（B2、B4），已完成revision8/游标2/待审阅，目标落盘901.75、-28.75、309.5。父交接后revision6，旧游标1/在途1及恢复材料、原审计保持。来源B3有手动校正留下的数字格式尾部填充差异，已保留并单列，不声称严格仅B2变化的全格式对照。原生setter次数仍未实证，不把计划或审计条数当物理调用计数。

用户点击「撤销本次更新」收到422：body.confirmed缺失。只读取证123348/123428确认后继仍revision8/待审阅，目标仍为接续后值，没有撤销成功处置。失败证据：outputs/a1-native-run-20261107-task-continuation/evidence/excel-l1-undo-http-422-failure.json。根因已证实在 apps/excel-addin/src/api.ts 的 claimCellCopyRestore：只发expectedRevision，而服务端OfficeExecutionResumeRequest要求confirmed:Literal[True]；WPS共用同一函数，代码缺陷同样适用，但WPS未原生复现。此前面板测试mock了此API，漏测序列化边界。

修复仅补发送confirmed:true，表达用户已经点击撤销，不新增确认步骤、不放宽服务端校验，不更改恢复、授权、身份、游标或副本生命周期。新增真实API客户端四例，修复前2红/2绿，修复后连同原API测试52通过；真实FastAPI与独立SQLite的两宿主HTTP测试连同交接17通过，缺字段/false/旧revision/重复认领均拒绝且不推进游标。Excel完整受影响面板123通过，WPS完整面板274通过/5跳过。新WPS HTTP夹具最初未符合无矩阵协议导致1红，修正测试材料后全17通过，原失败日志保留。测试/构建日志outputs/copy-restore-confirmed-*。冻结修复版位置outputs/a1-candidate-20261107-task-continuation-v3/manifest.json；加载前不重试原生撤销。

989b冻结副本、原失败执行和旧R2均保留，A1未放行、A2不启动。本次原生尚未验证更新撤销；WPS正常面板L1、L2同值映射、已写部分三分支、身份与真实双窗格竞争仍按原门槛待验。


修复候选加载核验（2026-11-07）：用户在原终端切换至 b39781aef6ea9a12e4a4dfab10b0e673180e49e6f9b1519ef281bf23dc587047。1349源文件、后端启动归属/协议通过；Excel含api.ts的5模块匹配，WPS3987未运行仍为待验（全前端聚合不是通过）。125442 collect与125517摘要确认原L1仍唯一后继、revision8/待审阅、原父游标/在途/材料/审计不变，HTTP/隔离SQLite关联成立。此时尚未刷新窗格或完成原生撤销，不把模块GET当窗格已加载。下一停点是用户刷新原L1窗格并仅撤销本次更新后保存。A1未放行，A2未启动。


### 2026-11-07：原生更新撤销取得分项通过证据（跨989b→b397，不外推整版L1）

用户刷新独立Excel L1原对话后，点击「撤销本次更新」并保存，确认界面准确表达范围。130126 collect/130201摘要确认目标恢复17.125/-28.75/-303，来源B2保持901.75，手动校正B3的显示填充保留；后继execution-ccd9b349-6828-4f0d-893a-5795fd922176为completed/revision9/游标2、review=discarded、abandoned_at已记、undone_at为空。这是审阅放弃本次更新的正确处置，不把状态completed或undone_at为空误报成恢复失败，不宣称整个原任务已撤销。唯一父子关系保留，父revision6/旧游标1/在途1、材料与原审计均不变；子正向审计也不变。

精确归属：来源拦截和最新数据正向接续在989b发生；b39781aef6ea9a12e4a4dfab10b0e673180e49e6f9b1519ef281bf23dc587047修复后的原生分项通过是「刷新找回既有后继→更新范围撤销→正确审阅终态」。这不是b397从头单候选完整L1通过，实际setter次数仍未实证。原989b的422失败保留，不反改；WPS未原生验。正式摘要outputs/a1-native-run-20261107-task-continuation/evidence/excel-l1-scoped-native-result.json及对应保存簿。

本轮再次按computer-use技能初始化，kernel37808/code1在JavaScript前helper_unknown_error/setup refresh had errors，未控制任何窗口。继续用户操作正常入口、工具只读采证。下一项准备WPS独立L1，尚需候选3987前端加载、测试进程隔离和正常任务取证。两端L2/已写部分原生矩阵、身份与真实双窗格竞争仍待验；A1未放行、A2不启动。


WPS前置核验（2026-11-07）：用户切换后，登记name=excel-bro-wps/type=et指向http://127.0.0.1:3987/；两端7模块与b397冻结源码一致，另沿WPS面板实际import URL核对共用api.ts一致。后端启动/协议仍匹配；WPS L1文件初态SHA一致、该簿执行数0。证据outputs/a1-native-run-20261107-task-continuation/evidence/wps-l1-preflight.json及130700/130706/130822记录。尚未有该WPS任务证明实际存储隔离，不用Excel执行关联代替；尚未证明窗格已刷新、专用实例隔离或任何WPS写入/恢复场景。已交接唯一首停点：专用WPS测试实例中授权两表，原句三单格静态复制，启用第二步写后丢回执后保存，不继续。若同实例有日常簿，先停止任务准备而不关闭日常簿。A1仍未放行。


### 2026-11-07：b397 WPS 正常 L1 来源读取阻断，未进入写入

独立WPS L1真实规划turn-01a69eeeb9c246f49766aa78d8b0867b已授权综合票房、汇总表，三个query_table均失败，之后submit_clarification（decisionKind=business_decision）提示宿主读不到综合票房!B2:B4，尚未生成可执行结果或登记WPS执行。132110 collect与初态SHA一致，任务与原澄清均保留；不能据此声称物理setter调用计数为0。失败摘要outputs/a1-native-run-20261107-task-continuation/evidence/wps-l1-source-read-blocked.json。这与旧Excel“根本没有读工具调用”不同；本次真实进入了读取桥，但细分原因被WholeInputUnverifiable→HOST_UNAVAILABLE映射隐藏，持久进度也未保留具体错误码。未证实SId、矩阵、范围或宿主getter哪项出错，不猜测后放宽保护。

为取得可归因证据，添加仅DEV可见的「来源读取诊断（开发专用，只读）」：用户显式加载当前已授权表，指定单一固定矩形，再调用真实readWpsWholeSheetInput。报告仅枚举/布尔/计数/类型，不含值、表名、路径、ID、指纹或异常message；不自动读取、不写宿主/账本、不调用模型，不改变生产判据。独立无效身份/不完整矩阵/越权/超限/异常隐私/点击前重验授权测试及原整表/复制恢复共33通过，WPS构建（含类型检查）通过。初版文件名仅大小写不同在Windows发生解析冲突，1红及构建失败日志保留；已改用独立Diagnostics文件名后通过。该开发诊断不是来源读取故障已修复，也不计作WPS L1通过；下一停点只读采集原簿B2:B4的报告。当前b397冻结现场不改，诊断源码另行冻结并记录其与后端版本的精确组合。A1未放行、A2不启动。


WPS诊断交付补充：新增开发按钮已命名「生成读取诊断（只读）」以区别恢复检查。先前4项旧恢复测试把前缀「检查」的开发按钮识别为恢复主操作而失败，保留日志wps-input-read-probe-panel.log；未修改这些恢复断言，改按钮语义后完整面板274通过/5跳过，新增诊断9通过（同次合计283/5）。最终构建日志wps-input-read-probe-build-final.log。诊断分支仅更换WPS前端，后端/Excel仍固定b397；将明确记录诊断指纹与组合，不把这一混合诊断环境作为正式A1通过。之前诊断快照8b2657…含面板失败，保留但不加载，最终诊断快照另存v2。


诊断环境已加载核验（2026-11-07）：WPS前端03ea12824ccb5493207b724e340bf4e7c9626a57f70fb34e2370ec2940f55db5三模块及1352源码匹配；后端仍固定b397，启动归属/协议通过。证据135648 diagnostic-runtime/probe、135730 collect。原WPS规划仍clarification/revision12/9事件，保存L1仍初态，无WPS执行。该组合仅用于读取诊断，不计原生恢复通过。已交接只读停点：刷新同一本WPS L1面板，开发诊断显式选择已授权综合票房和B2:B4，生成一次标量JSON并回报；不取消澄清、不重发、不写入。具体SId/矩阵/边界/宿主getter根因仍待此报告。A1未放行。


诊断页面重载限制补充（2026-11-07）：用户确认专用WPS实例只有L1并保存关闭，但只读进程检查发现原et PID26188仍在，不能记完整宿主退出。未强制结束任何进程；仅用已观察的et.exe重开指定L1，启动返回50740不能当成独立新宿主PID。141440 collect的保存单元格/格式和表名与135730一致，原澄清revision12/9事件、WPS执行数0。此重开仅为加载只读诊断，不满足正式完整退出验收；用户右键无重载菜单及showTaskPane复用旧页面的限制已记录。下一停点仍是诊断JSON；若入口继续缺失，不靠关闭全部窗口/结束进程绕过。证据wps-l1-diagnostic-window-reopen.json。


WPS窗格版本证据边界收紧（2026-11-07）：用户仍有对话/输入框，但看不到诊断入口；并非白屏。只读网络元数据确认promecefpluginhost.exe PID29444连接3987，不能据此证明已加载哪个App模块。最初WPS三次读取失败时，后端与服务器提供的模块曾匹配b397，但实际窗格模块版本未实证，因此该失败尚不能归因为b397适配器的具体产品缺陷或SId宿主限制。此前“b397 WPS阻断”仅指验收环境/后端归属，须连同此边界理解。

已利用Vite内置HTML watcher做mtime-only重载通知：诊断index.html字节与冻结SHA保持，未注入脚本、未写宿主、未结束进程。证据wps-diagnostic-vite-reload-request.json；142508模块/完整源码复核仍一致。是否被当前窗格接收尚待用户观察，不把触发通知当重载成功。已查ribbon.showTaskPane确实复用已有窗格，没有产品内重载按钮；右键无刷新、窗口关闭后后台ET仍在均按实情保留。下一步只取诊断可见性/标量报告，A1仍未放行。
<!-- /A1_NATIVE_989B_RUN -->


## 2026-11-07：原任务内三格静态复制接续已接通，双端原生待验

在 e1a6 展示层上新增可信逐格映射、SQLite 唯一后继、双端正常面板「按最新数据继续」与独立「查看已写部分」。范围限定完整显式区域、一个来源表/一个目标表的独立单格数值复制。三格相同值不影响映射。后继实际 B2 一次/B3 零次/B4 一次，落笔前再次检查全部原目标和来源；更新撤销回到更新前态，明确不是整项原任务撤销。旧游标与在途事实不推进，双窗格/响应丢失只产生一个有效后继，后继恢复材料同交接事务持久化。对话/消息 taskOrigin 正式保存并继承。

旧材料缺可信映射不能按最新数据接续；已有材料仍可独立核对已写部分。来源变化后第二步已写/未写/歧义分别显示两格/一格/停止，查看阶段零 setter/零游标推进。真实恢复另认领、全范围复核，恢复中断保留现场不自动重放。当前缺原授权表回选择器；同名替代不继承授权。

定向结果：共享54、服务端180、Excel执行器13/WPS执行器11、Excel撤销Hook和审阅条连同执行器41通过；正常面板核心矩阵两端各11通过（含零写入完成）。完整受影响面板文件串行：Excel123通过；WPS301通过/5跳过（含恢复判据）。双端构建、共享类型与Python编译检查通过；未宣称全仓全量通过。证据来自替身宿主、真实本机接口/SQLite分层测试，未冒充原生。详见 [实现、写入计数与限制](TASK_COPY_CONTINUATION_2026-11-07.md)。新候选 manifest：outputs/a1-candidate-20261107-task-continuation-v2/manifest.json。

原生控制在JS前初始化失败（helper_unknown_error / setup refresh had errors），没有操作用户当前工作簿或原账本；旧运行版、R2与 e1a6 冻结副本保持。新原生材料 outputs/a1-native-run-20261107-task-continuation/HANDOFF.md。A1仍未放行，A2保持设计。

剩余代码不伪装为待验：本批不支持跨父子的一键整任务恢复、部分动作后继再次来源变化的二次重规划、多目标表/历史口径/复杂计算接续；不提供不能兑现的按钮。本子集的下一步是加载新候选后做双端最小原生复验，再按原 A1 身份与竞争门槛判定。


## 历史记录：2026-11-07 展示子批（后续实施见顶部新记录）

本次保留7c6e运行候选、R2旧执行和全部证据，未切换前后端、未操作工作簿或账本。双端共享恢复结论新增结构化原因；Excel用CalculatedSourceChanged异常分类、WPS用calculated_source_changed诊断码，不按中文提示匹配。来源变化摘要为「来源已变化 · 剩余步骤已停止」，新阻断原因出现时待处理区展开一次，用户收起后保持摘要；移除该状态无效的重新核对按钮和续跑说明。目标冲突优先于来源变化。Excel在途未明时不再引导重复核对后撤销，明确当前独立恢复核对入口尚未实现。

验证：共享恢复结论/撤销材料51通过；Excel组件及三步复制执行器10通过，正常App查询恢复6通过；WPS正常面板查询相关15通过、复制定向1通过（选名过滤），另WPS完整复制执行器及恢复判据32通过。加强双端正常面板cells-source各1通过，断言自动展开、具体摘要、无无效核对、零新增setter/补记/认领。这些组有重叠，不合计。双端构建及共享/两端类型检查通过；都是宿主和网络替身，本改造尚无新原生证据。日志outputs/recovery-experience-20261107-*；原生R2来源拒绝证据继续只归7c6e。

**未完成的产品代码，不标为实机待验：**
- 原任务内「按最新数据继续」：需在可信地址读取/编译时持久保存逐格来源→目标映射、原消息/任务与历史口径；当前QueryReceipt只有请求和结果指纹，不能从旧数字相等推断映射。需给旧材料明确兼容边界。
- 服务端原子交接及新旧执行关系：现有register/claim/reconcile只约束单执行，无唯一后继决策、防双窗格重复后继与交接中断发现；不能用浏览器锁替代。
- 所有原目标只读核对、逐格跳过正确值/更新过期值/补齐漏写；人工编辑需冲突决定。新执行恢复点应明确为本次更新前态，不能误称整任务撤销。
- 在途已写/未写/歧义三分支的独立「查看已写部分」及准确撤销：Excel检查在applied分支仍复核来源，现有rebuildExecutionUndo拒绝in_flight_unknown；WPS恢复检查同样先查来源。尚未接入独立无游标推进核对、恢复执行权和栈顶保护，不能展示可用撤销按钮。
- 授权缺表返回原任务选择器、普通中断单主操作接续、历史口径确认与具体目标冲突交互、刷新持久发现均未完成。

因此本子批不是用户要求的完整双端产品交付，不能宣布「按最新数据继续」已实现，不能用已有普通续跑/放弃替身结果替代上述新场景。A1未放行，A2不启动。下一批优先完成可信逐格意图和服务端交接事务，再接双端正常面板，不把缺代码转交人工验收。


## 2026-11-07：7c6e候选 Excel 来源变更后完整重开，拒绝旧结果续写

Windows Excel 独立簿 `R2-source-change.xlsx`、执行 `execution-dcd1a681-24f5-461e-b0c2-7988046bd156`，候选 `7c6e44f9bfbfb7162a0de424e5c3e36cf25b489bfca6339f54975eb065e8f62d`。第二步已写、完成回执未落账时保存；用户仅将来源「综合票房」B3 从 -28.75 改为 901.75 并保存，完整退出测试实例后重开，只点击检查。展开详情明确显示「计算使用的来源数据已改变，不能继续旧结果；请保留现场并重新发起计算。」，没有继续入口。

检查前后账本仍 revision=5、nextActionIndex=1、inFlightActionIndex=1，原始宿主写入审计仍为两行且内容相同；没有补记、游标推进或终态发布。目标 B2/B3/B4 保持 17.125/-28.75/-303，检查前后保存文件、单元格内容与数字格式未变。持久来源证据仍为历史 B2:B4 的 `calc:v1:10b10730`，当前来源对应 `calc:v1:6af89f82`，没有用当前读数补造历史基线。重开前后文件SHA曾因保存变化，但内容核对一致；不以SHA变化推断写入或用户是否按过保存。

证据：`outputs/a1-native-run-20261107-cell-copy/evidence/20261107T072756-r2-source-change-native-result.json`，关联检查前后collect、展开详情截图和保存簿归档。**该具体来源变更停止分支原生通过**；没有独立原生setter拦截器，写入计数证据准确表述为零新增持久写入审计、保存内容不变，不能将旧 hostWriteCalls=3 当三次setter。保留已修改来源和在途旧执行，不继续、不强行撤销、不重发旧计划。

A1仍未放行，A2仍仅设计。下一步在同一冻结候选和隔离数据环境准备WPS正常入口的独立原生验收；WPS、目标同名替换四入口、真实跨窗格竞争等原有门槛未由本例代替。本段只更新报告，不修改冻结候选或运行源码。下方记录按发生时间保留。




## 2026-11-07：7c6e候选 Windows Excel 三处标记一次清理实机通过

候选 `7c6e44f9bfbfb7162a0de424e5c3e36cf25b489bfca6339f54975eb065e8f62d` 已核实后端启动归属/协议及Excel实际标记模块。沿原隔离state保留旧执行，不重建账本。旧I1刷新后剩余B2标记已落盘清除，三格负值、放弃时间和正向审计均未改变。

新独立M1任务 `execution-0cc35d70-4911-4c7b-978b-5002aa238d51`（M1-marker-cleanup.xlsx）正常读取来源，完成三个独立单格动作并保存三条同nonce条件格式。用户按一次放弃后保存：B2/B3/B4=-101/-202/-303，保存XML无残留条件格式，整簿内容和数字格式与初态比较无差异，来源未变，review_state=discarded、abandoned_at已记录，原三条正向审计不变。证据：outputs/a1-native-run-20261107-cell-copy/evidence/20261107T065130-m1-three-markers-saved.json、20261107T065344-m1-single-discard-result.json及对应collect/xlsx。没有要求重试清理；该结论是本次用户操作与前后文件/账本证据支持的一次清理成功，没有独立原生API拦截器。

**精确通过范围：Windows Excel，三单格结果待审阅→一次放弃恢复→三处同次标记清理。** 不将06aa原先清理失败反改为通过，不把该正常执行案例替代新候选的中断/来源变化/身份替换/跨窗格竞争，也不外推WPS。06aa的跨完整重开、补记、仅续第三格和数据恢复证据继续按原候选分项保留。A1仍未放行，WPS原生与来源变化等继续待验。

本段是验收后的文档更新；冻结7c6e源码/manifest不改，运行候选未换版。


## 2026-11-07：Excel 原生续写与整次恢复取得证据，标记清理阻断并修复

06aa候选的独立Excel任务已完成保存→测试进程退出/新进程重开→补记第二步→只续第三格→整次放弃。落盘三格恢复为-101/-202/-303，来源与数字格式保持，账本discarded已记录；各正向动作各一条written/verified审计，hostWriteCalls=3不能当三次setter。实际规划prompt为同语义显式映射，原始聊天到规划prompt逐字链未完整取到；原句自主规划证据仍按真实模型＋宿主夹具单列。

整次收尾**未通过**：放弃后B2/B3两条本次条件格式残留，重试一次只去掉B3。已保留XML、截图、保存簿及审计，确认是清理产品缺陷，不是数据恢复失败。Excel清理适配器已移除跨区域sheet+id合并，改为全部归属预检后逐区域重新取句柄/删除/sync/回读；WPS机制不同，生产代码不改，新增三区域保护回归。Excel139、WPS310（5跳过）、共享58通过，双端构建通过；修复前3红和一次并行授权时序失败日志均保留。

详见[标记清理修复与原生记录](REVIEW_MARKER_CLEANUP_FIX_2026-11-07.md)。新候选manifest为outputs/a1-candidate-20261107-marker-cleanup/manifest.json；旧06aa与390e不覆盖。当前运行仍是06aa，新补丁尚待手动切换和一次清完三条的实机复验；WPS原生、来源变化、身份反例和竞争仍待验。A1未放行，A2不启动。


## 2026-11-07：明确跨表数值复制修复，新候选准备原生复验

正常规划入口缺口已补代码：新增明确矩形cells读取和逐格结果计划，B2为第一条数据，不附工作表列、不输出表头，单次提交三个独立writeValues；结构化澄清守卫区分来源值与真正用户决策。用户原话经真实模型正常create_plan在Excel/WPS宿主夹具自主走query_table→submit_result_plan，各目标一次，原始值未进入模型；异名/英文请求独立通过。Excel正常App、WPS正常恢复面板覆盖持久重开、第二步回执丢失、补记0写、仅第三格1写、双击一次认领、来源变化/缺材料停止和整次放弃。不能把预排工具的下游测试冒充模型规划，亦不能把宿主夹具冒充原生。

本轮Excel完整串行1933通过/9跳过；WPS定向285通过/5跳过，但完整串行1171通过/238失败/8跳过（17失败文件），不能写全量绿。失败文件与390e相同；旧候选3个代表文件复跑同样103失败/6通过，已保留原日志，不放宽身份或网络保护。服务端定向206通过；双端构建及共享类型检查通过。

详细实现/日志/限制见[CELL_VALUE_COPY_FIX_2026-11-07.md](CELL_VALUE_COPY_FIX_2026-11-07.md)。新候选manifest：outputs/a1-candidate-20261107-cell-copy/manifest.json（完整源码指纹，不只HEAD）；旧390e及原执行不动。原生控制重试仍在JS前失败，8765未切换到新候选，两端本次原生I1/仅续第三步/来源变化/放弃仍待验。A1没有新增原生放行范围，A2仍设计。下一步完成新候选前后端实际加载与新隔离任务关联，再从新测试簿验保存→完整退出→重开→只检查，不能复用丢失写入的旧I1执行。


## 2026-11-07：正向重试在规划入口过度澄清处阻断，未进入新执行

用户按“已授权来源格复制当前值到明确目标、三个独立writeValues动作”发起请求，界面却让用户逐格填写来源值，并推荐改写公式。代理先前建议用户手填111/222/333，是不当的绕过：这会把自动读取来源的请求变为用户提供常量，不能当作原正常入口已通过。停止该绕过，不选择公式，不提交代填值。

隔离 planning_tasks 中 turn-1a98f28f1f90484a9955a39b14127c84 已返回clarification；planning_task_events 只记录 planning.model开始、submit_clarification、planning.model完成，没有query_table事件。冻结 claude_sdk_agent.py 的工具目录会注册 local_query_tool_definitions，agent_tools.py提供不向模型暴露原值的query_table和结果引用写回工具。因此已证实“未记录来源查询即要求用户提供原值”；尚不能据此断言读取→三个独立动作的完整路径已经可用，仍需对照工具子集和编译器验证。不能只隐藏澄清界面、放开原始数据或把公式代替数值作为修复。

本次没有新Office执行登记；原执行仍failed/rev7/next1/inFlight=NULL。证据见 outputs/a1-native-run-20261106-02/evidence/20261107T020255564481Z-unnecessary-source-value-clarification.json。390e冻结候选不改，A1不放行；此条列为正常产品入口阻断，后续产品修复应独立建立候选及双端定向证据，不能拿原全量通过代替新实现验证。


## 2026-11-07 09:32：展开详情确认已完成前缀不匹配，继续被拒绝

用户展开“待处理1项·恢复核对”后的原生截图明确显示：“第1个动作的目标已经不是这次执行写入后的样子了（可能已被撤销或被改过）；不能继续剩余动作。”。这补齐上一段尚缺的具体阻断原因：完成回执虽在，当前目标未保持写后现场，已有前缀保护阻止了续写。不能将其归因为授权缺失或来源变化，也不能将停止解释成数据恢复失败。

截图归档：outputs/a1-native-run-20261106-02/evidence/20261107-excel-i1-prefix-mismatch-user-screenshot.png（用户提供，原字节复制）。展开后只读采证 20261107T013239168144Z-collect.json：revision仍7、next仍1、inFlight=NULL，无撤销或放弃处置；原始审计仍与检查前两行完全相同，保存文件SHA未变。此次没有独立原生setter计数器，沿用“无新增审计、保存文件无变化”的准确证据口径。

已取得的原生局部证据：重开找回原执行；在途第2步按现场写前态补记not_applied；已完成第1步写后现场不匹配时拒绝继续。原I1所需的“保存后保留已写结果、跨完整重开认回、补记已执行后仅续第三步”仍未完成，A1不放行、A2不启动。旧执行、测试簿及审计保留，不继续、不强行撤销、不重放旧计划。后续正向序列需使用新的独立测试副本及新执行，明确保存并核验落盘后再退出；不是重新执行旧执行ID。


## 2026-11-07 09:25：真实面板检查后，第2步核对为未写入，后续仍被阻断

用户截图确认 I1 重开后找回原任务并显示“检查写入结果”；按要求只点一次检查，未点继续、确认、放弃或撤销。左侧显示来源“综合票房”，不能当作目标当前值证据。检查后界面显示“当前不能继续”并将恢复入口收进待处理条；具体阻断详情尚未展开。

检查前证据 20261107T012322414673Z-collect.json，检查后 20261107T012554127136Z-collect.json，逐项比较见同目录 20261107T012554127136Z-reconciliation-comparison.json。原执行从 needs_reconciliation/rev5/next1/inFlight1 变为 failed/rev7/next1/inFlight=NULL；before_snapshot_json=NULL；error_json 为 OFFICE_RECOVERY_RECHECK_REQUIRED / “核对完成，剩余动作等待来源与本机材料复核。”。按冻结候选 reconcile_office_action 的确定性分支，保留游标1且清除在途对应 not_applied；随后 App 主动挂起执行权，所以 failed 不能解释成恢复数据失败。没有发布确认、放弃或撤销终态。

原始审计两行逐项完全相同，保存文件 SHA 完全相同。App.tsx 与 excel.ts 的实际前端模块内嵌源码抽样均与390e冻结副本相同；候选核对分支不调用工作表 setter。本次没有独立的原生 setter 计数器，因此准确报告“零新增宿主写入审计、零保存文件变化”，不将旧 hostWriteCalls=3 改成新口径，也不将审计无新增单独冒充完整原生调用计数。

纠正下方23:31的未实测代码推测：候选 App.tsx 的 officeRecoveryEvidenceFor 会调用 officeSceneVerdictFor，经 observeOfficeExecutionPostState 与 verifyResumeScene 检查已完成前缀。不能声称候选没有前缀写后核对，也不能断言继续后一定漏写B2。本轮界面确实阻止继续，但其具体原因需展开待处理详情后确认；不擅自将其归因于前缀、授权或来源中的任一项。

本次取得重启丢失未保存写入后、从真实面板执行只读核对的 not_applied 分支证据；不满足原I1“保存后认回目标并补记已执行”的验收序列。Excel I1仍未通过原门槛，A1未放行，A2未启动。下一步仅展开“待处理1项·恢复核对”记录具体原因，不继续或撤销，不重发任务。


## 2026-11-07 08:02：候选后端重启后已核验，原 I1 保存停点仍已失效

用户在原终端执行 switch_backend.ps1，新服务 PID 31000。check_runtime.ps1 退出 0，启动归属及真实 OpenAPI 匹配；只读 collect 将原 I1 的 HTTP 状态与隔离 SQLite 对上，isolationConfirmedByNativeTask=true，执行数仍 1。证据为 outputs/a1-native-run-20261106-02/evidence/20261107T000207934662Z-probe.json、20261107T000208050284Z-census.json、20261107T000229907771Z-collect.json 及同次进程归属文件。

原执行仍 needs_reconciliation、revision 5、next/inFlight=1；原始审计仍为 actionIndex 0/1 两行，每行 hostWriteCalls=3、mutatingCalls=1。保存文件 SHA 仍为初态 634ef70f…，不据此判断是否按过保存。本轮未观察活宿主、未重验前端或电脑控制工具；没有认领、核对、补记或宿主写入。

已阅读并保留下方整机重启的新交接：原活宿主丢失，不能再等其保存，不能将本次后端就绪等同原 I1 场景恢复通过。下一步重开测试簿、刷新窗格，先采检查前，再只检查并采后证据，不继续。原设计 I1 需要另行保留证据后重新安排独立场景，不在本轮重发任务。A1 未放行，A2 未启动；统计代码与原始审计不变。

## 续验更新 3（23:31）：整机重启，宿主丢失，Excel I1 的「保存」路径已断

本段取代「续验更新 2」的人工停点（那段要求的窗口与进程已经不存在）。历史证据全部保留，不改措辞。

**发生了什么（`outputs/a1-native-run-20261106-02/evidence/20261106T1531362338Z-environment-diff.json`）：**

- 系统日志：`21:25:10` 事件 1074 —— RuntimeBroker 代表用户 `AC\jia` 发起关机，原因「其他(计划外)」；`21:26:23` 事件 6006 事件日志停止；`21:26:36` 开机。后端访问日志最后写入 `21:23:40`，与关机时间吻合。
- 现状：8765 无监听、3000/3987 无监听；`python.exe` 只剩 VSCode 的 jedi 语言服务；**没有任何 EXCEL 进程**（上一轮记录的日常簿 12140 与测试实例 45012 都已不存在）。
- 测试簿没被破坏：长度 6102、mtime `2026-11-06 18:28:21`、`sha256 634ef70f…` 仍等于 `manifest.initialSha256`。
- 冻结候选仍完整：`acceptance_tools.py verify` → **1326/1326**，tree sha `390e09b6…`。主树这轮的 Mac 黑屏诊断改动不影响该副本。
- 隔离账本跨重启仍在：同一执行 `needs_reconciliation`／rev 5／next 1／inFlight 1／`office_host_writes` 2 行／`discovery_dismissed_at` 空；`execution-recovery`、`review-copies`、`worksheet-checkpoints` 仍无文件。
- **恢复协议本轮无法在线复核**：后端没起，`check_runtime.ps1` 在 probe 一步 `HTTPError` 并按设计打印 `Not ready` 退出非零。这是"没有服务可问"，**不是**版本不符，也不能记成协议失败。

**影响（必须写清，避免下一轮又去等"保存"）：** 第 1/2 步的写入随进程结束消失，**从未落盘**。I1 的设计序列是「保存 → 完整退出 → 重开 → 只读取核对 → 只补第二步」，其中"保存"要求活宿主持有那两次写入；宿主已被关机杀掉，这一步在本执行上**不可能再完成**。保存文件的 SHA 等于初态只说明没有落盘证据，不回答是否按过 `Ctrl+S`。

**本轮实际完成的（只读，无写入）：** 冻结副本 1326/1326 校验、隔离账本现状直读、测试簿落盘状态核对、环境差异留证、以及把即将被覆盖的旧访问日志另存（`evidence/20261106T1531362338Z-backend-access-pre-restart.log`，sha256 `3c35350345101f2e284e838d5420007da9a907c00021b8f61688e48d4b936946`）。另外先把「检查前」基线以离线只读方式固定下来：`evidence/20261106T153932034765Z-excel-i1-baseline-before-reconcile.json`（23:39 采，`needs_reconciliation`／rev 5／next 1／inFlight 1／`office_host_writes` 2 行／`discovery_dismissed_at` NULL／`review_state` NULL／`integrity_check=ok`／`user_version=14`／执行总数 1；库文件 `sha256 428ef9d5…39400d` 采前采后不变，证明读取没有改账本）。23:38 复查：8765、3000、3987 仍无监听，仍无任何 EXCEL 进程 ⇒ 后续人工三步尚未发生。**没有**启动后端（那会把 `launcherPid` 记成代理进程，破坏"启动归属属于用户终端"这条证据）、**没有**打开 Excel、**没有**动日常簿与日常账本。

**仍能取的唯一原生数据（不等于 I1）：** 重启后重开同一簿并刷新窗格，只点「检查写入结果」。按候选源码只读核对，预期如下：宿主 B3 现在是 `-202`，正好等于写前快照 ⇒ `classifyOfficeActionState` 返回 `not_applied`（`excel.ts:5625`）；界面应为「已把第 2 个动作补记为未写入（现场仍是写前）。」；账本 `next_action_index` 仍 1（不前进）、`in_flight_action_index` → NULL、`before_snapshot_json` → NULL；**判零写入要看 `office_host_writes` 仍 2 行、`mutatingCalls` 无新增，不能看 `revision`** —— 核对与挂起都是账本动作，各推进一次 revision（`reconcile_office_action` 里 `revision = revision + 1` 写死在 `task_ledger.py:2506`）。我先前把"revision 不前进"当成零写入判据是错的，已改正。原审计 2 行必须原样还在。

这条检验的是**核对阶段不得凭审计自报就补记成功**，它**不满足** I1（I1 要的是保存后写入仍在宿主里、按历史目标 ID 认回、只补第二步）。

**顺带记一条代码级观察（本轮未实测，不声称是缺陷）：** 第 1 步（B2=111）的完成回执已落账本，但那次写入同样随关机丢失。核对只看**在途**的第 2 步，续跑前也不复核已完成动作的宿主后置状态（`assertUndoPostState` 只在撤销/放弃链路）。所以"检查完再继续"只会写 B3、B4，**B2 会留在 -101**，而账本认为 3 步都完成。这是"完成 ≠ 已保存"在**丢失未保存写入**下的更硬后果（既有记录只写到"磁盘不能当判据"，见 `A1_E3_NATIVE_ACCEPTANCE_2026-10-25.md` §观察）。要不要在续跑前加一次后置核对，属产品判定；本轮不修、也不拿它当验收结论。

**档位：** Excel I1 = **未通过**，且本执行已失去取得 I1 设计证据的条件；要拿该证据必须重跑场景（重发任务 → 第二步中断 → 保存 → 退出 → 重开 → 核对 → 只补第二步 → 第三步）。其余场景仍待验。A1 未放行，A2 未启动。

**下一步人工（最短三步，见 `outputs/a1-native-run-20261106-02/HANDOFF.md`「接续段（23:31）」）：** 用户在原终端跑 `switch_backend.ps1` 重起后端 → `/x` 重开测试簿 → 刷新窗格并回报，代理采"检查前"，用户只点「检查写入结果」，代理采"检查后"。


## 续验更新 2（21:08）：Excel I1 已停在第二步，保存/重开/核对仍待人工 —— **停点已被上方「续验更新 3」取代（宿主随关机消失）**

本段取代下方"当前人工停点=发任务"的说法：任务已经发过并中断。环境与隔离的复核结论仍有效；**没有任何原生通过项**。

**已复核（只读，新证据在 `outputs/a1-native-run-20261106-02/evidence/`）：**

- 启动归属 `33112 python → 35296 python → 14344 pwsh(launcherPid) → Code.exe`，`--app-dir` 固定 390e 候选副本，真实 OpenAPI 规范化摘要与冻结候选一致，隔离账本执行数 1。`check_runtime.ps1` 三项全过（`…1306156169Z-process-ownership.json`、`…130616906278Z-probe.json`、`…130617205288Z-census.json`）。
- **实际存储隔离成立**：`execution-9b5e7ab5-2e4d-4db2-902f-2827fa743075` 的 HTTP 状态与隔离 SQLite 逐字段一致（`status/revision/nextActionIndex/inFlightActionIndex/workbookIdentity`）。
- **停点现场（未推进）**：`needs_reconciliation`、revision 5、`next_action_index=1`、`in_flight_action_index=1`；历史目标 `汇总表`／`{00000000-0001-0000-0100-000000000000}`；原簿身份 `url:e:/codex/.../i1-original.xlsx`。
- **保存文件仍是初态**：`sha256 634ef70f0110e49bec8fc3668747f4475293f39722115b78d7e695f1e87975d0`、mtime `2026-11-06T10:28:21Z`，与 12:53 首次采证逐字节相同；汇总表 B2/B3/B4 = -101/-202/-303。这只证明尚未取得本次写入的落盘证据，不能单凭 SHA 或 mtime 断言用户没有按过 `Ctrl+S`；活宿主现场仍待核实。
- **独立佐证（不依赖上一次采证）**：36 本验收簿按 `manifest.initialSha256` 逐一核对，**36/36 仍等于初态**；`excel-windows/I1-original.xlsx` 的当前 SHA 正是 `634ef70f…`，与清单登记的初态 SHA 相等。
- **重开后入口的先决条件已具备**：只读 `GET /api/office/executions/pending?workbookIdentity=url:…i1-original.xlsx` 返回该执行，`kind=resume`、`requiresReconciliation=true`、`canResume=true`、`ownerActive=false`、`next=1`、`inFlight=1`、`total=3`。查询后 `revision` 仍 5、`office_host_writes` 仍 2 行、`discovery_dismissed_at` 仍为空 —— 发现接口确实不认领、不推进。**这只证明"入口找得到"，不证明重开后界面真的画出来了。**
- **前端窗格活着但不等于通过**：测试窗格（客户端端口 5114）仍在轮询 `/health`、`/api/models`；窗格内界面状态没有任何工具能观测，因此"界面仍显示待核对"仍是用户口头陈述，未取到独立证据。

**两条按设计的事实（先写清，免得被当成缺陷）：**

1. Excel 端不写 `/api/execution-recovery` 材料：`api.ts` 有该接口但**无调用者**，访问日志里该路由一次都没有，`recovery_package_digest=null`、`execution-recovery/` 为空。Excel 的撤销/放弃依据是账本 `checkpoint_json.ranges` 与 `before_snapshot_json`；恢复包是 WPS 那条线。所以这**不是**本轮缺陷。
2. `checkpoint.ranges` 只有 `actionIndex 0`（汇总表!B2），`before_snapshot_json` 只有 `actionIndex 1`（汇总表!B3，`formulas=[[-202]]`），两条 `HostWriteReport`（actionIndex 0/1）都是 `written`+`readback=verified`，但 `actions/complete` 只发生过 1 次、随后是 `suspend`。这与"第 2 步写进去了、完成回执没落"完全一致。

**证据不足（不得据此判通过）：** 活宿主里 `汇总表!B3` 当前到底是 222 还是 -202，本轮**未观测**。保存文件、端上自报的 `readback=verified` 都不能替代活宿主现场。

**口径问题（单列，不改原始记录）：** 同一动作 `hostWriteCalls=3`、`mutatingCalls=1`，与本文档第 68 行「三单格简单夹具期望每动作一次」不一致。差异在统计窗口——3 个 `context.sync` 批里含只读身份同步，所以**不能把 3 读成三次单元格 setter**，也不能据此说动作被重放过。原始 `office_host_writes` 保持原样。要不要把"窗口只计承载写入的 sync"定成新口径，留待决定，不擅自改断言。

**环境限制（本轮新增，与上一段不同）：** 这次不是 sandbox bootstrap 失败，而是**本会话根本没有电脑控制能力**——可用工具只有 shell（PowerShell/Bash）、文件读写、浏览器预览与生成类工具，没有截图、鼠标键盘注入或 UIA。没有可执行的尝试，也没有用 `AppActivate + SendKeys` 绕过：两个 Excel 实例同产品，误激活会把 `Ctrl+S` 发给用户日常簿，且无截图可复核。

**当前人工停点（唯一）：** 在 `I1-original.xlsx` 窗口 `Ctrl+S` → 完整退出该测试进程（不动日常簿）→ `/x` 独立重开同一路径 → 刷新窗格只点「检查写入结果」，不顺手续写、不确认/放弃。命令与判据见 `outputs/a1-native-run-20261106-02/HANDOFF.md` 的「接续段（21:08）」。

**档位：** Excel I1 = 停在第二步，尚缺本次写入的落盘、完整重开和只读核对证据 —— **未通过**（不是失败，也不是通过）。其余场景（Excel I3、WPS I1/I3、R1、V1–V4、C1、WPS 公式 B）仍为待验。A1 未放行，A2 仍仅设计。


## 续验更新：390e副本已切换，第一原生停点待操作

本段取代下方上一轮“8765仍为旧协议”的当前环境结论，历史失败/限制记录保留。证据目录 `outputs/a1-native-run-20261106-02/`。

- **旧协议阻断已解除。** 用户在原开发终端自行Ctrl+C并运行switch_backend.ps1，未由代理结束进程或抢端口。实际8765 PID33112→35296→用户pwsh PID14344，进程链与launcher.json一致；--app-dir固定本次candidate副本。真实OpenAPI完整规范化SHA与从390e副本离线生成的期望协议一致，不只是端口或某一字段可读。
- **隔离已配置、尚待首条原生任务实证。** 源码副本1326文件逐字节匹配完整390e指纹，运行代码未改，沿用1925 passed/9 skipped。EXCEL_BRO_CONFIG_DIR指向本次state，CLAUDE_AGENT_SDK_STATE_DIR指向sdk-state；tasks、execution-recovery、worksheet-checkpoints、review-copies分别位于其下。仅复用本机模型连接配置，不复制.env、日常账本、聊天、快照或SDK会话；不输出密钥。启动前置核查见专用账本存在且执行数量0；需用真实验收任务同ID的HTTP与该SQLite记录关联后，才能声明实际存储隔离已验证。
- **原生控制阻断未解除，定位更精确。** 两次仅执行nodeRepl.write的内核探针都在JavaScript运行前失败，诊断为windows sandbox bootstrap / helper_unknown_error，未进入@oai/sky或Office/WPS API。改为用户人工操作、工具只读取证；不要求用户先修复控制工具才能采首条证据。
- Excel/WPS前端7个关键模块（App、合同、目标身份、API及WPS恢复包）的sourcesContent SHA均与390e一致；真实窗格刷新和实际宿主目标身份仍待人工流程，未把源码GET当成原生通过。
- 已准备 `HANDOFF.md`、`switch_backend.ps1`、`check_runtime.ps1` 和 `acceptance_tools.py`。观察工具4项独立测试通过，PowerShell静态解析无错误；工具位于outputs、不修改冻结产品源码、不关闭用户窗口，拒绝旧协议及非本次数据根，保留原始审计且不把缺观测补为0。只读工具不会登记、认领、补记或写格。

当前人工停点（**已被上方「续验更新 2」取代**：任务已发送并在第二步中断，下一步是保存/退出/重开/核对，不再重发任务）：独立Excel进程打开已有excel-windows/I1-original.xlsx，刷新插件、新对话、只选综合票房/汇总表，启用第二步中断并从正常面板发送三格值任务。第二步中断后Ctrl+S、停止并回报；代理再读取专用记录/目标ID/游标/审计/恢复材料摘要及保存文件。完整退出重开、同名替代以及WPS对应组仍为待验，没有原生通过项。日常簿插件不发送任务，若出现其待处理入口立即停止，按真实原簿身份核查。A1仍未放行，A2仅设计。

运行目录：`outputs/a1-native-run-20261106-01/`。A2保持设计阶段。原生结论是**前置环境未具备，A1未放行**，不是恢复数据错误已经证实，也不是原生测试通过。

## 1. 候选与通过范围

| 候选 | 完整源码指纹 treeSha256 | 本轮实际结果 |
| --- | --- | --- |
| 原冻结候选 | `7af7c028c6980337e706310649449eb41bcc84493bf9b76caca5cc6479d29878` | 全量前、全量/定向后均完整校验匹配。Excel全量失败：12文件失败、137通过、3跳过；99项失败、1826通过、9跳过。没有原生通过项。 |
| 夹具修正中间候选 | `0506dc134efe4eedf21bb0e229975fd383d93e7588e80644414f92d6b70e19ec` | 12文件定向255通过、3失败；失败及源码归档保留，不标为合格候选。 |
| 最终测试候选 | `390e09b6d8448cd72bf40e76cb1e29e0ead14ae550d17232aa50387b28831242` | Excel单worker全量149文件通过、3跳过；1925项通过、9跳过，退出0。SDK定向12通过，Excel完整类型检查与diff检查退出0。全量后完整指纹再验匹配；没有原生通过项。 |

三个候选HEAD均为 `ce7e81c30ada4ef5a7b2b0dee8e7740f0b52d17a`，仅HEAD不足以区分。完整manifest、source.zip、tracked.patch分别保存在 `outputs/a1-candidate-20261106/`、`a1-candidate-20261106-fixture-fix-01/`、`a1-candidate-20261106-fixture-fix-02/`。`candidate-delta.json`证明最终测试候选与原候选仅10个`.test.ts/.test.tsx`文件不同，生产源码、协议、配置和网络闸门均未改。

这10个夹具的修正：

- 六个真实App测试文件明确替身 `listWorksheetCheckpoints => []`，表示该夹具没有历史删表任务，避免漏进真实网络；没有给测试网络闸门加白名单。SDK桥测试原先把所有非receipt/result的fetch都当poll，新增发现请求过早触发了“中途换簿/改源”注入；明确发现接缝后这些负向守卫测试仍保留并通过。
- controlledScriptExecution、filteredCopyExecution夹具给出已保存工作簿URL，使写前目标ID与Undo记录有实际的合成原簿身份，不放宽生产缺身份停止。
- numberFormat夹具记录实际返回的 `sheet.name`，而不是把按ID定位时传入的ID当表名；格式与whole计算核对夹具显式传当前授权。第二步歧义停止、实际setter次数和整次恢复断言都保留。

本轮修改的是旧测试夹具，未确认出需修改生产恢复逻辑的缺陷；这不代表没有原生产品缺陷，因为身份关卡尚未进入。

**准确命令与日志：**

| 命令 | 结果 / 日志 |
| --- | --- |
| `npm run test:addin`，原候选 | 退出1；11月6日19:57:37开始，121.71s。`excel-full.log`、`test-exits.json`、`excel-full-failures.json`。环境见environment.json，Node v24.12.0 / npm11.8.0 / Windows。 |
| 原候选12失败文件定向 | 97失败/161通过，`excel-targeted.log`。嵌套root npm脚本吞掉了--maxWorkers，日志有Unknown cli config，**实际不是串行**；不将此前口头“串行”当证据。 |
| 中间候选12文件定向 | 255通过/3失败，`excel-targeted-fixture-fix-2.log`，同样未生效的worker参数已如实保留。更早一次编辑脚本语法错误后的复查被中止，`excel-targeted-fixture-fix.log`不纳入通过统计。 |
| `npm run test --workspace @excel-bro/addin -- src/sdkIntentRouting.test.tsx --maxWorkers=1` | 12通过；`excel-sdk-fixture-final.log`，Vitest日志明确带参数。 |
| `npm run test --workspace @excel-bro/addin -- --maxWorkers=1`，最终测试候选 | 1925通过/9跳过，149文件通过/3跳过，退出0；20:15:28开始，273.19s。`excel-full-fixture-final.log`、`full-fixture-final-exit.json`。这是全量，不是只验12文件。未提高超时或放宽断言。 |
| `npm exec --workspace @excel-bro/addin -- tsc --noEmit` | 退出0，`excel-types-final.log`、`excel-types-exit.json`。 |
| 最终测试候选 `freeze_a1_candidate.py --verify ...fixture-fix-02/manifest.json` | 全量后匹配，`final-candidate-verify-after.log`、`final-verification-exits.json`。 |

初次全量的两项5秒超时在定向中通过；其他失败主要来自上述夹具接缝。不能把原候选99项失败笼统归为机器慢。未替身的检查点请求被 `testNetworkGate` 在进程内拒绝，并未借全量测试访问用户8765账本。

## 2. 原生环境与阻断分类

| 检查项 | 客观证据与结论 | 分类 |
| --- | --- | --- |
| Windows Excel | 已安装/运行16.0.17932.20076；现有窗口是非本包工作簿，未关闭、保存或操作它。版本来自只读进程文件元数据，不等于Office.js ID已核实。 | 身份及后续场景：环境未具备，原生0项通过 |
| Windows WPS | 已安装/运行12.1.0.29158，两个et进程；原生工具失败，不能核查所有打开簿/真实窗格。未操作或退出。 | 身份及后续场景：环境未具备，原生0项通过 |
| 前端3000/3987 | GET App.tsx / WpsAgentPanel.tsx，inline sourcemap的sourcesContent SHA与候选对应文件完全一致。Excel使用Windows默认TLS信任成功；Python较严格证书校验曾失败，原始错误也保留。只证明这两份模块下一次取到的源码相符，**不证明全部模块或已开的窗格已重载**。 | 磁盘/服务模块抽样相符；已打开窗格运行版本未确认 |
| 后端8765 | PID35808及父进程21820，2026-11-05T14:34:26Z启动。只读OpenAPI中没有TargetWorksheetEvidence schema及targetWorksheetEvidence字段，而候选models.py已有该合同。原响应与SHA保留。 | 已证实运行协议不匹配，不可称为候选后端 |
| 验收数据隔离 | 当前后端命令无可证明的隔离目录绑定，运行进程的实际EXCEL_BRO_CONFIG_DIR未获证实。未读取、复制或写入用户账本，未改现有进程配置。 | 环境未具备，不向该实例登记测试执行 |
| 原生控制 | @oai/sky初始化重试两次均trusted Node process exited；cua.getState同样失败，诊断为 `windows sandbox failed: helper_unknown_error: setup refresh had errors`。Codex Document Control也没有连接中的Excel会话。错误原文转录见native-tool-failures.json；没有截图或UI操作。 | 工具/环境阻断，不是Excel Bro恢复逻辑错误 |
| Excel Mac | 本机无Mac；第七批明确限制可能复用的Worksheet.id，同等持久恢复仍缺充分身份能力。 | 宿主限制；未取得Mac原生停止证据 |

运行核对证据：runtime-http-checks.json、excel-module-source-check.json、backend-openapi.json、excel-served-module.txt、wps-served-module.txt、processes.json、listeners.json。未重启/停止任何现有服务，未另启后端抢8765。

**36本簿与模板。** 初始文件逐个SHA核对36/36匹配，fixture-integrity.json；没有重生成或改写。复制原manifest结构填写 `native-evidence.json`，原模板保持原样。每行关联请求候选、宿主版本、环境证据，执行ID/原生目标ID/写入计数仍为null，实际加载候选也为null，不虚构0次或通过。

| 原生场景 | Excel Windows | WPS |
| --- | --- | --- |
| I1完整退出重开原表 / I2仅重排标签 / I3同名同内容替代表四入口拒绝 | 环境未具备，未进入身份关卡 | 环境未具备，未进入身份关卡 |
| R1第二步回执丢失：只读补记、仅第三格；实际调用次数 | 未执行，前置身份未通过 | 未执行，前置身份未通过 |
| V1刷新确认不重写 / V2全次放弃 / V3人工编辑保护 | 未执行，前置身份未通过 | 未执行，前置身份未通过 |
| V4原/副本不同标签放弃、窗口/范围栏及清理 | 未执行，前置身份未通过 | 未执行，前置身份未通过 |
| C1两真实窗格争用与总setter数 | 未执行，前置身份未通过 | 未执行，前置身份未通过 |
| R2公式B改来源后完整重开 | 本项单列WPS，不从Excel代验 | 未执行，前置身份未通过 |
| 格式/计算/查询/纯删表原生关键假设 | 继续待验，不拿本轮替身通过替代 | 同左 |

## 3. A1放行范围与下一步

**本轮无新增可原生放行的A1范围。** 最终测试候选的Excel自动化基线已经通过；Windows Excel/WPS当前工作簿的值/公式、已支持格式、计算/查询子集和纯删表回执恢复仍是冻结候选能力，尚未取得本候选身份、回执、审阅与竞争的原生放行证据。以前版本的局部实机记录保留，不能自动转成新候选的原生通过。Mac充分持久目标身份仍不支持，不把它写成只差一次成功实机测试。

剩余阻断明确分为：已修的自动化夹具缺陷（最终全量绿）；未解决的运行版本/隔离/原生控制环境阻断（缺实机证据）；Mac宿主身份能力缺口。没有证据表明本轮实际恢复数据出错，也没有证据证明原生恢复正确。

下一次先修复原生工具连接，取得无用户工作簿干扰的专用宿主窗口；将**已有**后端按候选更新并绑定专用验收数据目录，记录其版本/隔离根，再刷新两端窗格。不能仅凭源码路径或HEAD通过版本关卡。按I1/I2/I3逐宿主进入，身份通过才执行R1、V1–V4、C1和WPS公式B，保留原始HostWriteAudit/账本游标和执行权记录。格式与纯删表的精确原生故障注入工具缺口仍按原清单记录，不靠碰时机或改账本制造通过。

**报告导致的文档差异。** 本文及主线/候选/清单更新发生在最终测试候选校验之后，未改生产或测试源码。完整报告收尾快照另存 `outputs/a1-candidate-20261106-acceptance-report/manifest.json`；它与390e…候选仅有验收文档差异，不能宣称又跑了一次全量或原生。后续验收应先选定并校验该快照，或从明确的测试候选source.zip复建，不混用指纹。

没有擅自提交Git、没有清理或迁移材料、没有启动A2。


兼容性收尾：旧任务查看/撤销已写部分不依赖最新数据接续的待写目标基线，但仍核验原恢复快照、稳定目标身份和完整拟恢复范围；新增独立回归。首个9f239冻结副本保留，当前交付使用task-continuation-v2完整源码指纹，未切换运行服务。


### 2026-11-07：澄清中断恢复入口归属（交互修复，不计来源读取通过）

WPS 已将 resumableRecord→消息操作卡改为原输入位置的 TaskResumeComposer：合法恢复记录加入现有事项选择，原消息保留原问题/状态；普通发送不再与恢复按钮同屏。尚未回答时显式核实后回到原题作答，已回答时沿原回调重读；多条中断可选，取消按消息/任务定位。Excel 历史 pending/resolving 的既有回答模式保留，消息的重复操作移入输入区，修改数据范围只开选择器、不隐式取消。原因沿结构化 TaskResumeRecord 与原 reason 展示，不根据中文猜测来源/授权；未知写入仍先核对。工具栏相邻布局和开发诊断保留。

验证：WPS 完整受影响面板+两组定向 299 passed / 5 skipped，发送防护/范围指路最终小改后两组 25 passed；Excel 真实 App/共享组件/事项选择/底部契约 89 passed，新增选表不取消原任务单例 1 passed（其余67为定向过滤未运行，不是产品跳过）；共享恢复/优先级34 passed。Chromium两端320/400/500宽度新增长阻断说明测试均过，正文自滚、操作行可见；原审阅/执行恢复布局回归同过。构建最终结果与日志见专项记录。

新冻结候选清单：outputs/a1-candidate-20261107-clarification-composer/manifest.json。原989b v2、b397、03ea及WPS L1/R2现场、现有运行配置均保留，未提交/推送、未操作真实工作簿/账本、未切换或另启服务。双端原生交互待验，WPS来源读取失败仍未解决/待诊断JSON，不把UI通过计为计算/恢复实机通过。A1未放行、A2保持设计。详见 [专项记录](CLARIFICATION_RECOVERY_COMPOSER_FIX_2026-11-07.md)。下一步仅在独立簿加载新前端验输入区接管；原来源失败任务不取消、不重发。


2026-11-08 澄清输入区候选原生复验前置：用户切换3987后，4ff40ceb7533fec19747138cbf0fb83137ff5a59e44e56a5d7ae74f8d0850905冻结副本1356源码文件校验通过，实际WpsAgentPanel及共享TaskResumeComposer模块匹配，新前端PID33140；后端和Excel前端保持原运行版。原WPS规划turn-01a69eeeb9c246f49766aa78d8b0867b仍completed/revision12/last_sequence9，隔离执行数2、保存L1文件摘要均与切换前相同；不据此推断活宿主setter次数或窗格已重载。证据outputs/a1-native-run-20261107-clarification-composer/evidence/20261108T022027272054Z-wps-frontend.json及20261108T022026226521Z-after-frontend-switch-baseline.json。原生控制初始化在JS前失败：kernel29792/code1/helper_unknown_error/setup refresh had errors，未发出UI输入。当前仅等待用户只读观察原L1窗格是否由输入区接管；未点击继续/取消/重发。WPS来源读取故障独立保留，双端原生交互未判通过，A1未放行、A2未启动。此次只追加验收报告，不改变冻结候选源码。


## 2026-11-08：原生入口归属通过，恢复区视觉对齐补修

用户已确认4ff40ceb候选的WPS恢复操作融合到输入位置，消息流无操作按钮；附件codex-clipboard-cdc99fd4-1330-4142-97ea-d0f8c447a9da.png同时证明样式未对齐：三个白色全宽按钮、完整技术正文常驻。只记录原生入口归属分项通过，不判双端交互或A1通过。原生失败现场见outputs/a1-native-run-20261107-clarification-composer/evidence/20261108-wps-ownership-and-visual-gap.json。

根因：TaskResumeComposer沿用旧.clarification-recovery-actions；styles.css在max-width:560px强制flex-basis:100%，且所有按钮同级白底。补修改为复用Excel已有RecoveryComposer的标题、滚动正文、ghost次按钮及主题色primary按钮样式，取消/选表在左、主操作在右，极窄时允许主操作换行。移除旧动作类继承，完整技术原因、保留信息及范围进默认折叠详情。常驻保留原始原因首句（仅按标点缩略，不参与原因分类、状态或动作判定）；未知/待核对写入状态及缺表警告仍在详情外。动作回调、授权、执行和恢复判据均不变。

验证：Excel项目内共享TaskResumeComposer及原RecoveryComposer 19通过；WPS真实面板/恢复/身份保护299通过、5跳过。双端build（含tsc）通过。Chromium两端320/400/500宽度验证一颗主题色反白主按钮、次按钮、详情默认折叠、展开后正文自滚及动作完整；已查看320和500宽度WPS渲染截图。截图属于浏览器夹具，不是原生宿主；主按钮顺序变化造成的两条旧断言失败已保留在clarification-parity-wps.log，最终改为正确顺序且安全断言不减。布局截图读取结果的小错误也已修正，最终日志clarification-parity-layout-{excel,wps}.log均过。

新候选清单：outputs/a1-candidate-20261108-clarification-parity/manifest.json。4ff及其原生现场、旧v2和原WPS读取失败任务保留，当前运行版未自动切换。原生视觉复验待新前端加载后只读观察，不需重发、继续、取消或写入任务。来源读取故障独立未解，Excel仍须本端原生检查，A1未放行、A2不启动。


### 2026-11-08：57523115 WPS 原生展示确认

用户切换 WPS 前端后，冻结候选 `575231159acfe19551498a3c1eeafb3324ae7a95e90ce8fae484193855e6c83d` 的1356源码文件及实际 WpsAgentPanel/TaskResumeComposer模块匹配，后端仍为b397且启动归属/协议检查通过。原WPS planning revision12、last_sequence9和隔离执行数2未变化，保存文件摘要未变化；这些记录不证明活宿主setter计数。

针对紧凑恢复标题、详情默认折叠、主题色主按钮及次操作的观察问题，用户回复「已显示新布局」。记录为WPS当前窗格原生展示分项通过（用户观察，无新截图/自动化）；不外推继续、取消、原题回答流程或全部窄宽度原生通过。Excel同项原生待验。证据：outputs/a1-native-run-20261107-clarification-composer/evidence/20261108-wps-parity-native-observation.json；实际模块与未推进基线分别见同目录20261108T033102813842Z-wps-frontend.json、20261108T033101927090Z-parity-switch-baseline.json。

下一步为原WPS L1的开发专用来源读取诊断，只在已授权综合票房B2:B4上显式生成不含源值的标量JSON，不继续、不取消、不重发原任务。来源读取失败未解，A1未放行、A2保持设计。本段是冻结后的验收报告追加；冻结副本和指纹不变，工作区文档字节会相应不同。


### 2026-11-08：只读来源诊断的完整复制入口

用户在WPS原生诊断区反馈「无法全部复制，滚不动」，报告内容尚未取得，不能由此推断读取故障原因。WpsInputReadProbe新增「复制诊断」：仅复制已生成的完整报告，复用共享剪贴板API和传统复制回退，不再次读宿主、不调用模型或账本。报告改为有界只读文本框；剪贴板失败如实提示，点击文本框可全选完整内容，无需滚动选取。生成/复制按钮type=button，不提交原任务。报告仍仅包含枚举/布尔/计数/类型，不增加源值、表名、路径、身份值或异常message。

定向11用例通过，覆盖报告完整复制、无额外Range读取、零setter、失败不假报成功与完整选择。首次build因新增测试spy的never类型访问报错，已改为保留真实Range行为的类型化计数替身，未放宽生产类型；原失败日志保留于outputs/wps-diagnostic-copy-build.log。最终WPS build含类型检查结果见outputs/wps-diagnostic-copy-build-final.log。Excel和协议未改，本次开发诊断不计双端产品能力或A1通过。新冻结清单outputs/a1-candidate-20261108-diagnostic-copy/manifest.json；当前已确认的57523115展示与原WPS任务保留，需切换WPS前端后再取报告。


### 2026-11-08：WPS 原生来源读取拒绝已归因到当前 SId 入口

01519c67718d57f15b4a6df24fc78c46e67bd8dc3e4df714b6c190017413b265 前端实际模块已核验，用户从独立WPS L1返回完整只读诊断：workbookSaved=true；rangePresent=true，rows=3/columns=1/boundsMatch=true；valuesShape=matrix/valuesComplete=true；stableIdType=undefined/stableIdAccepted=false；productionReaderPassed=false，outcome=refused，phase=production-reader。完整报告与原任务标量状态：outputs/a1-native-run-20261107-clarification-composer/evidence/20261108-wps-source-sid-unavailable.json。复制报告已可用，但此项不是写入/恢复通过。

已证实的当前阻断：wpsWholeSheetInput.ts 的snapshot在第21–22行要求来源SId，缺失时在签发持久读取收据前抛WholeInputUnverifiable；queryRecoveryHost.ts第19–22行将按地址读取分支的异常统一包装为HOST_UNAVAILABLE；wpsSdkBridgeHost.ts及共享bridgeErrorCode再变为host_unavailable，导致规划提示混同连接/读数失败。数据矩阵可以直接读到，不能继续称为“宿主读不到来源值”，更不能让用户抄值或改为公式绕过。

范围收紧：只证明当前宿主对象的该来源表SId不可得；未取得目标表SId、其他WPS版本、跨保存重开稳定性或可替代身份契约。Text=null本次也被观察到，但正式读取器先因SId停止，不能归为Text导致失败。公开桌面Worksheet文档有CodeName，但未据此取得可防同名替代表、跨重开且不复用的身份保证，不能以其、动态Id、表名/索引/XML sheetId或对象引用补造持久绑定，也不写隐藏标记。

WPS L1暂记“当前适配入口缺必要持久来源身份，执行前阻断”，不是恢复失败；原始三次查询失败及澄清仍留存，不能将当前新候选诊断当成旧运行版每一项现场均已复现。下一项代码/宿主能力工作为核实桌面可用持久身份接口，并把材料/身份不足与暂时读取失败结构化区分；未实现前不开放当前WPS L1接续、确认或恢复路径。Excel已有分项证据不受此报告扩大。A1未放行，A2不启动。本轮只新增验收证据和报告，冻结源码不变。


### 2026-11-08：来源身份不足已独立分类并停止无效规划

在原生SId缺失证据上完成代码修复：共享异常保留identity_unavailable，Excel/WPS真实读取桥区分身份缺失与暂时读取失败，服务端首次身份失败后停止派发与后续澄清/计划提交，固定失败答案而不要求手抄值或改公式。新停止方法不清理任何任务或恢复材料。身份失败检查点落账后、失败终态前中断，正式继续资格返回PLANNING_HOST_IDENTITY_UNAVAILABLE；重复继续不认领、不推进revision/sequence。旧记录不凭中文重分类，原L1和R2现场不动。TypeScript/Python合同同步，WPS包装保留停止码；没有扩大授权或白名单。

定向证据：共享2 passed、完整共享tsc通过；Excel真实面板/读取桥/恢复164 passed；WPS392 passed、5 skipped；服务端规划桥/SDK/正式继续入口/协议254 passed。双端build含tsc及Python编译通过。缺来源ID的宿主替身写入0；Excel值读取0，WPS数据确实可读仍被身份判据拒绝。有ID正常对照与暂时读失败保留。模型传输替身双端只派发第一笔读取；后续澄清和计划被拒。均非新增原生实机通过。

持久身份接口仍未补齐：官方桌面Worksheet文档未提供可直接替代的跨重开/不复用保证，不能退回CodeName/名字/索引或制造标记。当前WPS L1仍执行前阻断，A1未放行、A2不启动。详见docs/WPS_INPUT_IDENTITY_CAPABILITY_2026-11-08.md；新冻结清单outputs/a1-candidate-20261108-identity-capability/manifest.json。协议变化需后端和两端前端同候选加载后验证，当前运行版未自动切换。


## 2026-11-09：来源缺授权选表接续修复（非原生通过）

原52d6/cba的Excel S1澄清失败现场保留。本批共享30、Excel面板等124、WPS面板等390/5跳过、后端86及双端构建通过；实际SDK意图原句选择read_only/明确来源/缺授权结构，证据新source-authorization运行目录035708920823Z。两端宿主替身证实授权前零来源读取、确认后仅指定B2:B4且B2为首行、原turn一次接续和零setter。关闭/稍后/漏选/换簿/替表反例无查询。

新候选清单outputs/a1-candidate-20261109-source-authorization/manifest.json。原生控制kernel50488在初始化前失败，尚未切换用户原终端，Excel/WPS本批原生均待验，不修改既有原生通过范围；实际宿主setter次数未实证。详见SOURCE_AUTHORIZATION_CONTINUATION_2026-11-09.md。WPS持久写入L1仍宿主限制，A1未放行，A2未启用。


## 2026-11-09：4254 Excel S2 等待选表入口原生可见，按钮样式缺陷

同候选后端协议及Excel/WPS实际模块已匹配。用户从Excel独立S2当前汇总表发送来源只读原句，输入区正确显示等待授权及选择/稍后，无业务问卷。按钮未适配的反馈成立：组件缺共享主/次类和显式CSS导入，已在新样式候选补修。只记等待选表入口原生观察通过，选表提交/查询一次接续和WPS原生未通过。0匹配正式规划/0写入执行登记不等于物理零setter。原任务不刷新、不取消，继续停在打开真实选表器前。详见SOURCE_AUTHORIZATION_CONTINUATION_2026-11-09.md，旧候选/现场保持。


## Excel S2 来源选表接续原生正例通过（4254）

2026-11-09 15:31 UTC+8：4254 / Windows Excel / 独立 S2 原生正例闭环。用户确认保留汇总表原勾选、定位综合票房，已勾选并正式确认，结果卡依次17.125/-28.75/309.5，仍原对话、无重复用户需求，已保存。任务 turn-f304641394464d4ea51f04dfbc84c7af completed/revision7；read_only，query_table调用1次，综合票房!B2:B4，hasHeaders=false；归属校验取回三行正确，隔离库0写入执行。不能将登记数当成物理setter次数。证据source-authorization运行目录072928557406Z、073123622773Z及最新Excel S2汇总。此前发现已有查询，经用户确认已点确认，非“仅打开选择器提前读”的缺陷证据。

只放行本次选表接续与结果显示正例；草稿单独未提交、关闭/稍后/漏选、双击、换簿/替表反例仍原生待验。4254按钮样式缺陷保留；a741样式修复原生待验，69个后端文件与4254完全一致，仅需切两端前端。WPS S2完整原生仍待，A1未放行，A2设计不变。冻结运行副本未改，工作区文档追加不改变其指纹。


## 2026-11-09：WPS S2 在来源选表前置身份检查失败

a741前端/4254后端已核验，WPS12.1.0.29158原生提示“原查询的工作簿或来源工作表身份无法核实，未读取来源。”；0匹配正式规划、0写入执行登记，物理读写未实证。未到选表入口，记失败，根因尚待逐条件桌面证据。Excel4254 S2正例保留。组合判据已拆四类，新增只读元数据引用探针；未修改生产身份判据、不以unknown放行。40诊断/身份用例与288面板用例通过（另5跳过），WPS构建通过；这些不能代替原生修复。新WPS前端诊断候选与SP1准备后继续采证，原S2不取消、不重发。A1未放行，A2仅设计。


## 2026-11-09：WPS SP1 实机包装引用与事件实验准备

SP1 用户复制的原生报告已归档：工作簿/表引用重复取得为 false，元数据一致，SId/CodeName 不可用，strict identity=unknown；不是用户换簿/替表的证据。原 S2/L1 保留，Excel S2 通过证据不变。新 DEV 事件探针只记录 SheetBeforeDelete、WorkbookBeforeClose、WorkbookNewSheet、WorkbookOpen、确认停点和刷新失效时间线，不读取区域、不提交选表或接续。注册返回与无事件均不构成授权依据，连续性仍 unverified；关闭取消也保守使旧选择失效。

独立运行目录 outputs/a1-native-run-20261109-wps-session-events，验收顺序见 docs/WPS_READONLY_SESSION_EVENTS_2026-11-09.md。先取得12.1.0.29158/xlsx正常加载项的实际事件顺序，再决定生产接入或本次确认内完成读取的路径。当前会话只读接续/替代表保护均未通过，跨重开恢复不开放，A1未放行，A2仅设计。电脑控制初始化超时及kernel41560/helper_unknown_error已记录，没有GUI操作。


本轮自动化最终结果：5文件320 passed、5既有skipped；WPS build（含tsc）通过。首次诊断测试5条断言错误及一次面板textarea断言失败均保留原日志，修正后最终通过。日志outputs/wps-readonly-event-probe-final-tests.log、outputs/wps-readonly-event-probe-final-build.log。后端4254真实协议/启动归属仍匹配；旧WPS acd45000的12个实际模块匹配。新事件探针尚未加载、没有原生回调证据。未提交Git，未切换或停止任何服务。


## 事件入口不可达：独立诊断滚动修复

用户截图中SP2已激活，但授权仍指向SP1；其后明确回报诊断区无法滚动。截图底部被裁，不能把入口不可见说成旧模块未加载。08fc模块已验证匹配。原因是DEV诊断直接堆在固定输入页脚中，没有限高滚动，事件入口又排在旧诊断后。仅为WpsInputReadProbe加独立max-height:min(32vh,260px)/overflow-y:auto/可聚焦容器，将事件入口前置；不改生产任务、选表、身份或事件监听实现。原08fc冻结副本保留。

定向组件15 passed。scripts/check_wps_probe_layout.mjs使用真实组件、共享/WPS样式、独立Chromium页面，在320/400/754x640验证诊断容器位于视口内、无横向裁剪，真实mouseWheel使scrollTop分别160/160/114；查看320截图确认。它是浏览器布局证据，不是WPS原生通过。截图outputs/probe/wps-event-diagnostic-*.png；日志outputs/wps-event-scroll-tests-v2.log、wps-event-scroll-layout.log。原生事件仍未采到，等待新前端加载后在同一SP2只取注册报告。当前WPS同实例还有S2、SP1，后续关簿实验不得退出整个实例或关闭这些旧簿。


## 诊断新页面白屏：兼容与错误隔离

39ed实际14模块匹配，用户截图报告整个窗格白屏，当前激活为SP1，旧S2/SP2仍开着。原生异常堆栈尚未取得，不能把兼容夹具异常直接当桌面错误日志。已确认新增探针代码缺陷：挂载时直接crypto.randomUUID()；禁用该API的夹具确实抛TypeError（outputs/wps-event-blank-legacy-red.log）。已改为受保护的诊断页标签生成；降级标签只用于本地事件日志，不是身份、授权nonce或恢复收据。新增局部React错误边界，诊断失败只提示诊断不可用，不卸载原对话/草稿。既有事件机制、身份/授权/查询逻辑不变。

最终4文件316 passed、5既有skipped；WPS构建含tsc通过。禁用randomUUID后的真实Chromium320/400/754滚轮检查仍通过（outputs/wps-event-blank-fix-layout.log）。日志outputs/wps-event-blank-fix-tests.log、wps-event-blank-fix-build.log。这些证明兼容修复及布局，不代替WPS实机；当前白屏恢复和注册事件仍待验，A1未放行，L1持久恢复限制不变。


## SP2 第一份原生注册报告

用户在93c实际模块已核验后复制报告，当前page=afc1d390-cdcd-475a-a200-938f8e758a04，2026-11-09T10:23:27.844Z开始注册，.848Z四项返回。SheetBeforeDelete/WorkbookBeforeClose/WorkbookNewSheet/WorkbookOpen均registration returned，active=true；当前尚无host-event回调，continuity仍unverified。诊断区可操作由用户实际生成/复制报告支持，不等于完整聊天所有功能通过。sourceReadCalls/hostSetterCalls的0仅限探针；actualReadUtc=null。旧页面时间线不绑定当前候选，不能据此验收重开/刷新或宿主事件。

白屏根因仍未取得原生异常；当前及部分历史page标签为UUID，不能宣称原生白屏已经确认为缺randomUUID。缺API导致启动抛错是单独已复现并修复的代码缺陷，局部错误隔离保留。下一步只在同SP2做真实选表器正常选择/确认停点，不发查询、不变更表结构。WPS会话接续/替代表保护未通过，持久恢复L1限制不变，A1未放行。


## SP2 正常选表后的报告：仍无宿主回调

用户返回同页afc1d390的报告，原21条前缀保持，增加sequence8页面invalidation（2026-11-09T10:50:07.975Z）及sequence9人工confirmation-marker（12:08:43.222Z）。active仍true，continuity仍unverified，无host-event。marker是探针按钮的收到时间，不是正式授权提交的客观时点；用户未另附两张表的独立确认，不能由此认定当前正式选表集合。0计数仍只限探针，未执行查询。中间失效阻止连续性通过；不能将“正常选表不触发结构事件”当作事件机制已可靠。

下一停点：保持监听，不关SP2/S2/SP1，打开SP3新独立簿只观察WorkbookOpen；先不删除、复制或改名。若没有回调，记录这个具体送达失败/证据缺口再查监听作用域，不靠无事件放行。正常只读接续、替代表保护均未通过，持久恢复L1独立限制不变。


## 首次桌面host-event：SP3 WorkbookOpen

用户明确“已打开SP3”并复制同页报告。12:11:57.066Z–.068Z注销四项后停止；12:12:04.126Z–.129Z重新注册；12:12:32.746Z收到WorkbookOpen，参数类型object。页仍afc1d390，确认窗口内首次存在真实host-event；不再把该入口记为完全无事件能力。注册后至该回调未记录页面失效，但这仍不证明监听连续或回调与原生操作同步；不读取或比较回调对象，事件归属只有人工开簿操作支持。

SP3保存文件及结构变更前快照已归档。下一步在该新独立簿验证删除后同名重建的SheetBeforeDelete/WorkbookNewSheet，保留旧选择草稿、不提交查询。会话只读接续/替代表保护仍未通过，L1跨重开写入身份限制单列，A1未放行。


## SP3 删除后同名重建：两个结构事件送达

原生报告附件原字节已归档，前次事件前缀完全一致；当前同页新增seq22 SheetBeforeDelete（2026-11-09T12:17:17.150Z，object）→seq23 WorkbookNewSheet（12:17:18.304Z，object/object）→seq24人工停点（12:22:15.127Z）。收到删除与新建回调间隔约1154.3ms，没有在此增量记录页面重开、停止或注销。此证据证明这次操作回调可达，不证明BeforeDelete一定早于原生删除完成，不证明监听无静默间隙。

SP3保存快照与来源/目标逐格值及数字格式分别读取归档；这些仅核验独立夹具现场，不作为工作表身份。未运行正常查询，sourceReadCalls/hostSetterCalls的0仅限探针，不代表用户人工删/建/录入的结构或setter次数。旧选择失效字段本来就为true，不能以它证明产品能识别替代表。会话只读正例和替代表保护未通过，A1未放行。下一项SP4复制后替代，继续只观察、不查询。


## SP4 复制后替代：删除事件送达，新表事件未观察到

用户明确SP4已复制并删除原来源。同页新增seq25 WorkbookOpen（2026-11-09T12:25:40.746Z）、seq26 SheetBeforeDelete（12:28:04.058Z）、seq27人工停点（12:29:35.893Z），无WorkbookNewSheet。只能说本次复制未观察到新表回调，不能推断所有建表方式均会触发，也不能把一次缺失推广至其他版本。删除回调可作为保守撤回选择的候选证据，仍未证明同步时序/连续性。

SP4保存快照、来源/目标值与数字格式已采证，不作为工作表身份证据。没有提交正常查询，替代表保护未通过；计数0只限探针。下一项SP5关簿同路径重开，只关闭新SP5文件标签，不退出含旧S2/SP1等的WPS实例。L1持久恢复限制独立，A1未放行。


## SP5 同路径关簿重开：页面没有自动销毁

用户确认SP5已关闭并重开；同页seq28 WorkbookOpen（2026-11-09T12:33:31.213Z）→seq29 WorkbookBeforeClose（12:36:37.482Z，object/object）→seq30 WorkbookOpen（12:36:56.302Z）。前缀保持，页面标识afc1d390未变，active仍true，无注销/stop/page-open。这是只关单个文件标签、不退出应用的实验，不能记为完整退出WPS，也不能认定跨关簿授权可继承。生产待执行读取须在关簿/再打开时撤回，不靠页面是否销毁判断。

保存快照/来源目标值及格式另行核验；没有正常查询或恢复，0调用只限探针；不证明同步送达和持续监听。下一项先SP7关闭取消，最后SP6页面刷新，避免刷新先破坏当前观察窗口。L1持久恢复限制独立，A1未放行。


## SP7 关闭取消：BeforeClose仍送达

用户明确取消后SP7仍开着；同页新增seq31 WorkbookOpen（2026-11-09T12:40:08.516Z）、seq32 WorkbookBeforeClose（12:41:19.849Z，object/object）、seq33人工停点（12:41:36.436Z）。探针没有读取/改变Cancel对象。说明该例关闭尝试最终取消也会收到BeforeClose，不能因文件仍开着而恢复旧选择；生产撤回逻辑尚未接入，不把字段一直true当成产品保护通过。SP7 C10为人工未保存临时编辑，保持不保存、不关闭；磁盘初态与活宿主未保存状态分开。

下一项SP6页面刷新：现有ribbon重新显示只改Visible，会复用任务窗格，不能当完整刷新。拟由采证者核验当前Vite后，触发入口HTML文件时间戳变更对应的full-reload；不改任何源码字节，记录前后哈希/时间戳和Vite消息，之后再由新页面报告验证没有恢复监听。需先让用户打开SP6并取得刷新前报告，未取得前不触发。其他簿/旧任务不动，A1未放行。

## 2026-11-10：SEL6 导出入口缺陷，先保留现场再读取旧日志

5f965592 精简版的复制控件在首次成功后改为“已复制”且永久禁用；逐次 JSON 又位于结果表内部的受限滚动区。用户完成来源替换后无法导出新终态，不能从旧剪贴板、按钮消失或来源数值推断 SEL6 通过。旧 attempt 843975d8-8a9a-4d9f-9c32-3fb2d2108ca7 的已知基线仍是 awaiting-read/0/0；替换后终态待取证，截图中临时来源标签尚未改回原名，最终改名未确认。

导出修复保持单一固定名“复制逐次报告”，仅复制进行中禁用；每次读取最新持久日志，报告文本直接放在结果表前、不额外折叠。不改 InputBox 参数、Range 核验、getter、生命周期与存储键，不重跑旧尝试，不产生生产授权或写入材料。新候选仅供导出历史；切换/刷新新增事件不能倒算为来源替换证据。只有原 attempt 的结构失效和零 getter 终态在切换前已记录，才支持对应 SEL6 子项；若只有切换时 pagehide 失效，来源替代表保护仍未知。
