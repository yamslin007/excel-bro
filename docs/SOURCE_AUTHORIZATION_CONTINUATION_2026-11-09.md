# 明确来源缺授权：原查询内选表接续

## 故障与根因

原生失败现场保留在 `outputs/a1-native-run-20261108-scope-attention/evidence/20261109T022653223930Z-excel-authorization-clarification.json` 及同组截图。当前跟随「汇总表」，请求明确只读「综合票房」B2:B4，却出现“加入来源 / 改读当前表 / 其他 / 提交回答”。这是缺少授权，来源和区域没有业务歧义。

- `server/app/intent.py` 原规划指令没有单独表达明确来源的授权等待；`turn_state.py` 的工具请求也未区分等待选表与等待执行工具。
- Excel `App.tsx`、WPS `wpsReadonlyAgent.ts` 没有保存原工具请求并交给真实选表器的通路。WPS 的意图目录还只列授权表名，模型无法从元数据识别未选来源。
- 两端选择器原有即时授权机制不能直接用于“确认后接回原查询”，否则勾选草稿就可能提前生效。

## 实现

1. 意图协议新增可选 `sourceAuthorization`（`missing_source_authorization`、所需表、缺少表）。服务端根据结构化 query_table 目标、当前文件目录和已提交授权派生，忽略模型自行填入的该字段。正常模型仍负责识别来源与区域；没有明确来源的真实歧义继续使用澄清。TS/Python 合同同步。
2. 共享 `sourceAuthorization.ts` 与 `useSourceAuthorizationTask.ts` 保存原任务/turn、对话、原消息、查询参数及选表前的身份元数据。输入区由 `SourceAuthorizationComposer` 接管，提供「选择工作表」「稍后处理」；消息仅留短状态。正式提交后交回原查询，不追加用户消息。
3. 复用真实选择器，保留原勾选并定位缺少的来源；此分支的勾选、搜索和模式切换只是草稿。只有「确认并继续查询」沿正式授权提交，核实所需表均包含、文件与表身份未变，才认领一次接续。关闭、漏选、稍后处理不查询；切换对话清理选择器操作归属。
4. 选表授权集合与查询集合分开。原任务仍为 `read_only`；本地桥将实际查询限定在原结构化来源与矩形，保存原 hasHeaders、行序等参数。即使勾选两张表，也不扩成读取两张表。此接续不执行全选表的数据指纹扫描；每次工具调用前重验文件/来源身份。
5. WPS 未选表只增加名称元数据，不发送未授权表的结构或数据。WPS 在本次会话内还验证原工作簿和工作表对象归属；无法证明相同时停止，不以同名同内容替代身份。此能力不放宽 L1 跨重开的持久写入身份要求。

## 验证证据

本轮最终定向日志均在 `outputs/source-auth-*-final.log`：

| 检查 | 结果 | 证据性质 |
| --- | --- | --- |
| 共享规则、授权与范围 | 4 文件 / 30 passed | 单元测试 |
| Excel 正常面板、真实选择器、桥、用途 | 7 文件 / 124 passed | 宿主及模型替身 |
| WPS 正常根面板、真实选择器、agent、桥 | 4 文件 / 390 passed，5 既有 skipped | 宿主及模型替身 |
| 后端意图、用途绑定、协议 | 86 passed | 协议与运输替身 |
| Excel / WPS 构建 | 通过 | 包含各端 TypeScript 检查 |
| 完整共享 tsc / Python compileall | 通过 | 静态检查 |

双端面板正例使用截图原句及可区分的 17.125、-28.75、309.5：授权前来源值读取为零；草稿不启动查询；正式确认两次只有一个查询接续、同一 turn/对话/原用户消息；只读取来源 B2:B4，B2 为数据第一行。Excel 记录 range.values getter 地址，WPS 记录 Value2 地址，均无 setter。getter 访问次数不能等同于原生 Office sync 次数。

双端反例覆盖关闭、稍后处理、漏选来源、换簿和同名替表，均无查询接续、无来源读取。已有授权直接查询及真实歧义的澄清回归保留。最终 124/390 的集合与早期 129/390 集合选择略有不同，不把二者相加。

真实 SDK 模型另测原句，未提供原始行，返回 `tool_request/read_only`、指定综合票房 B2:B4、hasHeaders=false 和缺授权结构，无业务问卷：`outputs/a1-native-run-20261109-source-authorization/evidence/20261109T035708920823Z-online-intent.json`。这是在线意图证据，不是桌面面板或真实宿主读取证据。

## 兼容边界与实机门槛

- 本批开放当前工作簿明确来源的只读选表接续，不扩大文件夹授权、不新增写入动作。
- 已保存任务元数据可保留原需求，但前端完整重载后若缺少选表前会话身份证据，明确停止，不能用当前对象补造历史绑定。该情况下不显示无法兑现的选表接续按钮；可稍后处理。跨重开选表接续未实现。
- WPS 对象包装若不能提供正向同一性证据，也会停止；是否在此桌面版本保持同一性须原生验证。缺 SId 的可恢复写入 L1 继续记宿主限制。
- 本轮 computer-use 内核 50488 初始化失败（helper_unknown_error / setup refresh had errors，code 1），未取得任何新桌面操作证据。未操作原 S1、L1、日常簿或日常账本。
- 新候选清单位于 `outputs/a1-candidate-20261109-source-authorization/manifest.json`；独立验收和切换说明见 `outputs/a1-native-run-20261109-source-authorization/HANDOFF.md`。需在用户原终端切换同候选后端和两端前端，先核验真实协议/模块，再执行独立 S2。旧服务不被脚本结束或抢占。

Excel、WPS 本批均为代码与替身通过、原生待验。A1 未放行，A2 保持设计阶段，未提交或推送 Git。


## 2026-11-09：首个原生等待选表停点与样式补修

4254 候选的后端启动/协议及双端实际模块均已核验。Excel 独立 S2 用户确认输入区出现正确的读取范围待授权、明确来源和选择/稍后按钮，无业务问卷；但按钮未适配。只记本停点有效，不记完整查询接续通过。保存文件初态保持，隔离库0个匹配的正式规划任务、0写入执行登记，物理getter/setter次数未实证。证据source-authorization运行目录063625375948Z及同目录用户观察记录。

已证实 SourceAuthorizationComposer 缺少主/次按钮样式类及显式样式导入，非授权判据问题。补修复用 recoveryComposer.css、主题色白字主按钮和描边次按钮，标题/正文滚动/固定动作行也沿用同一结构；不修改回调、原任务、授权、查询及账本。双端真实Chromium在320/400/500宽度，普通及长错误正文共12个分项通过，输出outputs/probe/source-authorization[-long]-{excel|wps}-{width}.png；代理已查看Excel320和WPS400截图。这是浏览器布局证据，不是宿主窗格样式通过。

补修回归：Excel正常面板文件22 passed、WPS正常根面板287 passed/5既有skipped；日志outputs/source-auth-ui-*.log。双端构建另记同前缀日志。旧4254源码副本不改；新样式候选清单outputs/a1-candidate-20261109-source-authorization-ui/manifest.json。当前4254原任务保持打开，先完成其选表/查询再切换样式前端，避免完整重载丢失会话身份证据。WPS相应原生仍待验，A1未放行。


## Excel S2 原生正例闭环

2026-11-09 15:31 UTC+8：4254 / Windows Excel / 独立 S2 原生正例闭环。用户确认保留汇总表原勾选、定位综合票房，已勾选并正式确认，结果卡依次17.125/-28.75/309.5，仍原对话、无重复用户需求，已保存。任务 turn-f304641394464d4ea51f04dfbc84c7af completed/revision7；read_only，query_table调用1次，综合票房!B2:B4，hasHeaders=false；归属校验取回三行正确，隔离库0写入执行。不能将登记数当成物理setter次数。证据source-authorization运行目录072928557406Z、073123622773Z及最新Excel S2汇总。此前发现已有查询，经用户确认已点确认，非“仅打开选择器提前读”的缺陷证据。

只放行本次选表接续与结果显示正例；草稿单独未提交、关闭/稍后/漏选、双击、换簿/替表反例仍原生待验。4254按钮样式缺陷保留；a741样式修复原生待验，69个后端文件与4254完全一致，仅需切两端前端。WPS S2完整原生仍待，A1未放行，A2设计不变。冻结运行副本未改，工作区文档追加不改变其指纹。


## WPS S2 原生阻断与会话身份诊断（2026-11-09）

已核验 a741 两端实际模块/按钮CSS及4254后端；Windows WPS进程文件版本实读12.1.0.29158。用户在独立S2报告“原查询的工作簿或来源工作表身份无法核实，未读取来源。”；未到等待选表入口，记失败，不记待验或通过。WPS0匹配正式规划、0写入执行登记；物理getter/setter未观测。保存证据source-authorization/evidence/20261109T073926432202Z-wps-query.json、074804488770Z-wps-source-preflight-block.json。原S2、需求和旧冻结候选保留，Excel已通过正例仍有效。

代码定位为WpsAgentPanel.applyTurnResult的source_authorization前置组合判据：历史请求存在、请求/对话对应、verifyWpsObjectIdentity必须same。原提示不能确定哪个条件失败。宿主包装对象变化可能使严格引用比较返回unknown，但当前原生没有逐条件证据，不能断言已换簿/换表或直接归因SId。WPS已授权纯查询的既有ID-7通过证据不受影响；本次缺口是补选来源的接续闸。

本批不修改WPS生产身份适配器、不将unknown当same、不用名称/索引/内容放行。仅拆分missing_context、task_mismatch、unknown、different错误原因，并新增DEV“生成会话身份诊断（仅元数据）”：只观察已提交授权表，比较重复取到的工作簿/表引用、元数据一致性及SId/CodeName可读性，输出session-reference-20261109-v1。报告不包含路径、身份值、表名或单元格值；不调用Range/Value2/Text，不修改授权、账本或执行。未知与明确不同分开，不把观察报告当授权或持久恢复依据。

定向：诊断/身份/组件40 passed；WPS正常根面板288 passed、5既有skipped（含新包装对象停为未知且来源零读）；WPS构建/tsc通过。首次诊断测试因夹具UsedRange不可重新定义失败，改用测试包装对象后通过，失败日志保留。新候选清单outputs/a1-candidate-20261109-wps-source-preflight/manifest.json；准备单独SP1簿采桌面引用证据后再决定适配器工作。当前WPS S2仍失败，不能把诊断工具交付算成接续修好；A1未放行，A2不启动。


## 2026-11-09：WPS SP1 实机包装引用与事件实验准备

SP1 用户复制的原生报告已归档：工作簿/表引用重复取得为 false，元数据一致，SId/CodeName 不可用，strict identity=unknown；不是用户换簿/替表的证据。原 S2/L1 保留，Excel S2 通过证据不变。新 DEV 事件探针只记录 SheetBeforeDelete、WorkbookBeforeClose、WorkbookNewSheet、WorkbookOpen、确认停点和刷新失效时间线，不读取区域、不提交选表或接续。注册返回与无事件均不构成授权依据，连续性仍 unverified；关闭取消也保守使旧选择失效。

独立运行目录 outputs/a1-native-run-20261109-wps-session-events，验收顺序见 docs/WPS_READONLY_SESSION_EVENTS_2026-11-09.md。先取得12.1.0.29158/xlsx正常加载项的实际事件顺序，再决定生产接入或本次确认内完成读取的路径。当前会话只读接续/替代表保护均未通过，跨重开恢复不开放，A1未放行，A2仅设计。电脑控制初始化超时及kernel41560/helper_unknown_error已记录，没有GUI操作。
