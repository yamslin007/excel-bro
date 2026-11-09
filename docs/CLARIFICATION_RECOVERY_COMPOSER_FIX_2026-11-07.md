# 澄清中断恢复：输入区归属修复（2026-11-07）

## 范围与根因

WPS 正常面板在 `resumableRecord(message) → TaskResumeRecoveryCard` 消息渲染分支提供继续/取消，但 `clarification` 内存态在重开后为空，输入区未将该记录计入事项选择，仍呈现普通发送。此为恢复入口归属缺陷，与三次 query_table 失败的来源读取故障分别记录，后者根因仍未确定。

Excel 的非本地映射澄清在历史水合后仍绑定原消息/问题，已经有输入区回答模式；但消息流仍有修改范围、按原话继续和取消按钮，且原问题整行被跳过。修改范围回调原先还隐式取消澄清、把原需求填回普通输入。这些展示和操作归属同步修复。

## 最终产品路径

- WPS：仅在当前对话筛选有合法 TaskResumeRecord、非终态的澄清。复用 selectCurrentAction 的审阅 > 执行恢复 > 澄清优先级；原问题/简短状态留在消息，输入区原位置由 TaskResumeComposer 接管，普通 textarea、附件发送和新任务发送均不挂载，form/主发送分派另行拦截。多条中断澄清有显式选项，取消只处置所选消息。事项切换可返回澄清输入区，原审阅/恢复事项仍保留，不画第二份操作卡。
- WPS：继续仍调用 resumeInterruptedTask，保留原 taskId、原需求、已有回答、busy、目标守卫与显式范围确认。尚未回答的原问题在核实后切回该消息的回答模式；此时不调用规划，不自动选择答案。用户回答后沿原回调继续；已提交答案的中断沿原重新读取/规划路径继续。异步核实跨对话后不落入新对话；按钮同步锁及 event.detail 防止重复派发。
- Excel：历史 pending / resolving→pending 的原问题继续进入既有 ClarificationComposer。消息流保留原问题及状态，非本地映射操作集中输入区；普通发送变为发送回答，原消息/问题 ID 不变。修改范围只开既有选择器，不是取消或回答。
- 原始 reason 原样可见，不以中文字符串匹配判断来源失败、授权变化或写入状态。写入状态由 TaskResumeRecord 决定，unknown 不显示未写入。新 WPS 澄清只补充当前真实授权表名和 questionId 展示元数据，缺表时点名；元数据读取失败不冒充缺表。旧历史缺表清单不从文字反推。新旧记录继续由既有授权/身份判据决定，不制造身份证据。
- 不保存未选择选项的模型 resolution；恢复时仅提供已持久显示的选项标签，只有后续用户显式选中才成为答案。已提交确认仍按问题身份替换/保留。
- 工具栏与输入容器仍是 composer-dock 相邻两子节点。开发诊断保持独立折叠；长恢复说明内部滚动，操作行不随正文消失。

## 兼容与边界

本批不改变 AnalysisPlan、执行账本、恢复包、授权保护、恢复点、审阅确认/放弃、主表数据或副本生命周期；未修改公共 HTTP 协议，无 TS/Python 合同变更。既有本地映射专用界面及没有合法恢复记录的历史停止行为未扩展。旧记录没有原题选项 ID 时仍不重建隐藏语义，可显式提交原题回答。WPS 来源读取失败继续独立调查，显示恢复界面不代表读取或 A1 已通过。

## 验证与证据

日志位于 outputs/clarification-composer-*。主线记录列最终检查数字；WPS 完整受影响面板与恢复测试 299 passed / 5 skipped，后续选表/发送防护小改另跑两组恢复测试 25 passed。Excel 真实 App 消息优先/持久重开、共享组件、事项选择、底部结构89通过；新增选表不取消原任务定向1通过（其他67仅过滤未运行）。共享 taskResume/currentActionCard 34 passed。双端最终 build:addin/build:wps（均含 tsc --noEmit）exit 0；未改协议/后端，未运行无关服务端全量。测试断言 .message-stream 内无操作按钮，.composer-input-region 拥有恢复/回答按钮，刷新不调用规划，原消息/问题/任务身份保留，取消不改其他待办，双击不重复派发，未知写入不重新规划。

真实 Chromium 用已有布局脚本追加 task-resume 模式，Excel/WPS 样式分别在320/400/500宽度验证长原因内部滚动、按钮完整可见、无横向溢出；这不是原生宿主验收。

## 冻结与实机状态

新候选：outputs/a1-candidate-20261107-clarification-composer/manifest.json（完整源码、HEAD、原未提交差异及日志摘要）。本轮不提交 Git、不更改运行配置，不启动/停止服务；989b v2、b397、03ea 诊断候选与原 WPS L1/R2 现场保留。运行中的 b397 后端 / 03ea WPS 诊断前端未切换。

Excel、WPS 原生界面均待验：新候选前端加载后，在各自独立簿/原对话重开，确认消息只读、输入区单套操作、继续回原题、取消只处置所选任务；再核对审阅/执行恢复并存时可切回且无重复按钮。无需为了这个前端修复重发原复制任务或动日常账本。既有后端接口未变，后端无需因本批重启；前端需按冻结副本重启并重新加载窗格。原生实际宿主写入计数本批未取得，不以组件通过替代。A1 未放行，A2 不启动。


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
