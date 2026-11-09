# Excel 多区域审阅标记清理缺陷与修复


## 2026-11-07：7c6e候选 Windows Excel 三处标记一次清理实机通过

候选 `7c6e44f9bfbfb7162a0de424e5c3e36cf25b489bfca6339f54975eb065e8f62d` 已核实后端启动归属/协议及Excel实际标记模块。沿原隔离state保留旧执行，不重建账本。旧I1刷新后剩余B2标记已落盘清除，三格负值、放弃时间和正向审计均未改变。

新独立M1任务 `execution-0cc35d70-4911-4c7b-978b-5002aa238d51`（M1-marker-cleanup.xlsx）正常读取来源，完成三个独立单格动作并保存三条同nonce条件格式。用户按一次放弃后保存：B2/B3/B4=-101/-202/-303，保存XML无残留条件格式，整簿内容和数字格式与初态比较无差异，来源未变，review_state=discarded、abandoned_at已记录，原三条正向审计不变。证据：outputs/a1-native-run-20261107-cell-copy/evidence/20261107T065130-m1-three-markers-saved.json、20261107T065344-m1-single-discard-result.json及对应collect/xlsx。没有要求重试清理；该结论是本次用户操作与前后文件/账本证据支持的一次清理成功，没有独立原生API拦截器。

**精确通过范围：Windows Excel，三单格结果待审阅→一次放弃恢复→三处同次标记清理。** 不将06aa原先清理失败反改为通过，不把该正常执行案例替代新候选的中断/来源变化/身份替换/跨窗格竞争，也不外推WPS。06aa的跨完整重开、补记、仅续第三格和数据恢复证据继续按原候选分项保留。A1仍未放行，WPS原生与来源变化等继续待验。

本段是验收后的文档更新；冻结7c6e源码/manifest不改，运行候选未换版。


## 06aa候选的原生证据

候选 `06aa9d5aa92630cb8983ea976be197879e7edfeeb9ef09a29dd9039e3c31f72c` 的独立Windows Excel任务：`execution-491b7958-42ce-4904-a8e9-47b66e6dbdef`，簿为 `outputs/a1-native-run-20261107-cell-copy/fixtures/excel-windows/I1-original.xlsx`。

本次取得正常面板的本地读取→三个单格数值动作→第二步回执丢失→保存→退出/新进程重开→只读核对并补记→只续第三格→整次放弃的原生局部证据。规划层实际prompt是同语义的显式地址映射表述，原始聊天消息到规划prompt的逐字转换链未完整采集；不能据此断言用户改写了原句，也不能冒充原句逐字原生验证。原句真实模型规划已有独立夹具证据。

- 保存停点：汇总表B2/B3/B4=17.125/-28.75/-303，来源不变，数值均已落盘；执行rev5、next=1、inFlight=1。
- 退出前测试标题对应PID46636已消失，重开后测试标题对应PID38636；进程归属依据标题、用户操作及同一路径工作簿身份，没有独立原生ID探针。重开检查后同一执行rev7、next=2、inFlight=NULL，检查前后原始写入审计相同、保存文件SHA相同。`failed / OFFICE_RECOVERY_RECHECK_REQUIRED`是当前候选挂起等待继续状态，不能解释为恢复数据失败。
- 继续后rev11、next=3、completed、review_state=pending。仅新增actionIndex2的written/verified审计，原0/1两行逐字段相同；保存三格为17.125/-28.75/309.5。各动作审计mutatingCalls=1；hostWriteCalls=3包含只读同步，不等于三个setter，没有独立原生setter拦截器。
- 放弃后B2/B3/B4=-101/-202/-303；整簿与保存停点的预期内容逐格比较通过，数字格式无差异、来源不变。review_state=discarded且abandoned_at已记录。
- **标记清理失败**：保存包XML仍有本次随机nonce的两条条件格式（B2/B3），B4已消失；普通填充样式均为空，因此不是业务底色或截图缓存。一次“重试清理标记”后B3消失、仅B2残留；数据、原三条正向写入审计及放弃时间不变。

证据均在 `outputs/a1-native-run-20261107-cell-copy/evidence/`：

- `20261107T034530-save-comparison.json`、`20261107T045932-reconciliation-comparison.json`
- `20261107T050348-resume-comparison.json`、`20261107T050734-discard-comparison.json`
- `20261107-marker-xml-before-after.json`、`20261107T060256-marker-retry-comparison.json`
- 对应collect、原始用户截图与保存xlsx归档。

结论必须分项：数据恢复成功；审阅标记清理失败；整项收尾不通过，A1未放行。没有把这次故障归因于数据恢复，也没有让用户重新执行/恢复或手动清掉业务格式。

## 代码缺陷与最小修复

Excel `resultReviewMarkers.ts` 原先收集所有区域的条件格式对象后，以 `sheet + rule.id` 放入Map，一次删除。这依赖跨区域ID足以去重、跨同步加载的代理持续有效。替身分别注入“不同区域同ID”“删除使其他代理失效”，旧代码三个新增用例全部失败，前者产生只删除最后一处的同形现象。**原生各条Office.js ID尚未独立采到，因此不将碰撞说成已唯一确认的宿主根因。**

修复只在Excel适配层：先检查所有记录区域的归属，再逐区域重新取得规则、核对工作簿及完整随机nonce、删除并sync，最后回读所有区域，全部消失才移除本机归属记录。不再跨区域按ID合并，也不跨删除沿用其他区域的旧代理。ID丢失仍只接受原范围内唯一的完整nonce匹配，歧义/篡改/身份变化继续停止；不按颜色、前缀或区域整批删除用户条件格式。

WPS使用逐区域记录和Formula1/句柄，不存在同一sheet+id Map。未改WPS生产逻辑，新增三单格一次清理且保留每格用户规则的回归；旧WPS静默删除失败、归属与跨簿保护继续验。

没有改AnalysisPlan、来源/目标身份、恢复/确认/放弃、执行权、审计口径或副本生命周期。共享retryMarkerCleanup仍只清标记，不再次restore或execute；恢复已经成功的终态不回滚。

## 定向验证

日志目录 `outputs/marker-cleanup-fix-20261107/`：

| 检查 | 结果 |
| --- | --- |
| 修复前标记新用例 | 3 failed、16 passed，保留excel-red.log |
| Excel标记＋正常App（顺序） | 139 passed，其中标记21项，含同ID、重载认领、代理失效、相交区域、后位篡改先停止 |
| WPS标记＋正常面板（顺序） | 310 passed、5 skipped，其中标记41项 |
| 共享ResultReview生命周期 | 58 passed，清理重试不重复restore/execute |
| build:addin、build:wps（含完整tsc） | 均通过 |

第一次两Excel文件并行跑出现一项既有授权同步时序断言失败（⑨关闭选择器），标记21项通过；原日志保留为excel-green.log。没有修改该断言或守卫，按既定顺序复跑139通过。不能将顺序结果冒充先前那次通过。

本次仅运行受影响检查，不复跑完整套件。06aa的Excel全量1933通过/9跳过、WPS全量238失败的历史基线仍保留，不能标作新候选全量通过。

## 新候选与下一实机停点

新完整候选在 `outputs/a1-candidate-20261107-marker-cleanup/manifest.json`，指纹从manifest读取；06aa源码和原生失败文件不覆盖。新源码展开在 `outputs/a1-native-run-20261107-marker-cleanup/candidate`。后台Python生产文件和配置应逐文件证明与06aa一致；为使前后端运行归属可核实，仍由用户在既有终端切换，不抢占8765。

继续使用旧验收run的**同一隔离state与sdk-state**，只切换候选来源；切换前归档run.json/launcher，保留旧执行已放弃的处置。不得把原任务重放成新任务，也不得复制日常账本。启动脚本及版本检查沿用当前run目录；next配置在用户停止现有前后端后才激活。新代码尚未加载时不宣称修复实机通过。

切换并刷新原I1窗格后只核对残留标记清理：三格保持负值、review_state保持discarded、原正向审计及放弃时间不变。另用全新M1测试簿与新执行产生三处标记，一次放弃并保存，必须三个目标恢复且本次三条条件格式全部移除、其他格式不变。**剩余一条清掉不够证明多区域修复。** WPS同类功能原生仍待验。

另已登记续跑完成后旧消息仍说“还有一次写入没有收尾”的显示一致性问题，本补丁不扩大到它。来源变更拒绝、身份替换、双窗格争用等原A1清单继续待验，A2仍设计阶段。
