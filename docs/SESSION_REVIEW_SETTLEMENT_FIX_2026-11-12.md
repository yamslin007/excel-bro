# 当前会话审阅误报账本缺失（2026-11-12）

## 现场与根因

Windows Excel，xlsx，候选53b9e4e0。V4C-context同表公式M40=L39*3已执行并回读2/2；用户放弃后M40视觉为空、副本关闭，但正常面板残留“审阅状态仍未写进执行记录：未找到这次执行记录”及重试按钮。证据`outputs/a1-native-run-20261112-session-review-settlement/evidence/context-discard-ledger-missing-user.png`。

执行前只读核查已证明本簿没有持久执行记录。同表公式来源不能区分任务自身变动与外部编辑，既有officeRecoverySupport保守不登记精确恢复；本轮不改变这条限制。正常执行的撤销快照仍有executionId，原审阅适配器无条件把它传给持久审阅接口；本地执行身份被误当成已注册账本身份，重试不会使不存在的记录出现。

## 修复边界

共享ResultReviewReceipt新增仅本地使用的persistence=session/ledger。只有实际执行成功回调明确报告未注册，才标session；按执行器当次真实注册状态提供，不能由HTTP404、撤销ID格式、表名或缓存缺失猜测。未标记的旧/恢复回执继续走既有持久适配器；已登记记录丢失或网络失败仍保留decisionPending和只重发决定的重试。

session的确认/放弃在当前会话正常结束，执行、恢复、标记、展示副本关闭仍走既有核实路径；不请求不存在的审阅账本、不补造执行记录、不重跑计划。不是新持久协议，不增加或放宽恢复资格。已有故障会话不通过刷新、重发或吞404冒充修复；新候选用新独立簿验收。

Excel runPlan成功回调传实际officeState是否存在，正常面板据此绑定回执；WPS从confirmPendingPlan当次wpsLedgerState绑定相同语义。WPS已有登记失败即零写入的规则、缺持久身份限制与原生窗口保持不变。恢复后审阅入口仍是已登记路径，不标为session。

## 证据与验证

输出目录`outputs/a1-native-run-20261112-session-review-settlement`；before保存本批改动前文件，原53b9候选、工作簿、故障副本和账本不改。共享旧实现两个代表用例复现失败（red-core-executed.log）；最初red-core.log为沙箱esbuild spawn EPERM，不当作产品红灯。

共享定向62项通过；包含显式session确认/放弃不调用持久适配器、恢复只一次，以及已登记/未知回执404仍重试、重试不二次恢复。Excel正常面板同表公式确认/放弃两例通过；夹具显式补齐真实编译器会生成的formulasEqual验收条件，保留先前缺条件所致“未完整验证”日志，不改产品验证门槛。WPS正常面板已登记确认/放弃失败重试通过；仅离线证据。双端构建及全量结果另以本目录NATIVE_RESULT.md收口。

当前上下文自动视野仍未知：前一截图经过用户缩放/滚动，提示出现在调整后，不能当自动对齐失败或通过。它与本次已定位的审阅账本收尾缺陷分列。候选5cd0f8e5的SR1放弃/SR2确认提醒分支已获用户正常面板及保存文件证据；所有全宿主setter次数仍未知；账本审计、保存文件和用户原生观察分别报告。A1不整体放行，A2不开始。

## 最终自动化状态（未整体全绿）

共享1332 passed；Excel新增正常面板2例、共享审阅定向62例、WPS正常面板6例通过。WPS全量1578 passed/8 skipped，双端tsc及构建、compileall通过。后端完整复跑2335 passed/29 skipped，保留既有pytest缓存权限警告。

Excel首轮默认并发2044 passed/1超时/9 skipped（中断重开confirm），完整单worker复跑2044 passed/1 failed/9 skipped，失败为folderScopeSafety首个data-scope-pending时序断言；本次未改该文件，与53b9源码字节一致，单独原断言重跑通过。旧批次已记录同一时序失败，具体全量时序根因仍未证明，不写成全绿或本批已修。首次npm命令的maxWorkers被npm当未知配置消费，单worker复跑直接调用vitest以确保参数实际生效，均保留完整日志。

后端首次受限环境的初始化权限错误及一次独立临时目录运行的传输取消超时（1244 passed后停）均保留；新独立目录完整复跑通过。另一次审阅定向命令在受限环境因临时目录ACL初始化失败，不当产品红灯或通过证据。没有修改全局ACL、清缓存、调高超时或增加跳过。本批后端生产代码与窗口桥均未改。当前候选只能用于有限新簿复验，A1整体不放行。

## 用户原生收口（2026-11-12）

候选`5cd0f8e5f8e5655565ad082c3d1b360122e1fa3d054bfb0e42c9a9a8ee00ee7e`，Windows Excel、xlsx、正常加载项面板，用户人工操作，无computer use。新SR1/SR2独立簿均先执行M40=L39*3、2/2，再保存采基线。

- SR1放弃：截图显示已放弃并恢复，待审阅/待办/重试按钮消失；保存文件M40恢复为空，A1与M39原公式等内容保持。与本次已执行保存文件比较，目标以外值/类型/基础格式字段无变化。
- SR2确认：截图显示已确认变更，用户明确确认重试按钮消失；保存文件M40仍=L39*3/缓存15，已检查值/类型/基础格式字段与确认前已执行保存文件无变化。
- 两本簿持久执行匹配均0条，不能说账本已记confirmed/discarded，也不能据此证明原生HTTP保存请求0次。0持久settle调用是代码/替身证据；全宿主原生setter次数及原生HTTP次数未知。
- WPS本轮只有离线回归，原生窗口不动；Windows WPS12.1.0.29158的持久身份限制不变。Excel刷新/完整重开、远处未手调双视图视野均不在此次提醒通过范围。

逐步证据在`outputs/a1-native-run-20261112-session-review-settlement/NATIVE_RESULT.md`、`evidence/SR1-discarded-observation.json`与`SR2-confirmed-observation.json`及对应保存文件/用户截图。原24执行/68本旧保存簿控制仍未变，见前一run evidence/controls-after-044851.json。本段为原生后的文档状态更新，不修改或重冻5cd0候选、运行代码或服务。Excel全量目录选表时序失败仍未收口，A1不整体放行，A2不开始。
