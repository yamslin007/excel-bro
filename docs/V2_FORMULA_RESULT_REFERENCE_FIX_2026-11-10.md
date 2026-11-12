# V2 公式计划结果引用与持久审阅 · 2026-11-10

首次失败保留在`outputs/a1-native-run-20261110-excel-remaining/evidence/V2-native-failure-assessment.json`：Windows Excel16.0.17932.20076/xlsx、c9b53449、任务turn-1d96ea2fd39f4f199a883ff591599294，三公式已写入，双视图打开后刷新丢失审阅/放弃/退出入口，副本仍开。没有点击放弃、手工恢复、重放原任务或修改原账本。

首个分歧在规划出口：模型自报localResultRef，而三动作是writeFormulas、calculatedResultEvidence为空。`officeRecoverySupport`因此进入计算结果检查，不能登记持久执行；原执行器按普通模式完成并提示不承诺跨重启，刷新无法从Office账本接回审阅。V1对照无引用，正常登记并刷新确认通过。不能仅把计算证据检查改为宽松，或删除结果引用后继续执行。

修复分两层：

- 共用服务端模型投影不再公布localResultRef；模型submit_plan与JSON回退提交的非空引用一律拒绝，不做静默清洗。SDK把可修正错误交回模型，原轮可提交不带结果绑定的公式计划；请求、授权、原消息不重发。合法结果写入仍须submit_result_plan可信编译，保持归属、用途、TTL、来源证据和只读引用拒绝。
- 共享公式判据拒绝公式动作携带结果引用或计算绑定。Excel公式来源准备及底层执行器、WPS计划准备均在宿主写入前检查；非法计划不降级普通执行。合法公式继续沿已有确定性来源读取、持久目标身份与审阅/恢复路径，不能为WPS无稳定身份放行恢复。

业务AnalysisPlan的localResultRef保留给可信编译器，TS/Python协议字段未变。文件夹模型规划共用拒绝入口；可信结果编译和执行边界不变。旧V2没有持久执行，不从重开现场补造历史证据；旧故障仍留原候选。

先红后绿覆盖SDK同轮修正与JSON绕行、Excel正常面板零内容写入/无执行登记、Excel底层执行器和WPS读取宿主前拒绝。双端已有合法公式登记/恢复及结果引用用途反例共同回归。日志位于`outputs/v2-reference-fix/`；测试失败和运行环境失败分别保留。当前运行服务尚未切换；新候选实机需用新独立V2簿，先核验模块和正常任务归属，再验证刷新后整次放弃、标记/账本/副本清理，不能以自动化代替。

WPS已收口只读正例和旧现场不操作，Windows WPS12.1.0.29158/xlsx持久身份限制单列。A1未整体放行，A2不实施。

验证结果：Excel全量1991 passed/9 skipped；WPS首轮与多项检查并行时5个5000ms超时，原日志保留；同一断言、未增加超时，使用`npm run test:wps -- --maxWorkers=2 --minWorkers=1`复跑全量1572 passed/8 skipped。后端全量2276 passed/29 skipped；双端类型检查/构建与Python compileall通过。SDK最后按正式write_preview目的复查2项通过。环境中的子进程EPERM及pytest临时目录错误另留原日志，不当作行为失败或通过；隔离目录和子进程权限正确后取得先红后绿证据。

新冻结源码和manifest放在`outputs/a1-candidate-20261110-v2-formula-reference/`，运行准备在`outputs/a1-native-run-20261110-v2-formula-reference/`。前后端已一起切换至04104efecdab6b3b2dce7623192be1dc9b82b26be4130d6b7ff875fdc9717c0b；1408冻结文件、3000关键模块和共享公式守卫、8765进程归属/协议均核验。WPS运行前端继续保留c9原版，不触碰已收口任务。沿用原验收state而不复制/清空账本，切换脚本不结束进程、不抢端口；新独立公式簿名称含ref-fix，避免误用旧V2故障。

## 新独立 V2 原生结果

Windows Excel16.0.17932.20076/xlsx正常面板，V2-formula-ref-fix.xlsx仅选来源/结果1/结果2/结果3，不授权表未选，原句只发送一次、不启中断。执行execution-f01ebcc5-e616-4f86-8ec3-98f726307955、任务turn-8b42b3cb54b44011a8f3c9015075ce20形成三个writeFormulas，保存公式缓存2/8/15；计划无localResultRef和计算绑定。此次原生没有证实模型先报非法引用再同轮修正，该分支仍由自动化证据支持。

打开一次双视图（新副本工作簿6），正常WebView右键刷新一次后，同一执行仍pending且放弃入口可用。点击一次放弃全部变更，三目标恢复空，原生面板显示恢复成功及标记清理；先聚焦Excel原生工作表再Ctrl+S。保存文件逐格值/类型/数字格式及基本样式与请求前原生保存基线完全一致，条件格式规则0；隔离账本review_state=discarded。四阶段正向原始审计始终3条且原始行不变，不能据此冒充恢复setter或全宿主setter计数，后两者未知。HTTP观察器的reviewState投影为空，终态依据原生UI及只读SQLite，非该HTTP字段。

放弃后新副本工作簿6窗口消失、原簿窗口位置恢复，旧失败原簿和工作簿5仍开；副本关闭功能分项通过，不声称取得原生Close次数或跨重开归档生命周期证据。完整进程退出重开、原簿/副本不同标签及退出重入、替表后的放弃拒绝尚未覆盖。

证据：`outputs/a1-native-run-20261110-v2-formula-reference/evidence/V2-native-assessment.json`包含逐阶段路径、SHA和限制；原生保存三阶段xlsx及`assess_v2.py`离线比较保留。该项为公式刷新后全次放弃/标记清理/本次副本关闭的原生分项通过，首次故障不改写，A1整体未放行、A2未开始。
