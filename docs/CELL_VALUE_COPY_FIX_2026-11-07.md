# 明确跨表数值复制：读取、规划与恢复修复

本轮针对用户原请求：

> 把「综合票房」的B2、B3、B4三格值分别写到「汇总表」的B2、B3、B4。保留三个独立单格writeValues动作，不修改其他格或格式。

冻结390e、旧执行及原始证据全部保留。新候选位置为 `outputs/a1-candidate-20261107-cell-copy/manifest.json`；完整源码指纹从该文件读取，不能只用HEAD标识。本页纳入新候选，避免在源文件中嵌入自身最终哈希形成循环。A1仍未放行，A2未启动。

## 已证实的缺口

1. **Excel 原生规划入口未读就问值。** 原证据 `outputs/a1-native-run-20261106-02/evidence/20261107T020255564481Z-unnecessary-source-value-clarification.json` 只有模型开始、submit_clarification、模型完成；没有query_table，没有新Office执行。来源与映射明确，不能因模型上下文没有原值就要求用户手抄，更不能推荐公式替代静态值。
2. **普通rows查询不是地址矩阵。** 双端正常注册工具最终共用的表格查询会附加工作表列；关闭表头推断仍产生3×2结果，无法直接消费为B2:B4的3×1复制。首轮实际引用编译测试复现size_mismatch，而不是用手工计划掩盖差异。
3. **缺逐格动作表达。** 原submit_result_plan没有逐格布局参数。390e WPS独立真实模型对照出现8次query_table、3次submit_result_plan，终态只保留第一个目标B2；未执行这个错误形状。不能把它描述为WPS原生也出现了Excel的同一澄清界面。
4. **原窄查询恢复证据只覆盖过滤求和。** 新地址读取必须把实际来源矩阵和既有持久证据接通，否则只修规划仍无法证明旧结果可续写。

代码位置：共享 `packages/core/src/queryRecovery.ts`；双端适配共用 `apps/excel-addin/src/queryRecoveryHost.ts`；后端 `query_recovery.py`、`result_plan.py`、`result_submission.py`；工具注册 `agent_tools.py`、`excel_agent.py`；规划 `claude_sdk_agent.py`。TS/Python合同 `contracts.ts` / `models.py`同步。

## 实现及精确范围

- query_table显式 `readSemantics=cells`，要求明确单表矩形、mode=rows、hasHeaders=false，禁止字段投影、过滤、聚合、合并、排序。读取B2:B4得到三个原值；B2为第一条，不附加工作表列，不增输出表头。完整读取限额与行数limit必须均满足。
- 来源必须在授权集合；身份不明、读取失败、截断或无历史来源证据明确停止。该分支不能静默退回普通表格查询。
- 可信结果引用关联operation/request/result指纹、固定范围、工作簿/来源表身份和实际矩阵指纹。后端重新核对矩阵形状及内容指纹，拒绝丢首行、加列、重排或变值的结果。
- submit_result_plan增加 `writeLayout=cells`，默认不写表头；一次编译整个矩阵，按行列地址顺序生成单格writeValues。沿用现有恢复动作数量上限，超限拒绝，不合并成整块。旧的range布局及其默认表头行为保留。
- 当前新分支只承诺**已授权、不同工作表间、明确矩形地址**的值复制；同表、非矩形/不连续映射、文件夹模式及不完整历史材料不在本次新增恢复范围。没有新增动作白名单或宿主任意脚本能力。
- 规划指令引导模型先本地读取并消费真实ref，禁止为了缺原始值而索取用户抄值/改写公式。澄清增加结构化decisionKind；source_values提交被拒绝并要求使用本地读取，真正目标缺失、映射歧义、业务决策保持可澄清。兼容旧澄清记录，不依赖中文字符串、特定表名或数值常量。
- 沿既有目标身份、来源现场、恢复点、执行权和后缀执行机制。确认不重写；放弃恢复整次执行；没有执行前确认按钮。没有修改旧统计口径或清理旧材料。

## 两段独立验证及正常入口

**工具下游（非规划证据）：** `excelCellCopyRecovery.test.ts` / `wpsCellCopyRecovery.test.ts` 从实际SDK宿主工具读取，经Python真实结果登记/引用/编译器，使用可区分值17.125、-28.75、309.5。断言精确三个单格动作；核对/补记零setter；丢第二步回执后只续第三步；整次每格各一次；来源/已写或待写目标被手改时停止；成功后放弃恢复-101/-202/-303。已有query恢复回归共同通过。

**自主规划（非原生宿主）：** `scripts/evaluate_cell_copy_planning.py` 调用正常 `create_plan`，使用原故障所选真实模型，未预设工具顺序。`scripts/cell_copy_live_host.ts`只替换原生API，通过产品注册工具、本地桥和白名单执行器。用户原话在Excel/WPS均自主走query_table→submit_result_plan，各三个目标setter一次；不同英文表名/英文表达亦通过。模型收到的提示和工具回执未包含三个来源值。原生API是夹具，不得当作Windows实机通过。

真实模型逐次证据在 `outputs/cell-copy-fix-20261107/*-after-*.json`、`*-normal-after-*.json`、`*-renamed-after-*.json`；WPS修复前对照在 `20261107T024301463421Z-before-wps-et-original.json`。冻结后复跑文件带 `candidateTreeSha256` 和宿主bundle哈希，优先用该组绑定最终源码。

**正常React面板恢复：** Excel `excelWriteEndToEnd.test.tsx` 新增cells / cells-source / cells-missing，发消息→桥实际读取→实际引用编译→第二步回执丢失→卸载/清空读证据内存及本机索引→JSON持久记录发现→只读核对→双击继续→整次放弃。WPS `WpsAgentPanel.test.tsx` 从正式恢复包/后台发现进入真实面板同组分支。它们不证明真实模型必选工具，故与上段自主规划证据分别记录。

| 场景（两端宿主夹具） | 中断前 | 核对/补记新增 | 续写新增 | 整次值setter |
| --- | --- | --- | --- | --- |
| 第二步已写、回执丢失 | B2一次、B3一次 | 0 | B4一次 | 每目标各1次 |
| 中断后来源值改变 | B2/B3各一次 | 0，拒绝 | 0 | 保留前两步现场 |
| 首写前来源已改变 | 0 | 不适用 | 0 | 0 |
| 已写/待写目标被手改 | B2/B3各一次 | 核对只读 | 0 | 保留人工修改 |
| 历史证据不足 | B2/B3各一次 | 不补记 | 0 | 不补造历史来源 |
| 双击继续 | B2/B3各一次 | 0 | B4一次、仅认领一次 | 每目标各1次 |
| 成功后放弃 | 已完成三次 | 不重放 | 不续写 | 另按已验证恢复点恢复三个目标 |

实际动作均为writeValues；测试检查来源和非目标内容不变，执行日志没有公式/格式动作。宿主夹具不能代替原生样式/条件格式/图表检查，原生验收仍需按保存文件与现场核对。

## 运行记录与原生待验

定向日志、完整回归、类型与构建结果统一保留在 `outputs/cell-copy-fix-20261107/`。服务端首次定向因系统pytest临时目录权限导致206项setup错误，保留 `server-targeted-environment.log`；换全新仓库隔离basetemp后206通过，不修改生产判据或放宽类型。新测试可空快照类型已按真实返回值修正后双端构建通过。

| 检查 | 本轮结果 |
| --- | --- |
| Excel：复制/查询执行器＋正常App面板 | 133 passed |
| WPS：复制/查询执行器＋正常恢复面板 | 285 passed、5 skipped |
| 共享查询判据 / 完整共享tsc | 3 passed / 退出0 |
| 服务端：查询收据、结果编译、SDK规划、桥与协议 | 206 passed |
| Excel完整串行回归 | 150文件通过、3跳过；1933 passed、9 skipped |
| WPS完整串行回归 | 17文件失败、64通过、2跳过；1171 passed、238 failed、8 skipped |
| 两端构建（含各自完整tsc） / 后端compileall | 均退出0 |

WPS全量失败不能隐藏：17个失败文件与390e冻结副本逐字相同，主要缺已开放目标SId和worksheet-checkpoints/list的明确替身，另有旧诊断断言。`wps-full-failure-source-comparison.json`记录对比。旧候选代表文件复跑日志另存 `wps-390e-baseline-sample-corrected.log`，旧候选该3文件同样103失败、6通过（现工作区这3文件也是103失败），用于区分历史基线与本轮复制路径；不得把文件相同单独当作所有失败的根因证明。本轮不扩大范围去批量放宽身份/网络闸门或改写238个断言。这些全量基线问题仍是提交/发布检查阻断，定向285通过不能代替全量通过。

原生控制本轮重新按computer-use技能初始化，两次均在JS执行前失败：最终诊断 `windows sandbox failed: helper_unknown_error: setup refresh had errors`，见 `native-control.json`。没有原生UI动作、没有把旧8765切成新候选、没有改用户簿或原账本。因此**本次代码与夹具/真实模型证据通过，不等于新候选原生恢复通过**。

新原生运行包为 `outputs/a1-native-run-20261107-cell-copy/`，使用新state / sdk-state、新测试簿及新执行；复用只读采证器。旧390e及原执行不动。需用户在原前台终端Ctrl+C后切换；脚本遇占用端口停止、不结束进程。切换后先验证源码、真实OpenAPI、进程归属、两前端模块，再开始任务并关联HTTP/隔离SQLite同ID。

最短原生顺序：只选综合票房/汇总表→启用第二步中断→发送上述原话→停在第二步已写/完成回执前→保存并核验B2/B3/B4=17.125/-28.75/-303→完整退出独立测试实例→重开→只检查（零新增写入）→单独继续第三格→整次放弃恢复三格。另用新的独立任务修改来源后重开，必须停止。两端各自记录宿主版本、持久目标ID、游标、原始审计与保存文件；未执行保持待验，禁止把旧hostWriteCalls=3当三个setter。

按原A1门槛，身份替换、真实双窗格竞争、刷新审阅与异表副本清理、WPS公式B等尚不能由本轮替身证据替代。A1当前无新增原生放行范围。
