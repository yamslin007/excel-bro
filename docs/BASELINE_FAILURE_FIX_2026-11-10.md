# 测试基线修复 · 2026-11-10

## 第二批：WPS 205项失败清零与SEL5/SEL6开发采证

最终按原命令 `npm run test:wps`：**1533 passed、8 skipped、0 failed**，95个文件中93通过、2跳过；原基线205 failed/1309 passed/8 skipped。新增19项（选区生命周期18项、缺身份新包装对象读取前阻断1项），没有删例或增加跳过。WPS构建含完整类型检查通过；Excel授权/原任务输入区70项通过。本批无后端改动，沿用前批2274 passed/29 skipped。

### 每个根因与文件

| 文件 | 原失败 | 现失败 / 通过 | 首个差异与处理 |
|---|---:|---:|---|
| `wpsNativeComparison.test.ts` | 46 | 0 / 46 | 正向原表/副本缺少独立SId |
| `wpsPlanningResumeClosure.test.tsx` | 47 | 0 / 49 | 缺恢复点列表网络替身 |
| `wpsPlanningPauseCard.test.tsx` | 30 | 0 / 30 | 缺恢复点列表网络替身 |
| `wpsBeforeComparison.test.ts` | 11 | 0 / 12 | 正向宿主缺SId |
| `wpsClarificationIdentityNecessity.test.tsx` | 6 | 0 / 6 | 5项网络替身遗漏；1项旧普通输入框断言 |
| `wpsContinuousPythonChain.test.tsx` | 1 | 0 / 1 | 正向目标宿主缺SId |
| `wpsEmptyStringBaseline.test.ts` | 4 | 0 / 4 | 正向宿主缺SId |
| `wpsExtendedFormats.test.ts` | 6 | 0 / 8 | 正向宿主缺SId |
| `wpsFormatCombinationBoundary.test.ts` | 12 | 0 / 12 | 正向宿主缺SId |
| `wpsFormatFlow.test.ts` | 9 | 0 / 10 | 正向宿主缺SId |
| `wpsLocalPlanOutbound.test.tsx` | 8 | 0 / 17 | 7项正向宿主缺SId；1项不稳定包装在读取后才要求范围同意 |
| `wpsPythonResult.test.ts` | 15 | 0 / 16 | 正向宿主缺SId |
| `wpsSortRange.test.ts` | 6 | 0 / 14 | 正向宿主缺SId |
| `WpsAgentPanelFormatReview.test.tsx` | 4 | 0 / 4 | 正向宿主缺SId |

- 先保存三重点文件红色日志 `priority-red.log`，再次用JSON确认123 failed/2 passed。代表差异：native在prepareWpsPlan的目标SId闸停止；pause/resume完成自己的断言后被未替身的worksheet-checkpoints/list请求判红。网络闸实际拦下出口，没有访问用户账本。补默认合成账本的空结构恢复点列表，而不是关闭网络检查。正向宿主只补原表/副本各自的模拟SId；没有给真实WPS造标识。三重点文件修复后125 passed。
- 其他文件红色见 `remaining-file-red-witnesses.json` 与原全量；其余11文件身份修正后仅余2项。旧输入框用例现在检查原任务接管composer、消息流无重复操作、data-task-id与历史绑定、取消后无第二次规划并恢复普通输入。
- local mapping的正常面板证据在 `outbound-first-difference.json`：有SId但工作表包装不稳定时，初始分析允许文档级证据，后续业务表单却要求显式同意，授权框与业务问卷并存。最终在读取字段/数据之前对不稳定工作表包装调用既有显式范围确认；工作簿单独换包装、稳定工作表对象的既有路径仍直接分析。确认沿原任务继续一次；业务补全后本地重读、一次执行与回读。持久身份/同名替表/写后人工编辑保护均保留。
- 曾尝试用相同稳定字段放行业务澄清，两个碰撞负例判红，已撤回，未纳入最终代码。完整保留 `mapping-guard2.json`。最终未修改wpsObjectIdentity、wpsTargetWorksheetIdentity或持久来源/目标适配器。
- 全量额外暴露“解析选表函数精确一次”的实现断言。元数据安全检查可以多次解析；现改为断言实际规划一次且使用发送时的[2]，而不是旧props[1]。没有把元数据解析计作查询/写入次数；查询次数断言未降低。出站规划路径统计也收窄为精确/api/turn及/api/turn/stream，排除轮次查询子路由。

### 完整验证与新出现的失败

最终日志 `outputs/baseline-fix-20261110/wps-final3.log`、`wps-build-final3.log`，命令/退出码见 `wps-final3-results.json`；逐文件/根因及中间计数见 `wps-root-causes-final.json`。探针43项见selection-final.json，Excel70项见excel-authorization-parity.json。首轮全量1 failed/1513 passed/8 skipped保留；后续全量3 failed/1530 passed/8 skipped（刷新授权回归、2项5000ms超时），再跑1 failed/1532 passed/8 skipped（解析次数断言），最终0 failed/1533 passed/8 skipped。两个超时定向重跑及后续两次全量均通过，未加超时、未跳过；它们曾经超时的事实保留，不能用定向数冒充首次全绿。最终仍未定位的失败：无。

### 能力结论分开记账

1. **WPS自动化基线：通过**。合成能力齐全的宿主不是Windows真实SId证据。
2. **当前会话只读接续：仍未原生通过**。旧SEL1/2/3/4仅证明原生选区子项；新DEV v4补齐开始、读取前停点、失效、getter尝试/成功和终态，18项新增夹具覆盖，不是生产补选授权路径已经交付。SEL5/SEL6新实机待验；操作方案见[采证交接](WPS_SELECTION_LIFECYCLE_2026-11-10.md)。
3. **跨重开持久恢复：宿主限制**。Windows WPS 12.1.0.29158/xlsx仍未提供可信SId/CodeName，L1不能放行。原L1、R2、ID-7与旧SEL候选/JSON不动。A1仍未放行，A2仍设计。

本批未启动/停止服务、未修改插件登记、用户工作簿或日常账本，未提交/推送。3987只读模块请求未能连接，没有新加载版本证据；不宣称新候选已进入实机。冻结指纹以outputs/a1-candidate-20261110-wps-baseline-selection/manifest.json为准。

本批接续Git检查点ebbd0f2f；工作区开始只有三个既有本地未跟踪目录，未改动它们。不操作真实工作簿、隔离验收账本或运行中的服务，不提交/推送Git。旧be2b95d3与62f候选及SEL原生报告不变。

## 修复与根因

- `server/app/excel_agent.py`：submit_plan模型工具schema原先内联了calculatedResultEvidence和targetWorksheetEvidence，使序列化体积31693超过26000门槛。仅在模型schema投影中移除本地可信链生成的证据，降至25629；动作结构、enum、长度约束保留，未抬阈值。AnalysisPlan真实模型及TS/Python业务合同不变。新增断言禁止这两个证据字段出现在模型工具schema。
- `server/tests/test_python_event_delivery.py`：成功事件测试只伪装runner健康状态，却没有执行器替身，会进入实际隔离运行路径。改为明确的合成隔离runner，真实数据登记/协调器/结果登记/SSE事件投影仍保留；隐私用例确认本地结果确实含ANALYZED_123，事件仍不泄漏它。未改生产runner、未开放宿主裸执行。
- `server/tests/test_docker_worker.py`：全量中额外暴露子进程UTF-8输出被默认GBK解码的问题。测试显式指定child PYTHONIOENCODING和父进程encoding为UTF-8，仍验证宿主worker拒绝执行、代码标记不出现。生产worker不变。
- `apps/wps-addin/src/wpsFormatExecutor.test.ts`：格式正向宿主夹具没有SId，被已有目标身份闸门挡住。只为该能力齐全的合成夹具补固定SId，未给真实WPS制造标识。目标身份证据缺失/替表等负例仍通过。

## 实际验证

| 检查 | 结果 |
|---|---|
| 后端最终全量 | 2274 passed，29 skipped，0 failed |
| WPS本次全量 | 205 failed，1309 passed，8 skipped（14文件失败） |
| WPS上次全量 | 215 failed，1299 passed，8 skipped |
| 格式及目标身份定向 | 23 passed；旧格式夹具单文件10 failed/4 passed，修正后14 passed |
| 后端相关定向 | 58 passed；后续编码/schema/事件28 passed有重叠，不相加 |
| WPS完整类型检查 / Python compileall | 通过 / 通过 |

第一次后端全量已不再出现原3项失败，但多出worker测试编码失败（2273 passed/1 failed/29 skipped）；该现场保留，修正编码后再跑全量2274通过。没有删除或跳过失败用例。原始红/绿日志与命令在outputs/baseline-fix-20261110。没有新原生验收，不把合成SId夹具通过用于解除WPS12.1.0.29158真实缺身份限制。

## WPS剩余工作

已通过单变量夹具修改和全量差额确认10项根因。剩余205项不能全归为一个问题；已观察其他格式/比对夹具因缺SId停止，以及澄清身份用例仍在旧普通输入框位置断言草稿。下一批应逐组修正正向夹具和按当前真实交互检查断言，同时保留缺身份、替表、授权撤回和人工编辑保护反例，不修改生产闸门凑绿。其余失败需独立定位。

剩余失败文件：
- `src/WpsAgentPanelFormatReview.test.tsx`
- `src/wpsBeforeComparison.test.ts`
- `src/wpsClarificationIdentityNecessity.test.tsx`
- `src/wpsContinuousPythonChain.test.tsx`
- `src/wpsEmptyStringBaseline.test.ts`
- `src/wpsExtendedFormats.test.ts`
- `src/wpsFormatCombinationBoundary.test.ts`
- `src/wpsFormatFlow.test.ts`
- `src/wpsLocalPlanOutbound.test.tsx`
- `src/wpsNativeComparison.test.ts`
- `src/wpsPlanningPauseCard.test.tsx`
- `src/wpsPlanningResumeClosure.test.tsx`
- `src/wpsPythonResult.test.ts`
- `src/wpsSortRange.test.ts`

A1未放行，A2仍设计。生产模型schema改动尚未切入当前运行服务；下一轮实机前须冻结/核验对应候选，不把旧原生证据重新归到新版本。
