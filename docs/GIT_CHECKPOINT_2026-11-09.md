# A1开发检查点提交前检查 · 2026-11-09

本次按用户明确指令整理并提交此前未提交的业务源码、测试和文档。原Git基线ce7e81c30ada4ef5a7b2b0dee8e7740f0b52d17a，分支codex/mac-installer-20261106。提交是保存开发进展，**不是A1放行，也不是发布版本**。

## 提交分组

1. 本地临时产物忽略规则：仅隐藏验收编辑脚本、临时数据/pytest目录，不删除文件。
2. A1开发检查点：双端持久恢复/来源与目标保护、原任务关联接续、只读用途与补选授权、输入区交互及WPS原生能力诊断，包含共享层/TS/Python合同、回归测试和主线记录。
3. Mac开发分发：未签名产物明确为开发包、阻止无签名公证的标签发布、可逆CSS绘制诊断及其测试/说明。

运行日志、冻结candidate/source.zip、独立验收簿、隔离账本/恢复包/归档、.tmp编辑脚本均保留本地，不纳入Git；.claude、.workbuddy-ai、本地claude-agent-sdk-python目录也不纳入。未执行git stash、reset --hard、clean、推送或服务重启。

## 本次实际检查

2026-11-09 15:14:33Z起顺序执行AGENTS.md要求的六项检查；Python使用仓库.venv，pytest临时目录使用本次outputs子目录，避免接触验收账本。原始命令、退出码、耗时和本地日志位置见outputs/git-organize-20261109/checks.json。

| 检查 | 本次结果 |
|---|---|
| npm run test:addin | 1984 passed，9 skipped（155文件通过、3跳过） |
| npm run build:addin | 通过，含类型检查 |
| npm run test:wps | **215 failed**，1299 passed，8 skipped（15文件失败、76通过、2跳过） |
| npm run build:wps | 通过，含类型检查 |
| .venv Python -m pytest server/tests -q --basetemp outputs/git-organize-20261109/pytest-151433 | **3 failed**，2271 passed，29 skipped；2条pytest缓存权限警告 |
| .venv Python -m compileall -q server/app | 通过 |
| npm run test:core | 1305 passed，91文件通过 |
| tsc --noEmit -p packages/core/tsconfig.json | 通过 |

构建产物体积警告不等于测试失败。上表没有使用旧候选全量结果替代此次执行，也没有把定向39项或原生SEL1/SEL3/SEL4通过当成WPS全量通过。

## 未解决的全量失败

WPS全量失败分布在以下15个文件。215与此前交接记录数量一致，但本次没有进行基线对照、也没有逐项归因，**不能推断它们全部既有或与本次所有开发无关**。不通过删除测试或放宽生产身份约束处理Git整理。

- `src/WpsAgentPanelFormatReview.test.tsx`
- `src/wpsClarificationIdentityNecessity.test.tsx`
- `src/wpsPlanningPauseCard.test.tsx`
- `src/wpsPlanningResumeClosure.test.tsx`
- `src/wpsBeforeComparison.test.ts`
- `src/wpsContinuousPythonChain.test.tsx`
- `src/wpsEmptyStringBaseline.test.ts`
- `src/wpsExtendedFormats.test.ts`
- `src/wpsFormatCombinationBoundary.test.ts`
- `src/wpsFormatExecutor.test.ts`
- `src/wpsFormatFlow.test.ts`
- `src/wpsLocalPlanOutbound.test.tsx`
- `src/wpsNativeComparison.test.ts`
- `src/wpsPythonResult.test.ts`
- `src/wpsSortRange.test.ts`

后端三个失败：

- test_planner.py::test_submit_plan_schema_is_compacted_but_preserves_action_fields
- test_python_event_delivery.py::test_python_completion_emits_event_with_result_handle
- test_python_event_delivery.py::test_python_event_includes_only_result_handle_not_values

事件投递两项观察到期望completed、实际unavailable；具体隔离执行器/夹具原因尚未排查。planner模式schema断言失败详情保留在test-server.log。此记录不擅自把失败归为环境或既有问题。

## 原生与候选边界

be2b95d35438e242a20eae0434bd565fa34f035060531bb53f57b685ca0228e7冻结副本和62f旧候选不修改，原生报告保留原候选归属，不因本次新Git提交而改写历史指纹。已通过的原生分项和剩余门槛以主线及A1执行记录为准：SEL1选区读取、SEL3错表、SEL4超范围有分项证据，SEL2取消计数缺口、SEL5刷新和SEL6替代表仍分别记录。正式WPS补选接续和L1持久恢复尚未放行，A2仍设计阶段。
