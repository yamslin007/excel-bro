# A1 恢复、审阅与双视图提交记录（2026-11-12）

本次提交汇总上一个 Git 检查点之后的相关代码、回归测试、独立夹具和文档。它是开发检查点，不是 A1 整体放行或 A2 实施。

## 改动范围

- WPS 自动化基线夹具身份与正常面板入口对齐；保留缺身份、同名替表、授权撤回等反例。
- 当前会话只读选区接续、取消与重开处理、只读审计和 SEL 生命周期探针。WPS 跨重开持久身份限制保持。
- 独立 retained 审阅终态、目标冲突聚合与处理、共享过程摘要及双端面板接入。
- M3 未写目标原始证据、核对及续写前保护；Excel 固定四表恢复与当前摘要同步。
- Excel 双视图异表退出、普通/最大化窗口恢复、同副本重入，以及执行前内容类型和上下文视野。
- 当前会话审阅与持久执行身份分离，避免已恢复后请求不存在的账本记录而留下重试待办。

具体根因与边界见各专项文档和主线计划。本次不纳入本机工具目录及独立 SDK 副本，不更改正在运行的服务、WPS 原生窗口或旧故障材料。

## 最近人工原生证据

用户手动操作 Windows Excel 的正常加载项面板；未使用 computer use。

- 前端候选：`5cd0f8e5f8e5655565ad082c3d1b360122e1fa3d054bfb0e42c9a9a8ee00ee7e`。
- 后端候选：`53b9e4e0697a6d288eebb9ea7cd984baf67262363b87856b7c9295e68e5d2866`。
- 提交准备时对冻结清单核对，现有源码差异仅为后续验收文档；没有将运行代码替换为新实验版本。
- SR1 放弃及 SR2 确认后，原生正常面板待审阅和重试提醒消失，保存内容符合各自决定。
- DV1 上下文 M40：两窗自动 K37/100%，原值空、执行后15，退出、同副本重入和放弃收尾获原生观察；原簿最终恢复真空白。
- DV2 最大化三表：三独立公式得到2/8/15并回读6/6，面板结果1→结果3切换显示标题及正确前后值，两侧 A1/100%。左结果1/右结果3异表退出后原簿恢复最大化，重入用户观察复用原副本，整次放弃后副本自动关闭，提醒消失。
- DV2 原生保存按钮落盘后，五表范围并集26格的值、公式、类型、数字格式、字体、填充、边框、对齐及保护字段与独立执行前输入差异0。三个 B2 均为真空白，标题保留。
- DV2 最终文件 SHA-256：`2c0e40e1de3a478a9e313ba3921d85ccffc579ceaf652560fe56ffa62cef8c43`。
- DV2 执行 `execution-b02dee9c-dfb8-4cf6-bf13-51a8406f1455` 的持久审阅为 `discarded`，API 与隔离账本一致；原动作报告仍为70/71/72三条。审计报告不等于独立全宿主 setter 测量，原生 setter/HTTP 次数仍为未知。

完整逐次记录、用户截图、保存文件及哈希在本机：

- `outputs/a1-native-run-20261112-session-review-settlement/NATIVE_RESULT.md`
- `outputs/a1-native-run-20261112-v4-context-retest/NATIVE_RESULT.md`
- `outputs/a1-native-run-20261112-v4-context-retest/evidence/DV2-toolbar-save-final-observation.json`
- `outputs/a1-native-run-20261112-v4-context-retest/evidence/20261112T070254663207Z-collect.json`

`outputs/` 沿用仓库忽略规则，本提交不批量纳入运行状态、账本、日志或截图；本机证据保持原位。

## 未关闭项

- DV1 实际归档副本仍有列宽、无填充变显式白色、少量边框和第1行高字段差异；完整格式及尺寸保真未通过，尚待定位修复。生命周期或显示值通过不能替代这项验收。
- 历次 Excel 全量超时/目录选表时序失败保留原证据；一次新的全量通过不能证明时序根因已经修复。
- WPS 独立双窗格竞争未形成原生前提，仍未实测；Windows WPS 12.1.0.29158 的持久身份限制单列。
- A1 整体放行另行判断，A2 未开始。

## 本次提交前检查

本轮日志保存在 `outputs/git-checkpoint-20261112/`。沙箱首次运行出现 esbuild `spawn EPERM` 和 pytest 临时目录权限错误，未当作产品失败或通过；保留日志后在沙箱外运行仓库规定的检查，不修改全局 ACL、用例超时或跳过条件。

| 检查 | 本次结果 | 日志 |
| --- | --- | --- |
| `npm run test:addin` | 2045 passed / 9 skipped | `excel-tests-native.log` |
| `npm run build:addin` | 通过，含类型检查 | `excel-build-native.log` |
| `npm run test:wps` | 1578 passed / 8 skipped | `wps-tests-native.log` |
| `npm run build:wps` | 通过，含类型检查 | `wps-build-native.log` |
| `python -m pytest server/tests -q` | 2335 passed / 29 skipped / 1 cache warning | `backend-tests-native.log` |
| `python -m compileall -q server/app` | 通过 | `backend-compile-native.log` |

pytest 使用本轮独立 `--basetemp`；唯一警告是既有 `.pytest_cache` 写权限，不影响用例结果。没有修改全局 ACL。原沙箱后端运行在持续初始化权限错误后停止，未当作完整测试结果；以上为随后完整复跑结果。

本次 Excel 默认并发完整通过，未改用例、调高超时或增加跳过。历史失败仍保留，时序问题根因没有因此被标为已修复。源码清单核对见本机 `outputs/git-checkpoint-20261112/source-verification.json`。
