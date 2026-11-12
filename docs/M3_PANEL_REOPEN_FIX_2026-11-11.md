# M3 刷新范围、冲突分流与原消息当前状态

91982883的两项Excel原生保护结果保留：未写目标人工999未被覆盖；目标未改时只续第三步。原故障、失败账本和WPS原生窗口不动。新原生运行：`outputs/a1-native-run-20261111-m3-panel-reopen/`，不覆盖旧记录。

## 根因与修改

1. `useScopeSelection`原先仅持久化文件夹选择，当前工作簿固定授权只在内存；App首次扫描以活动表播种。新增共享`committedScopeAuthorization`保存真实选表提交的工作簿/所选表ID，正式登记后绑定执行、计划和原对话。重开读原执行并重新核实现场身份，原提交未撤回才同批更新固定范围及守卫；并发启动扫描共享核实。缺材料、撤回、换簿、同名替表或核实中撤回均阻断，不以历史表名或草稿授权。无保存记录的新对话仍跟随当前。
2. 待写目标冲突原为通用Error，恢复兜底误给来源指引。共享`PendingTargetChanged`携带结构化目标，`executionRecoveryView`按`target_modified`显示地址和剩余数，无继续入口。普通公式来源指纹不匹配携带`source_changed`与明确只读重核能力，保留原入口；计算来源原有处理路径保持。不匹配中文文案。
3. 过程摘要原先将全局恢复/审阅状态套到不相干的旧消息，续写完成后未投影新账本状态。共享按消息明确的执行ID关联持久状态；Excel复用权威读数，WPS在原消息保留已有执行字段。completed/pending显示“执行已完成，等待审阅”，不等于confirmed；中断/补记/完成历史保留，其他执行不变。

修改位置：Excel `App.tsx`、`hooks/useScopeSelection.ts`、`hooks/useImmediateScopeAuthorization.ts`、`hooks/useReviewHistoryStatus.ts`；共享`committedScopeAuthorization.ts`、`pendingTargetState.ts`、`executionRecoveryView.ts`、`formulaWriteback.ts`、`processOutcome.ts`；WPS原消息执行绑定。没有后端协议、DB或环境变量变化。范围材料只存本机浏览器，不发模型，不是恢复收据；没有扩大恢复执行权或宿主写入能力。

## 验证边界

自动化日志：`outputs/m3-panel-fix-20261111/`。正常面板测试从真实选表提交及登记开始，刷新后不重选，覆盖StrictMode启动、999停止及未修改只续第三步、再次刷新摘要。共享反例覆盖撤回/换簿/替表、来源分流、同执行与其他中断隔离。首次失败及修正日志保留，最终计数在全量完成后追加。

Excel原生必须用新候选、两本独立F/P簿，从固定四表→第二步写后回执前中断→保存刷新→原四表自动核实→原消息检查完整走通；F保留999/停止第三步，P仅续第三步、6/6、当场及再次刷新completed/pending及审阅入口。实测结果写入新运行`NATIVE_RESULT.md`，不能以旧版手动重选四表路径冒充本版通过。

替身精确setter计数、原生单元格、账本请求/审计分开。全宿主setter、多独立窗格和完整Excel进程重启未直接取证时仍标未验。WPS仅离线，不切换3987或操作窗口，Windows WPS12.1.0.29158/xlsx持久身份限制保持。A1整体另判，A2未开始。

自动化最终：共享1328 passed，Excel2023 passed/9 skipped，WPS1576 passed/8 skipped；双端构建（含类型检查）及共享类型检查通过。后端213个源码/测试文件与919冻结候选逐字相同，沿用既有2287 passed/29 skipped，不切换8765。日志及替身值/公式setter分项见`outputs/m3-panel-fix-20261111/AUTOMATION_RESULT.json`。新候选Excel原生两项仍须单独验收。

## 新候选原生结果（冻结后追加）

dd8e2c7d42f57e84f8ae7128708ac9be3129b4827e7b21c2db9e860611267f9b、1424源码与实际模块匹配。Windows Excel16.0.17932.20076/xlsx：两本新簿均在结果3活动时刷新后直接显示固定4表，没有重选或重发。F人工999保留，检查一次仅补记第二步，再按具体目标冲突停止剩余1步，无来源改回指引或续写按钮；failed/cursor2，审计2不变。P只续第三步一次，公式15、6/6，completed/pending revision11，原消息及旧核对过程摘要当场和再次刷新均等待审阅，历史中断/补记/完成保留，确认/放弃入口正常且未点击。P完成后F仍待处理，五组旧文件/账本/审计hash相同。

完整[新候选原生记录](../outputs/a1-native-run-20261111-m3-panel-reopen/NATIVE_RESULT.md)及`evidence/M3-panel-native-assessment.json`分别列明原生格值、保存内容/基本格式比较、POST次数、原始审计和截图。F核对后无新动作审计，P仅新增第三步审计；不是全宿主setter计数。最终刷新既有审阅标记清理独立记录，pending不等于用户确认。完整进程重启、双窗格与本批其他原生反例未做，WPS窗口不动；A1整体另判，A2未开始。
