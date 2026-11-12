# WPS 只读接续原生复验与取消／重开修复

更新：87422324已实机加载，原待办重开、取消／稍后处理及RO4草稿刷新后原任务重新授权完成查询均已取得正常面板子项通过。详见[实机结果](../outputs/a1-native-run-20261110-wps-readonly-reopen/NATIVE_RESULT.md)。下文“待复验”是补丁冻结前记录，具体通过范围与未实证计数以本更新为准。

## 25236 候选的实机结果

Windows WPS 12.1.0.29158、xlsx、3987 正常加载项。实际五模块与 1402 源文件匹配；8765 仍使用 4254 冻结后端及 source-authorization/state 隔离目录。原 SEL/L1/S2、旧候选和账本保持。

RO1-positive.xlsx 从只授权「汇总表」开始，原句仅发送一次。输入区等待来源授权，真实选择器保留目标并补选来源；点击确认后原生 InputBox 展示准确「综合票房」B2:B4，确定一次后原任务取得结果。右侧结果卡依次显示 17.125、-28.75、309.5；B2 未被当作表头。原对话只有一条用户需求。完成后完整刷新窗格，仍找回同一结果。

正式 turn-41046922fff0497ca2903c6917430c80，planningGoal=read_only、completed、sequence=5、revision=9；query_table 只发起一次，operation=op_644ee9cba85b281c9ff082e7210c0aa4，resultRef=res_fa79df8ad1623c7f6f76bf68150d16a9。当前隔离账本写入执行数及 host-write 审计登记数均为 0。生产 getter/setter 没有独立逐次导出，次数记为「未实证」，不能用登记数或 DEV SEL 计数代替。测试文件保存字节未变，SHA-256 为 c41a304652c96f11dbbc9ba3c65aad8e46c21fa4d72b7ea5239f15843fedf541；未保存任何工作簿编辑。

RO1 首次以为没有结果，后续滚动发现结果已存在，属于过早诊断；20261110T093837Z-RO1-first-failure.json 原样保留，由 20261110T094203Z-RO1-corrected-assessment.json 明确更正，临时推测性的时序改动已全部撤回。结果未自动滚入视野、确认后旧范围提醒仍在，以及旧清理通知重复，是另列的界面缺口，不能把 RO1 功能结果改成失败或宣称这些缺口已修。

RO2-cancel.xlsx 原句仅发送一次，在原生框点击取消。界面明确显示原查询保留、未读取来源；服务没有 RO2 planning_task，也没有写入执行登记。取消后的只读返回行为已观察，生产 getter 次数仍未独立实证。关闭选表器再点稍后处理，工具栏仍被 busy 禁用；随后刷新恢复原任务出现白屏。RO4 虽已打开，但没有发送其任务，刷新期间授权反例尚未开始；RO3 生产替表反例与双窗格竞争仍待验，不借 SEL 子项补记。

## 两个已证实的产品根因与改动

1. 原生取消使正式选表核验返回 false，useImmediateScopeAuthorization 保留 generation > applied。原查询选择器关闭或稍后处理时没有释放该草稿，导致普通输入和工具栏保持忙碌。共享 Hook 增加 abandon：只废弃本次草稿的 generation/回调并失效迟到核验，不提交授权、不重试、不查询。Excel/WPS 的原任务选表关闭、稍后处理和对话切换接入；普通即时勾选的授权与撤销语义保持。
2. 旧任务从 localStorage 水合后，useSourceAuthorizationTask 在 render 中同步判断 freshSelection 支持能力，WpsAgentPanel 的 effectiveModelId 还未初始化。实机官方调试器报 ReferenceError；把模型目录与选择初始化移到该 Hook 之前，不将能力判断改为默认通过，也不忽略旧任务。

WPS 正常根面板回归先红后绿：2 failed /289 passed /5 skipped → 291 passed /5 skipped。覆盖原生取消后普通入口恢复、来源 getter 与 setter 为零的替身计数，以及清空组件内存重开原任务不自动查询。共享 Hook 回归新增失败草稿释放和迟到核验不得落账／重试；Excel 正常面板覆盖漏选拒绝后关闭、稍后处理并保留原问题。首轮 Excel 新断言错误假定稍后处理后草稿为空，失败日志保留；改为检查可编辑入口恢复及查询零次，不清空用户草稿。

新候选需单独冻结、加载后在原 RO2 现场复验重开，再用独立簿重验取消和 RO4。当前实机仍是 25236，不能以自动化通过宣称新补丁已原生通过。WPS L1 跨重开持久身份仍为宿主限制，A1 未放行，A2 设计阶段。

原始工具／任务证据与归档：outputs/a1-native-run-20261110-wps-readonly-selection/evidence。当前修复版的检查、指纹和启动说明见新运行目录 HANDOFF。

## 补丁验证

WPS 单独按原命令 npm run test:wps 全量1558 passed /8 skipped；Excel npm run test:addin 全量1989 passed /9 skipped。双端build（含完整tsc）通过。先并行跑两端全量时WPS有4项既有5000ms超时，保留4 failed /1554 passed /8 skipped日志；未修改测试代码、超时或命令，再单独复跑WPS通过。记录为并行时超时现象，不据此证明宿主行为或确定性能根因。两项新增共享Hook回归及双端正常面板均通过。后端本次未修改，沿用既有2274 passed /29 skipped；未提交或推送Git。

日志：outputs/readonly-native-fix-wps-full-isolated.log、readonly-native-fix-wps-full.log、readonly-native-fix-excel-full.log、readonly-native-fix-build-wps.log、readonly-native-fix-build-excel.log、wps-readonly-native-regression-red.log、wps-readonly-native-regression-green.log、readonly-cancel-hook-red-retry.log、readonly-cancel-hook-green.log。定向是全量子集，不累加计数。
