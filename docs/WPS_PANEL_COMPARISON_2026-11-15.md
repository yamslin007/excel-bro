# WPS 普通面板退出双视图（2026-11-15）

## 结论

**用户视觉复核更正**：当前侧栏方案不符合 Excel/原草图规范：前后顺序相反、缺两侧顶部标签、右侧空白面板占宽、按钮未在右侧视图窄条。布局状态为 **未通过**；下文三项只指现有侧栏路线的退出功能，不能称整体布局完成。差距与验收标准见 [复核记录](../outputs/wps-layout-gap-20261115/RESULT.md)。

Windows WPS 12.1.0.29158，一本新簿 `WPS-PANEL-EXIT-20261115.xlsx`，正常 Excel Bro 面板实机：首屏可见、左窗激活后一次点击退出、同一副本重入后右窗激活一次点击退出，三项通过。退出回到同一条待审阅任务；副本隐藏保留，原表 C1=1，副本 C1 为空。请求一次，业务 setter 一次，未确认、未放弃、未保存执行结果。

普通面板路线不再依赖 `ExcelBro.ReviewStrip.Connect` COM 加载项。不探测、连接或安装该组件；此前的组件登记问题仍未解决，不能把本结果解释为组件发现通过。当前无 SId 的受限写入与对比仍依赖已有的本机原生 STA 会话桥（使用宿主 COM 对象），不是完全无原生依赖。

Excel 沿用原有三项实机结论，不重测。本轮不操作 FF10、旧 E4、旧 WPS；未改注册表、信任或白名单，未复制凭据，未新增加载项标识。仅将现有 `excel-bro-wps` 地址从 3889 指向新候选 3890，前后 publish.xml 已备份。

## 调用链与修改

| 步骤 | 代码位置 | 本轮行为与依赖 |
|---|---|---|
| 授权 | `apps/wps-addin/src/wpsNativeSession.ts:62` | 取消授权后的自动 componentInfo；保留连接持有的原簿、原表与目标范围身份 |
| 正常任务审阅接线 | `apps/wps-addin/src/WpsAgentPanel.tsx:8128` | 原生会话用 showNativeComparison，避免误入要求稳定 SId 的旧副本路线 |
| 进入对比 | `apps/wps-addin/src/wpsNativeSession.ts:134`、`server/app/wps_native_session.py:235` | readPanelComparison 先登记真实执行前副本所有权；showPanelComparison 再排列、选中保留范围，核验两侧 VisibleRange 和同步开关 |
| 复用副本 | `apps/wps-addin/src/WpsAgentPanel.tsx:8163` | 核对目标后通过同一连接重新显示保留副本，不再执行计划 |
| 面板 UI | `apps/wps-addin/src/useWpsPanelComparison.ts:1`、`WpsAgentPanel.tsx:10099`、`styles.css:18` | 核实普通任务窗格归属和可见性；保持组件挂载，对比时 CSS 收起聊天，只显示固定在面板右上角的退出按钮 |
| 返回审阅 | `packages/core/src/resultReview.ts:399`、`server/app/wps_native_session.py:261` | exitComparison 保持审阅 key/phase；hidePanelComparison 停止并排、隐藏保留副本、激活原窗，不确认、不恢复、不关闭副本 |

旧 `compactReviewPane.ts`、旧 showComparison/componentInfo 路线仍依赖原生窄条组件；本轮普通面板不再调用它们。TypeScript 合同和 Python 模型同步增加三个固定命令 readPanelComparison/showPanelComparison/hidePanelComparison；命令不接受路径、窗口句柄或任意脚本。

原生桥每次核验连接、原簿、原表、原区域及副本/窗口归属，核验后只操作持有对象。前端按 copyName 取得的包装仅用于 UI 角色，不能授权写入或恢复。写前真实副本与快照、白名单 AnalysisPlan、唯一写入、回读及冲突恢复守卫保留。原生引用不进入持久恢复材料，刷新、断连或关闭重开后不能复用旧授权；原 SId 持久保护没有放宽。

## 实机时间线（UTC）

证据目录：`outputs/wps-panel-comparison-20261115/evidence/`。

- 06:06:20：新 ET PID 23740、新独立簿，Saved=true、C1 为空；完整文件名和 UI 根窗口 1378674 / wps PID 8588 唯一匹配。
- 06:08:02：普通面板唯一请求「在 C1 填入 1」已授权。
- 06:08:09：prepare writes=0 → commit state=verified writes=1 restores=0。
- 06:08:24：showPanelComparison ready，首屏两侧 C1 和唯一退出按钮同时可见；WPS 默认把原簿放左、副本放右。
- 06:08:56：只读确认左侧原簿激活，原 C1=1、副本为空、同步开关=true。
- 06:09:03：按钮单击一次，hidePanelComparison suspended；画面返回原待审阅。
- 06:09:11：同一会话/副本重入 ready，无新 prepare、commit 或复制。
- 06:09:28：只读确认右侧副本激活，两个 C1 值不变。
- 06:09:34：按钮单击一次，hidePanelComparison suspended；回到原待审阅。
- 06:09:50：原簿活动且可见，副本仍在同一 ET 内、窗口隐藏；C1=1/空，同步=false。保留现场，未确认或放弃。

左右子窗属于同一 WPS 根窗口。两次退出输入都只针对该根窗口发送一次 click，没有先激活另一个顶层窗口；点击前活动工作簿由原生只读记录分别证实。未发生“首次只激活浮窗”。

## 验证范围

新增后端定向用例 6 个通过：真实写前副本/重入保留，替表、替窗、断连、目标不可见停止和 DTO 边界。新增正常面板用例 1 个通过（其余 298 个跳过），覆盖正常请求到两次退出、不调用窄条组件、不重放计划。WPS 构建通过。没有重跑旧测试集或 Excel 实机；本轮不宣称全量回归、跨重开恢复、原生顶部标签条或窄条组件安装通过。

## 证据索引

- 候选：`outputs/wps-panel-comparison-20261115/manifest.json`，tree SHA256 `9901f6d09c55fdf766b10f66f662087feb55ec5f96cee000b00e01307c2e8d1b`。
- 实际加载：`evidence/frontend-loads.ndjson`、`service-start.json`、`backend.log`、`resume-window-binding.json`。
- 首屏：`evidence/comparison-first-screen.png`。
- 左侧：`evidence/left-before-click.json`、`left-exit-single-click.json`、`left-exit-original-pending.png`。
- 右侧：`evidence/reentry-retained-copy.json`、`right-before-click.json`、`right-active-before-exit.png`、`right-exit-single-click.json`、`right-exit-original-pending.png`。
- 最终保留：`evidence/final-pending-retained.json`；写入次数见 `backend.log`（read_state.py 的 cellWrites=0 仅指只读取证脚本自身）。
- 新增验证：`evidence/new-panel-native-tests-04.log`、`new-panel-frontend-test-03.log`、`wps-build.log`。

本轮首个业务阻断点：无。组件安装/发现问题仍按历史专项单列，当前面板路线没有该依赖。

后续独立新簿补验已完成正常面板放弃恢复，以及真实 ET 会话协议替表、断连、同路径关簿重开的零写入保护；没有重跑本页三项。见 [后续范围与证据](WPS_SESSION_GUARDS_2026-11-15.md)。
