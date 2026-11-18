# WPS 双视图滚动误退修复

**当前用户确认（2026-11-16）：缩放和滚动正常。** 按用户实机反馈更新验收状态，不再继续修改这两项；此前尺寸变化后的重绘观察、日志和自动化边界保留为历史，不再列为当前阻断。此更新没有操作宿主或重跑测试，用户证据见 `outputs/wps-scroll-fix-20261116/evidence/user-confirmation.json`。

## 问题与证据

用户截图中向下滚动后双视图被收起，面板显示“原生对比条连接已中断”，按钮却仍为“退出双视图”。旧候选日志在 2026-11-16 02:35:10.441Z、02:35:24.728Z 均明确记录 `readComparison rejected=SESSION_COMPARISON_TARGET_NOT_VISIBLE`，随后 hideComparison。该轮问题由修改格 C1 离开视野触发，不能据此认定 WebSocket 实际断连。

旧 `BoundLiteralSession.read_comparison()` 每次轮询都调用要求目标格可见的视野核验，把进入时的初始定位条件误用于持续浏览。共享原生条恢复会显示面板、关闭原生条，但 WPS 适配层没有同步调用原审阅退出路径，留下 comparing 状态。原始截图与日志摘录位于 `outputs/wps-scroll-fix-20261116/evidence/reported-scroll-failure.png`、`original-failure.log`。

## 改动

`server/app/wps_native_session.py`：进入时仍要求修改格在视野内；持续 readComparison 只放开“目标格必须可见”这一条件，仍验证原授权对象、真实执行前副本、唯一保留窗口、当前表/可见区域归属及写后内容。窗口当前表新增与所持原表/副本表的严格对象比对；未按名称或索引重绑。新行为只适用于显示轮询，不改写入或恢复权限。

`apps/wps-addin/src/compactReviewPane.ts`：发生真正的条失效或校验错误时沿现有 exit 回到同一审阅，成功停放副本后更新 comparing；错误信息保留实际安全错误，不统一冒称连接中断。身份/连接失效导致无法核实关闭时仍显示明确停止，不伪造退出成功。Excel 与共享 hook 未修改，协议未变化。

## 实机结论与限制

独立新 ET / 新簿正常面板仅请求一次「在 C1 填入 1」，prepare=1、commit=1、writes=1、restores=0。两侧实际 ScrollRow 从 1→7→13，再从右窗向上同步至 7→1；C1 在视野外仍持续 ready，条/按钮保留，不显示聊天侧栏。再次滚到第 7 行，从左窗单击退出成功；同任务/同副本重入定位回 C1 后，从右窗单击也返回原待审阅。同副本隐藏保留，没有确认、放弃、补保存或重发旧任务。

10 项后端定向用例通过（含初始定位、滚离目标、换表/换窗/替表/断连保护）；新增正常面板失效收口/同副本重入用例通过，其他 299 项跳过；WPS 构建通过。此轮没有实机注入替表/断连，没有重复旧保护用例或 Excel 实机。新服务 8772 保留旧 8769/8770/8771 会话；沿用普通 ID 与已允许的 3988/instance-v2 地址，不新增诊断加载项或修改信任/白名单/Excel 注册键。核对的保护摘要不变。

当时的历史显示观察：验收中发生窗口尺寸变化，其后重入时左窗曾出现内容重绘不完整。固定合成标签和值只读核对均完整，两窗 DisplayGridlines 都为 true，不能把此现象说成内容被删除。`09-right-active-reentered.png`、`unexpected-size-change.json`、`final-fixture-content-check.json` 保留当时现象与核对；用户后续确认缩放、滚动正常，当前不再以此观察阻断。折叠功能区仍未验。

最终详细时间线、候选、截图与日志见 [验收报告](../outputs/wps-scroll-fix-20261116/RESULT.md)。FF10、旧 E4、截图中的原 WPS 场景及其他旧窗口未操作；本轮新任务也保留待审阅。
