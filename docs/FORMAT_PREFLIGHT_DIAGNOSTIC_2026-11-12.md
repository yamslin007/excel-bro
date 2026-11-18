# 发送前保存状态诊断（2026-11-12）

## 当前问题记录（15:46 UTC 更新）

FF7 已从原 b7def63f 窗格发送原文 **一次**，没有刷新、重存原簿或格式重试。本次同页发送与捕获的 isDirty 观测均 false，首个 source-format=200；M40=15、回读 2/2 后进入待审阅。首次双视图 **失败**：原簿 E8、副本 K37；select-sheet=409 / `LAYOUT_COMPARISON_AMBIGUOUS` / `viewport-topology`，requestId `278afdeb-8202-4e51-a79b-60c4f2d1382a`。已正常确认并通过原生 SaveCopyAs 归档真实副本，未重跑业务或放弃；原簿执行后未再次保存。

独立读取真实副本对照首写前文件：588 格已覆盖值、空白、有效填充、四边及数字格式等差异 0；42 行高度一致，第 1 行为 **17.65 pt 且 customHeight=false**，K:N=23/12/12/20。原表 defaultColWidth 省略而副本为9，默认列实际显示宽度尚缺独立度量；本夹具没有显式实心白色正例。因此副本格式完整门槛仍 **未验**。原始 XML 表达差异另存，没有以结构差异直接充作视觉失败，也没有忽略未核实项。

三项状态：**保存状态与格式捕获通过（仅 FF7）；首次双视图定位失败；副本落盘格式部分字段通过、完整门槛未验**。成功格式请求未暴露 requestId，记未知，不拿布局 requestId 替代。FF6 保存后为何在发送时已脏仍未知。详见 [FF7 最新原生记录](../outputs/a1-native-run-20261112-format-preflight/NATIVE_RESULT.md) 的单次验收章节；以下保留前一停点与诊断准备历史，不再重复发送 FF7。

状态：**尚未完成根因修复与原生复验**。需分别处理保存状态拒绝和双视图定位失败，不能把两类 409 合并归因。

| 问题 | 已证实行为 | 尚缺证据 / 验收条件 |
| --- | --- | --- |
| 首写前格式材料取得失败 | FF6 在 `saved-state-before` 返回 `FORMAT_SOURCE_NOT_SAVED`；从发送入口开始的 8 个 Office.js isDirty 观测均为 true。缺少格式证据时拒绝生成可能失真的副本。 | 保存后至发送入口之间何时、为何变脏仍未知。须关联同一任务的发送前 checkpoint、发送入口、捕获与原生格式请求。不能用执行后保存或接口后来返回 200 补造首写前证据。 |
| 远处修改格的双视图自动定位失败 | FF1、FF5 截图分别出现副本 K37、原簿 D4/E4，原簿 M40 未显示；副本打开不等于两窗已对齐。FF5 另有窗口核实/调整失败提示。 | 实际失败阶段与最后生效的视野调整顺序仍待定位；自动视野须让两侧同名表、修改格及邻近上下文可见，不能用用户手调后的画面判通过。 |
| 格式保真原生收口未完成 | 旧原生副本存在无填充变白及首行 17.65→17.75 pt 等差异；已有代码修复和离线对照。 | 新修复版真实副本落盘后仍须独立核对填充、边框、宽高及首行 auto/custom 状态，不能用公式回读通过替代。 |

**新取得的 FF7 停点：**代理在用户重新授权 computer use 后，从新 `b7def63f` 黄色独立入口打开 FF7，只提交「上下文」授权，点击 Excel 顶部保存，再复制一次诊断。`2026-11-12T15:23:21.865Z` 的 `manual-copy-checkpoint` 为 `isDirty=false`，`request=null`；新 page `c4b32863-c5f5-4fb8-96ff-e8925f6338a4`、run `7c9b72f5-fc94-4857-91a1-cede8edecf4e`。落盘基线 M40 为真空白，未发送业务任务。这只证明发送前这个停点，不能据此认定原生 Saved 或 409 根因已修复。

原始报告、保存基线、指纹及核对明细见 [FF7 实机记录](../outputs/a1-native-run-20261112-format-preflight/NATIVE_RESULT.md)，原始报告为 `evidence/FF7-computer-use-pre-send-checkpoint.json`，基线为 `evidence/FF7-native-saved-before.xlsx`。下一步从该干净停点安排一次关联采证，保留第一次失败；当前不重跑旧任务、不清账本、不放宽保存与身份保护。WPS 不操作，A1 未整体放行，A2 不开始。

## 已取得的证据与空档

FF6 的请求 `6ca549e3-e6c0-4cbf-9886-3f0234e4d10f` 在 `saved-state-before` 返回 `FORMAT_SOURCE_NOT_SAVED`。用户报告执行后 M40 为 15、回读 2/2、待审阅；尚未再次保存或打开双视图。8 个 Office.js 观测点均为 isDirty=true，最早已在 send-entry-before-analysis。因此不能归因为捕获批次首次使文件变脏，也不能把用户保存过、磁盘基线存在当成发送时仍未变化的证据。具体原因仍未知。

原始阶段报告、日志和截图见 `outputs/a1-native-run-20261112-layout-diagnostic/evidence/FF6-user-phase-report.json`、`FF6-first-execution-log-segment.log` 和 `FF6-user-executed-awaiting-review.png`。用户 JSON 按会话内容转录归档，不声称剪贴板原始字节。

## 本轮诊断变更

`excelFormatPhaseTrace.ts` 在原 opt-in 开关下提供一次显式发送前采样。独立诊断页复用「复制保存状态诊断」按钮：单独 Excel.run 只 load isDirty、sync、读取属性，不保存、不启动任务、不排队业务命令、不轮询。普通构建不开启时没有新增宿主读取，也不安装诊断入口。没有新增产品按钮或业务协议。

复制报告包含 checkpoint 和同页同工作簿的 request；没有请求时为 null。开始发送时把此前同工作簿 checkpoint 克隆为 preflight，保留先后观察，不用后来状态改写历史。切簿不输出前簿请求；刷新不从 localStorage 重新激活旧请求。读取失败、身份切换或不支持均为 unknown。并发复制合并一次读取，记录最多 120 条；报告不输出路径、原始单元格或异常正文。

isDirty 只是指定停点的 Office.js 观测，不等于原生 Saved、所有 getter/setter 计数或因果证明。既有 Saved、唯一窗口、授权和身份保护均保持。

## 自动化与下一停点

Excel 定向 26 项、全量 2084 通过 / 9 跳过；WPS 副本回归 46 项通过，双端类型检查与构建通过。日志在 `outputs/format-preflight-20261112/`。首次受限环境 esbuild EPERM 日志保留，成功复跑另存，不抹去失败。后端代码未变，沿用已核验 3db859ab 后端及其回归证据，无需重启。

下一轮仅新独立 FF7：在新黄色入口打开，固定只选「上下文」，保存；不发送任务，点一次已有复制按钮，粘贴完整报告。若最新 checkpoint 为 true 或 unknown，停下定位；false 也仅证明该停点，取得报告后再安排下一操作。不得在旧 FF6 保存或重试来补造首写前基线。

新候选、加载脚本和原定人工步骤位于 `outputs/a1-native-run-20261112-format-preflight/`；本段原定的发送前操作已由代理在用户重新授权后完成，结果见上方更新。FF2–FF6、WPS 和旧故障证据不动。不宣称原生故障已修复，不整体放行 A1，A2 未开始。
