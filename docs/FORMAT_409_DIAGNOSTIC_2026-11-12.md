# 执行前格式 409：诊断修复与未决原生原因

本轮保留 FF2 当前任务、WPS、旧账本/工作簿/副本；不用 computer use，不自动操作界面或重发业务需求。A1 整体不放行，A2 不开始。

## 证据与结论边界

2026-11-12后续FF4受控采证已取得首次细分码：诊断候选264d4d69、黄色独立入口，用户在新簿保存并固定“上下文”后发送一次单格公式；正常面板格式POST返回409/`FORMAT_SOURCE_NOT_SAVED`，第一阶段`saved-state-before`，requestId=`870edb35-ef4b-4e46-96da-d679bb0bc81c`，errorCode/HRESULT为null。具体日志、真实保存基线和截图见[FF4原生记录](../outputs/a1-native-run-20261112-format-409-diagnostic/NATIVE_DIAGNOSTIC_RESULT.md)。该区间POST409一次、POST200零次；OPTIONS200不算格式成功。

这证明捕获时原生Saved=false，尚不证明从用户保存到捕获之间何时、为何变脏。所查正常面板链路的格式捕获早于execute/runPlan及颜色标记；仍缺发送前和读取批次间的状态证据，不能据此指认读取API或用户操作为根因。不自动保存或清脏标志，不放宽Saved门槛，不将执行后文件补作历史。FF2原始409原因仍未知；本缺陷尚未修复、格式保真实机未通过。

FF2 候选 `0650974cb6197dc51e955df024004d5e41ef6a4ded2aa6a163c59572965256d0` 的首次正常面板执行附近，`review-layout/source-format` 返回 409。首次访问日志只有状态码，没有响应体；具体根因不能追溯恢复。FF2 正常业务执行 M40=`=L39*3`、结果15及保存已单列证实，不等于格式核实通过。

本轮调用**已有的只读** source-format 接口，用 FF2 精确路径哈希、仅“上下文”的表名哈希与 A1:N42 有界坐标再次检查，返回 **200**。这是当前窗口/保存状态的格式元数据读取，不是首次失败的重放、历史基线、业务执行或新原生复验。原始响应保存在 `outputs/a1-native-run-20261112-ff2-format-viewport-fix/evidence/FF2-readonly-format-recheck.json`。没有调用 Save、Activate、单元格 setter 或执行/审阅 API。未独立测量的全原生 getter/setter 次数仍未知。

当前唯一已证实的产品问题是**诊断丢失和失败误分类**，不能根据后来200宣称首次409已解决，更不能猜测 Saved=false、COM繁忙、窗口歧义或路径失配就是首次原因。本次不放宽任何 Saved、窗口唯一性、工作表身份、文件版本和授权核实，不增加自动保存、请求重试、业务重放或执行前确认。

## 实现

- 后端 `source-format` 失败保留原 code，同时记录并返回服务端生成的 requestId、第一失败阶段、异常类型、可安全取得的数值错误码/HRESULT。后端日志与前端回执按 requestId 关联；不写异常原文/traceback、文件路径、表名或单元格内容。
- 阶段区分 native-initialize、owner-selection、document-binding、saved-state-before、worksheet-binding、saved-file-read、saved-state-after、owner-recheck。嵌套捕获不覆盖第一失败阶段。
- 原生对象未取得单列 `FORMAT_DOCUMENT_UNAVAILABLE`，路径失配仍是工作簿变化，只有实际 Saved=false 才报 `FORMAT_SOURCE_NOT_SAVED`。原 `_document_window` 默认失败返回 None 的兼容行为不变；此只读诊断路径显式要求保留 COM 异常，避免丢失 HRESULT。
- 前端 source-format 的409解析白名单错误码和有界机器字段；忽略任意服务器 message、额外键和无效字段。快照准备保存结构化 comparisonFailure，错误经过双视图入口时保留码、阶段和诊断编号，不再换成泛化的“窗口调整失败/副本已保留”。缺旧诊断时如实保存 null，不编造历史。
- TS/Python 同步诊断及失败合同。WPS 不使用新增原生格式端点，仅受共用 API 模块离线回归；持久身份门槛保持。

## 验证与下一停点

新增两项先在旧诊断实现得到 **2 failed / 10 deselected**：缺 diagnostic、未取得原生对象误报未保存。失败日志 `outputs/ff3-diag-red.log`。新增脱敏、HRESULT、各失败阶段及前端贯通测试。最终回归和冻结结果见新诊断运行目录的 VALIDATION.md。

最终全量回归：Excel **2067 passed / 9 skipped**，WPS **1578 passed / 8 skipped**，后端 **2355 passed / 29 skipped**（最终源码复跑90.86秒）；Excel诊断/副本定向57项，最终后端诊断/窗口桥定向163项通过。双端类型检查、生产构建和Excel functions构建通过；构建脚本为 `outputs/ff3_validate_builds.ps1`，与两个npm build脚本执行相同的tsc/vite阶段，输出只写 `outputs/ff3-build`，不覆盖现有部署。Python compileall 和 diff --check通过。后端原始日志为 `outputs/ff3-backend-final-full.log`；本轮没有提交Git。

在首次409未取得细分证据前，**不安排新独立簿业务复验，不把诊断修复称为格式409根因已修复**。新诊断候选仅供后续受控采证；现有服务不热改。用户手动加载诊断版后，先核对实际模块/后端归属，现有 FF2 仍不重发、不确认/放弃。取得可复现的失败码后，按该分支定位修复并准备全新的独立业务簿；不能拿执行后格式为原任务补造执行前快照。

## FF5 分阶段诊断准备

新增默认关闭的开发构建诊断，记录send-entry-before-analysis、普通读取批次、capture入口、used-range、values/direct-format/dimensions/merge批次及原生保存格式请求标记。run/page/planId用于本机对齐；失败保留既有白名单code/requestId/stage，缺能力/换簿/读取异常为未知，不收集数据行和路径。刷新只复制旧记录；不会恢复采样、保存、清脏标志或重试业务。FF5使用pristine字节的新独立簿，旧FF4当前状态保持。批次后首次观测到dirty只能缩小区间；若进入发送即dirty，原因仍待进一步证据。既有COM Saved=false证据独立保留。新诊断不是根因修复或格式原生通过。

FF5人工采证更新：14037eb1前端/264d4d69后端，用户报告8个可观察批次的Office.js isDirty均false，failure=null、native-saved-format-returned。该人工单次操作后的日志边界内source-format POST200一次/409零次（OPTIONS另列），本次未复现409；不追认旧FF4变脏时点或根因已修复。保存前基线、完整报告转录及日志区间见[FF5原生记录](../outputs/a1-native-run-20261112-format-phase-diagnostic/NATIVE_RESULT.md)。副本实际生成与保存后格式仍待验，完整原生setter未知；WPS/旧任务保持。
