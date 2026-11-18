# 来源身份能力拒绝的分类与规划停止（2026-11-08）

2026-11-14 原生补证：新独立 xlsx 的 COM ActiveSheet、Worksheets.Item(index/name) 也未识别 SId（DISP_E_UNKNOWNNAME），CodeName 返回空字符串；当前安装类型库未列出 SId。没有证明可以通过原生桥补传一个已存在的持久标识，身份能力仍未修复，生产保护不变。[新证据与修复所需条件](../outputs/wps-stable-identity-20261114/RESULT.md)。

## 当前范围

原生证据：WPS 独立 L1 的来源 B2:B4 矩阵可读、形状3×1且边界一致，但 Worksheet.SId 为 undefined。证据保存在 `outputs/a1-native-run-20261107-clarification-composer/evidence/20261108-wps-source-sid-unavailable.json`。这只说明该表/当前桌面入口，不说明目标表身份或全部 WPS 版本均不可用。

WPS [桌面 Worksheet 官方文档](https://open.wps.cn/documents/app-integration-dev/wps365/client/wpsoffice/jsapi/et/Worksheet/obj)列出 CodeName，但未找到 SId 的跨完整重开及不复用契约；CodeName 可读并不证明同名替代表不会继承。当前不添加任何名称/索引/XML sheetId/CodeName/动态 Id/对象引用或隐藏标记的持久身份降级。持久身份适配仍是未解决的代码/宿主能力缺口，不能列成只差验收。

## 已实现

- 共享 WholeInputIdentityUnavailable 区分缺少持久来源身份与暂时读取/矩阵/范围错误，不匹配中文。
- WPS 在真实读取器中单独核实 SId；Excel 同样单独核实 Worksheet.id。复用原身份命名空间和全部完整输入判据，不从当前读数补造历史身份。
- 按地址 query_table 不再将该异常包装成 HOST_UNAVAILABLE。两端共享桥发固定 `identity_unavailable`；无异常文本、源值、路径或ID出站。普通暂时读取失败仍是 host_unavailable。
- 服务端收到已确认的身份能力失败后，停止本轮桥派发和模型工具提交，包括同批迟到的查询、澄清和结果计划；输出本地确定性的失败答案 `outcome=failed / stopReason=identity_unavailable`。不再让模型通过反复重读、手抄源值或改公式制造无效下一步。
- 原需求/确认信息/失败工具码保留在正式规划检查点。新增停止方法不调用任何释放或删除材料函数；不修改执行账本、恢复包或用户工作簿。既有会话结束逻辑保持不变，本批不启用A2。
- 如果身份失败检查点落账后、最终失败结果落账前崩溃，服务端继续资格闸返回 `PLANNING_HOST_IDENTITY_UNAVAILABLE`，状态和继续接口都不认领、不增加revision/事件序号。已有执行优先走原执行核对，不允许用重新规划绕过。
- TypeScript contracts.ts、Python models.py、模型安全错误码白名单同步；WPS 包装层保留停止码。双端正常面板按既有失败答案路径展示具体原因，无澄清/计划登记/宿主写入。没有扩大动作白名单或调整外观。

## 验证与限制

| 检查 | 结果 | 证据 |
| --- | --- | --- |
| 共享完整输入判据 | 2 passed；完整共享tsc通过 | outputs/identity-capability-core.log、core-tsc.log |
| Excel读取器/查询桥/整表恢复/真实App | 164 passed | outputs/identity-capability-excel-final.log |
| WPS读取器/查询桥/整表恢复/真实面板/包装层/诊断 | 392 passed，5 skipped | outputs/identity-capability-wps-final.log |
| 服务端桥/SDK/来源停止/协议/正式继续入口 | 254 passed | outputs/identity-capability-server-complete.log |
| 两端构建（含tsc） | 均通过 | outputs/identity-capability-build-{excel,wps}-final.log |
| Python编译 | compileall通过 | 执行记录；未新启后端 |

缺SId的可读三格夹具，WPS正常桥拒绝，单元格setter为0；有真实SId的对照收据保持原范围、原值和SId前缀。Excel缺id在访问数据值前停止，值getter=0、setter=0。普通暂时读取失败仍可按原通道重试。模型传输替身连续尝试后续工具时，双端各只派发第一笔读取，后续澄清/计划均被拒；未将模型必然正确调用工具的替身当作真实模型验证。正式SQLite/HTTP继续入口重复请求被拒，checkpoint/revision/sequence不变。

上述写入计数来自宿主替身；新增分类未在原生宿主重跑，不宣称本批原生setter计数或WPS L1通过。原生只读SId缺失证据来自01519c67候选。旧原澄清仍保留host_unavailable，不按其中文文本补写identity_unavailable，也不修改旧任务。冻结候选和现场保留，A1未放行。

首次定向测试的回执绑定/工具裁剪假设和计数替身类型错误已修正，失败日志保留，最终以*-final/*-complete为准。自动审批曾拒绝含材料释放的草稿；该调用未落入修复，最终方法及测试明确断言不清理材料。

## 加载与下一步

新分类包含协议扩展，必须让后端及两端前端使用同一新候选后再验证；不能只切新前端配旧后端。当前运行的b397后端、01519c67 WPS前端、旧Excel前端未自动切换。本轮不停止进程、不另启8765、不操作真实簿/日常账本、不提交Git。

下一项实机只验证在新的独立任务中得到准确的身份能力失败和零写入，不重发原故障任务。要恢复WPS L1的可写/持久续写能力，仍须取得桌面宿主足够稳定且不复用的来源与目标身份，并验证保存、完整退出、重开及同名替代表；缺此能力时保持停止。不得将本批提示分类修复宣称为身份适配完成。
