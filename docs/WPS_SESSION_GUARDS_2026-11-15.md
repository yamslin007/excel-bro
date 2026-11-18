# WPS 会话身份与放弃恢复：实机补验

## 结论

候选 `9901f6d09c55fdf766b10f66f662087feb55ec5f96cee000b00e01307c2e8d1b` 未修改运行时代码。Windows WPS 12.1.0.29158 的独立新簿补验通过：正常面板放弃恢复、核验后同名同内容替表拒绝、真实连接断开撤销、同路径关闭重开后旧授权拒绝。三个反例的真实会话业务 setter/恢复 setter 均 0，目标 C1 仍为空，UsedRange 值/公式/地址摘要不变。

本轮补验不重复已通过的双视图三项或 Excel，不操作 FF10、旧 E4、旧 WPS，不新增诊断加载项、改注册表/信任/白名单或复制凭据。新增的本机审计服务只运行本轮新簿，结束后已停止；既有 3890/8767/8765 服务保留。

## 正例：普通面板

新 `WPS-GUARD-RESTORE-20261115.xlsx`，原生 ET PID 43432，完整路径和 UI 根窗口/进程归属先唯一核实。保存基线 C1 为空。正常面板一次「在 C1 填入 1」，出现范围确认时仅接续同一请求，没有重发。14:58:40Z commit verified writes=1；14:59:39Z 正常审阅点击放弃，discard restored writes=1 restores=1。原生回读 C1 为 null，面板显示已撤销并恢复。没有进入双视图。

## 三个反例：真实 ET、生产会话协议

三个反例使用新 ET 实例、独立新文件，以及同一候选的 `create_wps_native_session_router`、`StaSessionWorker`、`bind_native_scope` 和 `BoundLiteralSession`。只读计数包装在 owner STA 的操作完成处记录 writeCalls/restoreCalls/state，不改变生产校验、快照或 setter 方法；没有新增宿主命令。故障前都完成真实授权、prepare 和 inspect，写入计数为 0。

| 反例 | 新实例/场景 | 实机观测 |
|---|---|---|
| 替表 | ET PID 11140，`WPS-GUARD-REPLACEMENT-20261115-03.xlsx` | 核验后复制原表，在本测试簿删除原表并将副本改回 StripTest；canonical 对象不同，内容相同。commit 拒绝 SESSION_SHEET_REPLACED；discard 拒绝 SESSION_EXPIRED；0/0 setters，替代表内容未变 |
| 断连 | ET PID 35488，`WPS-GUARD-DISCONNECT-20261115.xlsx` | 关闭真实 WebSocket，路由 finally 撤销旧 worker。测试固定探测该旧 worker.submit(commit)，在入队前返回 SESSION_EXPIRED；新连接未授权 commit/discard 返回 SESSION_NOT_AUTHORIZED；0/0 setters |
| 关簿重开 | ET PID 2624，`WPS-GUARD-REOPEN-20261115.xlsx` | 不保存新测试簿的临时状态，关闭后按同一路径重开，仍为同一 ET 进程。旧授权连接尚在，但旧 Workbook/Worksheet 对象与新对象不同；commit 拒绝 SESSION_BOOK_REPLACED，discard 拒绝 SESSION_EXPIRED；0/0 setters |

上表是原生会话协议实机反例，不能说成正常面板故障注入已验。完整退出 WPS 进程再启动未单测。跨刷新/断连/重开恢复继续不开放，不能把旧会话材料升级为持久身份或代替原 SId 保护。

## 夹具构造失败与修正

替表第一、二本新夹具的 Copy(After=original) / Copy(Missing, original) 均创建了新工作簿，Count 检查立即停止；没有删原表、没有尝试 commit。记录保留。实际 etapi.dll 类型信息确认 Copy(Before, After)；[WPS 官方示例](https://open.wps.cn/documents/app-integration-dev/wps365/client/wpsoffice/jsapi/et/Worksheet/member/Copy) 使用 null Before。第三本夹具显式传 None 后在原簿内复制成功，才完成替表拒绝的有效验证。此修正只涉及测试夹具，没有修改产品接口或身份保护。

结构性复制/删除/改名是本轮明确授权的独立夹具故障注入，单独记录；业务写入/恢复计数来自真实保留会话。不能用“C1 没变”独自推断零 setter。

## 证据

总入口：[运行结论](../outputs/wps-session-guards-20261115/RESULT.md)。`outputs/wps-session-guards-20261115/evidence/result.json` 汇总四项及文件 SHA256；原生审计为 `native-counter-audit.ndjson`，拒绝码见 `guard-bridge.log`。正例截图 `restore-before-discard.png` / `restore-after-discard.png`，正例原生切片 `normal-panel-restore-bridge.log`。每个反例的 `*.json` 含逐次请求/回执、时间、路径/进程、计数与最终格值；`*-timeline.ndjson` 保留原始顺序。
