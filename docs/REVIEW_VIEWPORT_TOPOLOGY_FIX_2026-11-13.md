# 双视图局部视野与全局同步边界（2026-11-13）

FF7 首次 select-sheet 在 viewport-topology 被 LAYOUT_COMPARISON_AMBIGUOUS 拒绝，原簿停在 E8、副本 K37。旧代码把“原簿/副本不在集合中”与“目标都在、但另有模板窗口”交给同一全局排他判断，尚未设置视野即停止。FF7 已确认并归档，不重发；FF6 保存状态成因仍未知。

`server/app/excel_window_layout.py` 现在分别验证局部定位和全局并排权限。局部路径逐一检查目标 hwnd/pid、原簿路径哈希、副本 nonce、未另存状态及所选子表身份；集合必须各有且只有一个目标。缺失、重复、身份替换、操作中拓扑变化及同步关系无法核实分别拒绝。额外窗口只读句柄，不激活、不选格、不滚动、不读取其工作表内容。

有第三窗时，只有 SyncScrollingSideBySide 明确为 false 才能局部定位；不会调用 CompareSideBySideWith、BreakSideBySide 或同步设置 setter。同步为 true、不可读或操作中发生变化，均停止。仅恰好两扇已核验窗口时保留原有同步暂关/恢复流程。应用级全局操作仍要求集合严格只有本次两窗；另一份已登记副本也不是全局权限。跨进程局部路径要求两边应用的同步都明确关闭。

选择修改格与滚动原点分开：先核验/激活/选择，再对齐缩放，最后设置两窗上下文原点；每个修改点前复核拓扑与同步。返回前读取两窗 VisibleRange，原点须一致，目标须位于保守去除尾部可能部分可见行列后的矩形内，最后复核身份、拓扑与同步状态。只看 activeCell 不算通过。

诊断新增 LAYOUT_VIEWPORT_TARGET_MISSING、LAYOUT_VIEWPORT_TARGET_DUPLICATE、LAYOUT_VIEWPORT_TOPOLOGY_CHANGED、LAYOUT_VIEWPORT_SYNC_UNVERIFIED；Python 安全码白名单与 Excel TS 解码白名单同步，HTTP 合同字段及 WPS 协议不变。没有新增业务写入或授权入口。

旧实现独立替身复现：6 failed / 3 passed。修复后相关窗口桥 189 项通过；从原簿 E8、副本 K37、修改格 M40 出发，第三模板保留 G15 选区、C12 滚动及原缩放，局部路径全局设置写入为 0。覆盖缺窗、重复、同句柄替换、同步未知/开启、激活时同步或拓扑变化及最后回读后拓扑变化。替身计数不代表原生全宿主 getter/setter 计数。

全量验证：Excel 2089 通过、9 跳过；WPS 1578 通过、8 跳过；后端 2372 通过、29 跳过（最后新增的回读后拓扑变化用例另由 189 项定向覆盖）。双端类型检查及构建、server/app compileall 均通过。原始日志保留在 outputs/viewport-topology-*-20261113.log；旧版失败及临时目录权限失败不覆盖。

新候选 5e5c2645 的 FF8 原生首次结果：保留模板，正常面板原请求一次，格式首次 POST 200，8 个首写前状态观测均 isDirty=false。首次双视图已越过 FF7 的窗口归属拒绝，两侧均到 K37，但原簿 M40 被宽聊天窗格挤在右边缘，未完整可见；第一次 select-sheet 为 LAYOUT_VIEWPORT_UNVERIFIED / viewport-readback，requestId=8b978a3f-fd67-4ba0-8141-820c0d155642。因此局部归属分支已在本次运行中走通，首次定位整体仍失败，不能报告原生通过。未手调、未重试、未关闭模板，原任务及副本留作现场。

原生窗口、首帧、后台日志和完整报告见 `outputs/a1-native-run-20261113-viewport-topology/NATIVE_RESULT.md`。第三窗选区/滚动/全局设置和全宿主 setter 次数没有独立原生测量；替身证明不替代这些计数。默认列实际显示宽度、实心白色填充正例仍单列待验。WPS 仅离线回归，不操作其窗口；A1 整体另行判断，A2 未开始。
