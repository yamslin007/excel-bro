# WPS 当前只读确认窗口评估 · 2026-11-09

## 2026-11-09：SEL1接收对象修正原生正例通过（只限选区读取）

be2b95d35438e242a20eae0434bd565fa34f035060531bb53f57b685ca0228e7，WPS12.1.0.29158/xlsx，1393源码及3987实际模块已核验。用户在同一SEL1-positive.xlsx/同一入口复验一次，原八参数不变，改为application.InputBox方法调用。14:57:13.802Z原生报告returned-range、identityVerified=true；SEL1-positive.xlsx/综合票房/$B$2:$B$4，Value2尝试/成功1/1、3×1、match，failure=null。满足指定SEL1正例标准，不追加参数试验。

旧62f与首次host-unavailable/threw JSON保留，this接收对象回归旧红新绿；这支持本次接收对象修正，不补造旧异常详情，不宣称原生API不支持。39项定向与WPS tsc/build通过；本地异常字段与明确取消分类已补齐，区域核实/getter/匹配未放宽，业务协议无变。原生手工操作由用户完成、工具核验和归档；计数只限探针Value2，不是全宿主setter审计。

新报告outputs/a1-native-run-20261109-wps-selection/evidence/20261109T145851827900Z-sel1-receiver-native-report.json，评估20261109T145851827900Z-sel1-receiver-native-assessment.json；双候选结果见该运行目录SEL1_RESULT.md与SEL1_RECEIVER_RESULT.md。只将SEL1选区读取记为通过；替代表保护、生命周期反例、正式补选后查询接续均未通过，不以选区归属代持久身份。Excel既有证据保留，WPS L1限制与A1未放行保持，A2仅设计。


## 2026-11-09：SEL1接收对象受控修正准备（v3，原生尚待）

62f31a83及首次host-unavailable/threw报告保持不变。只将InputBox裸函数调用改为application.InputBox，原八参数不变；区域归属核实段逐字比对不变，getter计数及匹配保留。新增DEV failure对象记录interface-missing/property-access-threw/call-threw/value-read-threw与阶段、受限异常类型、code/number/HRESULT。元数据getter抛错不影响报告；不保存任意message、stack或异常对象。只有显式false记为用户取消，undefined/null记为意外返回，不伪称用户取消。此为本地探针报告，不修改后端协议或TS/Python业务合同。

普通函数替身要求this===application且断言原八参数，旧裸调用下失败日志outputs/wps-selection-receiver-red.log已保留；修正后4文件39 passed，含真实诊断面板首错复制、重渲染不重触发、错误分类与隐私字段用例。WPS build含tsc通过，日志outputs/wps-selection-receiver-tests.log和wps-selection-receiver-build.log。没有重跑全量，不宣称清掉既有全量失败；未提交Git。

新候选准备outputs/a1-candidate-20261109-wps-selection-receiver；专用配置/启动/校验均在原运行目录a1-native-run-20261109-wps-selection，以receiver命名，不覆盖62f配置或candidate目录。保持原SEL1-positive.xlsx；切换3987、核实模块后只复验一次。仍失败时归档安全错误字段，另行决定可选参数实验，本轮不连续换参数。当前未取得新原生报告；WPS L1与A1门槛不变，A2仅设计。


本文件是能力评估，不是已交付功能。范围为Windows WPS 12.1.0.29158、xlsx、桌面加载项，只针对用户明确来源和区域的read_only查询。Excel已通过的S2证据和WPS持久写入L1限制分别保留。

## 事件阶段的实际结论

| 场景 | 原生观察 | 能证明的范围 |
|---|---|---|
| SP2正常选表 | 四项注册返回，人工确认停点；期间曾有invalidation | 注册调用可达；不证明正式授权时刻、连续性或查询完成 |
| SP3删除后同名重建 | SheetBeforeDelete→WorkbookNewSheet | 此次删除/空白新建回调可达；不是原生同步时序证明 |
| SP4复制后替代 | WorkbookOpen→SheetBeforeDelete，无WorkbookNewSheet | 本次复制未观察到新表回调；不能假设所有新表途径都送达 |
| SP5关簿同路径重开 | Open→BeforeClose→Open，仍同页 | 文件标签关闭不一定销毁任务窗格；不得继承旧待执行读取 |
| SP7关闭取消 | BeforeClose已送达，用户确认文件仍开着 | 关闭尝试即需撤回旧选择；不能依据最终取消复活授权 |
| SP6受控完整刷新 | Vite full-reload后，新页cb420b1a、active=false | 新探针未自启；不等于独立检查旧原生监听已全部移除 |

候选93c1021d…b7ad675，源码1387文件校验通过。报告Application.Version=12.0，完整二进制版本12.1.0.29158来自此前进程证据，不能把两个字段混用。actualReadUtc均为空；sourceReadCalls/hostSetterCalls=0仅是探针范围，未实证正常查询或整宿主调用次数。没有提交查询，原任务与结果没有被处置。

SP6前后报告缺33条早先记录。诊断器按页保存整份内存时间线到同一个localStorage键，独立内存复现可丢掉另一页的新回调，与此次原生差异相符；没有原生逐次写日志跟踪，不作唯一根因断言。原报告分别归档，不合并伪造一条连续日志。后续若再采时序，应按页独立存储并显式汇总，报告存储覆盖/缺口；诊断记录本身始终不是授权令牌。

## 为什么不能直接用于正式接续

目前正常路径为：WpsProbePanel.commitScope先await admission.verify，再await sourceScopePicker.beforeCommit与confirmScope，提交React选表状态；useSourceAuthorizationTask.committed排队到effect，再await inspect/verify后调用原runTurn；规划/数据桥继续跨网络轮询、liveContext及queryFence，最终才调用readWpsReadonlyQueryInput。这些真实间隙不能由一个“注册返回”或回调计数不变覆盖。

本版本已观察到重复取得的工作簿/表包装引用不等、SId/CodeName不可用。因此不能以名称、索引、路径一致、相同内容或JS引用相等回填历史目标身份，也不能因新页面active=false反推旧页连续监听。事件仅可作保守撤回信号；没有事件不提供同一对象的正面证明。当前生产严格闸门保留，未把unknown改为放行。

## 本次确认内完成读取的可行路线与未满足项

1. 原任务保留可信的read_only用途、对话/消息/turn、明确来源及地址；不重新发用户消息，不让模型通过工具参数声明用途。
2. 任何旧草稿/监听失效后丢弃旧待执行读取。针对当前现场重新取得用户明确选择，不能静默把旧草稿改绑到同名替代表。
3. 将实际值读取前移到这次明确确认的本地窗口，生成一次性的本地查询输入。后续模型/桥仅消费这份被授权输入的引用和结构，不能隔一轮网络再按名称重新读取。
4. 可优先调查官方Application.InputBox(...,Type=8)返回用户确认的Range。直接使用返回的选区能力与用包装对象相等判断历史身份是两回事；但文档不能替代本版本实测，禁止用ActiveSheet/Name/Index在失败时回退。
5. 必须先证明：正常加载项中返回确为Range而非首格数值；取消无读取；来源/区域与当前明确选择对应；多区域、其他工作簿、超限或不符返回值被拒；选表期间删除/复制替换使旧选择无效；确认、关簿/刷新、读值间存在可验证的归属与失效顺序。若原生返回Range也会在替换后重绑定，或无法证明确认到读取的窗口，仍不接入。
6. 这不是新增宏或任意脚本：仅评估固定的官方选区API与有界只读getter。不得写入隐藏标记、修改Cancel、锁定日常工作簿、自动操作原任务。使用新的独立实验簿；不在本轮旧SP/R2/L1上试。
7. 通过能力验证后，再实现任务级一次性认领、确认内读取缓存、queryFence和失效处理；双击/响应丢失不能再次读取，刷新不能复活一次性输入。只读引用不能变为write_preview来源，不生成持久恢复收据。接回原消息后才验三行结果与实际读取次数。

**当前决定：尚不具备生产接入证据。** 已完成本轮事件观察与路径评估；WPS原只读查询补选正例、替代表保护、确认到读取原子窗口都没有通过。下一项具体工作是上述官方选区返回能力的最小实机验证，不是再重复四项事件注册或要求用户手抄来源值。持久恢复写入L1继续等待可靠工作表身份，独立于这条一次性只读路线。

## 来源与证据

- [官方ApiEvent](https://open.wps.cn/documents/app-integration-dev/wps365/client/wpsoffice/jsapi/addin-api/ApiEvent/obj)：通知/询问事件及网页关闭注销规则；未提供本场景的监听连续性证明。
- [官方ET事件](https://open.wps.cn/documents/app-integration-dev/wps365/client/wpsoffice/jsapi/addin-api/event/et-event)：列出Open/BeforeClose/NewSheet/BeforeDelete。不能以事件名含Before推导所有JS回调与区域读取的同步顺序。
- [官方InputBox](https://open.wps.cn/documents/app-integration-dev/wps365/client/wpsoffice/jsapi/et/Application/member/InputBox)：Type=8文档返回Range、取消返回false；在当前桌面版本是否照此工作待验。
- 原生报告、前后保存快照、版本取证与重载信号均在outputs/a1-native-run-20261109-wps-session-events/evidence。
- 独立复现脚本：该运行目录reproduce_event_log_collision.cjs，只使用候选源文件与内存存储，不访问WPS、服务或真实localStorage。
