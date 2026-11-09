# WPS 桌面工作表身份：证据优先验收

## 本轮采证结论（2026-11-08 11:31Z）

保留现场末核：原L1保存SHA从开轮49b58813…变为56f0214c…，mtime为09:48:17Z，原因未归因。对照原始字节副本，非空单元格值、数字格式、表序及已检查的字体/填充/边框/对齐/保护、列尺寸、合并区域无差异；其他属性未穷尽。旧任务completed/revision12/seq9、旧执行数2保持。原始和当前字节均保留，未写回或恢复原簿。证据20261108T113733355197Z-original-l1-preservation-audit.json及20261108-original-l1-style-audit.json；首份末核false结果保留，不反改成全字节未变。

候选19f5860eb33108cb7e6d58e95fc00a821b0096d6beeb5d9b30a37d49a39b95ee，Windows WPS二进制12.1.0.29158（Application.Version另报12.0），xlsx，桌面ET的Excel Bro加载项。来源/目标经授权原簿Worksheets.Item(index)及Item(name)读取，范围与值矩阵可读；原表保存重开、调序、目标复制替代和删除新建替代后均未取得可用SId/CodeName。CodeName只记录为string/unavailable，未记录长度；不猜为空、不以null相等证明身份相同，也不声称ID复用。新建替代有三格格式留白差异，原始限制保留。**没有依据增加生产身份降级，WPS L1未通过。** 此结论仅限已验证接口/格式/版本，不外推全部WPS版本。

新版写入任务身份分类在ID-6正常面板通过。ID-7纯查询则**实机失败，确认为产品误挡**：任务turn-9094091df1774259b77f2543ebad66e1正式登记planningGoal=read_only，仅授权综合票房，仍query_table→identity_unavailable，failed/revision9/seq5、canContinue=false。HTTP/隔离SQLite/独立簿绑定匹配，用户原文与持久结果一致，全部非空单元格值和数字格式未变。证据20261108T113126000791Z-id7-native-readonly-misblocked.json。新目录合计2个失败规划、0笔工作簿执行；物理setter及人工结构调用次数未独立计数。

根因位置：wpsSdkBridgeHost.ts:233无用途区分地调用executeRecoverableQuery；后者使用readWpsWholeSheetInput（第23–24行强制SId）。这是只读/可恢复查询用途未分离的代码缺口，不能归咎为“宿主数值不可读”。下一项代码应以可信登记的规划用途分离纯读结果与可写恢复证据；仍保留授权/隐私/限额，禁止纯读结果绕过来源证据进入写入计划。本轮仅采证，未实施此生产修复。

已使用独立ID-1/4/5/6/7；来源替代专用ID-2/3和额外聚合纯查询未实机执行，不能写成7本全通过。来源和目标基本身份均已观察，替代反例本轮选写入目标。Excel本轮无新增实机结论，可沿既有门槛独立继续。55项定向宿主夹具/桥/UI测试及WPS构建含完整tsc通过，日志见下文；不是全仓全量或L1通过。A1未放行，A2保持设计，冻结副本与旧现场保留。

## 分时采证记录

### ID-6 正常面板：具体身份阻断分类通过

19f候选任务turn-fde3ca15a972412fbb12eff85a82cc57按原三格复制原句进入query_table；正式检查点失败码与最终结果stopReason均为identity_unavailable，状态failed/revision9/lastSequence5。用户提示与持久结果全文一致，未要求抄值或重复授权。HTTP与新隔离SQLite一致、工作簿绑定精确命中ID-6、授权为原两张表，首任务存储隔离已证实。taskContext.originalPrompt保留原句；意图prompt和checkpoint.prompt不是逐字原句，不混为同一件事。状态接口canContinue=false。

新目录1个规划任务、0笔写入执行，ID-6保存来源和目标值未变。没有原生setter拦截器，0笔执行不等于实证0次setter。证据outputs/a1-native-run-20261108-wps-identity/evidence/20261108T112127348704Z-id6-native-classification.json。此结论仅放行错误分类与隔离分项；持久身份/L1未通过，下一项ID-7纯只读正常面板。生产身份适配器不改，A1未放行。

### 2026-11-08 10:47Z 删除后新建目标反例

ID-5在10:43Z采集替代前基线，用户响应“删除原目标→新建空白同名表→恢复相同测试内容→保存退出重开”步骤后回传10:47Z报告。两表两路径SId继续undefined、CodeName继续string/unavailable；来源和目标全部非空单元格值、表序与基线一致。来源数字格式保持；新目标B2/B3/B4的格式从0.0000变为0.0000_空格，单列为人工格式留白差异，不宣称严格全格式相同的反例。身份探针不以此格式代替身份。

新ET30664在10:47:01Z创建，原测试ET34028已退出，旧ET26188保留。结构操作按用户响应的步骤记录，无逐次原生结构API或setter计数。没有取得可用身份，不是ID复用证据；WPS L1仍阻断，生产身份适配器未修改。证据20261108T104304485Z-id5-native-baseline.json、20261108T104725433Z-id5-native-new-target.json及前后快照。

目前原表保存重开、调序、目标复制替代、目标新建替代均未取得SId/CodeName可用值；此结论仅限Windows二进制12.1.0.29158、xlsx、桌面JS加载项及已探测两条对象路径。正常面板新版分类和纯只读查询仍须独立验收，不以探针拒绝代替。

### 2026-11-08 10:34Z 目标复制替代反例

ID-4在10:17Z采集基线，用户按本簿复制目标、删原目标、同名同位置、保存退出重开的清单回传10:34Z双表报告；两表两路径仍SId undefined、CodeName string/unavailable。保存文件与基线快照的全部非空单元格值和数字格式一致，表序一致，来源保持。目标Text从string变为null仅记返回类型，不作为身份。新ET47328，上一测试ET42208已消失，原ET26188仍在。

没有可比较的身份，不能宣称ID复用或成功识别替代表。操作顺序依据用户响应清单，无原生结构API/单元格setter计数，均记未实证。证据为本轮evidence/20261108T103459600Z-id4-native-copy-replaced.json及前后快照。生产适配器不变；ID-5新建替代及正常面板分类/纯查询仍待验。

### 2026-11-08 10:13Z 调整标签顺序后保存重开

用户将汇总表移到综合票房左侧并保存退出重开。原测试进程37944消失，新测试ET42208于10:11:49Z创建，另一ET26188保留。保存文件的顺序为汇总表/综合票房/备用表，来源和目标三格数值未改；双表原生报告来源index=2、目标index=1，但SId仍undefined，CodeName仍string/unavailable，两表范围和值矩阵可读。证据20261108T101305647Z-id1-native-reordered.json及对应保存快照。

这只验证了调序前后两个文档化取得路径的观察结果；没有取得稳定身份，因此不是“仅调序原表可被持久认回”的通过证据。下一步在新的ID-4-copy-target中做写入目标的复制替代，再在ID-5-new-target做删除/新建同名同内容替代；分别留基线和替代后报告。原L1不参与。

### 2026-11-08 10:02Z 保存并退出测试进程后重开

用户保存ID-1并退出专用测试窗口；ET进程25784消失，原26188保留。保存文件中来源17.125/-28.75/309.5、目标-101/-202/-303保持，文件快照已归档。重新打开后出现新ET进程37944（10:01:58Z创建），用户回传10:02:57Z双表报告，SId/CodeName两条路径均继续不可用，两表3×1矩阵仍可读。过程由用户明确测试窗口操作与进程元数据共同支持，不宣称所有WPS进程都已退出，也不假装有原生UI截图或setter拦截器。

保存/完整退出本测试进程/重开这段已取得原生观察，但“原表被稳定身份认回”仍未通过：没有可用标识，不能把相同的unavailable/null判作同一表。来源与目标都不能由本轮证据放行恢复。证据为20261108T100257368Z-id1-native-reopened.json及前一save-exit JSON，均在本轮evidence目录。下一步仅调整标签顺序再保存重开；新版规划提示、纯只读查询及替代反例保持待验。

### 2026-11-08 09:52Z 原生双表基线

19f5860eb33108cb7e6d58e95fc00a821b0096d6beeb5d9b30a37d49a39b95ee已由后端启动归属、真实OpenAPI及WPS五个模块校验；7本独立簿初态SHA一致，新state为0任务/0执行。用户从ID-1-original.xlsx回传desktop-identity-20261108-v1双表报告，证明探针确实在当前原生窗格生效；不等于新规划错误提示已验收。证据：outputs/a1-native-run-20261108-wps-identity/evidence/20261108T095251861Z-id1-native-baseline.json。

来源「综合票房」与目标「汇总表」均经Item(index)/Item(name)取得：SId=undefined；CodeName类型为string但被探针判为unavailable；pathAgreement为null，不能把两个null当作身份相同。此版报告未记字符串长度，unavailable可能为空或超过256，不能单凭它断言空串。两表B2:B4均为完整3×1矩阵、边界匹配，正式恢复读取器拒绝。Application.Version回报12.0，与可执行文件元数据12.1.0.29158分开记录，不用API简写覆盖实际二进制版本。

结论限于本次xlsx/桌面加载项/首次观察：尚未取得可用持久身份。生产适配器不变，L1仍阻断；完整保存退出重开、表序及替代反例还未完成。新错误分类需要ID-6新正常规划单独验证，纯只读正常面板也未验。原L1未操作，A1未放行。

本轮未修改生产持久身份适配器、授权或恢复判据。已有原生标量报告证明来源 B2:B4 是完整3×1矩阵，边界一致，但来源 Worksheet.SId 为 undefined。目标尚未取证。不能据此认定全部 Windows WPS 无稳定身份，也不能把 CodeName 可读当作持久恢复通过。

本机 ET 可执行文件为 `D:\GeneralSoftware\wps\install\WPS Office\12.1.0.29158\office6\et.exe`，不是此前 Mac 的12.1.29182。当前格式是xlsx，入口为桌面ET的Excel Bro JS加载项。2026-11-08本次computer-use两次初始化失败于JS内核之前，最后错误为 `windows sandbox failed: helper_unknown_error: setup refresh had errors`；未取得窗口、未点击、未改变原L1。

开始时8765仍属于b397后端、3987仍为01519c67前端，3000未监听；两枚ET进程26188/46376的窗口/工作簿归属未实证。**不关闭或终止它们。** 新分类fd0e尚未实机加载，旧任务不能因换版被改写成新分类。

## 桌面接口依据及限制

- [Worksheet对象](https://open.wps.cn/documents/app-integration-dev/wps365/client/wpsoffice/jsapi/et/Worksheet/obj) 列出CodeName及按索引/名称取得Worksheet；本页未找到SId条目。
- [Worksheets对象](https://open.wps.cn/documents/app-integration-dev/wps365/client/wpsoffice/jsapi/et/Worksheets/obj) 明确支持Workbook.Worksheets与Item。
- 当前来源和目标生产路径均从授权原簿的 `Worksheets.Item(index)` 取得对象，分别读取SId；CodeName仅会话内辅助，未作为历史绑定。
- 官方成员页链接可解析但本轮抓取Worksheet.CodeName详情未成功；不将Workbook.CodeName文档、云端Sheet ID、Excel COM行为外推为桌面ET的跨重开/不复用保证。
- 开发探针仅观察SId与CodeName，不枚举未知属性、不写隐藏标记、不生成或回填历史ID，不访问其他工作簿。报告含选定测试表名及身份元数据，不含单元格值、路径或异常message。两次相同观察也不是证明所有替代表不复用；需结合以下反例和契约边界判断。

## 代码与只读查询审计

`wpsDesktopIdentityProbe.ts` 为DEV显式点击探针。两张已授权测试表分别沿Item(index)/Item(name)观察两个字段及路径一致性，复用真实来源读取探针报告范围/矩阵与正式读取器是否通过。结尾重新核实授权与工作簿，混合现场不输出成功。没有setter、模型、网络、storage或账本调用。原v1无身份值的读取诊断报告保持原协议。开发面板显示 `desktop-identity-20261108-v1`，配合实际Vite模块源码校验判断页面版本。

只读能力发现独立代码缺口：WPS `createWpsSdkBridgeHostPorts.execute` 无查询用途区分，符合固定单元格或单表equals/sum子集的query_table一律进入executeRecoverableQuery→readWpsWholeSheetInput；因此纯查询也会被缺SId挡住。正式本机只读读取器readAuthorizedWpsSheets及既有确定性聚合器可读取同一授权夹具。新增审计用例两种查询均固定返回identity_unavailable，独立只读对照成功，setter=0。这是替身证据，**正常面板纯查询原生待验**，不是只读产品故障已修复。后续需可信查询用途隔离及不可写结果约束，不能在缺ID时给写入计划降级来源收据。

定向4文件55 passed（双表探针5、复制诊断UI12、只读能力审计2、现有桥36）；日志 `outputs/wps-desktop-identity-directed.log`。WPS构建含完整类型检查结果见 `outputs/wps-desktop-identity-build-final.log`。首次构建的新测试spy类型错误保留在 `outputs/wps-desktop-identity-build.log`，未放松生产类型。旧fd0e分类的双端/服务端验证继续按原候选记录，不冒充本轮全量。

## 独立材料与执行顺序

运行目录：`outputs/a1-native-run-20261108-wps-identity/`。新冻结候选为 `outputs/a1-candidate-20261108-wps-desktop-identity/manifest.json`，完整源码独立展开，不修改原候选。新state只复制模型连接配置，**不复制原任务/账本/恢复包**；原L1和R2留在原目录及原state。新旧目录并存；切回原运行目录可继续找回原任务。前台服务必须由用户原终端Ctrl+C后切换，脚本遇端口占用直接拒绝，不启动第二个8765。

先校验实际后端启动归属、完整源码、OpenAPI和WPS实际模块，看到页面探针版本后才做实验。第一笔验收任务以新state的正式记录关联证明隔离，不以端口通判断。

身份探针和ID-6只勾选「综合票房」「汇总表」，诊断区域B2:B4；ID-7纯查询只授权「综合票房」。新簿从原独立夹具字节复制，未预置或制造CodeName/SId。

| 新文件 | 操作及采证停点 | 判据 |
| --- | --- | --- |
| ID-1-original.xlsx | 基线报告→保存→完整退出专用测试实例→重开报告→调整两表标签顺序→保存/完整退出/重开报告 | 同一身份值仍可读且按原表对应；索引变化不当ID。未确认PID退出不能记完整退出 |
| ID-2-copy-source.xlsx | 基线→在簿内复制来源→删除原来源→副本改回原名和原位置→保存/完整退出/重开报告 | 新来源必须与历史来源可区分；目标作为对照 |
| ID-3-new-source.xlsx | 基线→删除来源→新建同名同位置并还原原内容→保存/完整退出/重开报告 | 同内容来源不能继承原ID |
| ID-4-copy-target.xlsx | 对目标做复制/删原/改回同名同位置；前后均报告且完整退出重开 | 替代目标不能继承原ID；来源作为对照 |
| ID-5-new-target.xlsx | 对目标做删除/新建同名同内容反例，前后均报告且完整退出重开 | 同名目标不能继承原ID |
| ID-6-new-task.xlsx | 新正常对话，原三格复制原句，不改写，不手填来源或改公式 | 缺身份时应固定具体分类，保留需求，无执行登记；若新证据满足全部门槛才另冻结生产适配器并做L1 |
| ID-7-readonly-query.xlsx | 正常面板只查询「综合票房」B2:B4，不修改工作簿；另做单表过滤聚合 | 纯查询结果与读写恢复分别记录；若identity_unavailable，记误挡，不当作数值不可读 |

任意阶段字段不可读、复用或路径不一致都不开放恢复。身份比较不使用表名、位置、内容、xlsx XML sheetId或隐藏标记替代。若字段缺失，仍保留“未取得可用候选身份”的结论；不是对全部WPS版本的永久否定。

## 原生状态与放行

| 问题 | 状态 |
| --- | --- |
| 新错误分类实机生效 | ID-6正常面板通过，任务/HTTP/隔离SQLite一致 |
| 来源/目标持久身份 | 已测两条对象路径与重开/调序/目标两种替代均无可用标识；未取得安全生产适配依据 |
| 纯只读正常查询 | ID-7实机误挡，正式read_only仍要求恢复SId；产品缺陷，未修复 |
| WPS L1 | 阻断，未通过；不能降低身份门槛 |
| Excel | 原分项原生证据保留，可独立继续；本轮未新增证据 |
| A1 / A2 | A1未放行；A2保持设计 |

本轮不进行恢复材料自动删除、不迁移旧记录、不提交Git。原生setter次数未观察时明确记未实证，不用审计条数或sync次数冒充setter计数。
