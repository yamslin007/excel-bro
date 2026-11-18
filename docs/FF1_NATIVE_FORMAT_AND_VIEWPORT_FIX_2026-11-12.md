# FF1 原生格式及视野差异修复

## 失败证据与归因范围

旧候选 `a257cb7e550c6c1f9f6f4058d2ba9564ebcd6932dea0bb53a14ab4d193577e7f` 的 FF1 原生副本与首次写前保存文件比较：583 格无填充变实心白色；row1 由 17.65 pt / 无 customHeight 变为 17.75 pt / customHeight=1；打开后左 K37、右 D4，等待五秒不变。原证据留在 `outputs/a1-native-run-20261112-v4-format-fidelity/evidence/`，没有操作旧簿、旧副本或 WPS。

捕获到的原生 getCellProperties.pattern 原始返回值未留存，不能声称其具体值已被实测。已证实的代码缺口是颜色缺少 pattern 时仍会生成实心白色。另一个确定缺口是把 rowHeight 的宿主测量值当固定高度写出；useStandardHeight 只表示是否等于标准高度，不能证明是否自动高度，见 [Office RangeFormat](https://learn.microsoft.com/en-us/javascript/api/excel/excel.rangeformat?view=office-js)。窗口桥原先先对齐，随后正常面板 useReviewPaneRatio.setWidth；新增替身模拟 resize 将原表滚回 D4，可抓住这个顺序缺口。但 FF1 原生尚无完整时序，不能把这一因果猜测当实机根因已证。

## 产品修复

- `excelNativeComparison.ts`：Windows 首写前，在正常 Office.js 授权目标快照中补充已保存格式证据；不从执行后的表倒推。只读本机桥按当前唯一原窗口工作簿路径哈希核实 Workbook.Saved，前后复核身份。客户端只发送工作簿/表名哈希及有界坐标，不发送路径、值或公式。返回只含行高/自动或自定义标志/隐藏标志及 None、Solid 填充模式。Office.js 再核对原表稳定 ID、名称及工作簿身份，原有执行授权、来源和目标守卫不变。
- `excel_saved_review_format.py`：原生对象取得文件路径，按工作簿关系只解析目标 worksheet XML 和样式/关系元数据；不解析其他 worksheet ZIP 成员，不返回原数据或访问模型。范围/文件/解压成员按既有限额，拒绝外部关系、XML 实体及越界。文件大小/mtime 变化、Saved=false、未知或多个原窗口一律不作为当前格式证据。没有保存、激活或单元格 setter。
- `manualReviewFile.ts`：保存格式证据覆盖宿主含糊的填充模式；None 忽略宿主返回的白色。显式 Solid 白色保持白色；旧无 pattern 的非白色材料仍沿用原兼容处理。savedRows 原样保存 `ht`，自动行不添加 customHeight，自定义/隐藏保持；真正 resizeRange 的目标行才转为新的自定义高度。不会减去 0.10 pt 硬凑结果。
- `useReviewPaneRatio.ts`：仅在本次 setWidth 请求被实测宽度确认后，再用同一 nonce、最新表名和 focusAddress 做一次身份核实的视野对齐，并沿既有 select-sheet 回执验证 VisibleRange。未确认宽度不对齐，人工滚动/普通重渲染不重排，销毁后不再发请求，回执失败保留调整指引。位置取修改点邻近上下文，不固定 A1。

新增 `/api/office/review-layout/source-format` TS/Python 合同，仅限本机 Excel Origin；不授予授权或持久恢复身份。Windows 保存证据缺失、复杂填充不支持或表身份变化时，本次双视图明确不可用，正常执行与主表审阅继续，不新增执行前确认。不会自动保存工作簿或拿旧磁盘数据拼造当前画布。非 Windows 与旧快照仍保留原限制；WPS 本批仅做离线共享影响回归，不调用此端点或改变持久身份门槛。文件夹模式不使用本机窗口桥。

## 验证与实机门槛

新回归对冻结旧源码（临时测试副本，不改运行候选）得到 8 failed / 79 passed，涵盖白色推断、原始自动高度、Windows 格式证据和 resize 后定位。日志 `outputs/ff2-old-candidate-red.log`。新实现定向绿色计数、全量及构建结果见新运行目录的 `VALIDATION.md`。

最终回归：共享1332通过；Excel复跑2061通过/9跳过，WPS1578通过/8跳过，后端2345通过/29跳过；双端类型检查与构建、Python编译通过。首轮Excel全量2060通过/1选表等待失败/9跳过，完整正常面板文件独立复跑136通过，再完整复跑绿色；未改该测试、放宽断言或调高超时。首轮同时运行后端是资源时序线索，尚无独立因果证据。后端首次默认临时目录ACL失败，改用新的工作区隔离basetemp后通过，旧错误不删除。离线真实FF1写前文件的588格/42行/K:N字段对照无差异；导出row1准确17.65/非custom，与原生最终文件保存结果分开。

原生待用户手工复验：新独立 FF2 首次保存 → 只改上下文!M40 为 =L39*3 → 保存 → 打开双视图后不手调缩放或滚动，核对两侧 K37、100%、左 M40 空/右15；保留第一次截图。随后确认一次，取得这次新增归档，比对首次写前保存文件 588 格、行/列与 auto/custom 标志。必须把 Office 打开/保存后的真实结果与生成文件 XML 分开；17.65 pt 自动行经宿主重新排版后的最终保存高度仍属原生待测，不能以导出 XML 通过代替。

本批不重测已通过的退出、重入及整次放弃；不声称已测全宿主 setter 次数。替身中快照采集零单元格 setter，原生计数未知。公式仍显示历史缓存值，不称为公式完整克隆；条件格式、图表/形状、主题复杂效果并非全工作表保真承诺。A1 整体放行另评，A2 未开始。
