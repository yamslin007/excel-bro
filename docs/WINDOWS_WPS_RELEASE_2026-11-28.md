# Windows WPS 发布候选（2026-11-28）

本次候选把原有 WPS 能力从开发构建迁到生产构建的精确宿主范围，不新增授权或写入入口。`wpsWrite.verifiedVersionPrefixes` 仍为空。生产写入必须同时匹配配置中的 JSAPI `Version=12.0`、`Build=29158` 和 `OperatingSystem=Windows (64-bit) NT 10.0`；原生 STA 在绑定真实打开簿后再次独立核对这组信息。缺字段、不同 build 或平台均拒绝，开发前缀不作为生产原生会话的回退。`wpsNativeSession.developmentOnly=false` 只让既有单卡链路在通过上述核验的生产页可达，不提供普通双 JS 窗格接手。

只读宿主核对在专属 ET、新只读合成簿及既有隔离登记完成：页面 Build 为数字 `29158`，同一原生宿主 Build 为字符串 `29158.0`；两者按整数 build 对齐。工作簿及登记哈希保持不变。记录在 `outputs/windows-rc-20261128/wps-acceptance/host-probe.jsonl`。该观察不代替生产写入、确认、放弃或安装包验收；后续结论记录在同目录报告。

Windows 安装命令调用 `update_registration(user_home, port, owner=install_root)`。目标是 `%APPDATA%/kingsoft/wps/jsaddons/publish.xml`，与开发启动器相同；不会写 macOS 目录。旁边的 `publish.xml.excel-bro-install.json` 只记录安装目录归属、安装后的本项目条目和被替换的本项目旧条目。安装、重试及卸载均检查该归属；其他插件的条目与后续修改保留。卸载只在登记仍匹配本次安装时恢复原本项目条目。没有本次所有权记录时不凭相同名称或 URL 删除。若另一安装已占有记录，或原条目被外部重新绑定，则停止并保留现场，不强制覆盖。

冻结后端的资源根下必须有以下原目录和摘要清单，`component.json` 的 SHA256 及实现版本须匹配：

- `native/wps-recovery-card/build/v4/ExcelBro.WpsRecoveryCard.xll`（实现版本 4）
- `native/wps-review-strip/build/ExcelBro.WpsReviewStrip.xll`（实现版本 65542）

后端在导入路由前设置 `EXCEL_BRO_WPS_RECOVERY_CARD=1`，才能启用现有单原生卡。XLL 通过既有 `RegisterXLL` 在已核实 ET 内加载，不新增 WPS COM 加载项登记。单卡仍限原打开簿和现有时限；跨重开恢复及生产 SDK 转录恢复不因打包而开启。构建端与运行端须使用同一版 `config/capabilities.json` 和上述资源。
