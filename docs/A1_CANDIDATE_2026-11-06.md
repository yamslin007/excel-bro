# A1 集中验收候选说明

**集中验收执行更新：** 本页下文为原7af7…候选的准备记录。11月6日实跑原候选Excel全量99项失败后，仅修正10个测试夹具，最终测试候选390e09b6…28831242全量1925通过/9跳过；Windows Excel/WPS原生因运行版本、隔离和控制工具未具备而未执行。完整指纹/日志/逐端结论见 [验收执行记录](A1_NATIVE_ACCEPTANCE_RESULT_2026-11-06.md)。原归档不覆盖；报告文档收尾快照另在 `outputs/a1-candidate-20261106-acceptance-report/manifest.json`，不可将本页旧的“无后续全量绿”当作最新结论。

候选性质：**带前七批未提交业务改动的工作区快照，不是仅HEAD，不是已发布版本**。本轮冻结已支持动作，生产恢复逻辑与协议未改；新增离线验收工具/清单和A2草案，修正两个测试夹具。没有提交Git、没有读取用户账本、没有启动或重启后台服务。

## 基线与可重现材料

- 分支 `codex/mac-installer-20261106`；HEAD `ce7e81c30ada4ef5a7b2b0dee8e7740f0b52d17a`，提交 `build: migrate retired macOS runner to macos-15`，提交时间 2026-11-06T09:35:49+08:00。
- 完整候选指纹、逐文件SHA256、tracked/untracked来源、排除的本地路径、日志SHA及生成时间：`outputs/a1-candidate-20261106/manifest.json`。以manifest的 `treeSha256` 为本候选标识；本说明也在指纹内，避免在说明中嵌入自身最终哈希形成循环。
- `source.zip` 保存业务范围的**当前实际字节**（包括新增未跟踪实现/测试），`tracked.patch` 保存相对HEAD的已跟踪差异；仅应用patch会遗漏新文件，不能用作完整候选。manifest与zip/patch应一起备份，原工作区继续保留。
- 验收前核对：

  ```powershell
  .venv/Scripts/python.exe scripts/freeze_a1_candidate.py --verify outputs/a1-candidate-20261106/manifest.json
  ```

  校验HEAD及全部业务源文件指纹。发生变化必须新候选/新目录，并重跑受影响检查。源码一致不证明正在运行的前后端已经加载该版本；另记录现有进程启动版本和窗格重载。Mac传输包需按manifest核文件字节，宿主能力限制不因同包而解除。

## 未提交差异的审查范围

| 类别 | 影响本候选的内容 / 完整性核对 |
| --- | --- |
| 共享业务 | 计算结果/完整UsedRange/查询收据、持久目标身份判据、恢复包、纯删表检查点及测试；新增 `.ts` 必须随包，不只看git diff统计 |
| Excel | App正常/重开/审阅入口、目标ID、执行器及快照、读取/SDK桥、查询/公式/计算/身份测试和真实App集成 |
| WPS | 正常面板、SId身份、v3格式/v4计算恢复、账本/准备/现场判定/包/执行器/桥及对应测试 |
| TS/Python协议与配置 | `apps/excel-addin/src/contracts.ts`、`server/app/models.py`均在候选；CalculatedResultEvidence/TargetWorksheetEvidence/检查点归属、配置与跨语言夹具均纳入；旧材料不能补历史。`config/capabilities.json`及恢复包case同步在包内 |
| 服务端 | 计算输入→协调器→结果登记/编译/查询桥，结构检查点、恢复材料合同/登记/发现的实现与测试；没有新后台启动项 |
| 本轮 | `composerPrimaryAction.test.ts`两处显式paused:false并断言原因；`prepare_a1_acceptance.py`、`freeze_a1_candidate.py`及隔离测试；本说明、原生清单、A2草案和主线记录 |
| 保留但不入业务包 | `.tmp*`编辑脚本/测试临时目录、`.claude/`、`.workbuddy-ai/`、本地SDK源码checkout、运行数据/输出日志等。没有删除、移动或提交；排除路径只作分类索引，不读取秘密内容。`outputs/`日志另以指定证据文件SHA记录，不能当源码 |

snapshot工具扫描Git已跟踪与未跟踪业务文件，按apps/packages/server/config/scripts/docs/packaging/.github及根配置取实际字节；排除node_modules/dist/虚拟环境、服务运行数据、凭据和临时文件。依赖锁文件入包，安装依赖/宿主二进制不入源码包；测试环境版本另记录 `outputs/a1-prep-environment.json`。本地SDK checkout不自动等于当前运行时依赖。没有增加动作白名单、保留期配置或协议字段。前七批兼容性和新材料回读的定向证据可复用，但不能据此称所有原生验收已完成。

## 验证基线与全量记录核对

本轮先复现：`npm run build --workspace @excel-bro/core` 仅报 composerPrimaryAction.test.ts 两处缺必需paused。写入/回读仍在运行、控制器丢失仍未确认暂停，这两种夹具均应为paused:false。保留生产类型强约束，增加禁用原因断言，不把字段改可选。

本轮定向 `composerPrimaryAction.test.ts` **24 passed**；完整共享 `tsc --noEmit` **退出0**。日志 `outputs/a1-prep-core-before.log`（预期失败）、`a1-prep-core-focused.log`、`a1-prep-core-typecheck.log`；最终复跑日志见manifest。离线工具测试与生成验证的精确结果同样写入主线及manifest，均不是宿主实机结果。

11月6日的两项Excel全量失败已经定位，按Asia/Singapore时间：

| 证据日志 | 范围与结果 | 后续证据 |
| --- | --- | --- |
| `outputs/git-round-excel.log`，11月5日23:59:30→11月6日00:00:32 | 全量147文件：143 passed/1 failed/3 skipped；1853 passed/1 failed/9 skipped。失败 `excelWriteEndToEnd.test.tsx`：⑥确认期间在飞的旧读数：返回后既不弹提示，也不放行旧请求 | 后续定向通过，不能称本轮全量已绿 |
| `outputs/git-round-excel-serial.log`，11月6日07:43:53→07:47:26 | 全量同147文件，`vitest run --maxWorkers=1`；同样1853 passed/1 failed/9 skipped。失败 `folderScopeSafety.test.tsx`：failed selection checks stay in the existing picker, without data reads or a second dialog | 最近可追溯全量仍失败1项 |
| `outputs/git-round-excel-recheck.log`，07:48:35→07:49:12 | 仅上述两文件，119 passed | 是定向证据，非全量 |
| `outputs/batch7-excel-release.txt` | 第七批6文件204 passed（真实App115等），两个构建含tsc通过 | 是目标身份批次证据，非全量 |

审计现有后续Excel测试/构建日志，未发现这两项之后的全量通过记录。本轮不因修改共享测试夹具而重跑两端完整套件；本候选尚无新的全量通过结论。原失败日志保留，不靠重命名或定向替换。下次完整提交/发布前仍需按AGENTS运行双端全测/构建、后端全测/编译；两项授权用例需要当前候选的稳定全量结果。

## 原生放行

详见 [按顺序执行的清单](A1_CONCENTRATED_ACCEPTANCE_2026-11-06.md)。本轮生成36本合成簿及待填证据模板；未取得新Excel/WPS原生证据。WindowsExcel/WPS支持子集仍需身份、只补第三步、WPS公式B、刷新审阅、人工保护、副本清理、真实双窗格竞争。Mac充分目标身份仍是能力缺口，验证明确停止，不能写成同等恢复已实现。A2见 [设计草案](A2_LIFECYCLE_DESIGN_2026-11-06.md)，未实施删除或迁移。
