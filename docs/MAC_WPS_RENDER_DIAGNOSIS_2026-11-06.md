# Mac WPS 黑屏诊断（尚未定位唯一根因）

用户现场：MacBook Pro 13-inch M1 / 16 GB，macOS Sequoia 15.7.4，WPS 12.1.29182。Mac 本机也黑屏；关闭选表弹层后仍黑；拖窄、拖宽没有改善。选表弹层和宠物能绘制，说明部分前端已有执行与绘制，不能把整页加载失败当作已确认根因。远控采集异常可以排除，单纯宽度刷新问题不再作为首要方向。

已核查：WPS `main.tsx` 导入共享基础样式、WPS 样式、滚动条、外观、对话样式；`.wps-chat-shell.chat-shell` 明确采用主题背景并撑满父容器，没有找到主动将该主容器设黑的规则。存在全页装饰伪元素和嵌套 backdrop-filter/filter 绘制层，是否触发该宿主异常仍待原生对照。`ribbon.ts` 的 1080 默认宽度是已知行为，不因看到宽度代码就将其宣布为根因。

现存旧 arm64 安装包收据：`dist/mac-20261106/build-receipt.json`，SHA-256 `0a7ee34e51848d6141ffe58cfd7d8aa4185eb8091ec49da3f6942ca94104596b`，来源树 `c569095ac5988b9b4aa5cc19d2b0bcf8b25e42fc`；收据明确 `nativeHostAcceptance: not performed`。尚未核实用户 Mac 上正在加载的全部资源与此收据一致。没有生成或发布新的安装包。

## 可回退的 CSS 对照

工具与操作说明：`packaging/mac/render-probe/`。仅显式 apply 时给已知 WPS 前端入口附加一条 CSS 引用，关闭透明模糊、滤镜、壁纸装饰和动画，使用浅色实底。黄色标识暴露其生效情况及网页右边界。所有原 JavaScript 与原样式资产保持字节不变；不调用 API，不读取/写入工作簿、账本或恢复材料，不改 Excel 前端和 WPS 登记。默认 status 为只读。

这不是已证实的修复，也不作为 A1 验收通过证据。Mac 用户只需保存工作、退出 WPS、显式 apply、重开独立空白簿观察，然后 restore 重开作对照；不发送任务，不点击恢复、确认或放弃。

- 纯色恢复且回退复现：继续拆分壁纸、filter 和 backdrop-filter，定位最小触发项后再做正式兼容实现。
- 黄色标识出现仍黑：此组合没有解决问题，继续采集 DOM/视口与宿主引擎证据，不扩大关闭其他功能。
- 黄色标识只到黑块左边：需查网页可绘制视口与原生容器差异。
- 无黄色标识：先核对加载入口/路径/缓存，不能把未生效的测试当作绘制分支失败。

## 验证与限制

`server/tests/test_mac_render_probe.py`：6 项 Git Bash 独立文件夹测试通过。覆盖默认只读、应用、重复应用拒绝、逐字节还原、重复还原、保留原 JS/CSS、升级后拒绝旧备份覆盖、备份被修改拒绝、错误入口/Excel 目录/已有诊断文件拒绝覆盖。Mac 使用 shasum；Windows Bash 使用 sha256sum。初次 Windows 执行缺少 shasum 的失败已定位并修正为应用前发现工具，未触碰安装目录。

Mac 原生 apply/restore、BSD 工具执行、黄色标识及黑屏变化均待验；不以 Windows 夹具测试替代。补丁无需重启后端，不启动服务，不改变冻结 A1 候选或其验收结论。当前 A1 仍未放行，A2 仍只设计。

另外发现但本轮未修改：`wpsAuthorizedTarget.ts` 只将 Windows 驱动器/UNC 路径当作 fileKey，会漏掉 POSIX 绝对路径；这会降低已保存 Mac 簿的身份判定能力。截图是未保存的「工作簿5」，不能直接将该提示归因于 POSIX 路径，也不能用放宽授权来消除提示。
