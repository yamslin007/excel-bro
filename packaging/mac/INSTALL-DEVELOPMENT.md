# Excel Bro macOS 内部测试包

本包包含 Excel/WPS 双端资源，但**没有 Developer ID 签名和 Apple 公证**。
PyInstaller 对运行时的 ad-hoc 签名、localhost HTTPS 证书、SHA-256 文件都不能代替它们。
包生成成功和运行时自检通过不代表 Gatekeeper 认可，也不代表双宿主实机验收通过。

没有 Apple Developer Program 账号时，当前只能交付此类内部测试包。
`Excel-Bro-Setup-0.1.0-arm64.pkg` 旧产物也属于这一类别，不能凭名称当作正式发行包。

如由项目维护者本人在测试 Mac 上选择安装：

1. 确认包来自本项目的预期构建，用 `shasum -a 256 <包文件>` 与同次构建的 `.sha256` 比较。
2. 双击包；遇到“Apple无法验证是否包含恶意软件”，先点“完成”。
3. 打开“系统设置 → 隐私与安全性”，找到这个包对应的拦截记录，手动选择“仍要打开”，再按系统提示确认。
4. 若没有该入口，或系统提示软件会损害电脑、已损坏、签名异常，应停下记录提示；不要通过关闭全局安全检查或批量清除隔离属性解决。

这是由测试者决定的单个文件手动批准，不会把包变成已公证的正式版本；右键“打开”不能保证在所有macOS版本上继续安装。
依据：[Apple：在Mac上安全地打开App](https://support.apple.com/102445)。

正式分发仍缺：Developer ID Application签署运行时及所含原生代码、Developer ID Installer签署pkg、Apple公证Accepted、stapler附票并验证，以及Gatekeeper安装评估与真实Mac双宿主验收。本仓库尚未实现这条正式签名发布流水线，release模式会停止，不会回退到未签名包。
