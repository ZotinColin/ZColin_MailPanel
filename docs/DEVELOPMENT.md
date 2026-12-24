# MailPanel 开发与构建

- `addin/` 包含 COM 生命周期、Ribbon、Outlook 操作、分批索引和窗口。Outlook 对象仅由宿主 STA 使用，SQLite 读写任务在线程池运行。
- `ui/` 是嵌入 DLL 的本地界面。`node scripts/prepare-bridge.mjs --preview` 生成可直接打开的 `build/preview.html`，只使用虚构数据。在预览地址末尾加 `#draft` 可查看独立草稿窗口。正式资源 `build/panel.html` 嵌入程序集，WebView2 只允许从内存加载该文档。
- `setup/` 包含按用户安装的 NSIS 脚本和仅在安装或卸载期间执行的维护程序。ProgID 为 `ZColin.MailPanel`，注册范围在 HKCU。
- 版本来源为 `internal/buildinfo/version.json`。修改后运行 `node scripts/prepare-bridge.mjs`。每次发布递增一次补丁版本，加载项发生变更时同步递增其补丁版本。

在 Windows 上准备 Python 3.9+、Node.js 20+、.NET Framework 4.8 的 C# 编译器、NSIS 3，运行 `python scripts/build.py`。Linux 下可使用 Mono、NSIS、Python 3、Node.js 运行 `python3 scripts/build.py`，需系统 SQLite 3.42 或更高版本，支持 FTS5 trigram 和 secure-delete。构建脚本从 NuGet 取得固定版本的 WebView2 SDK 和 SQLite 二进制文件并校验 SHA-256。输出位于 `dist/`。

Linux 上可运行 `MAILPANEL_STA_TEST=1 xvfb-run -a python3 scripts/build.py` 追加模拟宿主消息循环测试。Windows 上安装 WebView2 运行时后，在 PowerShell 设置 `$env:MAILPANEL_WEBVIEW_TEST="1"`，运行 `python scripts/build.py --test-only` 可验证两个面板的加载、画面和草稿交互，无须安装 Outlook。自动化覆盖范围和待验证项见 [验收清单](WINDOWS_ACCEPTANCE.md)。

推送与应用版本一致的 `vX.Y.Z` 标签后，GitHub Actions 在 Windows 上使用 .NET Framework 编译器构建。测试程序直接引用待打包的 DLL，使用模拟邮箱验证同步、检索、草稿与实际 WebView2 窗口。打包后解压核对 DLL 和许可证，再将安装包与同名 `.sha256` 发布到 GitHub Releases。Linux 下的构建仅供开发验证。
