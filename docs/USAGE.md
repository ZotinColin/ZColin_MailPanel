# MailPanel 使用说明

## 安装、修复与卸载

1. 使用 Windows 10/11、经典 Outlook x86 或 x64、.NET Framework 4.8 和 [Microsoft Edge WebView2 运行时](https://developer.microsoft.com/microsoft-edge/webview2/)。先在经典 Outlook 配好邮箱。新版 Outlook 不支持本加载项。
2. 保存正在编辑的邮件，正常退出 Outlook。双击安装包，按提示完成安装。仅安装到当前 Windows 用户，无须管理员权限、编译器或 PowerShell。此版本未签名，受管设备请遵守组织的软件安装和加载项策略。
3. 重新打开经典 Outlook。在 **开始 → MailPanel → 邮件检索** 进入，或先点击原生搜索框，再在 **搜索 → MailPanel** 打开。加载项使用 [Outlook 功能区与快捷菜单接口](https://learn.microsoft.com/office/vba/outlook/how-to/office-fluent-ui-extensibility/implementing-the-iribbonextensibility-interface)，保留原生搜索框行为。主入口排在“响应”组之后，实际位置随窗口宽度和功能区设置变化。
4. 首次使用会为当前配置建立本地索引。点底栏左侧的同步状态可检查进度、查看读取受限情况或立即更新。索引开始后可以关闭检索窗口，保持 Outlook 运行。

**升级或修复**　退出 Outlook 后重新运行安装包。安装器识别 Outlook 位数，将新文件写入独立目录，核对程序集后切换注册项。注册过程中遇到错误会尝试恢复先前的注册和文件。安装完成只表示已注册，仍需启动 Outlook 确认加载。

**卸载**　退出 Outlook，在 Windows 设置 → 应用 → 已安装的应用中卸载“ZColin MailPanel · Outlook 加载项”。即使已移除 Outlook，仍可卸载加载项。默认保留索引、窗口偏好和 WebView2 用户数据。若需清除本地副本，可在卸载后自行删除下文的 MailPanel 数据目录。

**窗口未显示内容**　界面启动超时、页面加载失败或显示进程退出时，点击“重新加载”。如果再次失败，请记录面板上的阶段和错误码，并检查 WebView2 运行时。

**未显示按钮**　检查经典 Outlook 的“文件 → 选项 → 加载项 → 管理 COM 加载项”，以及“禁用项目”和“慢速和已禁用的 COM 加载项”。安装器不会改动禁用或故障记录、企业策略，也不会关闭 Outlook 进程。

## 检索与阅读

- 搜索当前 Outlook 配置中的邮箱、缓存账户和已挂载的归档 PST。跳过各邮箱的[系统“已删除邮件”文件夹](https://learn.microsoft.com/office/vba/api/outlook.store.getdefaultfolder)、其下所有子文件夹以及搜索文件夹。不会自行挂载文件，也不搜索附件内部内容。
- 按 `Ctrl+F` 聚焦。输入关键词或更改筛选条件会自动查询本地索引，中文输入法选字完成后再查。按 Enter 立即搜索，按 Esc 可取消查询。主搜索框匹配主题、正文、发件人、收件人或抄送。默认最多展示 1,000 封，可在“更多筛选”中改为 2,000 或 5,000 封。
- 邮箱变化在下一次同步后生效。点击底部状态栏的 **立即更新** 可提前核对。移入“已删除邮件”或直接彻底删除的邮件会移出索引。归档移动后只显示新位置，复制到归档且仍保留原件时，两份都可查。归档库需已挂载并可供 Outlook 读取。
- 点击结果预览，双击或按 Enter 打开原件。可以拖动分隔线，双击复位。窄窗口用返回按钮在列表和阅读页间切换。
- 点击常用文档、图片和邮件附件的名称可打开，右侧下载图标用于另存为。打开范围包括 PDF、DOCX、XLSX、PPTX、常用位图、TXT、CSV、MSG 和 EML。其他格式仅提供另存为。文件操作使用 [Windows 附件管理器](https://learn.microsoft.com/windows/win32/api/shobjidl_core/nn-shobjidl_core-iattachmentexecute)，受 Outlook 权限和系统策略限制。
- “导出 MSG”请 Outlook 保存原始邮件。批量模式可跨页选择、全选本次返回的结果、停止和重试。重名文件自动编号，失败和尚未导出的项目保留勾选。
- 正文、附件和邮件头分开读取。纯文本不可用时尝试同一邮件上的 MAPI 文本和可读 HTML。正文不可用时保留可访问的标题等字段并标记受限。整封邮件被拒绝时，若 Outlook 列表仍提供主题，可按主题检索。原件也打不开时请核对权限或邮件是否已移动。部分邮箱、文件夹、邮件或附件不可用时，其他可用内容仍可使用。

[更多筛选界面](filters.png)

## 克隆成草稿

在 MailPanel 检索结果里右键目标邮件，选择 **克隆成草稿**。也可以选中一封邮件，点击预览区右上角的 **克隆成草稿**。窄窗口下，先单击结果进入预览。

[检索结果右键菜单](menu.png)

在 Outlook 原生邮件列表中右键单封邮件，或使用“开始”、阅读窗口和撰写窗口里的同名命令。Outlook 入口在索引完成前也可使用。

![按地址组选择，虚构数据预览](draft.png)

每次可单独选择收件人、抄送和可见密送，默认全不选。界面只显示各组地址条数，通讯组按一个地址计。取消时不会新建草稿。

确认后，MailPanel 按[原邮件格式](https://learn.microsoft.com/office/vba/api/outlook.mailitem.bodyformat)复制 HTML、RTF 或纯文本正文，保留主题、内嵌图片及附件。保存后从草稿箱[重新读取](https://learn.microsoft.com/office/vba/api/outlook.namespace.getitemfromid)并打开编辑。如果提示已保存但无法打开，请直接查看草稿箱，避免重复克隆。旧版已丢失格式的草稿需从原邮件重新克隆。

带附件的 RTF、嵌入邮件等需要由 Outlook 处理的项目，会使用 Outlook 的[转发功能](https://learn.microsoft.com/office/vba/api/outlook.mailitem.forward%28method%29)创建未发送的副本，再还原原件主题和正文。这一步可能触发其他加载项的转发检查。克隆会清除代发、指定回复地址和回执请求，不会自动发送。请在编辑窗口核对发件账户、收件人和附件。受权限保护、S/MIME 加密或签名的邮件，以及无法按原格式读取正文或复制附件的项目无法克隆。

## 本机数据与限制

数据目录为 `%LOCALAPPDATA%\ZColin\MailPanel`。每个 Outlook 配置单独建库。

| 子目录或文件 | 用途 |
| --- | --- |
| `Addin-<标识>` | 当前版本的加载项、依赖和卸载程序 |
| `Index\` | SQLite FTS5 索引，包含可读正文、地址、主题和摘要，未额外加密 |
| `WebView2\`、`width.txt` | WebView2 用户数据和分栏比例 |
| `Attachments\` | 用户打开附件时的临时副本，加载项退出时尝试清理，仍被占用的文件可能暂留 |

索引不保存原始 HTML 或附件文件。预览采用无脚本沙箱，仅按需显示可读取的 CID 位图，阻止外部资源。克隆时复制的普通附件及预览图片使用当前用户的临时目录，操作完毕尝试删除。请按邮件敏感程度管理本机数据和备份。

加载项在 Outlook 启动后分批核对邮件列表，每轮完成约 5 分钟后再次检查。每轮先核对所有可用文件夹，再读取新增、变更或上次读取失败的邮件。删除和归档后，已打开的结果列表会自动刷新。文件夹核对中断或邮箱断开时暂时隐藏相关结果，保留索引供下次核对。单封超过约 200 万字符的正文或受限邮件可能只有部分字段可检索。退出 Outlook 后同步停止。

清理仅针对本地检索库，不修改 Outlook 原邮件。索引启用 [SQLite 与 FTS5 删除清理](https://sqlite.org/fts5.html#the_secure_delete_configuration_option)，不负责清除独立导出的文件、临时附件或系统备份。
