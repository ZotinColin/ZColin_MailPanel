Unicode true
RequestExecutionLevel user
ManifestDPIAware true
!include "MUI2.nsh"
!include "LogicLib.nsh"
!include "..\build\version.nsh"
Name "ZColin MailPanel"
OutFile "..\dist\MailPanel-${VERSION}-Setup.exe"
BrandingText "MailPanel ${VERSION}   ·   BY ZotinColin"
SetCompressor /SOLID lzma
VIProductVersion "${VERSION}.0"
VIAddVersionKey "ProductName" "ZColin MailPanel"
VIAddVersionKey "FileDescription" "MailPanel · Outlook 加载项安装程序"
VIAddVersionKey "FileVersion" "${VERSION}"
VIAddVersionKey "LegalCopyright" "ZotinColin"
!define MUI_ABORTWARNING
!define MUI_WELCOMEPAGE_TITLE "MailPanel · Outlook 加载项"
!define MUI_WELCOMEPAGE_TEXT "在经典 Outlook 中检索邮件、导出 MSG 和克隆草稿。$\r$\n$\r$\n请先保存邮件并退出 Outlook。安装仅对当前 Windows 用户生效。再次运行可更新或修复，保留本地邮件索引。"
!insertmacro MUI_PAGE_WELCOME
!insertmacro MUI_PAGE_INSTFILES
!define MUI_FINISHPAGE_TEXT "打开经典 Outlook，在“开始”或“搜索”选项卡中选择“邮件检索”。首次启动将为当前 Outlook 配置建立本地索引。$\r$\n$\r$\n如需卸载，请打开 Windows 设置中的“已安装的应用”。"
!insertmacro MUI_PAGE_FINISH
!define MUI_UNCONFIRMPAGE_TEXT_TOP "请先退出经典 Outlook。卸载会移除当前用户的 MailPanel 加载项和注册项，保留本地索引与偏好设置。"
!insertmacro MUI_UNPAGE_CONFIRM
!insertmacro MUI_UNPAGE_INSTFILES
!insertmacro MUI_LANGUAGE "SimpChinese"

Function .onInit
  ReadRegDWORD $0 HKLM "SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full" "Release"
  ${If} $0 < 528040
    MessageBox MB_ICONSTOP "请先安装 .NET Framework 4.8 或更高版本。"
    Abort
  ${EndIf}
FunctionEnd

!macro RunMaintenance action
  File "..\build\Maintenance.exe"
  ClearErrors
  ExecWait '"$PLUGINSDIR\Maintenance.exe" ${action}' $0
  ${If} ${Errors}
  ${OrIf} $0 != 0
    SetErrorLevel 1
    Abort "操作未完成，请检查环境后重试。"
  ${EndIf}
!macroend

Section
  InitPluginsDir
  SetOutPath "$PLUGINSDIR"
  File "..\build\payload\ZColin.MailPanel.dll"
  File "..\build\payload\Microsoft.Web.WebView2.Core.dll"
  File "..\build\payload\Microsoft.Web.WebView2.WinForms.dll"
  File "..\build\payload\LICENSE.txt"
  File "..\build\payload\WebView2.LICENSE.txt"
  File "..\build\payload\WebView2.NOTICE.txt"
  File "..\build\payload\SQLite.LICENSE.txt"
  SetOutPath "$PLUGINSDIR\x86"
  File "..\build\payload\x86\MailPanelSQLite.dll"
  File "..\build\payload\x86\WebView2Loader.dll"
  SetOutPath "$PLUGINSDIR\x64"
  File "..\build\payload\x64\MailPanelSQLite.dll"
  File "..\build\payload\x64\WebView2Loader.dll"
  SetOutPath "$PLUGINSDIR"
  WriteUninstaller "$PLUGINSDIR\Uninstall.exe"
  !insertmacro RunMaintenance install
SectionEnd

Section "Uninstall"
  InitPluginsDir
  SetOutPath "$PLUGINSDIR"
  !insertmacro RunMaintenance uninstall
SectionEnd
