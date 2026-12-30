; Mail Island - per-user Windows installer (NSIS 3.11 / Modern UI 2)
Unicode true
!include "MUI2.nsh"
!include "LogicLib.nsh"
!include "x64.nsh"

!define APP_NAME "Mail Island"
!define APP_VERSION "10.0.0"
!define APP_EXE "dist\MailIsland.exe"
!define OUT_FILE "dist\MailIsland-Setup-10.0.0.exe"
!define UNINST_KEY "Software\Microsoft\Windows\CurrentVersion\Uninstall\MailIsland"

Name "${APP_NAME} ${APP_VERSION}"
OutFile "${OUT_FILE}"
InstallDir "$LOCALAPPDATA\Programs\Mail Island"
InstallDirRegKey HKCU "Software\MailIsland" "InstallDir"
RequestExecutionLevel user
BrandingText "${APP_NAME} ${APP_VERSION}  ·  本地邮件挂件"

VIProductVersion "10.0.0.0"
VIAddVersionKey /LANG=2052 "ProductName" "${APP_NAME}"
VIAddVersionKey /LANG=2052 "FileDescription" "Mail Island 安装程序"
VIAddVersionKey /LANG=2052 "FileVersion" "${APP_VERSION}"
VIAddVersionKey /LANG=2052 "ProductVersion" "${APP_VERSION}"
VIAddVersionKey /LANG=2052 "OriginalFilename" "MailIsland-Setup-10.0.0.exe"
VIAddVersionKey /LANG=2052 "LegalCopyright" "Mail Island"

!define MUI_ICON "mail_island.ico"
!define MUI_UNICON "mail_island.ico"
!define MUI_WELCOMEFINISHPAGE_BITMAP "installer-welcome.bmp"
!define MUI_ABORTWARNING
!define MUI_WELCOMEPAGE_TITLE "欢迎安装 ${APP_NAME}"
!define MUI_WELCOMEPAGE_TEXT "Mail Island 是一款常驻桌面的邮件提醒挂件。$\r$\n$\r$\n10.0 版实时显示新邮件，托盘可弹验证码通知并一键复制；已修复设置页切换邮箱类型的闪烁，支持邮件详情、可点击链接、尺寸调节与圆角磨砂外观。$\r$\n$\r$\n安装只需当前用户权限，无需管理员账户。点击“下一步”继续。"
!define MUI_DIRECTORYPAGE_TEXT_TOP "请选择 ${APP_NAME} 的安装位置。建议使用默认目录；安装文件只占用约 20 MB。点击“安装”开始。"
!define MUI_INSTFILESPAGE_FINISHHEADER_TEXT "安装完成"
!define MUI_FINISHPAGE_TITLE "Mail Island 已准备就绪"
!define MUI_FINISHPAGE_TEXT "Mail Island ${APP_VERSION} 已安装到你的电脑。$\r$\n$\r$\n可从开始菜单启动；启动后点击右上角“×”会最小化到托盘，在托盘图标菜单中可重新打开或退出。"
!define MUI_FINISHPAGE_RUN "$INSTDIR\MailIsland.exe"
!define MUI_FINISHPAGE_RUN_TEXT "立即运行 Mail Island"

!insertmacro MUI_PAGE_WELCOME
!insertmacro MUI_PAGE_COMPONENTS
!insertmacro MUI_PAGE_DIRECTORY
!insertmacro MUI_PAGE_INSTFILES
!insertmacro MUI_PAGE_FINISH

!define MUI_WELCOMEPAGE_TITLE_3LINES
!insertmacro MUI_UNPAGE_CONFIRM
!insertmacro MUI_UNPAGE_INSTFILES

!insertmacro MUI_LANGUAGE "SimpChinese"

Function .onInit
  ${IfNot} ${RunningX64}
    MessageBox MB_ICONSTOP|MB_OK "Mail Island 需要 64 位 Windows 10 或 Windows 11。"
    Abort
  ${EndIf}
  SetShellVarContext current
FunctionEnd

Function un.onInit
  SetShellVarContext current
FunctionEnd

Function CloseRunningApp
  ; The Tk widget keeps its native top-level window even while hidden to tray.
  FindWindow $0 "TkTopLevel" "${APP_NAME}"
  ${If} $0 != 0
    ${IfNot} ${Silent}
      MessageBox MB_OKCANCEL|MB_ICONQUESTION "检测到 Mail Island 正在运行。安装前需要关闭它，是否继续？" IDOK +2
      Abort
    ${EndIf}
    DetailPrint "正在关闭正在运行的 Mail Island..."
    nsExec::ExecToStack '"$SYSDIR\taskkill.exe" /IM MailIsland.exe /F'
    Pop $0
    Pop $1
    Sleep 700
  ${EndIf}
FunctionEnd

Section "Mail Island 主程序" SecMain
  SectionIn RO
  Call CloseRunningApp
  SetOutPath "$INSTDIR"
  SetOverwrite on
  File "${APP_EXE}"
  File "README.md"
  File "MAILBOX_SETUP_zh.md"
  File "OUTLOOK_SETUP_zh.md"
  File "MailIsland-preview.png"
  File "MailIsland-detail-preview.png"
  File "MailIsland-toast-preview.png"
  File "MailIsland-installer-preview.png"
  WriteUninstaller "$INSTDIR\uninstall.exe"

  ; Per-user registration: visible in Windows Installed apps, no elevation needed.
  WriteRegStr HKCU "Software\MailIsland" "InstallDir" "$INSTDIR"
  WriteRegStr HKCU "${UNINST_KEY}" "DisplayName" "${APP_NAME}"
  WriteRegStr HKCU "${UNINST_KEY}" "DisplayVersion" "${APP_VERSION}"
  WriteRegStr HKCU "${UNINST_KEY}" "Publisher" "${APP_NAME}"
  WriteRegStr HKCU "${UNINST_KEY}" "DisplayIcon" "$INSTDIR\MailIsland.exe,0"
  WriteRegStr HKCU "${UNINST_KEY}" "InstallLocation" "$INSTDIR"
  WriteRegStr HKCU "${UNINST_KEY}" "UninstallString" '"$INSTDIR\uninstall.exe"'
  WriteRegStr HKCU "${UNINST_KEY}" "QuietUninstallString" '"$INSTDIR\uninstall.exe" /S'
  WriteRegDWORD HKCU "${UNINST_KEY}" "NoModify" 1
  WriteRegDWORD HKCU "${UNINST_KEY}" "NoRepair" 1
  WriteRegDWORD HKCU "${UNINST_KEY}" "EstimatedSize" 19700

  CreateDirectory "$SMPROGRAMS\Mail Island"
  CreateShortcut "$SMPROGRAMS\Mail Island\Mail Island.lnk" "$INSTDIR\MailIsland.exe" "" "$INSTDIR\MailIsland.exe" 0 SW_SHOWNORMAL "" "Mail Island 邮件挂件"
  CreateShortcut "$SMPROGRAMS\Mail Island\使用说明.lnk" "$INSTDIR\README.md" "" "$INSTDIR\MailIsland.exe" 0 SW_SHOWNORMAL "" "Mail Island 使用说明"
  CreateShortcut "$SMPROGRAMS\Mail Island\卸载 Mail Island.lnk" "$INSTDIR\uninstall.exe" "" "$INSTDIR\uninstall.exe" 0 SW_SHOWNORMAL "" "卸载 Mail Island"
SectionEnd

Section "创建桌面快捷方式" SecDesktop
  CreateShortcut "$DESKTOP\Mail Island.lnk" "$INSTDIR\MailIsland.exe" "" "$INSTDIR\MailIsland.exe" 0 SW_SHOWNORMAL "" "Mail Island 邮件挂件"
SectionEnd

!insertmacro MUI_FUNCTION_DESCRIPTION_BEGIN
  !insertmacro MUI_DESCRIPTION_TEXT ${SecMain} "安装 Mail Island 主程序、使用说明、界面预览及卸载入口。"
  !insertmacro MUI_DESCRIPTION_TEXT ${SecDesktop} "在桌面创建 Mail Island 的快捷方式，可随时取消勾选。"
!insertmacro MUI_FUNCTION_DESCRIPTION_END

Section "Uninstall"
  ; Close the running application before removing its image and shortcuts.
  FindWindow $0 "TkTopLevel" "${APP_NAME}"
  ${If} $0 != 0
    ${IfNot} ${Silent}
      MessageBox MB_OKCANCEL|MB_ICONQUESTION "检测到 Mail Island 正在运行。卸载前需要关闭它，是否继续？" IDOK +2
      Abort
    ${EndIf}
    nsExec::ExecToStack '"$SYSDIR\taskkill.exe" /IM MailIsland.exe /F'
    Pop $0
    Pop $1
    Sleep 700
  ${EndIf}

  Delete "$DESKTOP\Mail Island.lnk"
  Delete "$SMPROGRAMS\Mail Island\Mail Island.lnk"
  Delete "$SMPROGRAMS\Mail Island\使用说明.lnk"
  Delete "$SMPROGRAMS\Mail Island\卸载 Mail Island.lnk"
  RMDir "$SMPROGRAMS\Mail Island"

  Delete "$INSTDIR\MailIsland.exe"
  Delete "$INSTDIR\README.md"
  Delete "$INSTDIR\MAILBOX_SETUP_zh.md"
  Delete "$INSTDIR\OUTLOOK_SETUP_zh.md"
  Delete "$INSTDIR\MailIsland-preview.png"
  Delete "$INSTDIR\MailIsland-detail-preview.png"
  Delete "$INSTDIR\MailIsland-toast-preview.png"
  Delete "$INSTDIR\MailIsland-installer-preview.png"
  Delete "$INSTDIR\uninstall.exe"
  RMDir "$INSTDIR"

  DeleteRegKey HKCU "${UNINST_KEY}"
  DeleteRegKey HKCU "Software\MailIsland"
  ; Deliberately preserve %APPDATA%\MailIsland: it may contain the user's account configuration.
SectionEnd
