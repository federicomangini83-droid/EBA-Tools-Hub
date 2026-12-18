!include "MUI2.nsh"
!include "x64.nsh"

!define UNINSTALL_KEY "Software\Microsoft\Windows\CurrentVersion\Uninstall\FlatDataModelCreator"
Name "Flat Data Model Creator ${APP_VERSION}"
OutFile "${ARTIFACT}"
InstallDir "$LOCALAPPDATA\Programs\FlatDataModelCreator"
RequestExecutionLevel user
SetCompressor zlib
VIProductVersion "${APP_VERSION}.0"
VIAddVersionKey "ProductName" "Flat Data Model Creator"
VIAddVersionKey "FileDescription" "Flat Data Model Creator installer for the current user"
VIAddVersionKey "FileVersion" "${APP_VERSION}"
VIAddVersionKey "LegalCopyright" "EBA Tools Hub contributors"
!insertmacro MUI_PAGE_WELCOME
!insertmacro MUI_PAGE_INSTFILES
!insertmacro MUI_PAGE_FINISH
!insertmacro MUI_UNPAGE_CONFIRM
!insertmacro MUI_UNPAGE_INSTFILES
!insertmacro MUI_LANGUAGE "English"

Function .onInit
  ${IfNot} ${RunningX64}
    MessageBox MB_OK|MB_ICONSTOP "Flat Data Model Creator requires 64-bit Windows." /SD IDOK
    Abort
  ${EndIf}
  SetRegView 64
  SetShellVarContext current
  ReadRegStr $0 HKCU "${UNINSTALL_KEY}" "InstallLocation"
  ${If} $0 != ""
  ${AndIf} $0 != "$INSTDIR"
    MessageBox MB_OK|MB_ICONSTOP "First uninstall the copy at $0." /SD IDOK
    Abort
  ${EndIf}
  ${If} ${FileExists} "$INSTDIR\*.*"
  ${AndIf} $0 != "$INSTDIR"
    MessageBox MB_OK|MB_ICONSTOP "The installation folder is not empty: $INSTDIR" /SD IDOK
    Abort
  ${EndIf}
  ${If} ${FileExists} "$SMPROGRAMS\Flat Data Model Creator.lnk"
  ${AndIf} $0 != "$INSTDIR"
    MessageBox MB_OK|MB_ICONSTOP "A Start menu shortcut already exists. Setup cannot continue." /SD IDOK
    Abort
  ${EndIf}
FunctionEnd

Section
  SetOutPath "$INSTDIR"
  SetOverwrite on
  File "${BUNDLE}\FlatDataModelCreator.exe"
  File "${BUNDLE}\THIRD-PARTY-NOTICES.txt"
  WriteUninstaller "$INSTDIR\Uninstall.exe"
  CreateShortcut "$SMPROGRAMS\Flat Data Model Creator.lnk" "$INSTDIR\FlatDataModelCreator.exe"
  WriteRegStr HKCU "${UNINSTALL_KEY}" "DisplayName" "Flat Data Model Creator"
  WriteRegStr HKCU "${UNINSTALL_KEY}" "DisplayVersion" "${APP_VERSION}"
  WriteRegStr HKCU "${UNINSTALL_KEY}" "InstallLocation" "$INSTDIR"
  WriteRegStr HKCU "${UNINSTALL_KEY}" "DisplayIcon" "$INSTDIR\FlatDataModelCreator.exe"
  WriteRegStr HKCU "${UNINSTALL_KEY}" "UninstallString" '"$INSTDIR\Uninstall.exe"'
  WriteRegDWORD HKCU "${UNINSTALL_KEY}" "NoModify" 1
  WriteRegDWORD HKCU "${UNINSTALL_KEY}" "NoRepair" 1
SectionEnd

Section "Uninstall"
  SetRegView 64
  SetShellVarContext current
  ReadRegStr $0 HKCU "${UNINSTALL_KEY}" "InstallLocation"
  ${If} $0 != "$INSTDIR"
    MessageBox MB_OK|MB_ICONSTOP "This installation folder is not registered: $INSTDIR" /SD IDOK
    Abort
  ${EndIf}
  Delete "$INSTDIR\FlatDataModelCreator.exe"
  ${If} ${FileExists} "$INSTDIR\FlatDataModelCreator.exe"
    MessageBox MB_OK|MB_ICONSTOP "Close Flat Data Model Creator before uninstalling it." /SD IDOK
    Abort
  ${EndIf}
  Delete "$INSTDIR\THIRD-PARTY-NOTICES.txt"
  Delete "$SMPROGRAMS\Flat Data Model Creator.lnk"
  DeleteRegKey HKCU "${UNINSTALL_KEY}"
  Delete "$INSTDIR\Uninstall.exe"
  RMDir "$INSTDIR"
SectionEnd
