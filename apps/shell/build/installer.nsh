; Keeps the genoffice command line (resources\cli, holding genoffice.cmd and the
; extension-less genoffice for Git Bash) on the installing user's PATH for the
; lifetime of the install. The value is read and written unexpanded
; (REG_EXPAND_SZ) so entries such as %USERPROFILE%\bin survive, and Explorer
; is told about the change so terminals opened afterwards see it.
; electron-builder compiles the script twice (the second pass, with
; BUILD_UNINSTALLER, only produces the uninstaller); an unreferenced function
; in either pass is a warning makensis treats as an error, hence the guards.
!include "WinMessages.nsh"
!include "StrFunc.nsh"
!include "nsProcess.nsh"
!include "LogicLib.nsh"
!include "install-identity.nsh"
!include "windows-associations.nsh"
!include "FileAssociation.nsh"

; Broadcast Environment changes with SMTO_ABORTIFHUNG (matching
; packages/cli/src/install.ts) so hung top-level windows elsewhere on the
; desktop cannot stall install or uninstall for minutes (NSIS's built-in
; SendMessage /TIMEOUT uses SMTO_NORMAL, which waits out the full timeout
; sequentially for every unresponsive window).
!ifndef SMTO_ABORTIFHUNG
  !define SMTO_ABORTIFHUNG 0x0002
!endif
!macro GenOfficeBroadcastEnvironmentChange
  System::Call 'user32::SendMessageTimeoutW(p ${HWND_BROADCAST}, i ${WM_WININICHANGE}, p 0, w "Environment", i ${SMTO_ABORTIFHUNG}, i 5000, p 0)'
!macroend

!macro BigDogKillHelper NAME
  ${nsProcess::FindProcess} "${NAME}" $R0
  ${if} $R0 == 0
    ${nsProcess::KillProcess} "${NAME}" $R0
    Sleep 300
  ${endIf}
!macroend

; electron-builder's stock CHECK_APP_RUNNING runs powershell.exe via nsExec
; (CREATE_NEW_CONSOLE + SW_HIDE); Windows Terminal as default host ignores
; SW_HIDE, so every silent update flashed a PowerShell window. nsProcess does
; the same work in-process. Used by both the installer and the uninstaller.
!ifndef BUILD_UNINSTALLER
Var BigDogForeignPath
!macro BigDogProtectDestination
  !insertmacro BigDogForeignDestination HKCU /currentuser $BigDogForeignPath
  ${If} $BigDogForeignPath == "0"
    !insertmacro BigDogForeignDestination HKLM /allusers $BigDogForeignPath
  ${EndIf}
  ${If} $BigDogForeignPath == "1"
    MessageBox MB_ICONSTOP "The selected folder belongs to GenOffice or an unverified legacy installation. Choose a separate BigDogOffice installation directory." /SD IDOK
    !insertmacro BigDogCleanupMigrationSeed HKCU
    ${If} ${UAC_IsAdmin}
      !insertmacro BigDogCleanupMigrationSeed HKLM
    ${EndIf}
    SetErrorLevel 2
    Quit
  ${EndIf}
!macroend

!macro customInit
  !insertmacro BigDogReadOwnedLegacy HKCU /currentuser $BigDogLegacyUserPath
  !insertmacro BigDogReadOwnedLegacy HKLM /allusers $BigDogLegacyMachinePath
  !insertmacro BigDogSeedOwnedLegacy HKCU $BigDogLegacyUserPath
  ${If} ${UAC_IsAdmin}
    !insertmacro BigDogSeedOwnedLegacy HKLM $BigDogLegacyMachinePath
  ${EndIf}
  !insertmacro initMultiUser
  !ifndef INSTALL_MODE_PER_ALL_USERS
    !ifndef ONE_CLICK
      ; Normal elevation handles a verified legacy machine install.
      ${If} $BigDogLegacyMachinePath != ""
      ${AndIf} $hasPerUserInstallation == "0"
      ${AndIf} $hasPerMachineInstallation == "0"
        StrCpy $hasPerMachineInstallation "1"
        StrCpy $installMode "all"
      ${EndIf}
    !endif
  !endif
  !insertmacro BigDogProtectDestination
!macroend

!macro customInstallMode
  ${If} $BigDogLegacyMachinePath != ""
  ${AndIf} $BigDogLegacyUserPath == ""
  ${AndIf} $hasPerUserInstallation == "0"
    StrCpy $isForceMachineInstall "1"
  ${ElseIf} $BigDogLegacyUserPath != ""
  ${AndIf} $BigDogLegacyMachinePath == ""
  ${AndIf} $hasPerMachineInstallation == "0"
    StrCpy $isForceCurrentInstall "1"
  ${EndIf}
!macroend

!macro customPageAfterChangeDir
  Page custom BigDogCheckDirectoryPage
  Function BigDogCheckDirectoryPage
    !insertmacro BigDogProtectDestination
    Abort
  FunctionEnd
!macroend

!define MUI_CUSTOMFUNCTION_ABORT BigDogAbortMigration
!macro customHeader
  Function BigDogAbortMigration
    !insertmacro BigDogCleanupMigrationSeed HKCU
    ${If} ${UAC_IsAdmin}
      !insertmacro BigDogCleanupMigrationSeed HKLM
    ${EndIf}
  FunctionEnd
  Function .onInstFailed
    Call BigDogAbortMigration
  FunctionEnd
!macroend
!endif

!macro customCheckAppRunning
  !ifndef BUILD_UNINSTALLER
    !insertmacro BigDogProtectDestination
  !endif
  ${nsProcess::FindProcess} "${APP_EXECUTABLE_FILENAME}" $R0
  ${if} $R0 == 0
    ${if} ${isUpdated}
      ; let the app finish quitting on its own
      Sleep 1000
      Goto genofficeStopApp
    ${endIf}
    MessageBox MB_OKCANCEL|MB_ICONEXCLAMATION "$(appRunning)" /SD IDOK IDOK genofficeStopApp
    Quit

    genofficeStopApp:
    DetailPrint "$(appClosing)"
    ${nsProcess::CloseProcess} "${APP_EXECUTABLE_FILENAME}" $R0
    Sleep 300
    StrCpy $R1 0

    genofficeWaitLoop:
      IntOp $R1 $R1 + 1
      ${nsProcess::FindProcess} "${APP_EXECUTABLE_FILENAME}" $R0
      ${if} $R0 == 0
        Sleep 1000
        ${nsProcess::KillProcess} "${APP_EXECUTABLE_FILENAME}" $R0
        ${nsProcess::FindProcess} "${APP_EXECUTABLE_FILENAME}" $R0
        ${if} $R0 == 0
          DetailPrint `Waiting for "${PRODUCT_NAME}" to close.`
          Sleep 2000
        ${else}
          Goto genofficeAppClosed
        ${endIf}
      ${else}
        Goto genofficeAppClosed
      ${endIf}
      ${if} $R1 > 1
        MessageBox MB_RETRYCANCEL|MB_ICONEXCLAMATION "$(appCannotBeClosed)" /SD IDCANCEL IDRETRY genofficeWaitLoop
        Quit
      ${else}
        Goto genofficeWaitLoop
      ${endIf}
    genofficeAppClosed:
  ${endIf}
  ; the stock macro closed every process under $INSTDIR; a killed app can
  ; orphan its helpers, which keep their binaries locked
  !insertmacro BigDogKillHelper "bigdogoffice-xlsx-sidecar.exe"
  !insertmacro BigDogKillHelper "bigdogoffice-win-ocr.exe"
  ${nsProcess::Unload}
!macroend

!define GENOFFICE_PATH_MAX 7900

; Scope templates to our ProgIDs (electron-builder uses fileAssociations.name).
; A shared .ext\ShellNew would overwrite Office/WPS templates. OOXML files
; must be copied from valid packages, never created with NullFile.
!macro BigDogRegisterShellNew EXT PROGID
  WriteRegStr SHELL_CONTEXT "Software\Classes\.${EXT}\${PROGID}\ShellNew" "FileName" "$INSTDIR\resources\shell-new\blank.${EXT}"
!macroend

!macro BigDogUnregisterShellNew EXT PROGID
  ; Only remove our own registration, including when uninstalling for an update.
  ReadRegStr $0 SHELL_CONTEXT "Software\Classes\.${EXT}\${PROGID}\ShellNew" "FileName"
  ${If} $0 == "$INSTDIR\resources\shell-new\blank.${EXT}"
    DeleteRegKey SHELL_CONTEXT "Software\Classes\.${EXT}\${PROGID}\ShellNew"
    DeleteRegKey /ifempty SHELL_CONTEXT "Software\Classes\.${EXT}\${PROGID}"
  ${EndIf}
!macroend

!macro customInstall
  ; New files and the new uninstall identity exist before migration is committed.
  ${If} $installMode == "all"
    !insertmacro BigDogCommitLegacyMigration HKLM /allusers
  ${Else}
    !insertmacro BigDogCommitLegacyMigration HKCU /currentuser
  ${EndIf}
  !insertmacro BigDogRegisterCapabilities
  !insertmacro BigDogAssociationRows BigDogRegisterAssociation
  ; Remove the old template entry only if its file is actually ours.
  !insertmacro BigDogUnregisterShellNew "docx" "Word Document"
  !insertmacro BigDogUnregisterShellNew "xlsx" "Excel Workbook"
  !insertmacro BigDogUnregisterShellNew "pptx" "PowerPoint Presentation"
  !insertmacro BigDogRegisterShellNew "docx" "BigDogOffice.docx"
  !insertmacro BigDogRegisterShellNew "xlsx" "BigDogOffice.xlsx"
  !insertmacro BigDogRegisterShellNew "pptx" "BigDogOffice.pptx"
  !insertmacro UPDATEFILEASSOC
  !insertmacro BigDogCleanupMigrationSeed HKCU
  ${If} ${UAC_IsAdmin}
    !insertmacro BigDogCleanupMigrationSeed HKLM
  ${EndIf}
!macroend

!macro customUnInstall
  Push "$INSTDIR\resources\cli"
  Call un.GenOfficeRemoveFromUserPath
  Push $0
  !insertmacro BigDogUnregisterShellNew "docx" "BigDogOffice.docx"
  !insertmacro BigDogUnregisterShellNew "xlsx" "BigDogOffice.xlsx"
  !insertmacro BigDogUnregisterShellNew "pptx" "BigDogOffice.pptx"
  Pop $0
  !insertmacro BigDogAssociationRows BigDogUnregisterAssociation
  ${IfNot} ${isUpdated}
    ; Old user-selected ProgIDs may still refer to our last release. Remove
    ; only the aliases whose open command is still this installation.
    !insertmacro BigDogAssociationRows BigDogUnregisterLegacyDefault
    !insertmacro BigDogAssociationRows BigDogUnregisterLegacyClass
  ${EndIf}
  !insertmacro BigDogUnregisterCapabilities
  !insertmacro UPDATEFILEASSOC
!macroend

!ifdef BUILD_UNINSTALLER
${UnStrStr}
${UnStrRep}

Function un.GenOfficeRemoveFromUserPath
  Exch $0 ; directory
  Push $1
  Push $2
  ReadRegStr $1 HKCU "Environment" "Path"
  StrCmp $1 "" done
  ${UnStrStr} $2 ";$1;" ";$0;"
  StrCmp $2 "" done
  StrCpy $1 ";$1;"
  ${UnStrRep} $1 $1 ";$0;" ";"
  ; strip the sentinels added above
  StrCpy $1 $1 -1
  StrCpy $1 $1 "" 1
  WriteRegExpandStr HKCU "Environment" "Path" $1
  !insertmacro GenOfficeBroadcastEnvironmentChange
done:
  Pop $2
  Pop $1
  Pop $0
FunctionEnd
!endif
