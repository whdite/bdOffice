; BigDogOffice's one-time installer identity transition.
; The old GUID was shared with another product. Never execute its uninstaller.
; The names below are overridable by the isolated NSIS regression harness.
!ifndef BIGDOG_LEGACY_INSTALL_KEY
  !define BIGDOG_LEGACY_INSTALL_KEY "Software\1ece084f-9421-5efe-a4ac-d7f537691850"
!endif
!ifndef BIGDOG_LEGACY_UNINSTALL_KEY
  !define BIGDOG_LEGACY_UNINSTALL_KEY "Software\Microsoft\Windows\CurrentVersion\Uninstall\1ece084f-9421-5efe-a4ac-d7f537691850"
!endif
!define BIGDOG_MIGRATION_SEED "BigDogLegacyInstallLocationPending"

!ifndef BUILD_UNINSTALLER
  Var BigDogLegacyUserPath
  Var BigDogLegacyMachinePath
  Var BigDogLegacySelectedPath
!endif

; All ownership markers must agree. OUT is a dedicated global variable,
; not one of the preserved scratch registers.
!macro BigDogReadOwnedLegacy ROOT SCOPE OUT
  Push $R0
  Push $R1
  Push $R2
  Push $R3
  Push $R4
  Push $R5
  StrCpy ${OUT} ""
  ReadRegStr $R0 ${ROOT} "${BIGDOG_LEGACY_INSTALL_KEY}" InstallLocation
  ReadRegStr $R1 ${ROOT} "${BIGDOG_LEGACY_UNINSTALL_KEY}" UninstallString
  ReadRegStr $R2 ${ROOT} "${BIGDOG_LEGACY_UNINSTALL_KEY}" DisplayName
  ReadRegStr $R3 ${ROOT} "${BIGDOG_LEGACY_UNINSTALL_KEY}" DisplayVersion
  ReadRegStr $R4 ${ROOT} "${BIGDOG_LEGACY_INSTALL_KEY}" ShortcutName
  ${If} $R0 != ""
  ${AndIf} $R3 != ""
  ${AndIf} $R2 == "${PRODUCT_NAME} $R3"
  ${AndIf} $R4 == "${PRODUCT_NAME}"
    GetFullPathName $R0 "$R0"
    StrCpy $R5 '"$R0\Uninstall bigdogoffice.exe" ${SCOPE}'
    ${If} $R1 == $R5
    ${AndIf} ${FileExists} "$R0\bigdogoffice.exe"
    ${AndIf} ${FileExists} "$R0\Uninstall bigdogoffice.exe"
    ${AndIf} ${FileExists} "$R0\resources\app.asar"
    ${AndIfNot} ${FileExists} "$R0\genoffice.exe"
      StrCpy ${OUT} "$R0"
    ${EndIf}
  ${EndIf}
  Pop $R5
  Pop $R4
  Pop $R3
  Pop $R2
  Pop $R1
  Pop $R0
!macroend

; Seed ONLY the new install-location key, never an uninstall string.
; The stock mode/directory selection recovers custom install paths; a
; crash-left pending seed is revalidated before it can be reused.
!macro BigDogSeedOwnedLegacy ROOT OWNED_PATH
  Push $R0
  Push $R1
  Push $R2
  ReadRegStr $R0 ${ROOT} "${INSTALL_REGISTRY_KEY}" InstallLocation
  ReadRegStr $R1 ${ROOT} "${UNINSTALL_REGISTRY_KEY}" UninstallString
  ReadRegStr $R2 ${ROOT} "${INSTALL_REGISTRY_KEY}" "${BIGDOG_MIGRATION_SEED}"
  ${If} $R1 == ""
  ${AndIf} $R2 != ""
  ${AndIf} $R0 == $R2
  ${AndIf} $R2 != ${OWNED_PATH}
    DeleteRegValue ${ROOT} "${INSTALL_REGISTRY_KEY}" InstallLocation
    DeleteRegValue ${ROOT} "${INSTALL_REGISTRY_KEY}" "${BIGDOG_MIGRATION_SEED}"
    DeleteRegKey /ifempty ${ROOT} "${INSTALL_REGISTRY_KEY}"
    StrCpy $R0 ""
  ${EndIf}
  ${If} ${OWNED_PATH} != ""
  ${AndIf} $R0 == ""
  ${AndIf} $R1 == ""
    ClearErrors
    WriteRegStr ${ROOT} "${INSTALL_REGISTRY_KEY}" "${BIGDOG_MIGRATION_SEED}" "${OWNED_PATH}"
    ${IfNot} ${Errors}
      ClearErrors
      WriteRegStr ${ROOT} "${INSTALL_REGISTRY_KEY}" InstallLocation "${OWNED_PATH}"
      ${If} ${Errors}
        DeleteRegValue ${ROOT} "${INSTALL_REGISTRY_KEY}" "${BIGDOG_MIGRATION_SEED}"
        DeleteRegKey /ifempty ${ROOT} "${INSTALL_REGISTRY_KEY}"
      ${EndIf}
    ${EndIf}
  ${EndIf}
  Pop $R2
  Pop $R1
  Pop $R0
!macroend

; Clean only our provisional marker, never a completed installation.
!macro BigDogCleanupMigrationSeed ROOT
  Push $R0
  Push $R1
  Push $R2
  ReadRegStr $R0 ${ROOT} "${INSTALL_REGISTRY_KEY}" InstallLocation
  ReadRegStr $R1 ${ROOT} "${UNINSTALL_REGISTRY_KEY}" UninstallString
  ReadRegStr $R2 ${ROOT} "${INSTALL_REGISTRY_KEY}" "${BIGDOG_MIGRATION_SEED}"
  ${If} $R1 == ""
  ${AndIf} $R2 != ""
    ${If} $R0 == $R2
      DeleteRegValue ${ROOT} "${INSTALL_REGISTRY_KEY}" InstallLocation
    ${EndIf}
    DeleteRegValue ${ROOT} "${INSTALL_REGISTRY_KEY}" "${BIGDOG_MIGRATION_SEED}"
    DeleteRegKey /ifempty ${ROOT} "${INSTALL_REGISTRY_KEY}"
  ${EndIf}
  Pop $R2
  Pop $R1
  Pop $R0
!macroend

; Commit after new files and new registry receipts exist. Re-read ownership
; of the old shared entry; preserve it if it now points at GenOffice.
!macro BigDogCommitLegacyMigration ROOT SCOPE
  !insertmacro BigDogReadOwnedLegacy ${ROOT} ${SCOPE} $BigDogLegacySelectedPath
  Push $R0
  Push $R1
  Push $R2
  ReadRegStr $R0 ${ROOT} "${INSTALL_REGISTRY_KEY}" InstallLocation
  ReadRegStr $R1 ${ROOT} "${UNINSTALL_REGISTRY_KEY}" UninstallString
  StrCpy $R2 '"$INSTDIR\Uninstall bigdogoffice.exe" ${SCOPE}'
  ${If} $R0 == $INSTDIR
  ${AndIf} $R1 == $R2
    ${If} $BigDogLegacySelectedPath != ""
    ${AndIf} $BigDogLegacySelectedPath == $INSTDIR
      DeleteRegKey ${ROOT} "${BIGDOG_LEGACY_UNINSTALL_KEY}"
      DeleteRegKey ${ROOT} "${BIGDOG_LEGACY_INSTALL_KEY}"
      DetailPrint "Migrated the previous BigDogOffice installation identity."
    ${EndIf}
    DeleteRegValue ${ROOT} "${INSTALL_REGISTRY_KEY}" "${BIGDOG_MIGRATION_SEED}"
  ${EndIf}
  Pop $R2
  Pop $R1
  Pop $R0
!macroend

; A registered old location with no verified owner must never become the
; destination of an in-place upgrade. OUT is a dedicated global variable.
!macro BigDogForeignDestination ROOT SCOPE OUT
  Push $R0
  Push $R1
  Push $R2
  !insertmacro BigDogReadOwnedLegacy ${ROOT} ${SCOPE} $BigDogLegacySelectedPath
  ReadRegStr $R0 ${ROOT} "${BIGDOG_LEGACY_INSTALL_KEY}" InstallLocation
  StrCpy ${OUT} "0"
  GetFullPathName $R1 "$INSTDIR"
  ${If} ${FileExists} "$R1\genoffice.exe"
    StrCpy ${OUT} "1"
  ${ElseIf} $R0 != ""
    GetFullPathName $R2 "$R0"
    ${If} $R1 == $R2
    ${AndIf} $BigDogLegacySelectedPath != $R2
      StrCpy ${OUT} "1"
    ${EndIf}
  ${EndIf}
  Pop $R2
  Pop $R1
  Pop $R0
!macroend
