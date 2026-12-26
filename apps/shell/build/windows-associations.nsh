; Windows associations owned by BigDogOffice, not the upstream generic
; ProgIDs. Never overwrite a foreign default or Windows UserChoice.
!ifndef BIGDOG_CLASSES_ROOT
  !define BIGDOG_CLASSES_ROOT "Software\Classes"
!endif
!ifndef BIGDOG_CAPABILITIES_KEY
  !define BIGDOG_CAPABILITIES_KEY "Software\BigDogOffice\Capabilities"
!endif
!ifndef BIGDOG_REGISTERED_APPS_KEY
  !define BIGDOG_REGISTERED_APPS_KEY "Software\RegisteredApplications"
!endif

!macro BigDogRegisterCapabilities
  WriteRegStr SHELL_CONTEXT "${BIGDOG_CAPABILITIES_KEY}" "ApplicationName" "${PRODUCT_NAME}"
  WriteRegStr SHELL_CONTEXT "${BIGDOG_CAPABILITIES_KEY}" "ApplicationDescription" "BigDogOffice document editor"
  WriteRegStr SHELL_CONTEXT "${BIGDOG_CAPABILITIES_KEY}" "ApplicationIcon" "$INSTDIR\bigdogoffice.exe,0"
  WriteRegStr SHELL_CONTEXT "${BIGDOG_REGISTERED_APPS_KEY}" "BigDogOffice" "${BIGDOG_CAPABILITIES_KEY}"
!macroend

!macro BigDogUnregisterCapabilities
  Push $R0
  ReadRegStr $R0 SHELL_CONTEXT "${BIGDOG_CAPABILITIES_KEY}" "ApplicationIcon"
  ${If} $R0 == "$INSTDIR\bigdogoffice.exe,0"
    ReadRegStr $R0 SHELL_CONTEXT "${BIGDOG_REGISTERED_APPS_KEY}" "BigDogOffice"
    ${If} $R0 == "${BIGDOG_CAPABILITIES_KEY}"
      DeleteRegValue SHELL_CONTEXT "${BIGDOG_REGISTERED_APPS_KEY}" "BigDogOffice"
    ${EndIf}
    DeleteRegKey SHELL_CONTEXT "${BIGDOG_CAPABILITIES_KEY}"
  ${EndIf}
  Pop $R0
!macroend

!macro BigDogReadMergedClass OUT KEY VALUE
  !ifdef BIGDOG_TEST_CLASSES
    ReadRegStr ${OUT} HKCU "${BIGDOG_CLASSES_ROOT}\${KEY}" "${VALUE}"
  !else
    ReadRegStr ${OUT} HKCR "${KEY}" "${VALUE}"
  !endif
!macroend

!macro BigDogAssociationRows ACTION
  !insertmacro ${ACTION} "docx" "docx" "Word Document" "1"
  ; Import-only formats. Offer Open With without claiming the default.
  !insertmacro ${ACTION} "wps" "docx" "WPS Writer Document" "0"
  !insertmacro ${ACTION} "et" "xlsx" "WPS Spreadsheets Workbook" "0"
  !insertmacro ${ACTION} "dps" "pptx" "WPS Presentation" "0"
  !insertmacro ${ACTION} "doc" "docx" "Word 97-2003 Document" "0"
  !insertmacro ${ACTION} "dot" "docx" "Word 97-2003 Template" "0"
  !insertmacro ${ACTION} "xlsx" "xlsx" "Excel Workbook" "1"
  !insertmacro ${ACTION} "xlsm" "xlsx" "Excel Macro-Enabled Workbook" "1"
  !insertmacro ${ACTION} "pptx" "pptx" "PowerPoint Presentation" "1"
  !insertmacro ${ACTION} "ppt" "pptx" "PowerPoint 97-2003 Presentation" "0"
  !insertmacro ${ACTION} "xls" "xlsx" "Excel 97-2003 Workbook" "1"
  !insertmacro ${ACTION} "xlsb" "xlsx" "Excel Binary Workbook" "0"
  !insertmacro ${ACTION} "csv" "xlsx" "CSV Document" "1"
  !insertmacro ${ACTION} "tsv" "xlsx" "TSV Document" "1"
  !insertmacro ${ACTION} "ods" "xlsx" "OpenDocument Spreadsheet" "1"
  !insertmacro ${ACTION} "ots" "xlsx" "OpenDocument Spreadsheet Template" "1"
  !insertmacro ${ACTION} "odt" "docx" "OpenDocument Text" "1"
  !insertmacro ${ACTION} "ott" "docx" "OpenDocument Text Template" "1"
  !insertmacro ${ACTION} "hwpx" "docx" "Hancom HWPX Document" "1"
  !insertmacro ${ACTION} "hwp" "docx" "Hancom HWP Document" "1"
  !insertmacro ${ACTION} "odp" "pptx" "OpenDocument Presentation" "1"
  !insertmacro ${ACTION} "otp" "pptx" "OpenDocument Presentation Template" "1"
  !insertmacro ${ACTION} "pdf" "pdf" "PDF Document" "1"
  !insertmacro ${ACTION} "md" "md" "Markdown Document" "1"
  !insertmacro ${ACTION} "markdown" "md" "Markdown Document" "1"
  !insertmacro ${ACTION} "txt" "txt" "Text Document" "0"
  !insertmacro ${ACTION} "json" "json" "JSON Document" "0"
  !insertmacro ${ACTION} "html" "html" "HTML Document" "1"
  !insertmacro ${ACTION} "htm" "html" "HTML Document" "1"
!macroend

!macro BigDogRegisterAssociation EXT ICON LEGACY MAY_DEFAULT
  Push $R0
  Push $R1
  Push $R2
  !insertmacro BigDogReadMergedClass $R0 ".${EXT}" ""
  !insertmacro BigDogReadMergedClass $R1 "${LEGACY}\shell\open\command" ""
  StrCpy $R2 '"$INSTDIR\bigdogoffice.exe" "%1"'
  WriteRegNone SHELL_CONTEXT "${BIGDOG_CLASSES_ROOT}\.${EXT}\OpenWithProgids" "BigDogOffice.${EXT}"
  WriteRegStr SHELL_CONTEXT "${BIGDOG_CLASSES_ROOT}\BigDogOffice.${EXT}" "" "${PRODUCT_NAME} ${LEGACY}"
  WriteRegStr SHELL_CONTEXT "${BIGDOG_CLASSES_ROOT}\BigDogOffice.${EXT}\DefaultIcon" "" "$INSTDIR\resources\file-icons\${ICON}.ico,0"
  WriteRegStr SHELL_CONTEXT "${BIGDOG_CLASSES_ROOT}\BigDogOffice.${EXT}\shell" "" "open"
  WriteRegStr SHELL_CONTEXT "${BIGDOG_CLASSES_ROOT}\BigDogOffice.${EXT}\shell\open" "" "Open with ${PRODUCT_NAME}"
  WriteRegStr SHELL_CONTEXT "${BIGDOG_CLASSES_ROOT}\BigDogOffice.${EXT}\shell\open\command" "" "$R2"
  WriteRegStr SHELL_CONTEXT "${BIGDOG_CAPABILITIES_KEY}\FileAssociations" ".${EXT}" "BigDogOffice.${EXT}"
  ${If} "${MAY_DEFAULT}" == "1"
    ${If} $R0 == ""
      WriteRegStr SHELL_CONTEXT "${BIGDOG_CLASSES_ROOT}\.${EXT}" "" "BigDogOffice.${EXT}"
    ${ElseIf} $R0 == "${LEGACY}"
      ; Older electron-builder wrote the executable without quotes. Match
      ; its entire command (and the quoted form), never a substring.
      ${If} $R1 == $R2
      ${OrIf} $R1 == '$INSTDIR\bigdogoffice.exe "%1"'
        WriteRegStr SHELL_CONTEXT "${BIGDOG_CLASSES_ROOT}\.${EXT}" "" "BigDogOffice.${EXT}"
      ${EndIf}
    ${EndIf}
  ${EndIf}
  Pop $R2
  Pop $R1
  Pop $R0
!macroend

!macro BigDogUnregisterAssociation EXT ICON LEGACY MAY_DEFAULT
  Push $R0
  Push $R1
  Push $R2
  ReadRegStr $R0 SHELL_CONTEXT "${BIGDOG_CLASSES_ROOT}\BigDogOffice.${EXT}\shell\open\command" ""
  StrCpy $R2 '"$INSTDIR\bigdogoffice.exe" "%1"'
  ${If} $R0 == $R2
    ReadRegStr $R1 SHELL_CONTEXT "${BIGDOG_CLASSES_ROOT}\.${EXT}" ""
    ${If} $R1 == "BigDogOffice.${EXT}"
      DeleteRegValue SHELL_CONTEXT "${BIGDOG_CLASSES_ROOT}\.${EXT}" ""
    ${EndIf}
    DeleteRegValue SHELL_CONTEXT "${BIGDOG_CLASSES_ROOT}\.${EXT}\OpenWithProgids" "BigDogOffice.${EXT}"
    DeleteRegKey SHELL_CONTEXT "${BIGDOG_CLASSES_ROOT}\BigDogOffice.${EXT}"
  ${EndIf}
  Pop $R2
  Pop $R1
  Pop $R0
!macroend

; Preserve legacy aliases during the upgrade (the signed Windows UserChoice
; cannot be rewritten). On removal clean defaults and then shared aliases,
; but only where the old open command still points at this BigDogOffice.
!macro BigDogUnregisterLegacyDefault EXT ICON LEGACY MAY_DEFAULT
  Push $R0
  Push $R1
  ReadRegStr $R0 SHELL_CONTEXT "${BIGDOG_CLASSES_ROOT}\${LEGACY}\shell\open\command" ""
  ${If} $R0 == '"$INSTDIR\bigdogoffice.exe" "%1"'
  ${OrIf} $R0 == '$INSTDIR\bigdogoffice.exe "%1"'
    DeleteRegValue SHELL_CONTEXT "${BIGDOG_CLASSES_ROOT}\.${EXT}\OpenWithProgids" "${LEGACY}"
    ReadRegStr $R1 SHELL_CONTEXT "${BIGDOG_CLASSES_ROOT}\.${EXT}" ""
    ${If} $R1 == "${LEGACY}"
      DeleteRegValue SHELL_CONTEXT "${BIGDOG_CLASSES_ROOT}\.${EXT}" ""
    ${EndIf}
  ${EndIf}
  Pop $R1
  Pop $R0
!macroend
!macro BigDogUnregisterLegacyClass EXT ICON LEGACY MAY_DEFAULT
  Push $R0
  ReadRegStr $R0 SHELL_CONTEXT "${BIGDOG_CLASSES_ROOT}\${LEGACY}\shell\open\command" ""
  ${If} $R0 == '"$INSTDIR\bigdogoffice.exe" "%1"'
  ${OrIf} $R0 == '$INSTDIR\bigdogoffice.exe "%1"'
    DeleteRegKey SHELL_CONTEXT "${BIGDOG_CLASSES_ROOT}\${LEGACY}"
  ${EndIf}
  Pop $R0
!macroend

; A shared .ext\ShellNew would overwrite Office/WPS templates. OOXML files
; must be copied from valid packages, never created with NullFile.
!macro BigDogRegisterShellNew EXT PROGID
  Push $0
  ReadRegStr $0 HKCU "${BIGDOG_CLASSES_ROOT}\BigDogOffice.QuickActions" "New-${EXT}"
  ${If} $0 != "off"
  ${OrIf} $installMode == "all"
    WriteRegStr SHELL_CONTEXT "${BIGDOG_CLASSES_ROOT}\.${EXT}\${PROGID}\ShellNew" "FileName" "$INSTDIR\resources\shell-new\blank.${EXT}"
  ${EndIf}
  Pop $0
!macroend

!macro BigDogUnregisterShellNew EXT PROGID
  ; Only remove our own registration, including when uninstalling for an update.
  ReadRegStr $0 SHELL_CONTEXT "${BIGDOG_CLASSES_ROOT}\.${EXT}\${PROGID}\ShellNew" "FileName"
  ${If} $0 == "$INSTDIR\resources\shell-new\blank.${EXT}"
    DeleteRegKey SHELL_CONTEXT "${BIGDOG_CLASSES_ROOT}\.${EXT}\${PROGID}\ShellNew"
    DeleteRegKey /ifempty SHELL_CONTEXT "${BIGDOG_CLASSES_ROOT}\.${EXT}\${PROGID}"
  ${EndIf}
!macroend

; Menu registrations are per-user. Preserve them during an in-place update.
!macro BigDogRemoveExplorerVerb PARENT SUFFIX
  ReadRegStr $0 HKCU "${BIGDOG_CLASSES_ROOT}\${PARENT}\shell\BigDogOffice.QuickActions${SUFFIX}" "BigDogOwner"
  ${If} $0 == "$INSTDIR\bigdogoffice.exe"
    DeleteRegKey HKCU "${BIGDOG_CLASSES_ROOT}\${PARENT}\shell\BigDogOffice.QuickActions${SUFFIX}"
  ${EndIf}
!macroend

!macro BigDogRemoveExplorerMenu PARENT
  !insertmacro BigDogRemoveExplorerVerb "${PARENT}" ""
!macroend

!macro BigDogRemoveExplorerMenus
  Push $0
  !insertmacro BigDogRemoveExplorerVerb "Directory\Background" ".01-docx"
  !insertmacro BigDogRemoveExplorerVerb "Directory\Background" ".02-xlsx"
  !insertmacro BigDogRemoveExplorerVerb "Directory\Background" ".03-pptx"
  !insertmacro BigDogRemoveExplorerMenu "SystemFileAssociations\.docx"
  !insertmacro BigDogRemoveExplorerMenu "SystemFileAssociations\.doc"
  !insertmacro BigDogRemoveExplorerMenu "SystemFileAssociations\.odt"
  !insertmacro BigDogRemoveExplorerMenu "SystemFileAssociations\.wps"
  !insertmacro BigDogRemoveExplorerMenu "SystemFileAssociations\.dotx"
  !insertmacro BigDogRemoveExplorerMenu "SystemFileAssociations\.xlsx"
  !insertmacro BigDogRemoveExplorerMenu "SystemFileAssociations\.csv"
  !insertmacro BigDogRemoveExplorerMenu "SystemFileAssociations\.tsv"
  !insertmacro BigDogRemoveExplorerMenu "SystemFileAssociations\.xls"
  !insertmacro BigDogRemoveExplorerMenu "SystemFileAssociations\.xlsb"
  !insertmacro BigDogRemoveExplorerMenu "SystemFileAssociations\.ods"
  !insertmacro BigDogRemoveExplorerMenu "SystemFileAssociations\.et"
  !insertmacro BigDogRemoveExplorerMenu "SystemFileAssociations\.xltx"
  !insertmacro BigDogRemoveExplorerMenu "SystemFileAssociations\.pptx"
  !insertmacro BigDogRemoveExplorerMenu "SystemFileAssociations\.ppt"
  !insertmacro BigDogRemoveExplorerMenu "SystemFileAssociations\.odp"
  !insertmacro BigDogRemoveExplorerMenu "SystemFileAssociations\.dps"
  !insertmacro BigDogRemoveExplorerMenu "SystemFileAssociations\.potx"
  !insertmacro BigDogRemoveExplorerMenu "SystemFileAssociations\.pdf"
  !insertmacro BigDogRemoveExplorerMenu "SystemFileAssociations\.md"
  !insertmacro BigDogRemoveExplorerMenu "SystemFileAssociations\.html"
  ReadRegStr $0 HKCU "${BIGDOG_CLASSES_ROOT}\BigDogOffice.QuickActions" "BigDogOwner"
  ${If} $0 == "$INSTDIR\bigdogoffice.exe"
    DeleteRegKey HKCU "${BIGDOG_CLASSES_ROOT}\BigDogOffice.QuickActions"
  ${EndIf}
  Pop $0
!macroend
