; LiteOffice installer hooks (included by Tauri's NSIS script).
;
; Adds LiteOffice to the "Open with" list for Office files WITHOUT making it the default
; app. Tauri's built-in fileAssociations set HKCU\Software\Classes\.docx's default value,
; which takes over double-click from Word; this registers an OpenWithProgids entry and an
; Applications key instead, which only offer LiteOffice as a choice.

!define LO_PROGID "LiteOffice.Document"

!macro LO_OPENWITH EXT
  WriteRegStr SHCTX "Software\Classes\.${EXT}\OpenWithProgids" "${LO_PROGID}" ""
  WriteRegStr SHCTX "Software\Classes\Applications\${MAINBINARYNAME}.exe\SupportedTypes" ".${EXT}" ""
!macroend

!macro LO_UN_OPENWITH EXT
  DeleteRegValue SHCTX "Software\Classes\.${EXT}\OpenWithProgids" "${LO_PROGID}"
  DeleteRegKey /ifempty SHCTX "Software\Classes\.${EXT}\OpenWithProgids"
  DeleteRegKey /ifempty SHCTX "Software\Classes\.${EXT}"
!macroend

!macro NSIS_HOOK_POSTINSTALL
  WriteRegStr SHCTX "Software\Classes\${LO_PROGID}" "" "Office document (LiteOffice)"
  WriteRegStr SHCTX "Software\Classes\${LO_PROGID}\DefaultIcon" "" '"$INSTDIR\${MAINBINARYNAME}.exe",0'
  WriteRegStr SHCTX "Software\Classes\${LO_PROGID}\shell\open\command" "" '"$INSTDIR\${MAINBINARYNAME}.exe" "%1"'
  WriteRegStr SHCTX "Software\Classes\Applications\${MAINBINARYNAME}.exe" "FriendlyAppName" "LiteOffice"
  WriteRegStr SHCTX "Software\Classes\Applications\${MAINBINARYNAME}.exe\DefaultIcon" "" '"$INSTDIR\${MAINBINARYNAME}.exe",0'
  WriteRegStr SHCTX "Software\Classes\Applications\${MAINBINARYNAME}.exe\shell\open\command" "" '"$INSTDIR\${MAINBINARYNAME}.exe" "%1"'
  !insertmacro LO_OPENWITH "docx"
  !insertmacro LO_OPENWITH "docm"
  !insertmacro LO_OPENWITH "doc"
  !insertmacro LO_OPENWITH "xlsx"
  !insertmacro LO_OPENWITH "xlsm"
  !insertmacro LO_OPENWITH "xls"
  !insertmacro LO_OPENWITH "csv"
  !insertmacro LO_OPENWITH "pptx"
  !insertmacro LO_OPENWITH "pptm"
  !insertmacro LO_OPENWITH "ppt"
  ; Tell Explorer the associations changed (SHCNE_ASSOCCHANGED).
  System::Call 'shell32::SHChangeNotify(i 0x08000000, i 0, p 0, p 0)'
!macroend

!macro NSIS_HOOK_POSTUNINSTALL
  !insertmacro LO_UN_OPENWITH "docx"
  !insertmacro LO_UN_OPENWITH "docm"
  !insertmacro LO_UN_OPENWITH "doc"
  !insertmacro LO_UN_OPENWITH "xlsx"
  !insertmacro LO_UN_OPENWITH "xlsm"
  !insertmacro LO_UN_OPENWITH "xls"
  !insertmacro LO_UN_OPENWITH "csv"
  !insertmacro LO_UN_OPENWITH "pptx"
  !insertmacro LO_UN_OPENWITH "pptm"
  !insertmacro LO_UN_OPENWITH "ppt"
  DeleteRegKey SHCTX "Software\Classes\${LO_PROGID}"
  DeleteRegKey SHCTX "Software\Classes\Applications\${MAINBINARYNAME}.exe"
  System::Call 'shell32::SHChangeNotify(i 0x08000000, i 0, p 0, p 0)'
!macroend
