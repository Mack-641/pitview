; Pitview installer hooks (included by Tauri's NSIS script).
;
; Adds Pitview to the "Open with" list for Office files WITHOUT making it the default
; app. Tauri's built-in fileAssociations set HKCU\Software\Classes\.docx's default value,
; which takes over double-click from Word; this registers an OpenWithProgids entry and an
; Applications key instead, which only offer Pitview as a choice.

!define PV_PROGID "Pitview.Document"

!macro PV_OPENWITH EXT
  WriteRegStr SHCTX "Software\Classes\.${EXT}\OpenWithProgids" "${PV_PROGID}" ""
  WriteRegStr SHCTX "Software\Classes\Applications\${MAINBINARYNAME}.exe\SupportedTypes" ".${EXT}" ""
!macroend

!macro PV_UN_OPENWITH EXT
  DeleteRegValue SHCTX "Software\Classes\.${EXT}\OpenWithProgids" "${PV_PROGID}"
  DeleteRegKey /ifempty SHCTX "Software\Classes\.${EXT}\OpenWithProgids"
  DeleteRegKey /ifempty SHCTX "Software\Classes\.${EXT}"
!macroend

!macro NSIS_HOOK_POSTINSTALL
  WriteRegStr SHCTX "Software\Classes\${PV_PROGID}" "" "Office document (Pitview)"
  WriteRegStr SHCTX "Software\Classes\${PV_PROGID}\DefaultIcon" "" '"$INSTDIR\${MAINBINARYNAME}.exe",0'
  WriteRegStr SHCTX "Software\Classes\${PV_PROGID}\shell\open\command" "" '"$INSTDIR\${MAINBINARYNAME}.exe" "%1"'
  WriteRegStr SHCTX "Software\Classes\Applications\${MAINBINARYNAME}.exe" "FriendlyAppName" "Pitview"
  WriteRegStr SHCTX "Software\Classes\Applications\${MAINBINARYNAME}.exe\DefaultIcon" "" '"$INSTDIR\${MAINBINARYNAME}.exe",0'
  WriteRegStr SHCTX "Software\Classes\Applications\${MAINBINARYNAME}.exe\shell\open\command" "" '"$INSTDIR\${MAINBINARYNAME}.exe" "%1"'
  !insertmacro PV_OPENWITH "docx"
  !insertmacro PV_OPENWITH "docm"
  !insertmacro PV_OPENWITH "doc"
  !insertmacro PV_OPENWITH "xlsx"
  !insertmacro PV_OPENWITH "xlsm"
  !insertmacro PV_OPENWITH "xls"
  !insertmacro PV_OPENWITH "csv"
  !insertmacro PV_OPENWITH "pptx"
  !insertmacro PV_OPENWITH "pptm"
  !insertmacro PV_OPENWITH "ppt"
  ; Tell Explorer the associations changed (SHCNE_ASSOCCHANGED).
  System::Call 'shell32::SHChangeNotify(i 0x08000000, i 0, p 0, p 0)'
!macroend

!macro NSIS_HOOK_POSTUNINSTALL
  !insertmacro PV_UN_OPENWITH "docx"
  !insertmacro PV_UN_OPENWITH "docm"
  !insertmacro PV_UN_OPENWITH "doc"
  !insertmacro PV_UN_OPENWITH "xlsx"
  !insertmacro PV_UN_OPENWITH "xlsm"
  !insertmacro PV_UN_OPENWITH "xls"
  !insertmacro PV_UN_OPENWITH "csv"
  !insertmacro PV_UN_OPENWITH "pptx"
  !insertmacro PV_UN_OPENWITH "pptm"
  !insertmacro PV_UN_OPENWITH "ppt"
  DeleteRegKey SHCTX "Software\Classes\${PV_PROGID}"
  DeleteRegKey SHCTX "Software\Classes\Applications\${MAINBINARYNAME}.exe"
  System::Call 'shell32::SHChangeNotify(i 0x08000000, i 0, p 0, p 0)'
!macroend
