; Adds "Compare with SheetMerge" to the Explorer right-click menu for .xlsx and
; .xlsm files (per user, no admin rights needed). Selecting two or three files and
; choosing it opens them all in one window: your copy, their copy, the original.
!macro customInstall
  WriteRegStr HKCU "Software\Classes\SystemFileAssociations\.xlsx\shell\SheetMerge.Compare" "" "Compare with SheetMerge"
  WriteRegStr HKCU "Software\Classes\SystemFileAssociations\.xlsx\shell\SheetMerge.Compare" "Icon" '"$INSTDIR\${APP_EXECUTABLE_FILENAME}",0'
  WriteRegStr HKCU "Software\Classes\SystemFileAssociations\.xlsx\shell\SheetMerge.Compare\command" "" '"$INSTDIR\${APP_EXECUTABLE_FILENAME}" "%1"'
  WriteRegStr HKCU "Software\Classes\SystemFileAssociations\.xlsm\shell\SheetMerge.Compare" "" "Compare with SheetMerge"
  WriteRegStr HKCU "Software\Classes\SystemFileAssociations\.xlsm\shell\SheetMerge.Compare" "Icon" '"$INSTDIR\${APP_EXECUTABLE_FILENAME}",0'
  WriteRegStr HKCU "Software\Classes\SystemFileAssociations\.xlsm\shell\SheetMerge.Compare\command" "" '"$INSTDIR\${APP_EXECUTABLE_FILENAME}" "%1"'
!macroend

!macro customUnInstall
  DeleteRegKey HKCU "Software\Classes\SystemFileAssociations\.xlsx\shell\SheetMerge.Compare"
  DeleteRegKey HKCU "Software\Classes\SystemFileAssociations\.xlsm\shell\SheetMerge.Compare"
!macroend
