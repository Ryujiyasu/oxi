; Start-menu entries for the three editors (setup.exe; the .msi gets the same
; from shortcuts.wxs). Each starts the one app at its editor (`--app=...`, read
; in src/main.rs), so the suite looks like Word / Excel / PowerPoint from the
; Start menu while the engine and the installer stay single. They sit beside
; the app's own entry, wherever the installer put that one.

!macro OXI_EDITOR_SHORTCUT_DIR
  ${If} $AppStartMenuFolder == ""
    StrCpy $R9 "$SMPROGRAMS"
  ${Else}
    StrCpy $R9 "$SMPROGRAMS\$AppStartMenuFolder"
  ${EndIf}
!macroend

!macro NSIS_HOOK_POSTINSTALL
  !insertmacro OXI_EDITOR_SHORTCUT_DIR
  CreateDirectory "$R9"
  CreateShortcut "$R9\Oxidocs.lnk" "$INSTDIR\${MAINBINARYNAME}.exe" "--app=docs" "$INSTDIR\${MAINBINARYNAME}.exe" 0
  CreateShortcut "$R9\Oxicells.lnk" "$INSTDIR\${MAINBINARYNAME}.exe" "--app=sheets" "$INSTDIR\${MAINBINARYNAME}.exe" 0
  CreateShortcut "$R9\Oxislides.lnk" "$INSTDIR\${MAINBINARYNAME}.exe" "--app=slides" "$INSTDIR\${MAINBINARYNAME}.exe" 0
!macroend

!macro NSIS_HOOK_PREUNINSTALL
  !insertmacro MUI_STARTMENU_GETFOLDER Application $AppStartMenuFolder
  !insertmacro OXI_EDITOR_SHORTCUT_DIR
  Delete "$R9\Oxidocs.lnk"
  Delete "$R9\Oxicells.lnk"
  Delete "$R9\Oxislides.lnk"
!macroend
