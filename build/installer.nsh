; Persönliche Installation für Nicole. Keine Fragen: immer nur für den angemeldeten Benutzer, fester Ordner.

!include "getProcessInfo.nsh"
Var pid

!macro customInstallMode
  StrCpy $isForceCurrentInstall "1"
!macroend

; Aktualisierung: Das Programm ruft die Installation unsichtbar auf (/S). Unsichtbar wusste aber niemand,
; dass gerade rund eine Minute lang etwas läuft – wer das Programm zu früh wieder öffnete, brach sie ab.
; Darum zeigt die Aktualisierung immer ein Fenster mit Fortschritt.
!macro customInit
  ${if} ${isUpdated}
    SetSilent normal
  ${endif}
!macroend

!macro customWelcomePage
  !insertmacro skipPageIfUpdated
  !define MUI_WELCOMEPAGE_TITLE "Hallo Nicole!"
  !define MUI_WELCOMEPAGE_TEXT "Gleich zieht deine eigene PDF-Maschine auf deinen Computer ein.$\r$\n$\r$\nDu musst nichts einstellen. Einmal drücken, kurz zurücklehnen, fertig."
  !define MUI_PAGE_CUSTOMFUNCTION_SHOW nicoleWelcomeShow
  !insertmacro MUI_PAGE_WELCOME
  Function nicoleWelcomeShow
    GetDlgItem $0 $HWNDPARENT 1
    SendMessage $0 ${WM_SETTEXT} 0 "STR:Okay, los"
  FunctionEnd
!macroend

!macro customPageAfterChangeDir
  !define MUI_PAGE_HEADER_TEXT "Nicole zieht ein …"
  !define MUI_PAGE_HEADER_SUBTEXT "Einen Moment, die PDF-Maschine wird aufgestellt."
  !define MUI_INSTFILESPAGE_FINISHHEADER_TEXT "Willkommen zu Hause"
  !define MUI_INSTFILESPAGE_FINISHHEADER_SUBTEXT "Alles steht an seinem Platz."
  !define MUI_PAGE_CUSTOMFUNCTION_SHOW nicoleInstShow
  Function nicoleInstShow
    SetDetailsView show
    ${if} ${isUpdated}
      !insertmacro MUI_HEADER_TEXT "Die neue Version wird eingerichtet …" "Das dauert etwa eine Minute. Das Fenster schliesst sich von selbst."
      BringToFront
    ${endif}
  FunctionEnd
!macroend

!macro customCheckAppRunning
  !ifndef BUILD_UNINSTALLER
    ${IfNot} ${Silent}
      SetDetailsPrint both
      DetailPrint "Die Kisten werden ausgepackt …"
      Sleep 900
      DetailPrint "Alles findet seinen Platz …"
      SetDetailsPrint none
    ${EndIf}
  !endif
  !insertmacro IS_POWERSHELL_AVAILABLE
  !insertmacro _CHECK_APP_RUNNING
!macroend

!macro customFiles_x64
  ${IfNot} ${Silent}
    SetDetailsPrint both
    DetailPrint "Die PDF-Maschine wird aufgestellt …"
    Sleep 900
    DetailPrint "Ein kurzer Probelauf …"
    Sleep 900
    SetDetailsPrint none
  ${EndIf}
!macroend

!macro customInstall
  !insertmacro nicoleMenu ".xlsx"
  !insertmacro nicoleMenu ".xls"
  !insertmacro nicoleMenu ".xlsm"
  !insertmacro nicoleMenu ".csv"
  !insertmacro nicoleMenu ".docx"
  !insertmacro nicoleMenu ".doc"
  !insertmacro nicoleMenu ".rtf"
  !insertmacro nicoleMenu ".pptx"
  !insertmacro nicoleMenu ".ppt"
  !insertmacro nicoleMenu ".jpg"
  !insertmacro nicoleMenu ".jpeg"
  !insertmacro nicoleMenu ".png"
  !insertmacro nicoleMenu ".txt"
  ${IfNot} ${Silent}
    SetDetailsPrint both
    ${if} ${isUpdated}
      DetailPrint "Fertig. Die neue Version ist eingerichtet."
      Sleep 900
    ${else}
      DetailPrint "Das Symbol kommt auf den Desktop …"
      Sleep 900
      DetailPrint "Alles bereit. Viel Freude damit, Nicole!"
      Sleep 700
    ${endif}
  ${EndIf}
!macroend

!macro customFinishPage
  Function StartApp
    ${if} ${isUpdated}
      StrCpy $1 "--updated"
    ${else}
      StrCpy $1 ""
    ${endif}
    ${StdUtils.ExecShellAsUser} $0 "$launchLink" "open" "$1"
  FunctionEnd
  ; Nach einer Aktualisierung keine Schlussseite: Fenster zu, und das Programm öffnet sich wieder,
  ; wenn «Jetzt aktualisieren» gedrückt wurde (--force-run). Wurde es nur geschlossen, bleibt es zu.
  Function nicoleFinishPre
    ${if} ${isUpdated}
      ${if} ${isForceRun}
        HideWindow
        Call StartApp
      ${endif}
      Quit
    ${endif}
  FunctionEnd
  !define MUI_PAGE_CUSTOMFUNCTION_PRE nicoleFinishPre
  !define MUI_FINISHPAGE_TITLE "Geschafft, Nicole!"
  !define MUI_FINISHPAGE_TEXT "Deine PDF-Maschine steht bereit, das Symbol liegt auf dem Desktop.$\r$\n$\r$\nFür die Taskleiste: Rechtsklick auf das laufende Programm, dann «An Taskleiste anheften»."
  !define MUI_FINISHPAGE_RUN
  !define MUI_FINISHPAGE_RUN_FUNCTION "StartApp"
  !define MUI_FINISHPAGE_RUN_TEXT "«Nicole wandelt um» jetzt starten"
  !define MUI_FINISHPAGE_BUTTON "Juhu, fertig"
  !insertmacro MUI_PAGE_FINISH
!macroend

; Rechtsklick im Explorer: «In PDF umwandeln (Nicole wandelt um)»
!macro nicoleMenu EXT
  WriteRegStr HKCU "Software\Classes\SystemFileAssociations\${EXT}\shell\NicoleWandeltUm" "" "In PDF umwandeln (Nicole wandelt um)"
  WriteRegStr HKCU "Software\Classes\SystemFileAssociations\${EXT}\shell\NicoleWandeltUm" "Icon" "$appExe"
  WriteRegStr HKCU "Software\Classes\SystemFileAssociations\${EXT}\shell\NicoleWandeltUm\command" "" '"$appExe" --umwandeln "%1"'
!macroend
!macro nicoleMenuOff EXT
  DeleteRegKey HKCU "Software\Classes\SystemFileAssociations\${EXT}\shell\NicoleWandeltUm"
!macroend
!macro customUnInstall
  !insertmacro nicoleMenuOff ".xlsx"
  !insertmacro nicoleMenuOff ".xls"
  !insertmacro nicoleMenuOff ".xlsm"
  !insertmacro nicoleMenuOff ".csv"
  !insertmacro nicoleMenuOff ".docx"
  !insertmacro nicoleMenuOff ".doc"
  !insertmacro nicoleMenuOff ".rtf"
  !insertmacro nicoleMenuOff ".pptx"
  !insertmacro nicoleMenuOff ".ppt"
  !insertmacro nicoleMenuOff ".jpg"
  !insertmacro nicoleMenuOff ".jpeg"
  !insertmacro nicoleMenuOff ".png"
  !insertmacro nicoleMenuOff ".txt"
!macroend
