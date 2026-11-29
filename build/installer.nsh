; Persönliche Installation für Nicole. Keine Fragen: immer nur für den angemeldeten Benutzer, fester Ordner.

!include "getProcessInfo.nsh"
Var pid

!macro customInstallMode
  StrCpy $isForceCurrentInstall "1"
!macroend

!macro customWelcomePage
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
  ${IfNot} ${Silent}
    SetDetailsPrint both
    DetailPrint "Das Symbol kommt auf den Desktop …"
    Sleep 900
    DetailPrint "Alles bereit. Viel Freude damit, Nicole!"
    Sleep 700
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
  !define MUI_FINISHPAGE_TITLE "Geschafft, Nicole!"
  !define MUI_FINISHPAGE_TEXT "Deine PDF-Maschine steht bereit, das Symbol liegt auf dem Desktop.$\r$\n$\r$\nFür die Taskleiste: Rechtsklick auf das laufende Programm, dann «An Taskleiste anheften»."
  !define MUI_FINISHPAGE_RUN
  !define MUI_FINISHPAGE_RUN_FUNCTION "StartApp"
  !define MUI_FINISHPAGE_RUN_TEXT "«Nicole wandelt um» jetzt starten"
  !define MUI_FINISHPAGE_BUTTON "Juhu, fertig"
  !insertmacro MUI_PAGE_FINISH
!macroend
