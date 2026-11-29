# PDF Wandler

Windows-Programm (Electron), das Excel, Word, PowerPoint, Bilder, Text und Webseiten-Dateien originalgetreu in PDF umwandelt.

- Office-Dateien wandelt immer das installierte Microsoft Office selbst um (`worker.ps1`, ein dauerhaft laufender PowerShell-Helfer, Aufträge als Base64-JSON über die Standardeingabe). Nie eine eigene Nachbildung von Word/Excel einbauen. Why: nur Office stellt Kopfzeile, Logo, Schriften und Tabellen 1:1 dar – andere Programme verloren den Kopfbereich (Kundenbeispiel 29.11.2026).
- Word in PowerShell: `Quit()` ohne Argument (mit Argument verlangt PowerShell `[ref]` und der Aufruf scheitert still – Word bleibt unsichtbar offen). PowerPoint nur beenden, wenn es nicht schon vom Nutzer geöffnet war.
- Dateien werden nur lesend geöffnet, Makros sind abgeschaltet, das Original wird nie verändert. Vorhandene PDFs werden nie überschrieben («Name (2).pdf»).
- Bilder, Text und HTML druckt ein unsichtbares Fenster (`printToPDF`), Zusammenfügen macht `pdf-lib`, die Vorschau zeichnet `pdfjs-dist`.
- Jede hinzugefügte Datei wird sofort im Hintergrund in einen Zwischenordner umgewandelt (Vorschau = echtes Ergebnis); der rote Knopf speichert nur noch.
- Oberfläche auf Deutsch, hell und dunkel nach Windows-Einstellung; Aufbau wie die abgenommene Vorschau (Liste links, Vorschau rechts, roter Knopf unten).
- Updates: `electron-updater` mit GitHub-Veröffentlichungen (jeangi71-dev/pdf-wandler). Neue Version: `version` in package.json erhöhen, `npm run dist`, dann `PDF-Wandler-Setup-x.y.z.exe`, die `.blockmap` und `latest.yml` aus `dist\` als Veröffentlichung `vx.y.z` hochladen. Die App lädt sie beim Start und installiert beim Schliessen.
- Prüfen: `powershell -File tools\make-testfiles.ps1` erzeugt Testdateien in `test-out\`; Start mit `--test-shot=<bild.png> --test-save=1 <dateien>` wandelt um, speichert ein Bildschirmfoto und beendet sich.
- Symbol: `powershell -File tools\make-icon.ps1`.
