# Sonderfaelle aus dem Alltag: Datei gleichzeitig in Office offen, sehr langer Pfad, fremde Schriftzeichen.
# Laesst Word und Excel mit je einer geoeffneten Datei laufen und gibt deren Prozess-Nummern aus (zum spaeteren Schliessen).
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$k = Join-Path $root 'test-out\korpus'
$s = Join-Path $root 'test-out\sonder'
if (Test-Path $s) { cmd /c "rd /s /q `"\\?\$s`"" | Out-Null }
New-Item -ItemType Directory -Force $s | Out-Null
Copy-Item "$k\20 Rechnung Kopf Logo.docx" "$s\A In Word offen.docx"
Copy-Item "$k\01 Rechnung Logo.xlsx" "$s\B In Excel offen.xlsx"
Copy-Item "$k\20 Rechnung Kopf Logo.docx" "$s\C Ünïcödé 日本語 Ελληνικά.docx"
Copy-Item "$k\01 Rechnung Logo.xlsx" "$s\D Wird nachher geaendert.xlsx"
$long = $s
foreach ($i in 1..5) { $long = Join-Path $long ('Sehr langer Ordnername Nummer ' + $i + ' mit vielen Zeichen und Umlauten äöü') }
[IO.Directory]::CreateDirectory('\\?\' + $long) | Out-Null
[IO.File]::Copy("$k\01 Rechnung Logo.xlsx", '\\?\' + (Join-Path $long 'E Langer Pfad.xlsx'))
[IO.File]::Copy("$k\20 Rechnung Kopf Logo.docx", '\\?\' + (Join-Path $long 'F Langer Pfad.docx'))
"Langer Pfad: " + (Join-Path $long 'E Langer Pfad.xlsx').Length + " Zeichen"
[IO.File]::WriteAllText((Join-Path $s 'langerpfad.txt'), $long, (New-Object Text.UTF8Encoding $false))

$w = New-Object -ComObject Word.Application; $w.Visible = $false
$d = $w.Documents.Open("$s\A In Word offen.docx")
$w.Selection.TypeText('NICHT GESPEICHERTE AENDERUNG ')
$x = New-Object -ComObject Excel.Application; $x.Visible = $false; $x.DisplayAlerts = $false
$wb = $x.Workbooks.Open("$s\B In Excel offen.xlsx")
$wb.Worksheets.Item(1).Range('A30').Value2 = 'NICHT GESPEICHERT'
"Word und Excel halten je eine Datei offen."
