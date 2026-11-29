# Erzeugt Testdateien mit Logo und Kopfzeile in test-out\ (nur zum Pruefen der Umwandlung).
$ErrorActionPreference = 'Stop'
$dir = Join-Path (Split-Path $PSScriptRoot -Parent) 'test-out'
New-Item -ItemType Directory -Force $dir | Out-Null
Add-Type -AssemblyName System.Drawing

$logo = Join-Path $dir 'logo.png'
$bmp = New-Object System.Drawing.Bitmap 300, 300
$bmp.SetResolution(300, 300)
$g = [System.Drawing.Graphics]::FromImage($bmp)
$g.SmoothingMode = 'AntiAlias'
$g.Clear([System.Drawing.Color]::FromArgb(200, 60, 60))
$g.FillEllipse([System.Drawing.Brushes]::White, 40, 40, 220, 220)
$f = New-Object System.Drawing.Font 'Arial', 54, ([System.Drawing.FontStyle]::Bold)
$g.DrawString('LOGO', $f, [System.Drawing.Brushes]::DarkRed, 48, 105)
$g.Dispose(); $bmp.Save($logo, [System.Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()

# ---- Word: Rechnung mit rotem Kopfbereich, Logo und Tabelle ----
$w = New-Object -ComObject Word.Application
$w.Visible = $false
$doc = $w.Documents.Add()
$hdr = $doc.Sections.Item(1).Headers.Item(1).Range
$pic = $hdr.InlineShapes.AddPicture($logo)
$hdr.InsertAfter("   Musterverein Beispielort - Max Muster, Hauptstrasse 1, 6000 Musterstadt")
$hdr = $doc.Sections.Item(1).Headers.Item(1).Range
$hdr.Font.Color = 16777215; $hdr.Font.Size = 13
$hdr.ParagraphFormat.Shading.BackgroundPatternColor = 6710015
$doc.Sections.Item(1).Footers.Item(1).Range.Text = 'Fusszeile: Musterverein · IBAN CH00 0000 0000 0000 0000 0'
$sel = $w.Selection
$sel.Font.Bold = 1; $sel.TypeText('Empfänger:'); $sel.TypeParagraph(); $sel.Font.Bold = 0
$sel.TypeText("Erika Beispiel`vBeispielweg 117`v6370 Stans"); $sel.TypeParagraph(); $sel.TypeParagraph()
$sel.TypeText('Datum: Dezember 2026'); $sel.TypeParagraph()
$sel.Font.Size = 16; $sel.Font.Bold = 1; $sel.TypeText('Rechnung'); $sel.TypeParagraph(); $sel.Font.Size = 11; $sel.Font.Bold = 0
$sel.TypeText('Ich erlaube mir, Dir wie folgt in Rechnung zu stellen:'); $sel.TypeParagraph()
$t = $doc.Tables.Add($sel.Range, 4, 4); $t.Borders.Enable = 1
$rows = @(@('Beschreibung', 'Menge', 'Einzelpreis', 'Preis in CHF'), @('Mitgliederbeitrag', '8x', 'CHF 15.00', 'CHF 120.00'), @('Schuhmiete', '8x', 'CHF 2.00', 'CHF 16.00'), @('Total:', '', '', 'CHF 136.00'))
for ($r = 0; $r -lt 4; $r++) { for ($c = 0; $c -lt 4; $c++) { $t.Cell($r + 1, $c + 1).Range.Text = $rows[$r][$c] } }
$t.Rows.Item(1).Range.Font.Bold = 1
$doc.SaveAs([string](Join-Path $dir 'Rechnung mit Kopf.docx'), 16)
$doc.SaveAs([string](Join-Path $dir 'Rechnung alt.doc'), 0)
$doc.Close(0); $w.Quit()

# ---- Excel: zwei Blaetter, Logo im Blatt und in der Kopfzeile ----
$x = New-Object -ComObject Excel.Application
$x.Visible = $false; $x.DisplayAlerts = $false
$wb = $x.Workbooks.Add()
$ws = $wb.Worksheets.Item(1); $ws.Name = 'Offerte'
$null = $ws.Shapes.AddPicture($logo, $false, $true, 5, 5, 60, 60)
$ws.Range('C2').Value2 = 'Offerte Nr. 2026-001'; $ws.Range('C2').Font.Size = 18; $ws.Range('C2').Font.Bold = $true
$ws.Range('A6').Value2 = 'Position'; $ws.Range('B6').Value2 = 'Menge'; $ws.Range('C6').Value2 = 'Preis'; $ws.Range('D6').Value2 = 'Total'
$ws.Range('A6:D6').Interior.Color = 15123099; $ws.Range('A6:D6').Font.Bold = $true
for ($i = 7; $i -le 16; $i++) { $ws.Cells.Item($i, 1).Value2 = "Artikel $($i - 6) äöü"; $ws.Cells.Item($i, 2).Value2 = $i; $ws.Cells.Item($i, 3).Value2 = 12.5; $ws.Cells.Item($i, 4).Formula = "=B$i*C$i" }
$ws.Range('A6:D16').Borders.LineStyle = 1; $ws.Columns.Item(1).ColumnWidth = 28
$ws.PageSetup.LeftHeaderPicture.Filename = $logo; $ws.PageSetup.LeftHeaderPicture.Height = 40; $ws.PageSetup.LeftHeaderPicture.Width = 40
$ws.PageSetup.LeftHeader = '&G'; $ws.PageSetup.CenterHeader = '&"Arial,Bold"&14Musterfirma AG'; $ws.PageSetup.RightHeader = '&D'
$ws.PageSetup.CenterFooter = 'Seite &P von &N'; $ws.PageSetup.TopMargin = 90
$ws2 = $wb.Worksheets.Add([Type]::Missing, $ws); $ws2.Name = 'Breite Tabelle'
for ($c = 1; $c -le 22; $c++) { $ws2.Cells.Item(1, $c).Value2 = "Spalte $c"; $ws2.Cells.Item(2, $c).Value2 = $c * 100 }
$ws2.PageSetup.CenterHeader = 'Zweites Blatt'
$ws.Activate()
$wb.SaveAs([string](Join-Path $dir 'Offerte mit Logo.xlsx'), 51)
$wb.SaveAs([string](Join-Path $dir 'Offerte alt.xls'), 56)
$wb.Close($false); $x.Quit()

Set-Content -LiteralPath (Join-Path $dir 'Notiz.txt') -Value "Erste Zeile äöü`nZweite Zeile" -Encoding UTF8
Get-ChildItem $dir | Select-Object Name, Length
