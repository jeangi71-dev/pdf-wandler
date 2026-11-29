# Erzeugt einen grossen Satz lebensnaher Testdateien in test-out\korpus\ (Herz-und-Nieren-Pruefung).
$ErrorActionPreference = 'Stop'
$dir = Join-Path (Split-Path $PSScriptRoot -Parent) 'test-out\korpus'
if (Test-Path $dir) { Get-ChildItem $dir -Recurse -File | ForEach-Object { $_.IsReadOnly = $false; [IO.File]::Delete($_.FullName) } }
New-Item -ItemType Directory -Force $dir | Out-Null
Add-Type -AssemblyName System.Drawing
$m = [Type]::Missing
$fail = @()
function Step($name, [scriptblock]$code) { try { & $code; "ok    $name" } catch { $script:fail += $name; "FEHLT $name : $($_.Exception.Message)" } }
function P($n) { Join-Path $dir $n }

# ---------- Bilder ----------
function New-Pic($file, $w, $h, $fmt, $text, [switch]$transparent) {
  $bmp = New-Object System.Drawing.Bitmap $w, $h
  $g = [System.Drawing.Graphics]::FromImage($bmp); $g.SmoothingMode = 'AntiAlias'
  if ($transparent) { $g.Clear([System.Drawing.Color]::Transparent) } else {
    $br = New-Object System.Drawing.Drawing2D.LinearGradientBrush (New-Object System.Drawing.Rectangle 0, 0, $w, $h), ([System.Drawing.Color]::FromArgb(40, 90, 160)), ([System.Drawing.Color]::FromArgb(230, 120, 60)), 35.0
    $g.FillRectangle($br, 0, 0, $w, $h)
  }
  $g.FillEllipse([System.Drawing.Brushes]::White, [int]($w * 0.1), [int]($h * 0.1), [int]($w * 0.35), [int]($h * 0.35))
  $f = New-Object System.Drawing.Font 'Arial', ([Math]::Max(10, [int]($h / 12))), ([System.Drawing.FontStyle]::Bold)
  $g.DrawString($text, $f, [System.Drawing.Brushes]::DarkRed, [int]($w * 0.12), [int]($h * 0.55))
  $g.Dispose(); $bmp.Save($file, $fmt); $bmp.Dispose()
}
$logo = P 'logo.png'
$b = New-Object System.Drawing.Bitmap 600, 200; $b.SetResolution(300, 300)
$g = [System.Drawing.Graphics]::FromImage($b); $g.SmoothingMode = 'AntiAlias'; $g.Clear([System.Drawing.Color]::FromArgb(200, 60, 60))
$g.FillEllipse([System.Drawing.Brushes]::White, 20, 20, 160, 160)
$g.DrawString('Muster AG', (New-Object System.Drawing.Font 'Arial', 20, ([System.Drawing.FontStyle]::Bold)), [System.Drawing.Brushes]::White, 200, 60)
$g.Dispose(); $b.Save($logo, [System.Drawing.Imaging.ImageFormat]::Png); $b.Dispose()
Step '40 Foto gross.jpg' { New-Pic (P '40 Foto gross quer.jpg') 4000 3000 ([System.Drawing.Imaging.ImageFormat]::Jpeg) 'Foto quer 12 MP' }
Step '41 Foto hoch.jpg' { New-Pic (P '41 Foto hoch.jpg') 1800 2700 ([System.Drawing.Imaging.ImageFormat]::Jpeg) 'Foto hoch' }
Step '42 Transparent.png' { New-Pic (P '42 Transparent.png') 900 600 ([System.Drawing.Imaging.ImageFormat]::Png) 'PNG durchsichtig' -transparent }
Step '43 Klein.gif' { New-Pic (P '43 Klein.gif') 200 120 ([System.Drawing.Imaging.ImageFormat]::Gif) 'GIF' }
Step '44 Bitmap.bmp' { New-Pic (P '44 Bitmap.bmp') 1200 800 ([System.Drawing.Imaging.ImageFormat]::Bmp) 'BMP' }
Step '45 Zeichnung.svg' { [IO.File]::WriteAllText((P '45 Zeichnung.svg'), '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 400 300"><rect width="400" height="300" fill="#eef"/><circle cx="200" cy="150" r="90" fill="#e5484d"/><text x="200" y="160" text-anchor="middle" font-size="28" fill="#fff" font-family="Arial">SVG äöü</text></svg>', (New-Object Text.UTF8Encoding $false)) }

# ---------- Text ----------
Step '50 Notiz UTF8.txt' { [IO.File]::WriteAllText((P '50 Notiz UTF8.txt'), "Einkaufsliste äöü ÄÖÜ ß € – «Zitat»`r`n1. Brot`r`n2. Käse`r`n`tEingerückt mit Tabulator", (New-Object Text.UTF8Encoding $false)) }
Step '51 Alt ANSI.txt' { [IO.File]::WriteAllText((P '51 Alt ANSI.txt'), "Alter Text aus Windows: äöü ÄÖÜ é à ç`r`nZweite Zeile", [Text.Encoding]::GetEncoding(1252)) }
Step '52 Unicode UTF16.txt' { [IO.File]::WriteAllText((P '52 Unicode UTF16.txt'), "Editor-Unicode: äöü ÄÖÜ`r`nZweite Zeile", [Text.Encoding]::Unicode) }
Step '53 Lang.txt' { [IO.File]::WriteAllLines((P '53 Lang.txt'), (1..1500 | ForEach-Object { "Zeile $_ : Dies ist ein längerer Protokolltext mit Umlauten äöü und Zahlen $($_ * 17)." }), (New-Object Text.UTF8Encoding $false)) }
Step '54 Seite.html' { [IO.File]::WriteAllText((P '54 Seite.html'), '<!doctype html><html><head><meta charset="utf-8"><style>body{font-family:Georgia;margin:30px}h1{color:#c33}table{border-collapse:collapse}td,th{border:1px solid #888;padding:6px 12px}th{background:#def}</style></head><body><h1>Bestellbestätigung äöü</h1><p>Vielen Dank für Ihre Bestellung.</p><img src="logo.png" width="200"><table><tr><th>Artikel</th><th>Preis</th></tr><tr><td>Schuhe</td><td>CHF 89.00</td></tr><tr><td>Tasche</td><td>CHF 45.50</td></tr></table></body></html>', (New-Object Text.UTF8Encoding $false)) }
Step '55 Liesmich.md' { [IO.File]::WriteAllText((P '55 Liesmich.md'), "# Titel`n`nEin *Markdown*-Text mit Liste:`n`n- Punkt eins`n- Punkt zwei äöü`n", (New-Object Text.UTF8Encoding $false)) }

# ---------- Excel ----------
$x = New-Object -ComObject Excel.Application
$x.Visible = $false; $x.DisplayAlerts = $false
function SetC($ws, $rc, $v) { $cell = $ws.Cells.Item([int]$rc[0], [int]$rc[1]); if ($v -is [string]) { $cell.Value2 = [string]$v } else { $cell.Value2 = [double]$v } }
function New-Rechnung {
  $wb = $x.Workbooks.Add()
  $ws = $wb.Worksheets.Item(1); $ws.Name = 'Rechnung'
  $null = $ws.Shapes.AddPicture($logo, $false, $true, 4, 4, 150, 50)
  $ws.Range('D1:F1').Merge(); $ws.Range('D1').Value2 = 'Muster AG · Bahnhofstrasse 1 · 6000 Luzern'; $ws.Range('D1').HorizontalAlignment = -4152
  $ws.Range('A5').Value2 = 'Rechnung Nr. 2026-117'; $ws.Range('A5').Font.Size = 16; $ws.Range('A5').Font.Bold = $true
  $ws.Range('A6').Value2 = 'Datum:'; $ws.Range('B6').Value2 = 46355; $ws.Range('B6').NumberFormatLocal = 'TT.MM.JJJJ'
  $heads = 'Pos', 'Beschreibung', 'Menge', 'Einheit', 'Einzelpreis', 'Betrag'
  for ($c = 0; $c -lt 6; $c++) { SetC $ws @((8), ($c + 1)) ($heads[$c] )}
  $ws.Range('A8:F8').Interior.Color = 12611584; $ws.Range('A8:F8').Font.Color = 16777215; $ws.Range('A8:F8').Font.Bold = $true
  $items = @('Mitgliederbeitrag Kindersteppen', 'Steppschuhmiete', 'Kostümdepot', 'Workshop «Rhythmus» inkl. Material', 'Fahrspesen')
  for ($i = 0; $i -lt $items.Count; $i++) {
    $r = 9 + $i
    SetC $ws @(($r), (1)) ($i + 1); SetC $ws @(($r), (2)) ($items[$i]); SetC $ws @(($r), (3)) (8 - $i)
    SetC $ws @(($r), (4)) ('Stk.'); SetC $ws @(($r), (5)) (15.5 + $i * 7); $ws.Cells.Item($r, 6).Formula = "=C$r*E$r"
  }
  $ws.Range('E14').Value2 = 'Zwischentotal'; $ws.Range('F14').Formula = '=SUM(F9:F13)'
  $ws.Range('E15').Value2 = 'MwSt 8.1 %'; $ws.Range('F15').Formula = '=ROUND(F14*0.081/0.05,0)*0.05'
  $ws.Range('E16').Value2 = 'Total CHF'; $ws.Range('F16').Formula = '=F14+F15'; $ws.Range('E16:F16').Font.Bold = $true
  $ws.Range('E9:F16').NumberFormat = '#,##0.00'
  $ws.Range('A8:F13').Borders.LineStyle = 1; $ws.Range('E16:F16').Borders.Item(8).LineStyle = -4119
  $ws.Columns.Item(2).ColumnWidth = 36; $ws.Columns.Item(5).ColumnWidth = 14; $ws.Columns.Item(6).ColumnWidth = 14
  $ws.Range('A19:F19').Merge(); $ws.Range('A19').Value2 = 'Zahlbar innert 30 Tagen. Herzlichen Dank fürs Vertrauen und viel Spass beim Training!'; $ws.Range('A19').WrapText = $true; $ws.Rows.Item(19).RowHeight = 32
  $ws.PageSetup.CenterFooter = 'Muster AG · IBAN CH00 0000 0000 0000 0000 0'; $ws.PageSetup.RightFooter = '&P / &N'
  $ws.PageSetup.CenterHeader = '&"Arial,Bold"&12Muster AG'
  return $wb
}
Step '01 Rechnung Logo.xlsx' { $wb = New-Rechnung; $wb.SaveAs([string](P '01 Rechnung Logo.xlsx'), 51); $wb.Close($false) }
Step '02 Uralt Excel 97-2003.xls' { $wb = New-Rechnung; $wb.SaveAs([string](P '02 Uralt Excel 97-2003.xls'), 56); $wb.Close($false) }
Step '03 Uralt Excel 95.xls' { $wb = New-Rechnung; $wb.SaveAs([string](P '03 Uralt Excel 95.xls'), 39); $wb.Close($false) }
Step '04 Diagramme.xlsx' {
  $wb = $x.Workbooks.Add(); $ws = $wb.Worksheets.Item(1); $ws.Name = 'Zahlen'
  $mon = 'Jan', 'Feb', 'Mär', 'Apr', 'Mai', 'Jun'
  $ws.Range('A1').Value2 = 'Monat'; $ws.Range('B1').Value2 = 'Einnahmen'; $ws.Range('C1').Value2 = 'Ausgaben'
  for ($i = 0; $i -lt 6; $i++) { SetC $ws @(($i + 2), (1)) ($mon[$i]); SetC $ws @(($i + 2), (2)) (1200 + $i * 310); SetC $ws @(($i + 2), (3)) (900 + $i * 150 )}
  $co = $ws.ChartObjects().Add(220, 10, 330, 200); $co.Chart.SetSourceData($ws.Range('A1:C7')); $co.Chart.ChartType = 51; $co.Chart.HasTitle = $true; $co.Chart.ChartTitle.Text = 'Einnahmen und Ausgaben'
  $co2 = $ws.ChartObjects().Add(10, 230, 300, 220); $co2.Chart.SetSourceData($ws.Range('A1:B7')); $co2.Chart.ChartType = 5; $co2.Chart.HasTitle = $true; $co2.Chart.ChartTitle.Text = 'Anteile'
  $ch = $wb.Charts.Add(); $ch.SetSourceData($ws.Range('A1:C7')); $ch.ChartType = 4; $ch.Name = 'Diagrammblatt'
  $ws.Activate()
  $wb.SaveAs([string](P '04 Diagramme.xlsx'), 51); $wb.Close($false)
}
Step '05 Querformat breit lang.xlsx' {
  $wb = $x.Workbooks.Add(); $ws = $wb.Worksheets.Item(1); $ws.Name = 'Liste'
  for ($c = 1; $c -le 24; $c++) { SetC $ws @((1), ($c)) ("Spalte $c" )}
  $ws.Range('A2:X400').Formula = '=ROW()*COLUMN()+0.5'; $ws.Range('A2:X400').NumberFormat = '#,##0.00'
  $ws.Range('A1:X1').Font.Bold = $true; $ws.Range('A1:X1').Interior.Color = 14277081
  $ws.PageSetup.Orientation = 2; $ws.PageSetup.PrintTitleRows = '$1:$1'; $ws.PageSetup.CenterFooter = 'Seite &P von &N'
  $wb.SaveAs([string](P '05 Querformat breit lang.xlsx'), 51); $wb.Close($false)
}
Step '06 Mehrere Blaetter versteckt.xlsx' {
  $wb = New-Rechnung
  $s2 = $wb.Worksheets.Add($m, $wb.Worksheets.Item(1)); $s2.Name = 'Sichtbar 2'; $s2.Range('A1').Value2 = 'Zweites sichtbares Blatt'; $s2.Range('A3:C8').Formula = '=ROW()*10'
  $s2.Rows.Item(5).Hidden = $true; $s2.Columns.Item(2).Hidden = $true
  $s3 = $wb.Worksheets.Add($m, $s2); $s3.Name = 'Versteckt'; $s3.Range('A1').Value2 = 'DARF NICHT IM PDF ERSCHEINEN'; $s3.Visible = 0
  $s4 = $wb.Worksheets.Add($m, $s2); $s4.Name = 'Sehr versteckt'; $s4.Range('A1').Value2 = 'DARF AUCH NICHT ERSCHEINEN'; $s4.Visible = 2
  $s5 = $wb.Worksheets.Add($m, $s2); $s5.Name = 'Druckbereich'; $s5.Range('A1:H30').Formula = '=ROW()+COLUMN()'; $s5.Range('J1').Value2 = 'AUSSERHALB DRUCKBEREICH'; $s5.PageSetup.PrintArea = '$A$1:$D$10'
  $wb.Worksheets.Item(1).Activate()
  $wb.SaveAs([string](P '06 Mehrere Blaetter versteckt.xlsx'), 51); $wb.Close($false)
}
Step '07 Bedingte Formatierung Filter.xlsx' {
  $wb = $x.Workbooks.Add(); $ws = $wb.Worksheets.Item(1)
  $ws.Range('A1').Value2 = 'Name'; $ws.Range('B1').Value2 = 'Punkte'; $ws.Range('C1').Value2 = 'Bemerkung'
  $names = 'Anna', 'Björn', 'Chloé', 'Dário', 'Émile', 'Françoise', 'Gül', 'Håkon'
  for ($i = 0; $i -lt 8; $i++) { SetC $ws @(($i + 2), (1)) ($names[$i]); SetC $ws @(($i + 2), (2)) (($i * 13) % 50); SetC $ws @(($i + 2), (3)) ('Ein längerer Bemerkungstext, der umbrochen werden muss, damit er in die Zelle passt.' )}
  $ws.Columns.Item(3).ColumnWidth = 30; $ws.Range('C2:C9').WrapText = $true
  $null = $ws.Range('B2:B9').FormatConditions.AddColorScale(3)
  $null = $ws.Range('B2:B9').FormatConditions.AddDatabar()
  $null = $ws.Range('A1:C9').AutoFilter()
  $null = $ws.Range('A2').AddComment('Kommentar zur Zelle')
  $x.ActiveWindow.FreezePanes = $false; $ws.Range('A2').Select(); $x.ActiveWindow.FreezePanes = $true
  $wb.SaveAs([string](P '07 Bedingte Formatierung Filter.xlsx'), 51); $wb.Close($false)
}
Step '08 Mit Makro-Format.xlsm' { $wb = New-Rechnung; $wb.SaveAs([string](P '08 Mit Makro-Format.xlsm'), 52); $wb.Close($false) }
Step '09 Binaer.xlsb' { $wb = New-Rechnung; $wb.SaveAs([string](P '09 Binaer.xlsb'), 50); $wb.Close($false) }
Step '10 Passwort geheim.xlsx' { $wb = New-Rechnung; $wb.SaveAs([string](P '10 Passwort geheim.xlsx'), 51, 'geheim'); $wb.Close($false) }
Step '11 Semikolon Umlaute.csv' { [IO.File]::WriteAllText((P '11 Semikolon Umlaute.csv'), "Name;Ort;Betrag`r`nMüller;Zürich;1'250.50`r`nGöttin;Genève;89.00`r`nÄbi;Küssnacht;12.35`r`n", [Text.Encoding]::GetEncoding(1252)) }
Step '12 Leer.xlsx' { $wb = $x.Workbooks.Add(); $wb.SaveAs([string](P '12 Leer.xlsx'), 51); $wb.Close($false) }
Step '13 OpenDocument.ods' { $wb = New-Rechnung; $wb.SaveAs([string](P '13 OpenDocument.ods'), 60); $wb.Close($false) }
Step '14 Blattschutz.xlsx' { $wb = New-Rechnung; $wb.Worksheets.Item(1).Protect('abc'); $wb.SaveAs([string](P '14 Blattschutz.xlsx'), 51); $wb.Close($false) }
Step '15 Externe Verknuepfung.xlsx' {
  $wb = $x.Workbooks.Add(); $ws = $wb.Worksheets.Item(1)
  $ws.Range('A1').Value2 = 'Wert aus anderer Datei:'; $ws.Range('B1').Formula = "='" + $dir + "\[01 Rechnung Logo.xlsx]Rechnung'!F16"
  $ws.Range('A2').Value2 = 'Zirkelbezug daneben';
  $wb.SaveAs([string](P '15 Externe Verknuepfung.xlsx'), 51); $wb.Close($false)
}
Step '16 Sonderzeichen & % # + ü ''.xlsx' { $wb = New-Rechnung; $wb.SaveAs([string](P "16 Sonderzeichen & % # + ü '.xlsx"), 51); $wb.Close($false) }
Step '17 Schreibgeschuetzt.xlsx' { $wb = New-Rechnung; $wb.SaveAs([string](P '17 Schreibgeschuetzt.xlsx'), 51); $wb.Close($false); (Get-Item (P '17 Schreibgeschuetzt.xlsx')).IsReadOnly = $true }
Step '18 Formular Kaestchen Rahmen.xlsx' {
  $wb = $x.Workbooks.Add(); $ws = $wb.Worksheets.Item(1); $ws.Name = 'Anmeldung'
  $ws.Range('A1:F1').Merge(); $ws.Range('A1').Value2 = 'Anmeldeformular Sommerlager 2027'; $ws.Range('A1').Font.Size = 18; $ws.Range('A1').HorizontalAlignment = -4108
  $lab = 'Name', 'Vorname', 'Geburtsdatum', 'Strasse', 'PLZ / Ort', 'Telefon', 'E-Mail', 'Allergien'
  for ($i = 0; $i -lt 8; $i++) { $r = 3 + $i * 2; SetC $ws @(($r), (1)) ($lab[$i] + ':'); $ws.Range("B${r}:F$r").Merge(); $ws.Range("B${r}:F$r").Borders.Item(9).LineStyle = 1; $ws.Rows.Item($r).RowHeight = 24 }
  $ws.Range('A20').Value2 = 'Unterschrift:'; $ws.Range('B20:D20').Borders.Item(9).LineStyle = 1
  $null = $ws.Shapes.AddShape(1, 300, 380, 14, 14); $ws.Range('F20').Value2 = 'Ich bin einverstanden'
  $ws.Range('A22:F26').Merge(); $ws.Range('A22').Value2 = 'Bemerkungen:'; $ws.Range('A22:F26').Borders.LineStyle = 1; $ws.Range('A22').VerticalAlignment = -4160
  $ws.Range('A28:F28').Interior.Pattern = 17; $ws.Range('A29:F29').Interior.Color = 13431551
  $wb.SaveAs([string](P '18 Formular Kaestchen Rahmen.xlsx'), 51); $wb.Close($false)
}
$x.Quit()

# ---------- Word ----------
$w = New-Object -ComObject Word.Application
$w.Visible = $false; $w.DisplayAlerts = 0
function New-Brief {
  $doc = $w.Documents.Add()
  $hdr = $doc.Sections.Item(1).Headers.Item(1).Range
  $null = $hdr.InlineShapes.AddPicture($logo)
  $hdr.InsertAfter("   Toe & Heel Musterort – Nicole Muster, Talstrasse 14, 6372 Musterdorf")
  $hdr = $doc.Sections.Item(1).Headers.Item(1).Range
  $hdr.Font.Color = 16777215; $hdr.Font.Size = 12; $hdr.ParagraphFormat.Shading.BackgroundPatternColor = 6710015
  $ft = $doc.Sections.Item(1).Footers.Item(1).Range; $ft.Text = 'Toe & Heel · IBAN CH00 0000 0000 0000 0000 0 · Seite '
  $ft.Collapse(0); $null = $doc.Fields.Add($ft, 33)
  $sel = $w.Selection
  $sel.Font.Bold = 1; $sel.TypeText('Empfänger:'); $sel.TypeParagraph(); $sel.Font.Bold = 0
  $sel.TypeText("Annina Beispiel`vBeispielhof 117`v6370 Stans"); $sel.TypeParagraph(); $sel.TypeParagraph()
  $sel.TypeText('Datum: Dezember 2026'); $sel.TypeParagraph()
  $sel.Font.Size = 16; $sel.Font.Bold = 1; $sel.TypeText('Rechnung'); $sel.TypeParagraph(); $sel.Font.Size = 11
  $sel.TypeText('Kindersteppen – August bis Dezember 2026'); $sel.TypeParagraph(); $sel.Font.Bold = 0
  $sel.TypeText('Liebes Toe & Heel Mitglied'); $sel.TypeParagraph(); $sel.TypeText('Ich erlaube mir, Dir wie folgt in Rechnung zu stellen:'); $sel.TypeParagraph()
  $t = $doc.Tables.Add($sel.Range, 4, 4); $t.Borders.Enable = 1
  $rows = @(@('Beschreibung', 'Menge', 'Einzelpreis', 'Preis in CHF'), @('Mitgliederbeitrag Kindersteppen', '8x', 'CHF 15.00', 'CHF 120.00'), @('Steppschuhmiete', '8x', 'CHF 2.00', 'CHF 16.00'), @('Total:', '', '', 'CHF 136.00'))
  for ($r = 0; $r -lt 4; $r++) { for ($c = 0; $c -lt 4; $c++) { $t.Cell($r + 1, $c + 1).Range.Text = $rows[$r][$c] } }
  $t.Rows.Item(1).Range.Font.Bold = 1; $t.Rows.Item(4).Range.Font.Bold = 1
  $sel.EndKey(6) | Out-Null; $sel.TypeParagraph()
  $sel.TypeText('Bei Fragen stehe ich dir gerne zur Verfügung.'); $sel.TypeParagraph()
  $sel.TypeText('Herzlichen Dank fürs Vertrauen und viel Spass beim Training!'); $sel.TypeParagraph()
  $sel.TypeText("Tänzerische Grüsse`vToe & Heel Musterort")
  return $doc
}
Step '20 Rechnung Kopf Logo.docx' { $d = New-Brief; $d.SaveAs([string](P '20 Rechnung Kopf Logo.docx'), 16); $d.Close(0) }
Step '21 Uralt Word 97-2003.doc' { $d = New-Brief; $d.SaveAs([string](P '21 Uralt Word 97-2003.doc'), 0); $d.Close(0) }
Step '22 Bilder Textfeld Formen.docx' {
  $d = $w.Documents.Add(); $sel = $w.Selection
  $sel.TypeText('Einladung zum Sommerfest'); $sel.Style = $d.Styles.Item(-2); $sel.TypeParagraph()
  $sel.TypeText('Wir freuen uns auf einen gemütlichen Abend mit Musik, Tanz und feinem Essen. ' * 6); $sel.TypeParagraph()
  $null = $sel.InlineShapes.AddPicture((P '41 Foto hoch.jpg')); $d.InlineShapes.Item(1).LockAspectRatio = -1; $sel.TypeParagraph()
  $tb = $d.Shapes.AddTextbox(1, 320, 140, 200, 80); $tb.TextFrame.TextRange.Text = 'Textfeld: Samstag, 14. August, ab 17 Uhr'; $tb.Fill.ForeColor.RGB = 13431551
  $sh = $d.Shapes.AddShape(12, 330, 260, 120, 120); $sh.Fill.ForeColor.RGB = 5296274; $sh.TextFrame.TextRange.Text = 'Stern'
  $sel.TypeText('Aufzählung:'); $sel.TypeParagraph(); $sel.Range.ListFormat.ApplyBulletDefault(); $sel.TypeText('Salat mitbringen'); $sel.TypeParagraph(); $sel.TypeText('Getränke sind vorhanden'); $sel.TypeParagraph(); $sel.Range.ListFormat.RemoveNumbers()
  $d.SaveAs([string](P '22 Bilder Textfeld Formen.docx'), 16); $d.Close(0)
}
Step '23 Lang Verzeichnis Fussnoten Quer.docx' {
  $d = $w.Documents.Add(); $sel = $w.Selection
  $sel.TypeText('Inhaltsverzeichnis'); $sel.TypeParagraph(); $tocPos = $sel.Range; $sel.TypeParagraph(); $sel.InsertBreak(7)
  for ($k = 1; $k -le 5; $k++) {
    $sel.Style = $d.Styles.Item(-2); $sel.TypeText("Kapitel $k – Überschrift mit Umlauten äöü"); $sel.TypeParagraph()
    $sel.Style = $d.Styles.Item(-1)
    for ($p = 1; $p -le 5; $p++) { $sel.TypeText('Lorem ipsum dolor sit amet, consetetur sadipscing elitr, sed diam nonumy eirmod tempor invidunt ut labore et dolore magna aliquyam erat. ' * 5); $sel.TypeParagraph() }
    $null = $d.Footnotes.Add($sel.Range, $m, "Fussnote zu Kapitel $k")
    $sel.EndKey(6) | Out-Null
  }
  $sel.InsertBreak(2); $d.Sections.Item($d.Sections.Count).PageSetup.Orientation = 1
  $sel.TypeText('Diese Seite ist im Querformat.'); $sel.TypeParagraph()
  $t = $d.Tables.Add($sel.Range, 5, 8); $t.Borders.Enable = 1; for ($c = 1; $c -le 8; $c++) { $t.Cell(1, $c).Range.Text = "Sp. $c" }
  $null = $d.TablesOfContents.Add($tocPos, $true, 1, 2)
  $pn = $d.Sections.Item(1).Footers.Item(1).PageNumbers.Add(1)
  $d.SaveAs([string](P '23 Lang Verzeichnis Fussnoten Quer.docx'), 16); $d.Close(0)
}
Step '24 Aenderungen Kommentare.docx' {
  $d = New-Brief; $d.TrackRevisions = $true; $sel = $w.Selection; $sel.EndKey(6) | Out-Null; $sel.TypeParagraph(); $sel.TypeText('NACHTRÄGLICH EINGEFÜGT (Änderung nachverfolgt)')
  $null = $d.Comments.Add($d.Paragraphs.Item(1).Range, 'Kommentar am Rand')
  $d.SaveAs([string](P '24 Aenderungen Kommentare.docx'), 16); $d.Close(0)
}
Step '25 Passwort geheim.docx' { $d = New-Brief; $d.Password = 'geheim'; $d.SaveAs([string](P '25 Passwort geheim.docx'), 16); $d.Close(0) }
Step '26 Brief.rtf' { $d = New-Brief; $d.SaveAs([string](P '26 Brief.rtf'), 6); $d.Close(0) }
Step '27 OpenDocument.odt' { $d = New-Brief; $d.SaveAs([string](P '27 OpenDocument.odt'), 23); $d.Close(0) }
Step '28 Vorlage.dotx' { $d = New-Brief; $d.SaveAs([string](P '28 Vorlage.dotx'), 14); $d.Close(0) }
Step '29 Aus dem Internet.docx' { $d = New-Brief; $d.SaveAs([string](P '29 Aus dem Internet.docx'), 16); $d.Close(0); Set-Content -LiteralPath (P '29 Aus dem Internet.docx') -Stream Zone.Identifier -Value "[ZoneTransfer]`r`nZoneId=3" }
$w.Quit()
Step '19 Aus dem Internet.xlsx' { Copy-Item (P '01 Rechnung Logo.xlsx') (P '19 Aus dem Internet.xlsx'); Set-Content -LiteralPath (P '19 Aus dem Internet.xlsx') -Stream Zone.Identifier -Value "[ZoneTransfer]`r`nZoneId=3" }

# ---------- PowerPoint ----------
$pptWasRunning = [bool](Get-Process POWERPNT -ErrorAction SilentlyContinue)
$pp = New-Object -ComObject PowerPoint.Application
function New-Deck {
  $pr = $pp.Presentations.Add(0)
  $s1 = $pr.Slides.Add(1, 1); $s1.Shapes.Item(1).TextFrame.TextRange.Text = 'Jahresrückblick 2026'; $s1.Shapes.Item(2).TextFrame.TextRange.Text = 'Toe & Heel Musterort'
  $s2 = $pr.Slides.Add(2, 2); $s2.Shapes.Item(1).TextFrame.TextRange.Text = 'Höhepunkte'; $s2.Shapes.Item(2).TextFrame.TextRange.Text = "Aufführung im Mai`rSommerlager`rNeue Kindergruppe äöü"
  $null = $s2.Shapes.AddPicture($logo, 0, -1, 420, 300, 240, 80)
  $s3 = $pr.Slides.Add(3, 12); $sh = $s3.Shapes.AddShape(9, 100, 100, 300, 200); $sh.Fill.ForeColor.RGB = 5296274; $sh.TextFrame.TextRange.Text = 'Danke!'
  $null = $s3.Shapes.AddPicture((P '42 Transparent.png'), 0, -1, 430, 120, 240, 160)
  return $pr
}
Step '30 Praesentation.pptx' { $pr = New-Deck; $pr.SaveAs([string](P '30 Praesentation.pptx'), 24); $pr.Close() }
Step '31 Uralt PowerPoint 97-2003.ppt' { $pr = New-Deck; $pr.SaveAs([string](P '31 Uralt PowerPoint 97-2003.ppt'), 1); $pr.Close() }
Step '32 Bildschirmpraesentation.ppsx' { $pr = New-Deck; $pr.SaveAs([string](P '32 Bildschirmpraesentation.ppsx'), 28); $pr.Close() }
Step '33 Passwort geheim.pptx' { $pr = New-Deck; $pr.Password = 'geheim'; $pr.SaveAs([string](P '33 Passwort geheim.pptx'), 24); $pr.Close() }
if (-not $pptWasRunning) { $pp.Quit() }

# ---------- Sonderfaelle ----------
Step '60 Kaputt.xlsx' { [IO.File]::WriteAllText((P '60 Kaputt.xlsx'), 'Das ist gar keine Excel-Datei, nur umbenannter Text.') }
Step '61 Null Byte.docx' { [IO.File]::WriteAllBytes((P '61 Null Byte.docx'), [byte[]]@()) }
Step '62 Kaputt.jpg' { [IO.File]::WriteAllText((P '62 Kaputt.jpg'), 'kein Bild') }
Step '63 Unbekannt.xyz' { [IO.File]::WriteAllText((P '63 Unbekannt.xyz'), 'unbekannter Typ') }

"---"
"Dateien: " + @(Get-ChildItem $dir -File).Count
"Nicht erzeugt: " + ($fail -join '; ')
