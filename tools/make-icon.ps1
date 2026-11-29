# Erzeugt aus build\logo.svg das Programmsymbol: build\icon.ico, build\icon.png und renderer\logo.png.
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
$root = Split-Path $PSScriptRoot -Parent
$big = Join-Path $root 'build\icon-gross.png'
$p = Start-Process (Join-Path $root 'node_modules\electron\dist\electron.exe') -ArgumentList 'tools\shot.js', 'build\icon.html', 'build\icon-gross.png', '512', '512', 'transparent' -WorkingDirectory $root -PassThru
if (-not $p.WaitForExit(40000)) { Stop-Process -Id $p.Id -Force; throw 'Zeichnen hat zu lange gedauert.' }
if (-not (Test-Path $big)) { throw 'Kein Bild erzeugt.' }
$src = [System.Drawing.Image]::FromFile($big)

function Get-Png([int]$s) {
  $bmp = New-Object System.Drawing.Bitmap $s, $s
  $g = [System.Drawing.Graphics]::FromImage($bmp)
  $g.InterpolationMode = 'HighQualityBicubic'; $g.PixelOffsetMode = 'HighQuality'; $g.CompositingQuality = 'HighQuality'
  $g.Clear([System.Drawing.Color]::Transparent)
  $g.DrawImage($src, 0, 0, $s, $s); $g.Dispose()
  $ms = New-Object System.IO.MemoryStream
  $bmp.Save($ms, [System.Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()
  return , $ms.ToArray()
}

$sizes = 256, 128, 64, 48, 32, 24, 16
$pngs = $sizes | ForEach-Object { , (Get-Png $_) }
$ms = New-Object System.IO.MemoryStream
$w = New-Object System.IO.BinaryWriter $ms
$w.Write([uint16]0); $w.Write([uint16]1); $w.Write([uint16]$sizes.Count)
$offset = 6 + 16 * $sizes.Count
for ($i = 0; $i -lt $sizes.Count; $i++) {
  $s = $sizes[$i]; $bs = if ($s -eq 256) { 0 } else { $s }
  $w.Write([byte]$bs); $w.Write([byte]$bs); $w.Write([byte]0); $w.Write([byte]0)
  $w.Write([uint16]1); $w.Write([uint16]32); $w.Write([uint32]$pngs[$i].Length); $w.Write([uint32]$offset)
  $offset += $pngs[$i].Length
}
foreach ($p in $pngs) { $w.Write([byte[]]$p) }
$w.Flush()

# Seitenbild für das Installationsfenster (164 x 314, BMP)
$side = New-Object System.Drawing.Bitmap 164, 314, ([System.Drawing.Imaging.PixelFormat]::Format24bppRgb)
$g = [System.Drawing.Graphics]::FromImage($side)
$g.SmoothingMode = 'AntiAlias'; $g.InterpolationMode = 'HighQualityBicubic'; $g.TextRenderingHint = 'AntiAliasGridFit'
$rect = New-Object System.Drawing.Rectangle 0, 0, 164, 314
$brush = New-Object System.Drawing.Drawing2D.LinearGradientBrush $rect, ([System.Drawing.Color]::FromArgb(255, 122, 89)), ([System.Drawing.Color]::FromArgb(216, 27, 96)), 60.0
$g.FillRectangle($brush, $rect)
$g.DrawImage($src, 27, 58, 110, 110)
$fmt = New-Object System.Drawing.StringFormat; $fmt.Alignment = 'Center'
$f1 = New-Object System.Drawing.Font 'Segoe UI', 17, ([System.Drawing.FontStyle]::Bold)
$f2 = New-Object System.Drawing.Font 'Segoe UI', 12
$g.DrawString('Nicole', $f1, [System.Drawing.Brushes]::White, (New-Object System.Drawing.RectangleF 0, 184, 164, 34), $fmt)
$g.DrawString('wandelt um', $f2, [System.Drawing.Brushes]::White, (New-Object System.Drawing.RectangleF 0, 216, 164, 26), $fmt)
$g.Dispose()
$side.Save((Join-Path $root 'build\sidebar.bmp'), [System.Drawing.Imaging.ImageFormat]::Bmp); $side.Dispose()
$src.Dispose()
[System.IO.File]::WriteAllBytes((Join-Path $root 'build\icon.ico'), $ms.ToArray())
[System.IO.File]::WriteAllBytes((Join-Path $root 'build\icon.png'), [byte[]]$pngs[0])
[System.IO.File]::WriteAllBytes((Join-Path $root 'renderer\logo.png'), [byte[]]$pngs[1])
Remove-Item $big -Confirm:$false
'Symbol erstellt'
