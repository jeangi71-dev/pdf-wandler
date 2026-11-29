# Erzeugt build\icon.ico und build\icon.png (rotes Quadrat, weisses Blatt, Haken).
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
$out = Join-Path (Split-Path $PSScriptRoot -Parent) 'build'
New-Item -ItemType Directory -Force $out | Out-Null

function New-IconPng([int]$s) {
  $bmp = New-Object System.Drawing.Bitmap $s, $s
  $g = [System.Drawing.Graphics]::FromImage($bmp)
  $g.SmoothingMode = 'AntiAlias'; $g.Clear([System.Drawing.Color]::Transparent)
  $k = $s / 256.0
  $p = New-Object System.Drawing.Drawing2D.GraphicsPath
  $r = 56 * $k; $a = 8 * $k; $b = 240 * $k; $d = 2 * $r
  $p.AddArc($a, $a, $d, $d, 180, 90); $p.AddArc($a + $b - $d, $a, $d, $d, 270, 90)
  $p.AddArc($a + $b - $d, $a + $b - $d, $d, $d, 0, 90); $p.AddArc($a, $a + $b - $d, $d, $d, 90, 90); $p.CloseFigure()
  $g.FillPath((New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(229, 72, 77))), $p)
  $page = New-Object System.Drawing.Drawing2D.GraphicsPath
  $pts = @(76, 60, 150, 52, 180, 82, 180, 196, 172, 204, 84, 204, 76, 196)
  $poly = @(); for ($i = 0; $i -lt $pts.Count; $i += 2) { $poly += New-Object System.Drawing.PointF (($pts[$i] * $k), ($pts[$i + 1] * $k)) }
  $poly[0] = New-Object System.Drawing.PointF ((76 * $k), (60 * $k))
  $page.AddPolygon([System.Drawing.PointF[]]@((New-Object System.Drawing.PointF ((76 * $k), (52 * $k)))) + $poly[1..6])
  $g.FillPath([System.Drawing.Brushes]::White, $page)
  $fold = [System.Drawing.PointF[]]@((New-Object System.Drawing.PointF ((150 * $k), (52 * $k))), (New-Object System.Drawing.PointF ((150 * $k), (82 * $k))), (New-Object System.Drawing.PointF ((180 * $k), (82 * $k))))
  $g.FillPolygon((New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(245, 181, 183))), $fold)
  $pen = New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(229, 72, 77)), (15 * $k)
  $pen.StartCap = 'Round'; $pen.EndCap = 'Round'; $pen.LineJoin = 'Round'
  $g.DrawLines($pen, [System.Drawing.PointF[]]@((New-Object System.Drawing.PointF ((102 * $k), (142 * $k))), (New-Object System.Drawing.PointF ((120 * $k), (160 * $k))), (New-Object System.Drawing.PointF ((156 * $k), (122 * $k)))))
  $g.Dispose()
  $ms = New-Object System.IO.MemoryStream
  $bmp.Save($ms, [System.Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()
  return , $ms.ToArray()
}

$sizes = 256, 64, 48, 32, 16
$pngs = $sizes | ForEach-Object { , (New-IconPng $_) }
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
[System.IO.File]::WriteAllBytes((Join-Path $out 'icon.ico'), $ms.ToArray())
[System.IO.File]::WriteAllBytes((Join-Path $out 'icon.png'), [byte[]]$pngs[0])
'Symbol erstellt'
