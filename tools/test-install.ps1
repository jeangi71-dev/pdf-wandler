# Spielt die Installation durch und speichert von jedem Schritt ein Bild in test-out\.
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$out = Join-Path $root 'test-out'
Add-Type -AssemblyName System.Drawing
Add-Type @'
using System; using System.Runtime.InteropServices;
public static class W {
  [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr h, IntPtr dc, uint f);
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] public static extern IntPtr GetDlgItem(IntPtr h, int id);
  [DllImport("user32.dll")] public static extern IntPtr SendMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
  [DllImport("user32.dll")] public static extern bool IsWindowEnabled(IntPtr h);
  [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
  [StructLayout(LayoutKind.Sequential)] public struct RECT { public int L, T, R, B; }
}
'@
function Shot($h, $name) {
  $r = New-Object W+RECT; [void][W]::GetWindowRect($h, [ref]$r)
  $bmp = New-Object System.Drawing.Bitmap ($r.R - $r.L), ($r.B - $r.T)
  $g = [System.Drawing.Graphics]::FromImage($bmp); $dc = $g.GetHdc()
  [void][W]::PrintWindow($h, $dc, 2); $g.ReleaseHdc($dc); $g.Dispose()
  $bmp.Save((Join-Path $out $name), [System.Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()
}
function Click($h) { [void][W]::SendMessage([W]::GetDlgItem($h, 1), 0xF5, [IntPtr]::Zero, [IntPtr]::Zero) }

$exe = Get-ChildItem (Join-Path $root 'dist') -Filter 'Nicole-wandelt-um-Setup-*.exe' | Sort-Object LastWriteTime -Descending | Select-Object -First 1
$p = Start-Process $exe.FullName -PassThru
$h = [IntPtr]::Zero
for ($i = 0; $i -lt 120 -and $h -eq [IntPtr]::Zero; $i++) { Start-Sleep -Milliseconds 500; $p.Refresh(); $h = $p.MainWindowHandle }
if ($h -eq [IntPtr]::Zero) { throw 'Kein Installationsfenster gefunden.' }
Start-Sleep -Milliseconds 1200
Shot $h 'install-1.png'
Click $h
$n = 2
for ($i = 0; $i -lt 240; $i++) {
  Start-Sleep -Milliseconds 700
  if ($p.HasExited) { break }
  $btn = [W]::GetDlgItem($h, 1)
  if ($i -eq 2 -or $i -eq 6 -or $i -eq 14) { Shot $h "install-$n.png"; $n++ }
  if ($i -gt 4 -and [W]::IsWindowEnabled($btn) -and [W]::IsWindowVisible($btn)) {
    Start-Sleep -Milliseconds 800
    Shot $h 'install-ende.png'
    if ($args -contains 'starten') { Click $h } else {
      $run = [W]::GetDlgItem([W]::GetDlgItem($h, 0), 1203)
      Click $h
    }
    break
  }
}
Start-Sleep -Seconds 3
"Schritte fotografiert: $($n - 1) + Ende"
Get-ChildItem $out -Filter 'install-*.png' | Select-Object Name, Length
