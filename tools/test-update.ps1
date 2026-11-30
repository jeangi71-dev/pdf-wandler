# Spielt eine Aktualisierung so durch, wie das Programm sie ausloest (--updated /S), und fotografiert das Fenster.
# Aufruf: test-update.ps1 [starten]   (mit "starten" wie nach "Jetzt aktualisieren": Programm oeffnet sich danach wieder)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$out = Join-Path $root 'test-out'
Add-Type -AssemblyName System.Drawing
Add-Type @'
using System; using System.Runtime.InteropServices;
public static class WU {
  [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr h, IntPtr dc, uint f);
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
  [StructLayout(LayoutKind.Sequential)] public struct RECT { public int L, T, R, B; }
}
'@
function Shot($h, $name) {
  $r = New-Object WU+RECT; [void][WU]::GetWindowRect($h, [ref]$r)
  if (($r.R - $r.L) -lt 50) { return }
  $bmp = New-Object System.Drawing.Bitmap ($r.R - $r.L), ($r.B - $r.T)
  $g = [System.Drawing.Graphics]::FromImage($bmp); $dc = $g.GetHdc()
  [void][WU]::PrintWindow($h, $dc, 2); $g.ReleaseHdc($dc); $g.Dispose()
  $bmp.Save((Join-Path $out $name), [System.Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()
}
$app = "$env:LOCALAPPDATA\Programs\Nicole wandelt um\Nicole wandelt um.exe"
$exe = Get-ChildItem (Join-Path $root 'dist') -Filter 'Nicole-wandelt-um-Setup-*.exe' | Sort-Object LastWriteTime -Descending | Select-Object -First 1
$a = @('--updated', '/S'); if ($args -contains 'starten') { $a += '--force-run' }
"Starte: $($exe.Name) $($a -join ' ')"
$t0 = Get-Date
$p = Start-Process $exe.FullName -ArgumentList $a -PassThru
$n = 1; $seen = $false
while (-not $p.HasExited -and ((Get-Date) - $t0).TotalSeconds -lt 180) {
  Start-Sleep -Milliseconds 1500
  $p.Refresh(); $h = $p.MainWindowHandle
  if ($h -and $h -ne [IntPtr]::Zero -and [WU]::IsWindowVisible($h)) {
    $seen = $true
    $s = [int]((Get-Date) - $t0).TotalSeconds
    if ($n -le 3 -and ($s -ge 4 * $n)) { Shot $h "update-$n.png"; $n++ }
    $last = $h
  }
}
"Fenster sichtbar: $seen | Dauer: $([int]((Get-Date) - $t0).TotalSeconds) s | Ende-Code: $($p.ExitCode)"
Start-Sleep -Seconds 6
"Version danach: " + (Get-Item $app).VersionInfo.ProductVersion
$run = Get-CimInstance Win32_Process -Filter "Name like 'Nicole wandelt um%'" | Where-Object { $_.CommandLine -notmatch '--type=' }
"Programm laeuft danach: " + [bool]$run + $(if ($run) { ' | ' + ($run.CommandLine -replace '^"[^"]*"\s*', '') })

