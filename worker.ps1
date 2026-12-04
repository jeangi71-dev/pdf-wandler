# Hintergrund-Helfer: laesst das installierte Microsoft Office Dateien als PDF ausgeben.
# Auftraege kommen zeilenweise als Base64-JSON ueber die Standardeingabe, Antworten gehen genauso zurueck.
$ErrorActionPreference = 'Stop'
$apps = @{}
$script:pptWasRunning = $false
$m = [Type]::Missing

function Send-Msg($o) {
  $j = ConvertTo-Json $o -Compress -Depth 4
  [Console]::Out.WriteLine([Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($j)))
  [Console]::Out.Flush()
}

function New-App($prog, $procName) {
  $before = @(Get-Process $procName -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
  $a = New-Object -ComObject $prog
  $after = @(Get-Process $procName -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
  foreach ($id in $after) { if ($before -notcontains $id) { $st = ''; try { $st = [string](Get-Process -Id $id).StartTime.Ticks } catch {}; Send-Msg @{ event = 'pid'; pid = $id; start = $st } } }
  return $a
}

function Get-Excel {
  if (-not $apps.excel) {
    $a = New-App 'Excel.Application' 'EXCEL'
    $a.Visible = $false; $a.DisplayAlerts = $false; $a.AskToUpdateLinks = $false; $a.EnableEvents = $false
    try { $a.AutomationSecurity = 3 } catch {}
    $apps.excel = $a
  }
  return $apps.excel
}

function Get-Word {
  if (-not $apps.word) {
    $a = New-App 'Word.Application' 'WINWORD'
    $a.Visible = $false; $a.DisplayAlerts = 0
    try { $a.AutomationSecurity = 3 } catch {}
    try { $a.Options.UpdateLinksAtOpen = $false } catch {}
    $apps.word = $a
  }
  return $apps.word
}

function Get-Ppt {
  if (-not $apps.ppt) {
    $script:pptWasRunning = [bool](Get-Process POWERPNT -ErrorAction SilentlyContinue)
    $a = New-App 'PowerPoint.Application' 'POWERPNT'
    try { $a.AutomationSecurity = 3 } catch {}
    $apps.ppt = $a
  }
  return $apps.ppt
}

function Convert-Excel($job) {
  $x = Get-Excel
  # "Local" nur bei Textdateien: bei manchen xlsx-Dateien scheitert das Oeffnen sonst ("Open-Eigenschaft kann nicht zugeordnet werden").
  $local = [bool]($job.input -match '\.(csv|txt)$')
  $wb = $x.Workbooks.Open($job.input, 0, $true, $m, '', $m, $true, $m, $m, $m, $m, $m, $false, $local)
  try {
    $q = 0; if ($job.small) { $q = 1 }
    $all = @()
    foreach ($s in $wb.Sheets) { if ($s.Visible -eq -1) { $all += [string]$s.Name } }
    $sheets = $all.Count
    $want = @()
    if ($job.sheetNames) { $want = @($job.sheetNames | Where-Object { $all -contains $_ }) }
    if ($job.fitWidth) {
      foreach ($ws in $wb.Worksheets) {
        try { $ws.PageSetup.Zoom = $false; $ws.PageSetup.FitToPagesWide = 1; $ws.PageSetup.FitToPagesTall = $false } catch {}
      }
    }
    if ($job.activeOnly) {
      $wb.ActiveSheet.ExportAsFixedFormat(0, $job.output, $q, $true, $false, $m, $m, $false)
    } elseif ($want.Count -gt 0 -and $want.Count -lt $all.Count) {
      # Nur die gewaehlten Blaetter: die uebrigen in der (nur lesend geoeffneten) Mappe ausblenden. Bei geschuetzter Mappe stattdessen auswaehlen.
      $hidden = $false
      try {
        foreach ($s in $wb.Sheets) { if ($s.Visible -eq -1 -and $want -notcontains [string]$s.Name) { $s.Visible = 0 } }
        $hidden = $true
      } catch {}
      if ($hidden) {
        $wb.ExportAsFixedFormat(0, $job.output, $q, $true, $false, $m, $m, $false)
      } else {
        $first = $true
        foreach ($n in $want) { $wb.Sheets.Item($n).Select($first); $first = $false }
        $x.ActiveWindow.SelectedSheets.ExportAsFixedFormat(0, $job.output, $q, $true, $false, $m, $m, $false)
      }
      $sheets = $want.Count
    } else {
      $wb.ExportAsFixedFormat(0, $job.output, $q, $true, $false, $m, $m, $false)
    }
  } finally { try { $wb.Close($false) } catch {} }
  return @{ sheets = $sheets; sheetNames = $all }
}

function Convert-Word($job) {
  $w = Get-Word
  $q = 0; if ($job.small) { $q = 1 }
  $doc = $w.Documents.Open($job.input, $false, $true, $false, 'x')
  try {
    $doc.ExportAsFixedFormat($job.output, 17, $false, $q, 0, 1, 1, 0, $true, $true, 1, $true, $true, $false)
  } finally { try { $doc.Close(0) } catch {} }
  return @{}
}

function Convert-Ppt($job) {
  $p = Get-Ppt
  # Der Zusatz "::x::" gibt ein Passwort mit: geschuetzte Dateien melden dann sofort einen Fehler, statt unsichtbar nachzufragen.
  $pres = $p.Presentations.Open($job.input + '::x::', -1, 0, 0)
  try { $pres.SaveAs($job.output, 32) } finally { try { $pres.Close() } catch {} }
  return @{}
}

function Reset-App($kind) {
  if ($apps[$kind]) {
    try { if ($kind -eq 'word') { $apps[$kind].Quit() } elseif ($kind -ne 'ppt' -or -not $script:pptWasRunning) { $apps[$kind].Quit() } } catch {}
    $apps[$kind] = $null
  }
}

try {
  while ($true) {
    $line = [Console]::In.ReadLine()
    if ($null -eq $line) { break }
    if (-not $line.Trim()) { continue }
    $job = ConvertFrom-Json ([Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($line)))
    if ($job.cmd -eq 'quit') { break }
    $res = $null
    $attempt = 0
    while ($null -eq $res) {
      $attempt++
      try {
        if (Test-Path -LiteralPath $job.output) { Remove-Item -LiteralPath $job.output -Force }
        if ($job.kind -eq 'excel') { $r = Convert-Excel $job }
        elseif ($job.kind -eq 'word') { $r = Convert-Word $job }
        elseif ($job.kind -eq 'ppt') { $r = Convert-Ppt $job }
        else { throw "Unbekannter Typ: $($job.kind)" }
        if (-not (Test-Path -LiteralPath $job.output)) { throw 'Es wurde kein PDF erzeugt.' }
        $r.ok = $true
        $res = $r
      } catch {
        $msg = $_.Exception.Message
        $lost = $msg -match 'RPC|0x800706|0x8001010|0x80010'
        Reset-App $job.kind
        if (-not $lost -or $attempt -ge 2) { $res = @{ ok = $false; error = $msg } }
      }
    }
    Send-Msg $res
  }
} finally {
  if ($apps.excel) { try { $apps.excel.Quit() } catch {} }
  if ($apps.word) { try { $apps.word.Quit() } catch {} }
  if ($apps.ppt -and -not $script:pptWasRunning) { try { if ($apps.ppt.Presentations.Count -eq 0) { $apps.ppt.Quit() } } catch {} }
}
