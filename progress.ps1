# progress.ps1
# Live progress monitor for kiwi_orchestrator. Updates every 3 seconds.
# Reads cache + log to show: progress bar, OK/fail counts, current file, ETA.

$work = "C:\Users\shiva\FigmaURL"
$cacheFile = "$work\figma_data_cache.json"
$logFile = "$work\kiwi_orchestrator.log"
$urlsFile = "$work\figma_urls.txt"

$totalUrls = (Get-Content $urlsFile | Where-Object { $_.Trim() }).Count
$startTime = Get-Date
$lastDoneCount = 0
$lastUpdate = Get-Date

$host.UI.RawUI.WindowTitle = "FigmaURL Progress"

while ($true) {
  Clear-Host

  # --- header ---
  Write-Host "Figma -> Elementor Mapping  |  Live Progress" -ForegroundColor Cyan
  Write-Host ("=" * 60) -ForegroundColor Cyan
  Write-Host "Time: $((Get-Date).ToString('HH:mm:ss'))" -ForegroundColor Gray

  # --- cache stats ---
  $okCount = 0; $failCount = 0; $cacheTotal = 0
  try {
    $c = Get-Content $cacheFile -Raw | ConvertFrom-Json
    $cacheTotal = $c.Count
    $okCount   = ($c | Where-Object { $_.status -eq 'ok' }).Count
    $failCount = ($c | Where-Object { $_.status -ne 'ok' }).Count
  } catch {
    Write-Host "  (cache unreadable - might be mid-write, retrying...)" -ForegroundColor Yellow
  }

  $processed = $cacheTotal
  $remaining = $totalUrls - $processed

  # --- progress bar ---
  $barWidth = 50
  $pct = if ($totalUrls -gt 0) { [Math]::Min(100, [Math]::Round(100 * $processed / $totalUrls)) } else { 0 }
  $filled = [Math]::Floor($barWidth * $pct / 100)
  $bar = ("#" * $filled) + ("." * ($barWidth - $filled))
  Write-Host ""
  Write-Host "  [$bar] $pct%" -ForegroundColor Green
  Write-Host ""
  Write-Host ("  Processed: {0,4} / {1,-4}     OK: {2,-4}  Fail: {3,-4}  Remaining: {4,-4}" -f $processed, $totalUrls, $okCount, $failCount, $remaining) -ForegroundColor White

  # --- success rate ---
  if ($processed -gt 0) {
    $sr = [Math]::Round(100 * $okCount / $processed, 1)
    Write-Host ("  Success rate: {0}%" -f $sr) -ForegroundColor Gray
  }

  # --- ETA ---
  $elapsed = (Get-Date) - $startTime
  if ($processed -gt 0 -and $remaining -gt 0) {
    $perItem = $elapsed.TotalSeconds / $processed
    $etaSec = $perItem * $remaining
    $etaMin = [Math]::Floor($etaSec / 60)
    $etaSecRem = [Math]::Floor($etaSec % 60)
    Write-Host ("  Elapsed: {0}m {1}s    ETA: ~{2}m {3}s    ({4:n1}s/file)" -f `
        [Math]::Floor($elapsed.TotalMinutes), [Math]::Floor($elapsed.TotalSeconds % 60), `
        $etaMin, $etaSecRem, $perItem) -ForegroundColor Gray
  }

  # --- current activity ---
  Write-Host ""
  Write-Host "  Current activity:" -ForegroundColor Cyan
  if (Test-Path $logFile) {
    $tail = Get-Content $logFile -Tail 6 -ErrorAction SilentlyContinue
    foreach ($line in $tail) {
      $color = "DarkGray"
      if ($line -match '  OK: ')        { $color = "Green" }
      elseif ($line -match 'FAIL')      { $color = "Red" }
      elseif ($line -match 'capturing') { $color = "Yellow" }
      elseif ($line -match 'decoding')  { $color = "Yellow" }
      elseif ($line -match '\[\d+/')    { $color = "Cyan" }
      # Trim timestamp prefix for readability
      $trimmed = $line -replace '^\[[^\]]+\] ', ''
      Write-Host "    $trimmed" -ForegroundColor $color
    }
  }

  # --- orchestrator process ---
  Write-Host ""
  $orch = Get-Process node -ErrorAction SilentlyContinue | Where-Object {
    try { (Get-CimInstance Win32_Process -Filter "ProcessId=$($_.Id)" -ErrorAction Stop).CommandLine -match 'kiwi_orchestrator' } catch { $false }
  }
  if ($orch) {
    Write-Host "  Orchestrator: RUNNING (PID $($orch.Id))" -ForegroundColor Green
  } else {
    Write-Host "  Orchestrator: NOT RUNNING" -ForegroundColor Red
  }

  # --- footer ---
  Write-Host ""
  Write-Host ("-" * 60) -ForegroundColor DarkGray
  Write-Host "  Auto-refreshes every 3s.  Close window to stop." -ForegroundColor DarkGray

  # --- exit if done ---
  if ((Select-String -Path $logFile -Pattern '^.*DONE: ' -ErrorAction SilentlyContinue)) {
    Write-Host ""
    Write-Host "  *** ORCHESTRATOR FINISHED ***" -ForegroundColor Green
    Write-Host ""
    Read-Host "Press Enter to close"
    break
  }

  Start-Sleep -Seconds 3
}
