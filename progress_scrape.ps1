# Live progress monitor for the Playwright scrape.
$host.UI.RawUI.WindowTitle = "Elementor Scrape Progress"
while ($true) {
  Clear-Host
  Write-Host "Elementor Scrape Progress" -ForegroundColor Cyan
  Write-Host "=========================" -ForegroundColor Cyan
  Write-Host "Time: $((Get-Date).ToString('HH:mm:ss'))" -ForegroundColor Gray
  try {
    $data = Get-Content 'C:\Users\shiva\FigmaURL\elementor_pages.json' -Raw | ConvertFrom-Json
    if ($null -eq $data) { $data = @() }
    $n = @($data).Count
    $ok = @($data | Where-Object { -not $_.error }).Count
    $fail = $n - $ok
    $pct = if ($n -gt 0) { [Math]::Round(100 * $n / 303) } else { 0 }
    $filled = [Math]::Floor(50 * $pct / 100)
    $bar = ('#' * $filled) + ('.' * (50 - $filled))
    Write-Host ""
    Write-Host "  [$bar] $pct%" -ForegroundColor Green
    Write-Host ""
    Write-Host ("  Scraped: {0,4} / 303     OK: {1,-4}  Fail: {2,-4}" -f $n, $ok, $fail) -ForegroundColor White
    if ($n -gt 0) {
      Write-Host ""
      Write-Host "  Latest 5 pages:" -ForegroundColor Cyan
      foreach ($e in ($data | Select-Object -Last 5)) {
        if ($e.error) {
          Write-Host ("    [FAIL] {0}" -f $e.url.Substring(0,[Math]::Min(80,$e.url.Length))) -ForegroundColor Red
        } else {
          Write-Host ("    [ OK ] {0}" -f $e.title) -ForegroundColor Green
        }
      }
    }
  } catch {
    Write-Host "  (cache temporarily unreadable)" -ForegroundColor Yellow
  }
  Write-Host ""
  Write-Host "Auto-refreshes every 3s. Close window to stop." -ForegroundColor DarkGray
  Start-Sleep -Seconds 3
}
