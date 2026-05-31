param(
  [string]$OutFile = "C:\Users\shiva\FigmaURL\elementor_pages.json",
  [string]$LogFile = "C:\Users\shiva\FigmaURL\scrape_elementor.log"
)

$urls = @(
  "https://anatomyisland.org/medkidsstaging.infinityfreeapp.com/?page_id=46935",
  "https://anatomyisland.org/medkidsstaging.infinityfreeapp.com/body-parts-that-help-you-stand/",
  "https://anatomyisland.org/medkidsstaging.infinityfreeapp.com/body-parts-that-help-you-stand-duplicate-734/",
  "https://anatomyisland.org/medkidsstaging.infinityfreeapp.com/?page_id=30676",
  "https://anatomyisland.org/medkidsstaging.infinityfreeapp.com/body_invaders-copy-copy-copy/"
)

$ua = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
$headers = @{
  "User-Agent" = $ua
  "Accept" = "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,*/*;q=0.8"
  "Accept-Language" = "en-US,en;q=0.9"
  "Cache-Control" = "no-cache"
}

function Decode-Entities([string]$s) {
  if ($null -eq $s) { return $null }
  $s = $s -replace '&#8211;','-'
  $s = $s -replace '&#8212;','-'
  $s = $s -replace '&#8217;',"'"
  $s = $s -replace '&#8216;',"'"
  $s = $s -replace '&#8220;','"'
  $s = $s -replace '&#8221;','"'
  $s = $s -replace '&amp;','&'
  $s = $s -replace '&nbsp;',' '
  $s = $s -replace '&quot;','"'
  $s = $s -replace '&#039;',"'"
  return $s
}

function Extract-Page([string]$html, [string]$url) {
  # Title
  $title = $null
  if ($html -match "(?is)<title[^>]*>(.*?)</title>") {
    $title = Decode-Entities(($matches[1] -replace '\s+',' ').Trim())
  }
  # Strip " - Medkids_Staging" suffix
  $cleanTitle = $title -replace '\s*-\s*Medkids_Staging\s*$',''

  # Meta description
  $meta = $null
  if ($html -match '(?is)<meta[^>]*name=["'']description["''][^>]*content=["'']([^"'']*)["'']') {
    $meta = Decode-Entities($matches[1].Trim())
  }

  # All image filenames (excluding obvious chrome)
  $imgs = New-Object System.Collections.ArrayList
  foreach ($m in [regex]::Matches($html, '<img[^>]*src=["'']([^"'']+)["'']')) {
    $src = $m.Groups[1].Value
    if ($src -match '/([^/?]+\.(?:png|jpg|jpeg|gif|webp|svg))(?:\?|$)') {
      $fn = $matches[1]
      if ($fn -notmatch '(?i)logo|loader|spinner|placeholder|sprite|favicon|^\d+x\d+|^\d+$') {
        [void]$imgs.Add($fn)
      }
    }
  }

  # Headings
  $headings = New-Object System.Collections.ArrayList
  foreach ($m in [regex]::Matches($html, '(?is)<h([1-3])[^>]*>(.*?)</h\1>')) {
    $txt = Decode-Entities(($m.Groups[2].Value -replace '<[^>]+>','' -replace '\s+',' ').Trim())
    if ($txt.Length -gt 0 -and $txt.Length -lt 300) { [void]$headings.Add($txt) }
  }

  # Visible text BEFORE nav (page-specific zone)
  $navIdx = $html.IndexOf('<nav')
  if ($navIdx -lt 0) { $navIdx = $html.Length }
  $pre = $html.Substring(0, $navIdx)
  $cleaned = $pre -replace '(?is)<script[^>]*>.*?</script>',' '
  $cleaned = $cleaned -replace '(?is)<style[^>]*>.*?</style>',' '
  $cleaned = $cleaned -replace '(?is)<[^>]+>',' '
  $cleaned = Decode-Entities $cleaned
  $cleaned = ($cleaned -replace '\s+',' ').Trim()

  # Pull out unique chunks 4-200 chars
  $segments = @($cleaned -split '\s{2,}|\.\s|\?\s|!\s' | ForEach-Object { $_.Trim() } | Where-Object { $_.Length -ge 4 -and $_.Length -lt 200 } | Select-Object -Unique | Select-Object -First 50)

  return [pscustomobject]@{
    url = $url
    title_raw = $title
    title = $cleanTitle
    meta_description = $meta
    headings = @($headings | Select-Object -Unique)
    image_filenames = @($imgs | Select-Object -Unique | Select-Object -First 50)
    visible_text = $segments
  }
}

$results = @()
foreach ($u in $urls) {
  $maxRetry = 4
  $page = $null
  for ($r = 1; $r -le $maxRetry; $r++) {
    try {
      $resp = Invoke-WebRequest -Uri $u -Headers $headers -UseBasicParsing -TimeoutSec 60 -ErrorAction Stop
      $page = Extract-Page $resp.Content $u
      "[OK r=$r] $u  title='$($page.title)' imgs=$($page.image_filenames.Count) headings=$($page.headings.Count)" | Tee-Object -FilePath $LogFile -Append
      break
    } catch {
      "[RETRY $r/$maxRetry] $u  $($_.Exception.Message)" | Tee-Object -FilePath $LogFile -Append
      Start-Sleep -Seconds (5 * $r)
    }
  }
  if ($null -eq $page) {
    "[FAIL] $u after $maxRetry retries" | Tee-Object -FilePath $LogFile -Append
    $page = [pscustomobject]@{ url=$u; title_raw=$null; title=$null; meta_description=$null; headings=@(); image_filenames=@(); visible_text=@(); error="fetch_failed" }
  }
  $results += $page
  Start-Sleep -Milliseconds 2500
}

$results | ConvertTo-Json -Depth 6 | Set-Content -Path $OutFile -Encoding utf8
"WROTE $OutFile ($($results.Count) pages)" | Tee-Object -FilePath $LogFile -Append
