param(
  # Pass via -Token, or set $env:FIGMA_TOKEN before invoking.
  # Generate a token at https://www.figma.com/developers/api#access-tokens
  [string]$Token = $env:FIGMA_TOKEN,
  [string]$UrlsFile = "C:\Users\shiva\FigmaURL\figma_urls.txt",
  [string]$CacheFile = "C:\Users\shiva\FigmaURL\figma_data_cache.json",
  [string]$LogFile = "C:\Users\shiva\FigmaURL\fetch_figma.log",
  [int]$PaceMs = 2200
)

$ErrorActionPreference = "Stop"
$h = @{ "X-Figma-Token" = $Token }

# Load existing cache so we can resume
$cache = @{}
if (Test-Path $CacheFile) {
  try {
    $existing = Get-Content $CacheFile -Raw | ConvertFrom-Json
    foreach ($e in $existing) { $cache[$e.figma_url] = $e }
    "Resumed cache with $($cache.Count) entries" | Tee-Object -FilePath $LogFile -Append
  } catch {
    "Could not parse existing cache; starting fresh" | Tee-Object -FilePath $LogFile -Append
  }
}

function Save-Cache {
  $arr = @($cache.Values)
  $arr | ConvertTo-Json -Depth 6 | Set-Content -Path $CacheFile -Encoding utf8
}

function Extract-Key([string]$url) {
  if ($url -match "figma\.com/(?:file|design)/([A-Za-z0-9]+)") { return $matches[1] }
  return $null
}

function Walk($node, [System.Collections.ArrayList]$texts, [System.Collections.ArrayList]$frames) {
  if ($null -eq $node) { return }
  if ($node.type -eq 'TEXT' -and $node.characters) {
    $t = ($node.characters -replace '\s+', ' ').Trim()
    if ($t.Length -gt 0 -and $t.Length -lt 500) { [void]$texts.Add($t) }
  }
  if ($node.type -in @('FRAME','COMPONENT','INSTANCE','SECTION','CANVAS','GROUP') -and $node.name) {
    $n = $node.name.Trim()
    if ($n.Length -gt 0) { [void]$frames.Add($n) }
  }
  if ($node.children) { foreach ($c in $node.children) { Walk $c $texts $frames } }
}

$urls = Get-Content $UrlsFile | Where-Object { $_.Trim() -ne "" }
$total = $urls.Count
$i = 0
$done = 0; $failed = 0; $inacc = 0; $skipped = 0

foreach ($url in $urls) {
  $i++
  $url = $url.Trim()
  if ($cache.ContainsKey($url) -and $cache[$url].status -eq 'ok') {
    $skipped++; continue
  }
  $key = Extract-Key $url
  if (-not $key) {
    "[$i/$total] BAD URL: $url" | Tee-Object -FilePath $LogFile -Append
    $cache[$url] = [pscustomobject]@{ figma_url=$url; file_key=$null; status='bad_url'; file_name=$null; texts=@(); frames=@(); pages=@() }
    Save-Cache; continue
  }
  $uri = "https://api.figma.com/v1/files/$key/nodes?ids=0:1&depth=20"

  $attempt = 0; $ok = $false; $lastErr = $null
  while ($attempt -lt 5 -and -not $ok) {
    $attempt++
    try {
      $r = Invoke-RestMethod -Uri $uri -Headers $h -Method Get -ErrorAction Stop
      $root = $r.nodes.'0:1'
      $texts  = New-Object System.Collections.ArrayList
      $frames = New-Object System.Collections.ArrayList
      $pages  = @()
      if ($null -ne $root -and $null -ne $root.document) {
        Walk $root.document $texts $frames
        if ($root.document.type -eq 'CANVAS') { $pages = @($root.document.name) }
      }
      # Dedupe and cap to keep cache small
      $textsArr  = @($texts  | Select-Object -Unique | Select-Object -First 400)
      $framesArr = @($frames | Select-Object -Unique | Select-Object -First 200)
      $cache[$url] = [pscustomobject]@{
        figma_url = $url
        file_key  = $key
        file_name = $r.name
        last_modified = $r.lastModified
        status = 'ok'
        pages  = $pages
        texts  = $textsArr
        frames = $framesArr
      }
      $done++
      "[$i/$total] OK   $($r.name)  (texts=$($textsArr.Count) frames=$($framesArr.Count))" | Tee-Object -FilePath $LogFile -Append
      $ok = $true
    } catch {
      $code = $null
      try { $code = $_.Exception.Response.StatusCode.value__ } catch {}
      $lastErr = "$code"
      if ($code -eq 429) {
        $wait = [Math]::Min(60, 5 * [Math]::Pow(2, $attempt))
        "[$i/$total] 429  $key  attempt=$attempt backoff=${wait}s" | Tee-Object -FilePath $LogFile -Append
        Start-Sleep -Seconds $wait
      } elseif ($code -eq 404 -or $code -eq 403) {
        "[$i/$total] $code  $key  (inaccessible)" | Tee-Object -FilePath $LogFile -Append
        $cache[$url] = [pscustomobject]@{ figma_url=$url; file_key=$key; status="http_$code"; file_name=$null; texts=@(); frames=@(); pages=@() }
        $inacc++
        $ok = $true  # don't retry inaccessible
      } else {
        "[$i/$total] ERR $code $key $($_.Exception.Message)" | Tee-Object -FilePath $LogFile -Append
        Start-Sleep -Seconds 3
      }
    }
  }
  if (-not $ok) {
    $failed++
    $cache[$url] = [pscustomobject]@{ figma_url=$url; file_key=$key; status="fail_$lastErr"; file_name=$null; texts=@(); frames=@(); pages=@() }
  }
  Save-Cache
  Start-Sleep -Milliseconds $PaceMs
}

"DONE total=$total ok=$done inaccessible=$inacc failed=$failed skipped=$skipped" | Tee-Object -FilePath $LogFile -Append
