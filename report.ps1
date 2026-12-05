# Stock technical analysis + news + market sentiment report (no Python needed).
# Works with Windows PowerShell 5.1 and PowerShell 7.
# Usage:  double-click run.bat
#         or: powershell -ExecutionPolicy Bypass -File report.ps1 [-Tickers GOOGL,AAPL] [-Days 180] [-NewsDays 7]
#             [-Range 10y] [-Benchmark QQQ] [-CopyTo "C:\Users\me\OneDrive\StockReport"] [-NoOpen]
# Data: Yahoo Finance chart API (prices), Yahoo Finance / Google News / Bing News RSS (news),
#       CNN Fear & Greed (optional, best effort). No API key.
# For information only, not investment advice.

param(
    [string[]]$Tickers,
    [string]$HoldingsFile = (Join-Path $PSScriptRoot 'holdings.csv'),
    [string]$Out = (Join-Path $PSScriptRoot 'report.html'),
    [int]$Days = 180,
    [int]$NewsDays = 7,
    [string]$Range = '10y',
    [string]$Benchmark = 'QQQ',
    [string]$CopyTo = '',
    [switch]$NoOpen
)

$ErrorActionPreference = 'Stop'
try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch {}
$UA = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36'

# optional settings file (one line: CopyTo=C:\path)
$cfgFile = Join-Path $PSScriptRoot 'settings.txt'
if (-not $CopyTo -and (Test-Path $cfgFile)) {
    foreach ($line in (Get-Content $cfgFile -Encoding UTF8)) {
        if ($line -match '^\s*CopyTo\s*=\s*(.+?)\s*$') { $CopyTo = $Matches[1] }
    }
}

function Get-Text([string]$url, [int]$tries = 3) {
    $wait = 2
    for ($k = 1; $k -le $tries; $k++) {
        try {
            $r = Invoke-WebRequest -Uri $url -UserAgent $UA -UseBasicParsing -TimeoutSec 20 -Headers @{ 'Accept-Language' = 'en-US,en;q=0.9' }
            $ms = New-Object System.IO.MemoryStream
            $r.RawContentStream.Position = 0
            $r.RawContentStream.CopyTo($ms)
            return [Text.Encoding]::UTF8.GetString($ms.ToArray())
        } catch {
            $code = 0
            try { $code = [int]$_.Exception.Response.StatusCode } catch {}
            $retryable = ($code -eq 429) -or ($code -ge 500) -or ($code -eq 0)
            if ($k -ge $tries -or -not $retryable) { throw }
            Start-Sleep -Seconds $wait
            $wait *= 3
        }
    }
}

function Get-Prices([string]$t, [string]$rng = $Range) {
    $last = $null
    foreach ($h in 'query1', 'query2') {
        try {
            $json = Get-Text "https://$h.finance.yahoo.com/v8/finance/chart/$([uri]::EscapeDataString($t))?range=$rng&interval=1d&includePrePost=false" 2
            $res = ($json | ConvertFrom-Json).chart.result[0]
            if (-not $res -or -not $res.timestamp) { throw "no data for $t" }
            $q = $res.indicators.quote[0]
            $nm = if ($res.meta.longName) { [string]$res.meta.longName } elseif ($res.meta.shortName) { [string]$res.meta.shortName } else { '' }
            return @{ t = @($res.timestamp); o = @($q.open); h = @($q.high); l = @($q.low); c = @($q.close); v = @($q.volume); name = $nm }
        } catch { $last = $_.Exception.Message }
    }
    throw $last
}

function Get-Rss([string]$url, [string]$defaultSource) {
    [xml]$x = Get-Text $url
    $items = @()
    foreach ($i in $x.rss.channel.item) {
        $src = $defaultSource
        if ($i.source) { $src = if ($i.source.'#text') { $i.source.'#text' } else { [string]$i.source } }
        $date = $null
        try { $date = ([DateTimeOffset]::Parse([string]$i.pubDate)).UtcDateTime } catch {}
        $link = [string]$i.link
        if ($link -match 'bing\.com/news/apiclick\.aspx.*[?&]url=([^&]+)') { $link = [uri]::UnescapeDataString($Matches[1]) }
        $items += [pscustomobject]@{ title = [string]$i.title; link = $link; source = $src; date = $date }
    }
    return $items
}

function Get-News([string]$t, [string]$name = '') {
    $all = @(); $errs = @()
    $enc = [uri]::EscapeDataString($t)
    $word = (($name -replace '[,.()]', ' ').Split(' ', [StringSplitOptions]::RemoveEmptyEntries) | Where-Object { $_.Length -gt 2 -and $_ -notmatch '^(Inc|Corp|Corporation|The|Invesco)$' } | Select-Object -First 1)
    $q = if ($word) { [uri]::EscapeDataString("$t OR `"$word`"") } else { "$enc+stock" }
    $sources = @(
        @{ name = 'Yahoo'; url = "https://feeds.finance.yahoo.com/rss/2.0/headline?s=$enc&region=US&lang=en-US"; src = 'Yahoo Finance' },
        @{ name = 'Google News'; url = "https://news.google.com/rss/search?q=$q+when:${NewsDays}d&hl=en-US&gl=US&ceid=US:en"; src = 'Google News' },
        @{ name = 'Bing News'; url = "https://www.bing.com/news/search?q=$q&format=rss&setlang=en-US"; src = 'Bing News' }
    )
    foreach ($s in $sources) {
        try { $got = @(Get-Rss $s.url $s.src); $all += $got } catch { $errs += "$($s.name)" }
        Start-Sleep -Milliseconds 400
    }
    $cutoff = (Get-Date).ToUniversalTime().AddDays(-$NewsDays)
    $seen = @{}; $out = @()
    foreach ($n in ($all | Sort-Object { if ($_.date) { $_.date } else { [datetime]::MinValue } } -Descending)) {
        if (-not $n.title) { continue }
        $key = ($n.title -split ' - ')[0].Trim().ToLower()
        if ($key.Length -gt 80) { $key = $key.Substring(0, 80) }
        if ($seen.ContainsKey($key) -or ($n.date -and $n.date -lt $cutoff)) { continue }
        $seen[$key] = 1
        $out += [pscustomobject]@{ title = $n.title; link = $n.link; source = $n.source; date = if ($n.date) { $n.date.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'") } else { $null } }
        if ($out.Count -ge 40) { break }
    }
    return @{ news = @($out); errors = @($errs); q = $q }
}

# ---- 社交媒体：StockTwits（用户自己标注看多/看空；尽力而为，失败不影响报告）。Reddit 屏蔽了云端服务器，X 的接口按条收费，所以没用 ----
function Get-StockTwits([string]$t) {
    $msgs = @(); $max = $null
    for ($k = 0; $k -lt 10; $k++) {
        $u = "https://api.stocktwits.com/api/2/streams/symbol/$([uri]::EscapeDataString($t)).json" + $(if ($max) { "?max=$max" } else { '' })
        $j = (Get-Text $u 2) | ConvertFrom-Json
        if (-not $j.messages) { break }
        foreach ($m in $j.messages) {
            $s = $null; if ($m.entities -and $m.entities.sentiment) { $s = [string]$m.entities.sentiment.basic }
            $cd = $m.created_at; if ($cd -is [datetime]) { $cd = $cd.ToUniversalTime().ToString("yyyy-MM-dd'T'HH:mm:ss'Z'") }
            $msgs += [pscustomobject]@{ id = [int64]$m.id; d = [string]$cd; s = $s; b = ([string]$m.body).Substring(0, [Math]::Min(200, ([string]$m.body).Length)); f = [int]$m.user.followers }
        }
        $max = $j.cursor.max; if (-not $j.cursor.more) { break }
        Start-Sleep -Milliseconds 700
    }
    return @($msgs)
}
# 近 8 周的新闻标题（按周分段查 Google News，避免只拿到最近几天），用于新闻情绪走势
function Get-NewsHistory([string]$q, [int]$weeks = 8) {
    $all = @(); $seen = @{}
    $today = (Get-Date).ToUniversalTime().Date
    for ($w = 0; $w -lt $weeks; $w++) {
        $before = $today.AddDays(1 - 7 * $w).ToString('yyyy-MM-dd'); $after = $today.AddDays(-7 * ($w + 1)).ToString('yyyy-MM-dd')
        $url = "https://news.google.com/rss/search?q=$q+after:$after+before:$before&hl=en-US&gl=US&ceid=US:en"
        try {
            $got = @(Get-Rss $url 'Google News'); $k = 0
            foreach ($n in $got) {
                if (-not $n.title -or -not $n.date) { continue }
                $key = ($n.title -split ' - ')[0].Trim().ToLower(); if ($key.Length -gt 80) { $key = $key.Substring(0, 80) }
                if ($seen.ContainsKey($key)) { continue }
                $seen[$key] = 1; $k++
                $all += [pscustomobject]@{ title = $n.title; link = $n.link; source = $n.source; date = $n.date.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'") }
                if ($k -ge 60) { break }
            }
        } catch { Write-Host "    news history week $w failed: $($_.Exception.Message)" -ForegroundColor Yellow }
        Start-Sleep -Milliseconds 800
    }
    return @($all)
}

function Get-FearGreed {
    $json = Get-Text 'https://production.dataviz.cnn.io/index/fearandgreed/graphdata' 2
    $fg = ($json | ConvertFrom-Json).fear_and_greed
    return @{ score = [double]$fg.score; rating = [string]$fg.rating; prev_week = [double]$fg.previous_1_week; prev_month = [double]$fg.previous_1_month }
}

# ---- holdings ----
$holdings = @()
if (-not $Tickers -and $env:STOCK_TICKERS) { $Tickers = @($env:STOCK_TICKERS) }
if ($Tickers) {
    foreach ($t in ($Tickers -join ',').Split(',')) { if ($t.Trim()) { $holdings += @{ ticker = $t.Trim().ToUpper(); shares = $null; cost = $null } } }
} elseif (Test-Path $HoldingsFile) {
    $lines = Get-Content $HoldingsFile -Encoding UTF8 | Where-Object { $_.Trim() -and -not $_.TrimStart().StartsWith('#') }
    foreach ($row in ($lines | ConvertFrom-Csv)) {
        if (-not $row.ticker) { continue }
        $sh = $null; $co = $null
        if ($row.shares -and $row.shares.Trim()) { $sh = [double]$row.shares }
        if ($row.cost -and $row.cost.Trim()) { $co = [double]$row.cost }
        $holdings += @{ ticker = $row.ticker.Trim().ToUpper(); shares = $sh; cost = $co }
    }
}
if (-not $holdings) { Write-Error 'No tickers. Edit holdings.csv or use -Tickers GOOGL,AAPL'; exit 1 }

# ---- stocks ----
$results = @()
foreach ($h in $holdings) {
    Write-Host "Fetching $($h.ticker) ..."
    $r = [ordered]@{ ticker = $h.ticker; shares = $h.shares; cost = $h.cost; socialErrors = @() }
    try {
        $p = Get-Prices $h.ticker
        foreach ($k in $p.Keys) { $r[$k] = $p[$k] }
        $n = Get-News $h.ticker $p.name
        $r.name = $p.name
        $r.news = $n.news; $r.newsErrors = $n.errors
        $r.newsHist = Get-NewsHistory $n.q
        try { $r.stocktwits = Get-StockTwits $h.ticker; Write-Host "  StockTwits: $($r.stocktwits.Count) messages" } catch { $r.socialErrors += @("StockTwits"); Write-Host "  StockTwits failed: $($_.Exception.Message)" -ForegroundColor Yellow }
        $note = if ($n.errors.Count) { " (skipped: $($n.errors -join ', '))" } else { '' }
        Write-Host ("  {0} bars, {1} news, {2} headlines in 8 weeks{3}" -f $p.c.Count, $n.news.Count, $r.newsHist.Count, $note)
    } catch {
        $r.error = $_.Exception.Message
        Write-Host "  FAILED: $($r.error)" -ForegroundColor Red
    }
    $results += $r
}

# ---- benchmark + market ----
$bench = $null
if ($Benchmark) {
    Write-Host "Fetching benchmark $Benchmark ..."
    try { $b = Get-Prices $Benchmark; $b.ticker = $Benchmark.ToUpper(); $bench = $b; Write-Host ("  {0} bars" -f $b.c.Count) }
    catch { Write-Host "  benchmark failed: $($_.Exception.Message)" -ForegroundColor Yellow }
}

Write-Host "Fetching market sentiment data ..."
$market = [ordered]@{}
foreach ($m in 'SPY', '^VIX', 'TLT', 'HYG', 'IEF') {
    try { $market[$m] = Get-Prices $m '10y' } catch { Write-Host "  $m failed: $($_.Exception.Message)" -ForegroundColor Yellow }
}
try { $market.cnn = Get-FearGreed; Write-Host ("  CNN Fear & Greed: {0:N0} ({1})" -f $market.cnn.score, $market.cnn.rating) }
catch { Write-Host "  CNN Fear & Greed unavailable, using own index only" }

# ---- StockTwits 情绪快照历史（靠 GitHub Actions 缓存在每次运行之间保留） ----
$histFile = Join-Path $PSScriptRoot 'history/social.json'
$hist = @{}
if (Test-Path $histFile) {
    try { $o = Get-Content $histFile -Raw -Encoding UTF8 | ConvertFrom-Json; foreach ($pp in $o.PSObject.Properties) { $hist[$pp.Name] = @($pp.Value | ForEach-Object { $dd = $_.d; if ($dd -is [datetime]) { $dd = $dd.ToString('yyyy-MM-dd') }; [pscustomobject]@{ d = [string]$dd; bull = [int]$_.bull; bear = [int]$_.bear; n = [int]$_.n; hrs = [double]$_.hrs } }) } } catch { Write-Host "  social history unreadable, starting fresh" }
}
$todayS = (Get-Date).ToString('yyyy-MM-dd')
foreach ($r in $results) {
    $m = @($r.stocktwits); if ($m.Count -lt 10) { continue }
    $bull = @($m | Where-Object { $_.s -eq 'Bullish' }).Count; $bear = @($m | Where-Object { $_.s -eq 'Bearish' }).Count
    $ds = @($m | ForEach-Object { [datetime]::Parse($_.d).ToUniversalTime() } | Sort-Object)
    $snap = [pscustomobject]@{ d = $todayS; bull = $bull; bear = $bear; n = $m.Count; hrs = [math]::Round(($ds[-1] - $ds[0]).TotalHours, 1) }
    $arr = @(@(@($hist[$r.ticker]) | Where-Object { $_ -and $_.d -ne $todayS }) + @($snap) | Select-Object -Last 180)
    $hist[$r.ticker] = $arr; $r.socialHist = $arr
}
try { New-Item -ItemType Directory -Force -Path (Split-Path $histFile) | Out-Null; ConvertTo-Json -InputObject $hist -Depth 5 | Set-Content $histFile -Encoding UTF8 } catch { Write-Host "  could not save social history" }

$data = [ordered]@{ generated = (Get-Date).ToString('yyyy-MM-dd HH:mm'); days = $Days; demo = $false; repo = $env:GITHUB_REPOSITORY; benchmark = $bench; market = $market; tickers = @($results) }
$json = $data | ConvertTo-Json -Depth 8 -Compress
$json = $json.Replace('</', '<\/')   # keep JSON safe inside a script tag

$tpl = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'report_template.html'), [Text.Encoding]::UTF8)
$html = $tpl.Replace('/*__DATA__*/null', $json)
[IO.File]::WriteAllText($Out, $html, (New-Object Text.UTF8Encoding($false)))
Write-Host "Report written: $Out" -ForegroundColor Green

# ---- symbol list for the in-page search box (cloud build only) ----
if ($env:GITHUB_ACTIONS) {
    try {
        $sym = [ordered]@{}
        foreach ($u in 'https://www.nasdaqtrader.com/dynamic/SymDir/nasdaqlisted.txt', 'https://www.nasdaqtrader.com/dynamic/SymDir/otherlisted.txt') {
            $rows = (Get-Text $u) -split "`r?`n"
            $hdr = $rows[0].Split('|')
            $iS = [Array]::IndexOf($hdr, 'Symbol'); if ($iS -lt 0) { $iS = [Array]::IndexOf($hdr, 'ACT Symbol') }
            $iN = [Array]::IndexOf($hdr, 'Security Name'); $iT = [Array]::IndexOf($hdr, 'Test Issue'); $iE = [Array]::IndexOf($hdr, 'ETF')
            foreach ($line in $rows[1..($rows.Count - 1)]) {
                $f = $line.Split('|'); if ($f.Count -le $iN -or $line.StartsWith('File Creation')) { continue }
                if ($iT -ge 0 -and $f[$iT] -eq 'Y') { continue }
                $t = $f[$iS].Trim(); if (-not $t -or $t -match '[\$\^]') { continue }
                $t = $t.Replace('.', '-')
                $nm = ($f[$iN] -replace '\s+-\s+.*$', '' -replace ' (Common Stock|Ordinary Shares|American Depositary Shares).*$', '').Trim()
                if (-not $sym.Contains($t)) { $sym[$t] = @($t, $nm, $(if ($iE -ge 0 -and $f[$iE] -eq 'Y') { 1 } else { 0 })) }
            }
        }
        $symOut = Join-Path (Split-Path $Out -Parent) 'symbols.json'
        [IO.File]::WriteAllText($symOut, (@($sym.Values) | ConvertTo-Json -Compress), (New-Object Text.UTF8Encoding($false)))
        Write-Host "Symbol list: $($sym.Count) symbols"
    } catch { Write-Host "  symbol list unavailable: $($_.Exception.Message)" -ForegroundColor Yellow }
}

if ($CopyTo) {
    try {
        if (-not (Test-Path $CopyTo)) { New-Item -ItemType Directory -Path $CopyTo -Force | Out-Null }
        Copy-Item $Out (Join-Path $CopyTo 'report.html') -Force
        Write-Host "Copied to: $(Join-Path $CopyTo 'report.html')" -ForegroundColor Green
    } catch { Write-Host "Copy failed: $($_.Exception.Message)" -ForegroundColor Yellow }
}
if (-not $NoOpen) { Start-Process $Out }
