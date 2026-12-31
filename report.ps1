# Stock technical analysis + news + market sentiment report (no Python needed).
# Works with Windows PowerShell 5.1 and PowerShell 7.
# Usage:  double-click run.bat
#         or: powershell -ExecutionPolicy Bypass -File report.ps1 [-Tickers GOOGL,AAPL] [-Days 180] [-NewsDays 7]
#             [-Range 10y] [-Benchmark QQQ] [-CopyTo "C:\Users\me\OneDrive\StockReport"] [-NoOpen]
# Data: Yahoo Finance chart API (prices), Yahoo Finance / Google News / Bing News RSS (news),
#       CNN Fear & Greed (optional, best effort), FRED CSV (US macro), Fed funds futures. No API key.
#       outlook.json = hand-curated bank forecasts, FOMC dates and release calendar.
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
            $d = @{ t = @($res.timestamp); o = @($q.open); h = @($q.high); l = @($q.low); c = @($q.close); v = @($q.volume); name = $nm }
            # 收盘后几个小时内 Yahoo 的当天日线常常还缺收盘价，用同一天的最新成交价补上，否则这一天会被整个丢掉
            $i = $d.t.Count - 1; $m = $res.meta; $px = $m.regularMarketPrice
            if ($i -ge 0 -and $null -eq $d.c[$i] -and $px -and $m.regularMarketTime -ge $d.t[$i] -and $m.regularMarketTime - $d.t[$i] -lt 86400) {
                $d.c[$i] = $px
                if ($null -eq $d.o[$i]) { $d.o[$i] = $px }
                if ($null -eq $d.h[$i]) { $d.h[$i] = if ($m.regularMarketDayHigh) { $m.regularMarketDayHigh } else { [Math]::Max($d.o[$i], $px) } }
                if ($null -eq $d.l[$i]) { $d.l[$i] = if ($m.regularMarketDayLow) { $m.regularMarketDayLow } else { [Math]::Min($d.o[$i], $px) } }
                if ($null -eq $d.v[$i]) { $d.v[$i] = $m.regularMarketVolume }
            }
            return $d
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
    # 搜索不分大小写，MRNA 会搜出一堆讲 mRNA 技术的文章，所以只搜公司名
    $q = if ($word -and $t -eq 'MRNA') { [uri]::EscapeDataString("`"$word`"") } elseif ($word) { [uri]::EscapeDataString("$t OR `"$word`"") } else { "$enc+stock" }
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

# ---- 宏观：FRED（圣路易斯联储，不用 key）+ 利率期货 + 大行观点新闻。单项失败时用上次成功的数据，页面会显示数据日期 ----
# FRED 会让 PowerShell 的请求一直等到超时，系统自带的 curl 正常（Windows 10 以上也自带），所以一次用 curl 把所有序列下载到临时文件夹
function Save-Fred([string[]]$ids, [string]$dir) {
    $curl = Get-Command curl.exe, curl -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
    if (-not $curl) { throw 'curl not found' }
    New-Item -ItemType Directory -Force -Path $dir | Out-Null
    $common = @('-s', '-f', '--connect-timeout', '10', '--max-time', '40', '--retry', '1', '-o', (Join-Path $dir '#1.csv'), "https://fred.stlouisfed.org/graph/fredgraph.csv?id={$($ids -join ',')}&cosd=2018-01-01")
    & $curl.Source -Z --parallel-max 4 @common
    if ($LASTEXITCODE -eq 2) { & $curl.Source @common }   # 旧版 curl 不支持并行
}
function Read-Fred([string]$id, [string]$dir) {
    $file = Join-Path $dir "$id.csv"
    if (-not (Test-Path $file)) { throw 'download failed' }
    $txt = [IO.File]::ReadAllText($file)
    $ds = New-Object System.Collections.ArrayList; $vs = New-Object System.Collections.ArrayList
    foreach ($line in ($txt -split "`r?`n" | Select-Object -Skip 1)) {
        $f = $line.Split(','); if ($f.Count -lt 2 -or $f[0] -notmatch '^\d{4}-\d{2}-\d{2}$') { continue }
        $x = 0.0
        if ([double]::TryParse($f[1], [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$x)) { [void]$ds.Add([int]($f[0] -replace '-', '')); [void]$vs.Add($x) }
    }
    if (-not $ds.Count) { throw "no data for $id" }
    return @{ d = @($ds); v = @($vs) }
}
function Get-Closes([string]$t, [string]$rng) {
    $p = Get-Prices $t $rng
    $ds = @(); $vs = @()
    for ($i = 0; $i -lt $p.t.Count; $i++) {
        if ($null -eq $p.c[$i]) { continue }
        $ds += [int]([DateTimeOffset]::FromUnixTimeSeconds([int64]$p.t[$i]).UtcDateTime.ToString('yyyyMMdd')); $vs += [math]::Round([double]$p.c[$i], 4)
    }
    if (-not $ds.Count) { throw "no data for $t" }
    return @{ d = $ds; v = $vs }
}

Write-Host "Fetching macro data ..."
$macroFile = Join-Path $PSScriptRoot 'history/macro.json'
$old = $null
if (Test-Path $macroFile) { try { $old = Get-Content $macroFile -Raw -Encoding UTF8 | ConvertFrom-Json } catch { Write-Host "  macro cache unreadable" } }
$series = [ordered]@{}; $macroFail = @()
$jobs = @()
$fredIds = 'DFEDTARU', 'DFEDTARL', 'DFF', 'DGS2', 'DGS10', 'T10Y2Y', 'DFII10', 'T10YIE', 'CPIAUCNS', 'CPILFENS', 'PCEPI', 'PCEPILFE', 'UNRATE', 'PAYEMS', 'ICSA', 'A191RL1Q225SBEA', 'GDPNOW', 'RSAFS', 'UMCSENT', 'BAMLH0A0HYM2', 'NFCI'
$fredDir = Join-Path ([IO.Path]::GetTempPath()) "fred-$PID"
try { Save-Fred $fredIds $fredDir } catch { Write-Host "  FRED: $($_.Exception.Message)" -ForegroundColor Yellow }
foreach ($id in $fredIds) { $jobs += @{ k = $id; fred = $true } }
foreach ($id in '^GSPC', 'DX-Y.NYB', 'CL=F') { $jobs += @{ k = $id; fred = $false; rng = '5y' } }
$mCode = 'FGHJKMNQUVXZ'; $m0 = (Get-Date).ToUniversalTime()
for ($k = 0; $k -le 12; $k++) { $mm = $m0.AddDays(1 - $m0.Day).AddMonths($k); $jobs += @{ k = "ZQ$($mCode[$mm.Month - 1])$($mm.ToString('yy')).CBT"; fred = $false; rng = '6mo' } }
foreach ($j in $jobs) {
    try { $series[$j.k] = if ($j.fred) { Read-Fred $j.k $fredDir } else { Get-Closes $j.k $j.rng }
        if ($old -and $old.($j.k) -and @($old.($j.k).d)[-1] -gt $series[$j.k].d[-1]) { throw 'incomplete download' } }
    catch {
        $macroFail += $j.k; Write-Host "  $($j.k) failed: $($_.Exception.Message)" -ForegroundColor Yellow
        if ($old -and $old.($j.k)) { $series[$j.k] = @{ d = @($old.($j.k).d); v = @($old.($j.k).v) } }
    }
}
if (Test-Path $fredDir) { Remove-Item $fredDir -Recurse -Force }
Write-Host "  macro: $($jobs.Count - $macroFail.Count) of $($jobs.Count) series"
$gold = $null
if (-not @($results | Where-Object { $_.ticker -eq 'GC=F' -and $_.t }).Count) { try { $gold = Get-Prices 'GC=F' } catch { Write-Host "  GC=F failed: $($_.Exception.Message)" -ForegroundColor Yellow } }
$views = [ordered]@{}
$banks = '("Goldman Sachs" OR JPMorgan OR "Morgan Stanley" OR "Bank of America" OR Citi OR UBS)'
$vq = [ordered]@{ spx = "$banks `"S&P 500`" (target OR forecast)"; gold = "$banks gold price (target OR forecast)"; fed = "$banks Fed (hike OR cut) forecast" }
foreach ($k in $vq.Keys) {
    try {
        $got = @(Get-Rss "https://news.google.com/rss/search?q=$([uri]::EscapeDataString("$($vq[$k]) when:14d"))&hl=en-US&gl=US&ceid=US:en" 'Google News' | Where-Object { $_.title -and $_.date } | Sort-Object date -Descending | Select-Object -First 8)
        $views[$k] = @($got | ForEach-Object { [ordered]@{ title = $_.title; link = $_.link; source = $_.source; d = [int]$_.date.ToString('yyyyMMdd') } })
    } catch { Write-Host "  views $k failed: $($_.Exception.Message)" -ForegroundColor Yellow }
}
$outlook = $null
$outFile = Join-Path $PSScriptRoot 'outlook.json'
if (Test-Path $outFile) { $outlook = [IO.File]::ReadAllText($outFile, [Text.Encoding]::UTF8) }   # 原样传给页面解析，避免日期被转换
$macro = [ordered]@{ series = $series; failed = @($macroFail); gold = $gold; views = $views; outlook = $outlook }
try { New-Item -ItemType Directory -Force -Path (Split-Path $macroFile) | Out-Null; ConvertTo-Json -InputObject $series -Depth 5 -Compress | Set-Content $macroFile -Encoding UTF8 } catch { Write-Host "  could not save macro cache" }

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

$data = [ordered]@{ generated = (Get-Date).ToString('yyyy-MM-dd HH:mm'); days = $Days; demo = $false; repo = $env:GITHUB_REPOSITORY; benchmark = $bench; market = $market; macro = $macro; tickers = @($results) }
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
