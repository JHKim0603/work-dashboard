<#
  Update-WorkDashboard.ps1
  Fetches a 7-day forecast + heat/cold advisories (Open-Meteo), the nearest upcoming Korean
  holiday block (Nager.Date), Vietnam-area typhoon activity and history relative to the
  하노이/호치민 hubs (GDACS), crude oil futures + USD/KRW (Yahoo Finance), PP/PE resin (DCE), KCl monthly prices
  (World Bank Pink Sheet), the SCFI container freight index (Shanghai Shipping Exchange),
  optionally Korean pump prices (Opinet, needs $env:OPINET_API_KEY), and commodity news
  headlines (Google News RSS), then regenerates dashboard.html.
  Run manually by double-clicking run.bat, or right-click > Run with PowerShell.
#>

$ErrorActionPreference = "Stop"
$root = $PSScriptRoot
$headers = @{ "User-Agent" = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36" }
# 제한 시간을 따로 적지 않은 요청의 기본값. 없으면 무기한이라, 2026-09-26 CI 에서 SSE 운임 한 건이
# 응답 없이 296초를 붙잡았다(실행 344초 중). 568초까지 걸린 실행들도 같은 모양이다. -TimeoutSec 을
# 직접 적은 호출(GDACS 45초, Pink Sheet 60초 등)은 그 값이 우선한다.
$PSDefaultParameterValues['Invoke-RestMethod:TimeoutSec'] = 30
$PSDefaultParameterValues['Invoke-WebRequest:TimeoutSec'] = 30

$config = Get-Content -Path (Join-Path $root "config.json") -Raw -Encoding UTF8 | ConvertFrom-Json

$spamKeywords = @($config.newsBlocklist.keywords)
$spamSources  = @($config.newsBlocklist.sources)
$spamBlocked  = 0

# CI gets its keys from Actions secrets; a local run.bat had none, so the pump-price cards were
# silently absent from the local page while the deployed one carried them. Reviewing the local
# file then means reviewing something the recipient never sees. This closes that gap: drop the
# keys in secrets.local.json (gitignored) and a local run renders exactly what CI renders.
# Environment variables still win, so CI is unaffected.
$secretsPath = Join-Path $root "secrets.local.json"
if (Test-Path $secretsPath) {
    try {
        $localSecrets = Get-Content -Path $secretsPath -Raw -Encoding UTF8 | ConvertFrom-Json
        foreach ($name in @("OPINET_API_KEY", "DATA_GO_KR_KEY", "CARD_TARGETS_JSON")) {
            $val = $localSecrets.$name
            # CARD_TARGETS_JSON may be written in the local file as an object rather than a string.
            if ($val -and $val -isnot [string]) { $val = ConvertTo-Json -InputObject $val -Depth 4 -Compress }
            if ($val -and -not (Get-Item "env:$name" -ErrorAction SilentlyContinue)) {
                Set-Item "env:$name" $val
                Write-Host "  secrets.local.json에서 $name 로드"
            }
        }
    } catch {
        Write-Warning "secrets.local.json을 읽지 못했습니다 (JSON 형식 확인): $($_.Exception.Message)"
    }
}

# Contract / budget reference prices per card, e.g. {"kcl": {"ref": 380, "label": "계약가", "alertPct": 3}}.
# They come from the CARD_TARGETS_JSON secret (or secrets.local.json) and are used in the mail
# only, never written into the page: this repo and its Pages site are public, and a contract
# price is exactly what must not be. config.json holds nothing here for the same reason.
$cardTargets = @{}
if ($env:CARD_TARGETS_JSON) {
    try {
        $rawTargets = $env:CARD_TARGETS_JSON | ConvertFrom-Json
        foreach ($p in $rawTargets.PSObject.Properties) {
            if ($null -ne $p.Value.ref -and [double]$p.Value.ref -gt 0) { $cardTargets[$p.Name] = $p.Value }
        }
        Write-Host "  기준가 설정 $($cardTargets.Count)개 (메일 전용)"
    } catch {
        Write-Warning "CARD_TARGETS_JSON 형식 오류 - 기준가 없이 진행합니다: $($_.Exception.Message)"
    }
}

# Per-card threshold for the subject's price-move flag; cards not listed keep the default.
# Public config, since a threshold says nothing about what is paid.
function Get-ChangeAlertPct {
    param($id)
    $v = $config.cardAlertPct.$id
    if ($null -ne $v -and [double]$v -gt 0) { return [double]$v }
    5
}

# ConvertFrom-Json on pwsh 7 (the Linux Actions runner) turns a full ISO timestamp like
# "2026-07-04T18:00:00" into a [DateTime], while Windows PowerShell 5.1 leaves it a [string] -
# so calling .Substring() on it works locally and crashes in CI. Date-only strings such as
# "2026-08-28" stay strings on both. Normalize before formatting rather than assuming either.
function Format-DateOnly {
    param($value)
    if ($null -eq $value) { return "" }
    if ($value -is [DateTime]) { return $value.ToString("yyyy-MM-dd") }
    if ($value -is [DateTimeOffset]) { return $value.ToString("yyyy-MM-dd") }
    $s = [string]$value
    if ($s.Length -ge 10) { return $s.Substring(0, 10) }
    return $s
}

# --- Accumulated history store ------------------------------------------------------------
# Opinet only serves the last 7 days and SSE gates SCFI history behind a subscriber login, so
# neither can be charted over a year from a single call. Instead every run merges what it just
# fetched into data-history.json, which the workflow commits back - the series then grows on
# its own, and re-running is idempotent because points are keyed by date.
$historyPath = Join-Path $root "data-history.json"
$HISTORY_MAX_DAYS = 730

function Read-HistoryStore {
    if (-not (Test-Path $historyPath)) { return @{} }
    try {
        $raw = Get-Content -Path $historyPath -Raw -Encoding UTF8 | ConvertFrom-Json
        $store = @{}
        foreach ($prop in $raw.PSObject.Properties) {
            $series = @{}
            foreach ($pt in $prop.Value.PSObject.Properties) { $series[$pt.Name] = $pt.Value }
            $store[$prop.Name] = $series
        }
        return $store
    } catch {
        Write-Warning "history store 읽기 실패, 새로 시작합니다: $($_.Exception.Message)"
        return @{}
    }
}

function Merge-HistorySeries {
    # $points: objects with .label (yyyy-MM-dd) and .value. Returns the merged series as a
    # sorted array of the same shape, so callers can chart the accumulated history directly.
    param($store, [string]$key, $points)

    if (-not $store.ContainsKey($key)) { $store[$key] = @{} }
    $series = $store[$key]
    foreach ($p in $points) {
        if ($null -eq $p -or -not $p.label) { continue }
        $series[[string]$p.label] = $p.value
    }

    $cutoff = (Get-Date).Date.AddDays(-$HISTORY_MAX_DAYS)
    $kept = @{}
    foreach ($k in $series.Keys) {
        [DateTime]$parsed = Get-Date
        if ([DateTime]::TryParse($k, [ref]$parsed) -and $parsed -ge $cutoff) { $kept[$k] = $series[$k] }
    }
    $store[$key] = $kept

    @($kept.Keys | Sort-Object | ForEach-Object {
        [PSCustomObject]@{ label = $_; value = $kept[$_] }
    })
}

function Write-HistoryStore {
    param($store)
    try {
        $ordered = [ordered]@{}
        foreach ($k in ($store.Keys | Sort-Object)) {
            $series = [ordered]@{}
            foreach ($d in ($store[$k].Keys | Sort-Object)) { $series[$d] = $store[$k][$d] }
            $ordered[$k] = $series
        }
        $json = ConvertTo-Json -InputObject $ordered -Depth 4
        $utf8NoBomLocal = New-Object System.Text.UTF8Encoding $false
        [System.IO.File]::WriteAllText($historyPath, $json, $utf8NoBomLocal)
        Write-Host "History store updated: $historyPath"
    } catch {
        Write-Warning "history store 저장 실패: $($_.Exception.Message)"
    }
}

# --- Weather ------------------------------------------------------------------------
# Switched from wttr.in to Open-Meteo: free, no key, and (unlike wttr.in's free tier, which
# caps at 3 days) supports a real week-ahead forecast in one call. Codes are WMO weather codes
# (0-99), a much smaller fixed set than wttr.in's WWO codes.
$weatherCodeKo = @{
    "0" = "맑음"; "1" = "대체로 맑음"; "2" = "부분 흐림"; "3" = "흐림"
    "45" = "안개"; "48" = "착빙 안개"
    "51" = "약한 이슬비"; "53" = "이슬비"; "55" = "강한 이슬비"
    "56" = "약한 착빙성 이슬비"; "57" = "강한 착빙성 이슬비"
    "61" = "약한 비"; "63" = "비"; "65" = "강한 비"
    "66" = "약한 착빙성 비"; "67" = "강한 착빙성 비"
    "71" = "약한 눈"; "73" = "눈"; "75" = "강한 눈"; "77" = "싸락눈"
    "80" = "약한 소나기"; "81" = "소나기"; "82" = "강한 소나기"
    "85" = "약한 눈 소나기"; "86" = "강한 눈 소나기"
    "95" = "뇌우"; "96" = "우박 동반 뇌우"; "99" = "강한 우박 동반 뇌우"
}

function Get-WeatherDescKo {
    param($code)
    if ($weatherCodeKo.ContainsKey("$code")) { return $weatherCodeKo["$code"] }
    return "정보 없음"
}

# KMA(기상청) 특보 발표 기준을 단순화한 임계값 - 체감/최고기온 33도 이상은 폭염주의보,
# 35도 이상은 폭염경보 수준. 최저기온 -12도 이하는 한파주의보, -15도 이하는 한파경보 수준.
function Get-TempAdvisories {
    param($heatRefC, $minC)

    $advisories = @()
    if ($null -ne $heatRefC) {
        if ($heatRefC -ge 35) { $advisories += [PSCustomObject]@{ text = "폭염경보 수준(온열질환 각별 주의)"; tone = "danger" } }
        elseif ($heatRefC -ge 33) { $advisories += [PSCustomObject]@{ text = "폭염주의보 수준(온열질환 주의)"; tone = "warn" } }
    }
    if ($null -ne $minC) {
        if ($minC -le -15) { $advisories += [PSCustomObject]@{ text = "한파경보 수준(동파 각별 주의)"; tone = "danger" } }
        elseif ($minC -le -12) { $advisories += [PSCustomObject]@{ text = "한파주의보 수준(대비 필요)"; tone = "warn" } }
    }
    @($advisories)
}

function Get-WeatherSnapshot {
    param($loc)

    $uri = "https://api.open-meteo.com/v1/forecast?latitude=$($loc.Lat)&longitude=$($loc.Lon)" +
           "&daily=temperature_2m_max,temperature_2m_min,precipitation_probability_max,weathercode" +
           "&current=temperature_2m,relative_humidity_2m,apparent_temperature,weathercode" +
           "&timezone=Asia%2FSeoul&forecast_days=7"
    try {
        # 날씨 서버가 가끔 한 번 응답하지 않아 그날 메일에서 그 지역 날씨가 통째로 빠졌다. 세 번까지 다시 묻는다(2026-11-17).
        $resp = $null
        for ($try = 1; $try -le 3; $try++) {
            try { $resp = Invoke-RestMethod -Uri $uri -Headers $headers -TimeoutSec 30; break }
            catch { if ($try -eq 3) { throw }; Start-Sleep -Seconds (3 * $try) }
        }
        $cur = $resp.current
        $daily = $resp.daily

        $days = @(for ($i = 0; $i -lt $daily.time.Count; $i++) {
            $maxC = [int][math]::Round($daily.temperature_2m_max[$i])
            $minC = [int][math]::Round($daily.temperature_2m_min[$i])
            [PSCustomObject]@{
                date         = Format-DateOnly $daily.time[$i]
                maxC         = $maxC
                minC         = $minC
                desc         = Get-WeatherDescKo $daily.weathercode[$i]
                chanceOfRain = [int]$daily.precipitation_probability_max[$i]
                # @(...) at the call site (not just inside the function) matters here - without
                # it, a function whose output happens to be an empty collection collapses to
                # $null on capture, and ConvertTo-Json then renders that as {} instead of [],
                # which crashes the dashboard's advisories.map() in the browser.
                advisories   = @(Get-TempAdvisories -heatRefC $maxC -minC $minC)
            }
        })

        $curAdvisories = @(Get-TempAdvisories -heatRefC ([int][math]::Round($cur.apparent_temperature)) -minC $null)

        # 앞바다(config 의 SeaPoints): 풍랑주의보 기준에 닿을 수 있는 날을 한 문장으로. 화면과 메일이 같은 문장을 쓴다.
        $sea = @(foreach ($sp in @($loc.SeaPoints)) { if ($sp) { Get-SeaForecast $sp } })
        $sea = @($sea | Where-Object { $_ })
        $seaNote = ""
        if ($sea.Count) {
            $ciW = [Globalization.CultureInfo]::InvariantCulture
            $md = { param($s) $t = [DateTime]::ParseExact($s, "yyyy-MM-dd", $ciW); "$($t.Month)/$($t.Day)($("일월화수목금토"[[int]$t.DayOfWeek]))" }
            $rule = "풍랑주의보 기준(파고 3m 초과, 또는 풍속 14m/s가 3시간 이상)"
            $hits = @(foreach ($s in $sea) {
                $ds = @($s.days | Where-Object { $_.warn } | ForEach-Object { & $md $_.date })
                if ($ds.Count) { "$($s.name) $($ds -join ', ')" }
            })
            $seaNote = if ($hits.Count) { "$($hits -join ', ')에 ${rule}에 닿을 수 있습니다." }
                       else { "$(($sea | ForEach-Object { $_.short }) -join '·') 앞바다는 7일 안에 ${rule}에 닿는 날이 없습니다." }
        }

        [PSCustomObject]@{
            id          = $loc.Id
            displayName = $loc.DisplayName
            country     = $loc.Country
            tempC       = [int][math]::Round($cur.temperature_2m)
            feelsLikeC  = [int][math]::Round($cur.apparent_temperature)
            humidity    = [int]$cur.relative_humidity_2m
            desc        = Get-WeatherDescKo $cur.weathercode
            advisories  = $curAdvisories
            days        = $days
            sea         = $sea
            seaNote     = $seaNote
        }
    } catch {
        Write-Warning "Weather fetch failed for '$($loc.DisplayName)': $($_.Exception.Message)"
        $null
    }
}

# --- Holidays -------------------------------------------------------------------------
function Get-HolidayBlock {
    # Merges KR public holidays (Nager.Date) with weekends into a set of non-working days,
    # then returns the nearest contiguous run (today or later) that contains at least one
    # actual public holiday - i.e. the soonest "연휴" (long weekend / holiday block), not just
    # an ordinary Saturday-Sunday.
    param($todayKst)

    try {
        # Three years, not two: with a two-year horizon a run started in December needs the
        # year after next to resolve, and the extra call is cheap.
        $year = $todayKst.Year
        $holidays = @()
        foreach ($y in @($year, ($year + 1), ($year + 2))) {
            $uri = "https://date.nager.at/api/v3/PublicHolidays/$y/KR"
            $holidays += Invoke-RestMethod -Uri $uri -Headers $headers
        }

        $today = $todayKst.Date
        # A 365-day horizon meant the list always died at the end of the current year - in late
        # August it stopped at 크리스마스 and showed nothing for the year after, which is exactly
        # when next year's 설날/추석 start mattering for shipping plans.
        $horizon = $today.AddDays(730)
        # Nager.Date reports a substituted holiday on its substitute date under the original name
        # and drops the real date: 개천절 2026 comes back as 10-05 (a Monday) because 10-03 is a
        # Saturday. The block arithmetic is unaffected - the real date is a weekend anyway - but
        # the list read "개천절 10/05". Solar-calendar holidays have a fixed date to compare
        # against, so those are labelled; 설날·추석·부처님 오신 날 move with the lunar calendar
        # and cannot be told apart this way, so they keep Nager's name.
        $fixedDates = @{
            "새해" = "01-01"; "3·1절" = "03-01"; "노동절" = "05-01"; "어린이날" = "05-05"
            "현충일" = "06-06"; "제헌절" = "07-17"; "광복절" = "08-15"; "개천절" = "10-03"
            "한글날" = "10-09"; "크리스마스" = "12-25"
        }
        $holidayByDate = @{}
        foreach ($h in $holidays) {
            $d = [DateTime]::Parse($h.date)
            if ($d -lt $today -or $d -gt $horizon) { continue }
            $name = $h.localName
            if ($fixedDates.ContainsKey($name) -and $d.ToString("MM-dd") -ne $fixedDates[$name]) {
                $name = "$name 대체공휴일"
            }
            # 화면 이름은 국내 기사·주식 대시보드와 같은 '성탄절'(Nager 이름은 '크리스마스', 2026-12-14 표현 점검). 대체공휴일 판정은 위에서 원래 이름으로 한다.
            $name = $name -replace '^크리스마스', '성탄절'
            $holidayByDate[$d.ToString("yyyy-MM-dd")] = $name
        }

        $offDates = New-Object System.Collections.Generic.List[DateTime]
        for ($d = $today; $d -le $horizon; $d = $d.AddDays(1)) {
            $isWeekend = ($d.DayOfWeek -eq [DayOfWeek]::Saturday) -or ($d.DayOfWeek -eq [DayOfWeek]::Sunday)
            $isHoliday = $holidayByDate.ContainsKey($d.ToString("yyyy-MM-dd"))
            if ($isWeekend -or $isHoliday) { $offDates.Add($d) }
        }
        if ($offDates.Count -eq 0) { return $null }

        # group into consecutive runs
        $runs = New-Object System.Collections.Generic.List[object]
        $runStart = $offDates[0]
        $runEnd = $offDates[0]
        for ($i = 1; $i -lt $offDates.Count; $i++) {
            if (($offDates[$i] - $runEnd).Days -eq 1) {
                $runEnd = $offDates[$i]
            } else {
                $runs.Add([PSCustomObject]@{ Start = $runStart; End = $runEnd })
                $runStart = $offDates[$i]; $runEnd = $offDates[$i]
            }
        }
        $runs.Add([PSCustomObject]@{ Start = $runStart; End = $runEnd })

        $target = $runs | Where-Object {
            $r = $_
            $hasHoliday = $false
            for ($d = $r.Start; $d -le $r.End; $d = $d.AddDays(1)) {
                if ($holidayByDate.ContainsKey($d.ToString("yyyy-MM-dd"))) { $hasHoliday = $true; break }
            }
            $hasHoliday
        } | Select-Object -First 1
        if (-not $target) { return $null }

        $namesInRun = @()
        for ($d = $target.Start; $d -le $target.End; $d = $d.AddDays(1)) {
            $name = $holidayByDate[$d.ToString("yyyy-MM-dd")]
            if ($name) { $namesInRun += $name }
        }

        # 6 raw dates collapsed to about four rows, and 추석 alone eats three of them. Korea has
        # roughly 16 holiday dates a year, so 40 carries the full two-year horizon; the page
        # scrolls the list rather than truncating it.
        $nextHolidays = @($holidayByDate.Keys | Sort-Object | Select-Object -First 40 | ForEach-Object {
            [PSCustomObject]@{ date = $_; name = $holidayByDate[$_] }
        })

        [PSCustomObject]@{
            startDate  = $target.Start.ToString("yyyy-MM-dd")
            endDate    = $target.End.ToString("yyyy-MM-dd")
            days       = ($target.End - $target.Start).Days + 1
            dDay       = ($target.Start - $today).Days
            holidayNames = @($namesInRun)
            nextHolidays = $nextHolidays
        }
    } catch {
        Write-Warning "Holiday fetch failed: $($_.Exception.Message)"
        $null
    }
}

# --- Vietnam / China holidays --------------------------------------------------------------
# 부자재 comes out of Vietnam and much of the freight runs through China, and both countries stop
# for a week at a time - 뗏, 국경절, 춘절 - which delays loading and pauses the SSE freight
# indices. The Korean card could not show any of that.
#
# Nager.Date, which the Korean card uses, is not good enough here: checked 2026-09, its Vietnam
# list has no 뗏 at all for 2027 and China's 국경절 is a single day instead of 10/1~10/7. Google's
# public holiday calendars carry the real blocks and mark each day "Public holiday" or
# "Observance", so only the former are kept. Keyless ICS, fetched once per run.
$foreignHolidayKo = [ordered]@{
    "Tet|Vietnamese New Year|Lunar New Year" = "뗏(음력 설)"
    "Spring Festival|Chinese New Year"       = "춘절"
    "Golden Week|National Day"               = "국경절"
    "Mid-Autumn"                             = "중추절"
    "Independence Day"                       = "독립기념일"
    "Reunification|Liberation Day"           = "통일기념일"
    "Hung Kings"                             = "훙왕 기념일"
    "Labou?r Day"                            = "노동절"
    "Qingming|Tomb[- ]Sweeping"              = "청명절"
    "Dragon Boat"                            = "단오절"
    "New Year"                               = "신정"
    "Culture Day"                            = "문화의 날"
}

function Get-ForeignHolidays {
    param($calendars, $todayKst, $horizonDays = 200)
    $out = @()
    foreach ($cal in @($calendars)) {
        try {
            $url = "https://calendar.google.com/calendar/ical/$([uri]::EscapeDataString($cal.Calendar))/public/basic.ics"
            $ics = (Invoke-WebRequest -Uri $url -Headers $headers -UseBasicParsing -TimeoutSec 30).Content
            $today = $todayKst.Date
            $horizon = $today.AddDays($horizonDays)
            $days = @{}
            foreach ($m in [regex]::Matches($ics, '(?s)BEGIN:VEVENT.*?END:VEVENT')) {
                $e = $m.Value
                if ($e -notmatch 'DESCRIPTION:Public holiday') { continue }
                $ds = [regex]::Match($e, 'DTSTART;VALUE=DATE:(\d{8})').Groups[1].Value
                if (-not $ds) { continue }
                $d = [datetime]::ParseExact($ds, "yyyyMMdd", [Globalization.CultureInfo]::InvariantCulture)
                if ($d -lt $today.AddDays(-10) -or $d -gt $horizon) { continue }
                $days[$d] = [regex]::Match($e, 'SUMMARY:([^\r\n]+)').Groups[1].Value.Trim()
            }

            # Consecutive days become one block. The block is named after its main day - the entry
            # without "Holiday"/"Eve" in it (Google lists 10/2~10/7 as "National Day Holiday").
            $blocks = @()
            foreach ($d in ($days.Keys | Sort-Object)) {
                $last = if ($blocks.Count) { $blocks[-1] } else { $null }
                if ($last -and ($d - $last.End).Days -eq 1) { $last.End = $d; $last.Names += $days[$d] }
                else { $blocks += [PSCustomObject]@{ Start = $d; End = $d; Names = @($days[$d]) } }
            }
            foreach ($b in $blocks) {
                if ($b.End -lt $today) { continue }
                $main = @($b.Names | Where-Object { $_ -notmatch 'Holiday|Eve' } | Select-Object -First 1)
                $en = if ($main.Count) { $main[0] } else { $b.Names[0] }
                $ko = $en
                foreach ($pat in $foreignHolidayKo.Keys) { if ($en -match $pat) { $ko = $foreignHolidayKo[$pat]; break } }
                $out += [PSCustomObject]@{
                    country   = $cal.Label
                    impact    = $cal.Impact
                    name      = $ko
                    nameEn    = $en
                    startDate = $b.Start.ToString("yyyy-MM-dd")
                    endDate   = $b.End.ToString("yyyy-MM-dd")
                    days      = ($b.End - $b.Start).Days + 1
                    dDay      = ($b.Start - $today).Days
                }
            }
        } catch {
            Write-Warning "해외 공휴일 조회 실패 ($($cal.Label)): $($_.Exception.Message)"
        }
    }
    @($out | Sort-Object startDate)
}

# --- Vietnam typhoon watch ---------------------------------------------------------------
# Vietnam-sourced 부자재 shipments get delayed when a typhoon disrupts the route, so this
# tracks tropical cyclones against the shipping corridor rather than only Vietnam itself.
#
# The first version compared one point - GDACS's last known storm position - to 하노이/호치민
# and required <=800km or Vietnam in the affected-country list. That silently missed the
# August 2026 storms a Vietnamese supplier actually reported delays for: NOUL-26 crossed the
# South China Sea and passed 78km from Hong Kong/Shenzhen, while DOLPHIN-26 and SAUDEL-26 ran
# up the Taiwan side. None list Vietnam and all ended far from it, yet each disrupts the
# transshipment hubs Vietnam cargo moves through. So relevance is now judged on the storm's
# whole track (fetched per event) against both the Vietnam hubs and those transshipment ports.
function Get-HaversineKm {
    param([double]$lat1, [double]$lon1, [double]$lat2, [double]$lon2)
    $R = 6371.0
    $dLat = ($lat2 - $lat1) * [math]::PI / 180
    $dLon = ($lon2 - $lon1) * [math]::PI / 180
    $a = [math]::Sin($dLat / 2) * [math]::Sin($dLat / 2) +
         [math]::Cos($lat1 * [math]::PI / 180) * [math]::Cos($lat2 * [math]::PI / 180) *
         [math]::Sin($dLon / 2) * [math]::Sin($dLon / 2)
    $c = 2 * [math]::Atan2([math]::Sqrt($a), [math]::Sqrt(1 - $a))
    [math]::Round($R * $c)
}

function Get-StormTrackPoints {
    # GDACS's event list carries only the storm's latest position; the per-event geometry
    # endpoint carries the whole track as LineString segments. Returns @() on any failure so
    # a storm without a usable track just falls back to its single reported point.
    # Retries, because the fallback is the method this card was rebuilt to stop using. Without a
    # track a storm is judged on its last reported point alone - the approach that missed
    # NOUL-26, DOLPHIN-26 and SAUDEL-26, every one of which actually delayed a shipment. A single
    # 45s attempt was leaving seven storms a run on that footing, silently.
    param($eventId, $episodeId, $attempts = 3)

    $uri = "https://www.gdacs.org/gdacsapi/api/polygons/getgeometry?eventtype=TC&eventid=$eventId&episodeid=$episodeId"
    for ($try = 1; $try -le $attempts; $try++) {
        try {
            # Shorter per-attempt timeout: GDACS either answers in a few seconds or is not going
            # to, and three 45s waits would push a run past its useful length.
            $geo = Invoke-RestMethod -Uri $uri -Headers $headers -TimeoutSec 20
            # Collect straight into an array. Accumulating into a List[object] and returning
            # @($list) throws "Argument types do not match" on Windows PowerShell 5.1, which is
            # what silently reduced every storm to its single last-known position.
            $pts = @(foreach ($f in $geo.features) {
                if ($f.geometry.type -ne "LineString") { continue }
                foreach ($c in $f.geometry.coordinates) {
                    [PSCustomObject]@{ lat = [double]$c[1]; lon = [double]$c[0] }
                }
            })
            if ($pts.Count -gt 0) { return $pts }
            # An empty answer is a real answer - this episode has no track published yet.
            return @()
        } catch {
            if ($try -lt $attempts) {
                Start-Sleep -Seconds ($try * 2)
                continue
            }
            Write-Warning "  태풍 경로 조회 실패 ($($attempts)회 시도, event $eventId): $($_.Exception.Message)"
            return @()
        }
    }
    return @()
}

# 끝난 태풍의 경로 캐시. 경로 조회 한 건이 2.5~7.7초라, 최근 이력 10건을 매번 다시 받느라
# 실행 시간의 절반이 여기서 나갔다. 끝난 태풍의 마지막 에피소드는 다시 바뀌지 않으므로 한 번
# 받은 것을 typhoon-tracks.json 에 두고(워크플로가 커밋) 다음부터는 네트워크를 타지 않는다.
# 진행 중인 태풍은 에피소드마다 경로와 예보가 바뀌므로 캐시하지 않고 매번 받는다. 부수 효과로
# GDACS 가 느리거나 죽은 날에도 지난 태풍 이력은 경로 기준 판정을 유지한다.
$trackCachePath = Join-Path $root "typhoon-tracks.json"

function Read-TrackCache {
    $cache = @{}
    if (-not (Test-Path $trackCachePath)) { return $cache }
    try {
        $raw = Get-Content -Path $trackCachePath -Raw -Encoding UTF8 | ConvertFrom-Json
        foreach ($p in $raw.PSObject.Properties) {
            $cache[$p.Name] = @(foreach ($pt in $p.Value) { [PSCustomObject]@{ lat = [double]$pt[0]; lon = [double]$pt[1] } })
        }
    } catch {
        Write-Warning "typhoon-tracks.json 을 읽지 못해 경로를 새로 받습니다: $($_.Exception.Message)"
    }
    $cache
}

function Write-TrackCache {
    # 이번 실행에서 쓴 태풍만 남긴다. 목록은 최신순 상위 N건이라 한 번 밀려난 태풍은 돌아오지
    # 않고, 그래서 파일이 자라지 않는다. 내용이 같으면 쓰지 않아야 매 실행이 커밋을 만들지 않는다.
    param($cache, $usedKeys)
    $ordered = [ordered]@{}
    foreach ($k in ($usedKeys | Where-Object { $cache.ContainsKey($_) } | Sort-Object -Unique)) {
        # 소수 셋째 자리(약 100m)면 400~500km 판정에 충분하고 파일이 작아진다.
        $ordered[$k] = @(foreach ($pt in $cache[$k]) { , @([math]::Round($pt.lat, 3), [math]::Round($pt.lon, 3)) })
    }
    $json = ConvertTo-Json -InputObject $ordered -Depth 4 -Compress
    $old = if (Test-Path $trackCachePath) { [System.IO.File]::ReadAllText($trackCachePath) } else { "" }
    if ($json -ne $old) {
        [System.IO.File]::WriteAllText($trackCachePath, $json, (New-Object System.Text.UTF8Encoding $false))
        Write-Host "  태풍 경로 캐시 갱신: $($ordered.Count)건"
    }
}

function Get-ClosestHub {
    # Nearest approach of the whole track to any hub in the list.
    param($track, $hubList)
    $best = $null
    foreach ($hub in $hubList) {
        foreach ($tp in $track) {
            $d = Get-HaversineKm -lat1 $tp.lat -lon1 $tp.lon -lat2 $hub.Lat -lon2 $hub.Lon
            if ($null -eq $best -or $d -lt $best.km) {
                $best = [PSCustomObject]@{ hub = $hub.DisplayName; km = $d }
            }
        }
    }
    $best
}

function Get-TyphoonWatch {
    param($hubs, $transshipHubs, $arrivalHubs, $maxTracks = 10)

    try {
        # GDACS routinely takes 7-15s to answer and intermittently fails outright; a single
        # attempt is what blanked this card in production. Retry a few times with a longer
        # timeout before giving up.
        $uri = "https://www.gdacs.org/gdacsapi/api/events/geteventlist/SEARCH?eventtypes=TC"
        $resp = $null
        # 2026-12-04: 45초씩 세 번(최대 2분 넘게)에서 30초씩 두 번으로 줄였다. 받지 못한 날은 아래 typhoon-last.json 의 마지막 정보를 쓴다.
        for ($attempt = 1; $attempt -le 2 -and -not $resp; $attempt++) {
            try {
                $resp = Invoke-RestMethod -Uri $uri -Headers $headers -TimeoutSec 30
            } catch {
                if ($attempt -eq 2) { throw }
                Write-Warning "  GDACS 응답 실패 ($attempt/2), 재시도: $($_.Exception.Message)"
                Start-Sleep -Seconds 3
            }
        }
        $tcs = @($resp.features | Where-Object { $_.properties.eventtype -eq "TC" })

        # Coarse pre-filter before spending a request per track: keep West-Pacific / SE-Asia
        # storms only. Everything else (Atlantic, Indian Ocean) can never touch this route.
        $candidates = @(foreach ($f in $tcs) {
            $p = $f.properties
            $lon = [double]$f.geometry.coordinates[0]
            $lat = [double]$f.geometry.coordinates[1]
            $inRegion = ($lat -ge -5 -and $lat -le 45 -and $lon -ge 95 -and $lon -le 145)
            $namesAsia = $p.country -match "Viet ?Nam|China|Philippines|Taiwan|Hong Kong|Japan|Cambodia|Laos|Thailand|Malaysia"
            if (-not ($inRegion -or $namesAsia)) { continue }
            [PSCustomObject]@{ f = $f; p = $p; lat = $lat; lon = $lon }
        })
        # newest first, capped - each track is a separate slow request
        $candidates = @($candidates |
            Sort-Object { if ($_.p.todate) { [DateTime]$_.p.todate } else { [DateTime]::MinValue } } -Descending |
            Select-Object -First $maxTracks)

        $trackCache = Read-TrackCache
        $usedKeys = @()
        $cacheHits = 0
        $items = @(foreach ($cand in $candidates) {
            $p = $cand.p
            $cacheKey = "$($p.eventid):$($p.episodeid)"
            $ended = ($p.iscurrent -ne "true")
            if ($ended -and $trackCache.ContainsKey($cacheKey)) {
                $track = $trackCache[$cacheKey]
                $cacheHits++
            } else {
                $track = Get-StormTrackPoints -eventId $p.eventid -episodeId $p.episodeid
                if ($ended -and $track.Count -gt 0) { $trackCache[$cacheKey] = $track }
                Start-Sleep -Milliseconds 250
            }
            if ($ended) { $usedKeys += $cacheKey }
            # Falling back is not the same as judging on a track, and the page has to say so:
            # a one-point verdict is the one this card exists to have stopped making.
            $trackOk = $track.Count -gt 0
            if (-not $trackOk) { $track = @([PSCustomObject]@{ lat = $cand.lat; lon = $cand.lon }) }

            $nearVn = Get-ClosestHub -track $track -hubList $hubs
            $nearPort = if ($transshipHubs) { Get-ClosestHub -track $track -hubList $transshipHubs } else { $null }
            # does the track cross the South China Sea lane Vietnam cargo sails through?
            $crossesScs = @($track | Where-Object {
                $_.lat -ge 5 -and $_.lat -le 23 -and $_.lon -ge 105 -and $_.lon -le 120
            }).Count -gt 0

            $nearKr = if ($arrivalHubs) { Get-ClosestHub -track $track -hubList $arrivalHubs } else { $null }

            # The shipment is only delivered when it is discharged in Korea, so the watch runs
            # the whole chain rather than the origin alone: 출발지 → 항로 → 도착지. The arrival
            # leg was missing entirely, and it is not covered by the other two - 47 years of
            # tracks put 4.0 storms a year within 400km of the Korean ports, 1.6 of which touch
            # neither Vietnam nor the transshipment route. A typhoon parked over 부산 stops the
            # box just as surely as one over 하이퐁.
            $mentionsVietnam = $p.country -match "Viet ?Nam"
            # Plain array, not List[object]: wrapping a generic list in @() throws
            # "Argument types do not match" on Windows PowerShell 5.1, the same trap that once
            # reduced every storm to its last reported point.
            $legs = @(
                if ($mentionsVietnam -or ($nearVn -and $nearVn.km -le 500)) {
                    [PSCustomObject]@{ code = "origin"; label = "출발지"
                        detail = "$($nearVn.hub) $($nearVn.km)km" }
                }
                if ($crossesScs -or ($nearPort -and $nearPort.km -le 400)) {
                    $d = @()
                    if ($crossesScs) { $d += "남중국해 통과" }
                    if ($nearPort -and $nearPort.km -le 400) { $d += "$($nearPort.hub) $($nearPort.km)km" }
                    [PSCustomObject]@{ code = "route"; label = "항로"; detail = ($d -join ", ") }
                }
                if ($nearKr -and $nearKr.km -le 400) {
                    [PSCustomObject]@{ code = "arrival"; label = "도착지"
                        detail = "$($nearKr.hub) $($nearKr.km)km" }
                }
            )
            if ($legs.Count -eq 0) { continue }

            # Primary leg drives the badge colour; arrival outranks route because cargo already
            # at sea has no way to wait it out.
            $impact = if ($legs.code -contains "origin") { "direct" }
                      elseif ($legs.code -contains "arrival") { "arrival" }
                      else { "route" }

            [PSCustomObject]@{
                name           = ($p.name -replace "^Tropical Cyclone ", "")
                alertLevel     = $p.alertlevel
                isCurrent      = ($p.iscurrent -eq "true")
                severityText   = $p.severitydata.severitytext
                country        = $p.country
                fromDate       = $p.fromdate
                toDate         = $p.todate
                impact         = $impact
                nearestHub     = $nearVn.hub
                distanceKm     = $nearVn.km
                nearestPort    = if ($nearPort) { $nearPort.hub } else { $null }
                portDistanceKm = if ($nearPort) { $nearPort.km } else { $null }
                crossesScs     = $crossesScs
                legs           = $legs
                arrivalHub     = if ($nearKr) { $nearKr.hub } else { $null }
                arrivalKm      = if ($nearKr) { $nearKr.km } else { $null }
                trackPoints    = $track.Count
                trackOk        = $trackOk
                reportUrl      = $p.url.report
            }
        })

        # $(...) 로 감싼다 - 그냥 $cacheHits건 이라고 쓰면 PowerShell 이 '건'까지 변수 이름으로 읽는다.
        Write-Host "  태풍 경로: 후보 $($candidates.Count)건 중 캐시 $($cacheHits)건, 조회 $($candidates.Count - $cacheHits)건"
        Write-TrackCache -cache $trackCache -usedKeys $usedKeys

        $active = @($items | Where-Object { $_.isCurrent } | Sort-Object distanceKm)

        # Not time-limited (unlike an "active" check) - showing when the last few Vietnam-relevant
        # typhoons actually happened, regardless of age, is what lets 부자재 shipping schedules be
        # extrapolated against typhoon-season timing rather than only reacting to a live storm.
        $today = (Get-Date).Date
        $past = @($items | Where-Object { -not $_.isCurrent -and $_.toDate } |
            Sort-Object { [DateTime]$_.toDate } -Descending | Select-Object -First 6 |
            ForEach-Object {
                $daysAgo = [math]::Round(($today - [DateTime]$_.toDate).TotalDays)
                $_ | Add-Member -NotePropertyName daysAgo -NotePropertyValue $daysAgo -Force
                # normalize so both the email and the page get a plain yyyy-MM-dd regardless
                # of whether this came back as a string or a DateTime
                $_.toDate = Format-DateOnly $_.toDate
                $_.fromDate = Format-DateOnly $_.fromDate
                $_
            })

        [PSCustomObject]@{
            active = $active
            past   = $past
        }
    } catch {
        Write-Warning "Typhoon watch fetch failed: $($_.Exception.Message)"
        $null
    }
}

# --- KCl (염화칼륨/potash) price trend -----------------------------------------------------
# World Bank's Pink Sheet is the only free, no-key numeric series found for either KCl or
# PP/PE - data.go.kr has an official petrochemical price API but it needs account signup, and
# SunSirs (the other PP/PE candidate) sits behind a bot-check challenge that only a real
# browser can clear, so it's not something a scheduled script can rely on.
function Get-ZipEntryXml {
    param($zip, $name)
    $entry = $zip.Entries | Where-Object { $_.FullName -eq $name }
    if (-not $entry) { throw "zip entry not found: $name" }
    $reader = New-Object System.IO.StreamReader($entry.Open())
    try { [xml]$reader.ReadToEnd() } finally { $reader.Close() }
}

# Last edition confirmed working. Only used if discovery below fails - the hash and the
# trailing 0050012026 are edition-specific, so this link dies whenever a new Pink Sheet ships.
$kclFallbackUrl = "https://thedocs.worldbank.org/en/doc/74e8be41ceb20fa0da750cda2f6b9e4e-0050012026/related/CMO-Historical-Data-Monthly.xlsx"

function Get-PinkSheetUrl {
    # The workbook lives under an edition-stamped path, so hardcoding it means the KCl card
    # disappears without a word the next time the World Bank publishes - a 404 here is caught
    # below, returns $null, and the card is simply never added. The Commodity Markets landing
    # page always links the current edition, so read the link from there and keep the last
    # known-good URL only as a fallback.
    param($fallbackUrl)

    try {
        $page = Invoke-WebRequest -Uri "https://www.worldbank.org/en/research/commodity-markets" `
            -Headers $headers -UseBasicParsing -TimeoutSec 30
        $match = [regex]::Match($page.Content, 'https://[^"''\s]*CMO-Historical-Data-Monthly\.xlsx')
        if ($match.Success) {
            if ($match.Value -ne $fallbackUrl) {
                Write-Host "  Pink Sheet 새 판 감지: $($match.Value)"
            }
            return $match.Value
        }
        Write-Warning "  Pink Sheet 링크를 페이지에서 찾지 못했습니다 - 마지막 확인된 URL로 시도합니다."
    } catch {
        Write-Warning "  Pink Sheet 링크 조회 실패 ($($_.Exception.Message)) - 마지막 확인된 URL로 시도합니다."
    }
    $fallbackUrl
}

function Get-KclPriceHistory {
    param($months = 60)

    $tmpXlsx = [System.IO.Path]::GetTempFileName() + ".xlsx"
    try {
        $xlsxUrl = Get-PinkSheetUrl -fallbackUrl $kclFallbackUrl
        # ~2MB over a link that may have just rotated; one attempt was enough to lose the card
        # to a transient failure, the same way a single GDACS attempt used to blank the typhoon one.
        $downloaded = $false
        for ($attempt = 1; $attempt -le 3 -and -not $downloaded; $attempt++) {
            try {
                Invoke-WebRequest -Uri $xlsxUrl -Headers $headers -OutFile $tmpXlsx -TimeoutSec 60
                $downloaded = $true
            } catch {
                if ($attempt -eq 3) { throw }
                Write-Warning "  Pink Sheet 다운로드 실패 ($attempt/3), 재시도: $($_.Exception.Message)"
                Start-Sleep -Seconds 3
            }
        }

        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $zip = [System.IO.Compression.ZipFile]::OpenRead($tmpXlsx)
        try {
            $wbXml = Get-ZipEntryXml $zip "xl/workbook.xml"
            $relsXml = Get-ZipEntryXml $zip "xl/_rels/workbook.xml.rels"

            # sheet name -> rId -> zip-internal worksheet filename, resolved dynamically since
            # the Pink Sheet's own internal sheet ordering isn't guaranteed stable release to release
            $nsWb = New-Object System.Xml.XmlNamespaceManager($wbXml.NameTable)
            $nsWb.AddNamespace("s", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")
            $nsWb.AddNamespace("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")
            $sheetNode = $wbXml.SelectSingleNode("//s:sheet[@name='Monthly Prices']", $nsWb)
            $rId = $sheetNode.GetAttribute("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")

            $nsRels = New-Object System.Xml.XmlNamespaceManager($relsXml.NameTable)
            $nsRels.AddNamespace("p", "http://schemas.openxmlformats.org/package/2006/relationships")
            $relNode = $relsXml.SelectSingleNode("//p:Relationship[@Id='$rId']", $nsRels)
            $target = $relNode.GetAttribute("Target")

            $sheetXml = Get-ZipEntryXml $zip "xl/$target"
            $sharedXml = Get-ZipEntryXml $zip "xl/sharedStrings.xml"
            $nsSheet = New-Object System.Xml.XmlNamespaceManager($sheetXml.NameTable)
            $nsSheet.AddNamespace("s", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")

            # .InnerText (not .t) so both plain <si><t>..</t></si> and rich-text-run
            # <si><r><t>..</t></r>...</si> shared-string entries resolve the same way
            $sharedStrings = @($sharedXml.sst.si | ForEach-Object { $_.InnerText })

            # row 5 holds the column titles - find which column is Potassium chloride
            $headerRow = $sheetXml.SelectSingleNode("//s:row[@r='5']", $nsSheet)
            $kclCol = $null
            foreach ($c in @($headerRow.c)) {
                $colLetters = ($c.r -replace '\d+$', '')
                $val = if ($c.t -eq "s") { $sharedStrings[[int]$c.v] } else { $c.v }
                if ($val -eq "Potassium chloride **") { $kclCol = $colLetters; break }
            }
            if (-not $kclCol) { throw "Potassium chloride column not found in Pink Sheet" }

            $dataRows = @($sheetXml.SelectNodes("//s:row", $nsSheet) | Where-Object { [int]$_.r -ge 7 })
            $points = foreach ($row in $dataRows) {
                $cells = @($row.c)
                $dateCell = $cells | Where-Object { ($_.r -replace '\d+$', '') -eq "A" } | Select-Object -First 1
                $valCell  = $cells | Where-Object { ($_.r -replace '\d+$', '') -eq $kclCol } | Select-Object -First 1
                if (-not $dateCell -or -not $valCell) { continue }
                $dateLabel = if ($dateCell.t -eq "s") { $sharedStrings[[int]$dateCell.v] } else { $dateCell.v }
                if (-not $dateLabel -or $dateLabel -notmatch '^\d{4}M\d{2}$') { continue }
                if ($valCell.t -eq "s") { continue }  # missing-data marker stored as text (e.g. "..")
                $rawVal = $valCell.v
                if (-not $rawVal -or $rawVal -notmatch '^-?[\d.]+$') { continue }
                [PSCustomObject]@{
                    label = ($dateLabel -replace 'M', '-')
                    value = [math]::Round([double]$rawVal, 1)
                }
            }
            $points = @($points | Select-Object -Last $months)
            if ($points.Count -eq 0) { return $null }

            [PSCustomObject]@{
                unit   = "USD/mt"
                source = "World Bank Pink Sheet"
                points = $points
            }
        } finally {
            $zip.Dispose()
        }
    } catch {
        Write-Warning "KCl price fetch failed: $($_.Exception.Message)"
        $null
    } finally {
        Remove-Item $tmpXlsx -ErrorAction SilentlyContinue
    }
}

# --- Yahoo Finance daily series (crude oil, USD/KRW) ------------------------------------
# Same keyless chart endpoint the stockdashboard repo already relies on. Monthly-sampled down
# to ~2 years so the chart shape matches the KCl one rather than being 500 noisy daily points.
function Get-YahooSeries {
    param($cfg)

    try {
        $uri = "https://query1.finance.yahoo.com/v8/finance/chart/$([uri]::EscapeDataString($cfg.Symbol))?interval=1wk&range=5y"
        $resp = Invoke-RestMethod -Uri $uri -Headers $headers
        $result = $resp.chart.result[0]
        $closes = $result.indicators.quote[0].close
        $stamps = $result.timestamp
        if (-not $closes -or -not $stamps) { throw "no series data returned" }

        $decimals = if ($null -ne $cfg.Decimals) { [int]$cfg.Decimals } else { 2 }
        $points = for ($i = 0; $i -lt $closes.Count; $i++) {
            if ($null -eq $closes[$i]) { continue }
            [PSCustomObject]@{
                label = [DateTimeOffset]::FromUnixTimeSeconds($stamps[$i]).ToString("yyyy-MM-dd")
                value = [math]::Round([double]$closes[$i], $decimals)
            }
        }
        $points = @($points)
        if ($points.Count -eq 0) { throw "all closes were null" }

        [PSCustomObject]@{
            id          = $cfg.Id
            displayName = $cfg.DisplayName
            unit        = $cfg.Unit
            note        = $cfg.Note
            source      = "Yahoo Finance"
            # Every series here used to be dollar-denominated. The FX card is quoted the other
            # way round - won per dollar - so a hardcoded "$" would print $1,374.6.
            currency    = if ($null -ne $cfg.Currency) { $cfg.Currency } else { "$" }
            points      = $points
            newsQuery   = $cfg.NewsQuery
        }
    } catch {
        Write-Warning "Yahoo series fetch failed for '$($cfg.Symbol)': $($_.Exception.Message)"
        $null
    }
}

# --- PP / PE resin futures (Dalian Commodity Exchange, via Sina) ---------------------------
# The README long listed PP/PE as unavailable: the Pink Sheet has no plastics column (checked -
# 89 commodities, none), data.go.kr's petrochemical API is key-gated, SunSirs sits behind a
# bot check, and FRED's resin PPI series answer empty. DCE is where Asian resin actually
# trades, and Sina's daily K-line endpoint serves it keyless as dated JSON going back to 2007.
#
# Read it as a direction indicator, not as a quote: this is a Chinese onshore futures price in
# CNY/t inclusive of VAT, not a Korean CFR purchase price. Northeast Asian resin moves together
# closely enough that the trend is the useful part, which is why the card says so on its face.
function Get-DceResinSeries {
    param($cfg, $years = 5, $everyNth = 5)

    try {
        $uri = "https://stock2.finance.sina.com.cn/futures/api/jsonp.php/var%20_k=/InnerFuturesNewService.getDailyKLine?symbol=$([uri]::EscapeDataString($cfg.Symbol))"
        # Sina rejects the request without a matching Referer, and answers GBK for the quote
        # endpoint - this K-line one is plain ASCII JSON, which is the other reason to prefer it.
        $resinHeaders = $headers.Clone()
        $resinHeaders["Referer"] = "https://finance.sina.com.cn"
        $resp = Invoke-WebRequest -Uri $uri -Headers $resinHeaders -UseBasicParsing -TimeoutSec 45

        # Payload is a JSONP wrapper with an anti-hotlink <script> comment in front of it, so
        # slice to the array rather than trying to strip a fixed prefix.
        $content = $resp.Content
        $start = $content.IndexOf('[')
        $end = $content.LastIndexOf(']')
        if ($start -lt 0 -or $end -le $start) { throw "K-line array not found in response" }
        # Assign before wrapping: Windows PowerShell's ConvertFrom-Json emits a JSON array as one
        # pipeline object, so @(... | ConvertFrom-Json) yields a 1-element array holding the whole
        # array rather than the rows. @() on an already-assigned array is the no-op we want.
        $parsed = ConvertFrom-Json ($content.Substring($start, $end - $start + 1))
        $rows = @($parsed)
        if ($rows.Count -eq 0) { throw "no rows returned" }

        # yyyy-MM-dd sorts lexicographically, so a string compare is exact here and avoids
        # per-row DateTime parsing across ~3,000 rows.
        $cutoff = (Get-Date).AddYears(-$years).ToString("yyyy-MM-dd")
        $recent = @($rows | Where-Object { $_.d -ge $cutoff })
        if ($recent.Count -eq 0) { throw "no rows inside the $years-year window" }

        # Every 5th trading day ~= weekly, matching the 1wk/2y shape the Yahoo cards already use
        # so the charts sit side by side at the same density.
        $sampled = @(for ($i = 0; $i -lt $recent.Count; $i += $everyNth) { $recent[$i] })
        if ($sampled[-1].d -ne $recent[-1].d) { $sampled += $recent[-1] }  # always keep the latest close

        $points = foreach ($r in $sampled) {
            [PSCustomObject]@{ label = $r.d; value = [math]::Round([double]$r.c, 0) }
        }

        [PSCustomObject]@{
            id          = $cfg.Id
            displayName = $cfg.DisplayName
            unit        = $cfg.Unit
            note        = $cfg.Note
            # Exchange comes from config: resin trades on Dalian, the alkalis on Zhengzhou.
            # Sina serves both from one endpoint, so only the label differs.
            source      = "$(if ($cfg.Exchange) { $cfg.Exchange } else { '대련상품거래소(DCE)' }), Sina"
            currency    = $cfg.Currency
            points      = @($points)
            newsQuery   = $cfg.NewsQuery
        }
    } catch {
        Write-Warning "중국 선물 조회 실패 '$($cfg.Symbol)': $($_.Exception.Message)"
        $null
    }
}

# --- 한국은행 ECOS 생산자물가지수 --------------------------------------------------------
# The one domestic-price series here. Everything else priced in this section is a foreign
# benchmark standing in for what Korea pays; this is what Korean producers actually realised.
#
# It exists because 염소 and 염산 have no free per-tonne price anywhere. Customs looks like it
# should work and does not: HS 280110 exports run 1.5-12 tonne shipments at $9,000-23,600/t,
# which is electronic-grade chlorine in cylinders. Bulk chlorine is hazardous and moves by
# pipeline and tanker inside the country, so it never appears in trade data at all. Paid
# subscriptions (ChemLocus, ChemAnalyst) are the only per-tonne sources, same as for KOH.
#
# So this is a category index, not a chlorine price: 기초무기화합물 bundles chlorine, HCl and
# caustic soda together, and it is published as an index rather than 원/톤. The card says so.
function Get-EcosSeries {
    param($cfg, $months = 60)

    # The public sample key works and is what runs without a secret; it caps a call at 10 rows,
    # so pages are 10 wide regardless of key rather than branching on which one is in use.
    $key = if ($env:ECOS_API_KEY) { $env:ECOS_API_KEY } else { "sample" }
    $pageSize = 10

    try {
        # PPI lags about two months, so anchor on a month that is certainly published rather
        # than on today - asking for an unpublished month returns nothing, not an error.
        $end = (Get-Date).AddMonths(-1)
        $start = $end.AddMonths(-($months - 1))
        $startStr = $start.ToString("yyyyMM")
        $endStr = $end.ToString("yyyyMM")

        $rows = @()
        for ($from = 1; $from -le $months; $from += $pageSize) {
            $to = $from + $pageSize - 1
            $uri = "https://ecos.bok.or.kr/api/StatisticSearch/$([uri]::EscapeDataString($key))/json/kr/$from/$to/" +
                   "$($cfg.StatCode)/M/$startStr/$endStr/$($cfg.ItemCode)"
            # 간헐적 시간 초과(10월 정상 실행 12회 중 2회)라 한 번 더 시도한다.
            $resp = $null
            for ($try = 1; $try -le 2 -and -not $resp; $try++) {
                try { $resp = Invoke-RestMethod -Uri $uri -Headers $headers -TimeoutSec 30 }
                catch { if ($try -eq 2) { throw }; Start-Sleep -Seconds 3 }
            }

            if ($resp.RESULT) { throw "ECOS: $($resp.RESULT.CODE) $($resp.RESULT.MESSAGE)" }
            $page = @($resp.StatisticSearch.row)
            if ($page.Count -eq 0) { break }
            $rows += $page
            if ($page.Count -lt $pageSize) { break }
            Start-Sleep -Milliseconds 250
        }
        if ($rows.Count -eq 0) { throw "no rows returned" }

        $points = foreach ($r in $rows) {
            $t = [string]$r.TIME
            if ($t -notmatch '^\d{6}$') { continue }
            $v = $r.DATA_VALUE
            if (-not $v -or $v -notmatch '^-?[\d.]+$') { continue }
            [PSCustomObject]@{
                label = $t.Substring(0, 4) + "-" + $t.Substring(4, 2)
                value = [math]::Round([double]$v, 2)
            }
        }
        $points = @($points | Sort-Object label)
        if ($points.Count -eq 0) { throw "no usable data points" }

        [PSCustomObject]@{
            id          = $cfg.Id
            displayName = $cfg.DisplayName
            unit        = $cfg.Unit
            note        = $cfg.Note
            source      = "한국은행 ECOS"
            currency    = ""
            points      = $points
            newsQuery   = $cfg.NewsQuery
        }
    } catch {
        Write-Warning "ECOS 지수 조회 실패 ($($cfg.Id)): $($_.Exception.Message)"
        $null
    }
}

# --- 관세청 수입 단가 (data.go.kr 품목별 국가별 수출입실적) --------------------------------
# Deliberately generic: this is the one source here that can price nearly any traded input, so
# it is driven entirely by config.customsSeries rather than wired to a particular commodity.
# Adding a material is one config entry - no code change.
#
# Unit price is derived, not published: the API reports value and weight, so 수입금액 ÷ 수입중량
# is the landed USD/톤. That is what makes it worth having - it is what Korea actually paid,
# not a foreign benchmark standing in for it.
#
# Two limits worth knowing before relying on it. The window is capped at one year per call, so
# a longer series costs one call per year. And the data is monthly with roughly a month's lag -
# on 2026-08-28 the newest month available was 2026-07 - which makes this a confirmation
# series, not a leading one. Do not put a fast-moving decision on top of it.
function Get-CustomsImportSeries {
    param($cfg, $months = 12)

    $key = $env:DATA_GO_KR_KEY
    if (-not $key) { return $null }
    # config 의 Months 가 있으면 그 길이로 받는다(KCl 수입 단가는 국제가격 카드와 견주려고 36개월).
    if ($cfg.Months -and [int]$cfg.Months -gt 0) { $months = [int]$cfg.Months }
    # Flow: imp(수입, 기본) 또는 exp(수출). Measure: price(금액 ÷ 중량 = USD/톤, 기본) 또는 weight(한 달 중량, 톤).
    # 한 응답에 수출과 수입이 함께 오므로, 같은 품목의 단가 카드와 물량 카드가 같은 조회를 두 번 하지 않게 응답을 기억해 둔다(2026-11-27).
    $flow = if ([string]$cfg.Flow -eq "exp") { "exp" } else { "imp" }
    $measure = if ([string]$cfg.Measure -eq "weight") { "weight" } else { "price" }
    $flowKo = if ($flow -eq "exp") { "수출" } else { "수입" }
    if (-not $script:customsCache) { $script:customsCache = @{} }

    try {
        $end = (Get-Date).AddMonths(-1)          # newest published month, given the lag
        $start = $end.AddMonths(-($months - 1))
        # 한 번에 1년까지만 조회되므로 1년씩 나눠 묻는다. 가장 최근 구간이 실패하면 카드 전체를 실패로 두고,
        # 그보다 앞 구간이 실패하면 받은 구간만으로 그린다(최신 값이 맞으면 카드의 쓸모는 남는다).
        $windows = @()
        $wEnd = $end
        while ($wEnd.ToString('yyyyMM') -ge $start.ToString('yyyyMM')) {
            $wStart = $wEnd.AddMonths(-11)
            if ($wStart.ToString('yyyyMM') -lt $start.ToString('yyyyMM')) { $wStart = $start }
            $windows += , @($wStart, $wEnd)
            $wEnd = $wStart.AddMonths(-1)
        }
        $items = @()
        for ($wi = 0; $wi -lt $windows.Count; $wi++) {
            $ws = $windows[$wi][0]; $we = $windows[$wi][1]
            $uri = "https://apis.data.go.kr/1220000/nitemtrade/getNitemtradeList" +
                   "?serviceKey=$([uri]::EscapeDataString($key))" +
                   "&strtYymm=$($ws.ToString('yyyyMM'))&endYymm=$($we.ToString('yyyyMM'))" +
                   "&hsSgn=$([uri]::EscapeDataString($cfg.HsSgn))"
            if ($cfg.CntyCd) { $uri += "&cntyCd=$([uri]::EscapeDataString($cfg.CntyCd))" }
            $got = $null
            if ($script:customsCache.ContainsKey($uri)) { $got = $script:customsCache[$uri] }
            $fetched = $false
            for ($try = 1; $try -le 2 -and -not $got; $try++) {
                try {
                    $resp = Invoke-WebRequest -Uri $uri -Headers $headers -UseBasicParsing -TimeoutSec 45
                    [xml]$xml = $resp.Content
                    $code = $xml.response.header.resultCode
                    if ($code -ne "00") { throw "resultCode=$code $($xml.response.header.resultMsg)" }
                    # 총계 repeats the window sum as a pseudo-row; a real month always looks like "2026.07".
                    $got = @($xml.response.body.items.item | Where-Object { $_.year -match '^\d{4}\.\d{2}$' })
                    $fetched = $true
                } catch {
                    if ($try -ge 2) {
                        if ($wi -eq 0) { throw }
                        Write-Warning "관세청 $flowKo 통계 앞 구간 조회 실패 ($($cfg.Id) $($ws.ToString('yyyy-MM'))~$($we.ToString('yyyy-MM'))): $($_.Exception.Message)"
                    } else { Start-Sleep -Seconds 3 }
                }
            }
            if ($got) { $script:customsCache[$uri] = $got; $items += $got }
            if ($fetched -and $wi -lt $windows.Count - 1) { Start-Sleep -Milliseconds 300 }
        }
        if ($cfg.StatKorMatch) {
            $items = @($items | Where-Object { $_.statKor -like "*$($cfg.StatKorMatch)*" })
        }
        if ($items.Count -eq 0) { throw "no rows matched" }

        # One HS heading spans several sub-items per month, so sum value and weight across them
        # before dividing - averaging the per-row unit prices would weight a 5-tonne shipment
        # the same as a 2,000-tonne one.
        $byMonth = @{}
        foreach ($it in $items) {
            $m = $it.year
            if (-not $byMonth.ContainsKey($m)) { $byMonth[$m] = @{ dlr = 0.0; wgt = 0.0 } }
            if ($flow -eq "exp") { $byMonth[$m].dlr += [double]$it.expDlr; $byMonth[$m].wgt += [double]$it.expWgt }
            else { $byMonth[$m].dlr += [double]$it.impDlr; $byMonth[$m].wgt += [double]$it.impWgt }
        }

        # Guard on value as well as weight. An HS code that does not exist still answers 정상서비스
        # with rows carrying impDlr=0 and a nonzero impWgt, which a weight-only check waves
        # through as a 0 USD/톤 card - a typo in config would ship a plausible-looking empty chart.
        $points = foreach ($m in ($byMonth.Keys | Sort-Object)) {
            $w = $byMonth[$m].wgt
            $d = $byMonth[$m].dlr
            if ($w -le 0 -or $d -le 0) { continue }
            [PSCustomObject]@{
                label = $m -replace '\.', '-'
                # 단가는 USD/톤, 물량은 한 달 톤(관세청 중량은 kg)
                value = $(if ($measure -eq "weight") { [math]::Round($w / 1000, 0) } else { [math]::Round(($d / $w) * 1000, 0) })
            }
        }
        $points = @($points)
        if ($points.Count -eq 0) { throw "no month had both $flowKo value and weight - check HsSgn/CntyCd/Flow" }
        # 물량은 배가 들어온 달에 몰려 전달 대비가 수천 %로 튀었다(KCl 9월 1,729톤 → 10월 85,734톤, +4859%).
        # Rolling 개월 이동 평균으로 흐름을 본다(2026-11-27).
        if ($measure -eq "weight" -and $cfg.Rolling -and [int]$cfg.Rolling -gt 1 -and $points.Count -ge [int]$cfg.Rolling) {
            $rn = [int]$cfg.Rolling
            $points = @(for ($i = $rn - 1; $i -lt $points.Count; $i++) {
                $sum = 0.0
                for ($j = $i - $rn + 1; $j -le $i; $j++) { $sum += [double]$points[$j].value }
                [PSCustomObject]@{ label = $points[$i].label; value = [math]::Round($sum / $rn, 0) }
            })
        }
        # 실행 기록에 최근 12개월 물량과 평균 단가를 남긴다(공개 연간 통계와 맞춰 볼 때 쓴다).
        $recentM = @($byMonth.Keys | Sort-Object | Select-Object -Last 12)
        $rw = 0.0; $rd = 0.0
        foreach ($m in $recentM) { $rw += $byMonth[$m].wgt; $rd += $byMonth[$m].dlr }
        if ($rw -gt 0) {
            Write-Host ("    {0}: {1}개월, 최근 12개월 {2} {3:N0}톤, 평균 {4:N0} USD/톤" -f $cfg.Id, $points.Count, $flowKo, ($rw / 1000), ($rd / $rw * 1000))
        }

        [PSCustomObject]@{
            id          = $cfg.Id
            displayName = $cfg.DisplayName
            unit        = if ($cfg.Unit) { $cfg.Unit } elseif ($measure -eq "weight") { "톤" } else { "USD/톤" }
            note        = $cfg.Note
            source      = "관세청 수출입무역통계 (data.go.kr)"
            currency    = $(if ($measure -eq "weight") { "" } else { "$" })
            points      = $points
            newsQuery   = $cfg.NewsQuery
        }
    } catch {
        Write-Warning "관세청 $flowKo 통계 조회 실패 ($($cfg.Id)): $($_.Exception.Message)"
        $null
    }
}

# --- SCFI (Shanghai Containerized Freight Index) ------------------------------------------
# The AJAX endpoint behind SSE's own public SCFI page. Their historical-series endpoint
# (/singleIndex/scfi) requires a subscriber login, so only the current and prior week are
# available - shown as a value + weekly change rather than a chart.
# One fetcher for every Shanghai Shipping Exchange index, because the payload shape is identical
# across them - only indexName and which dataItemTypeName row to pick differ.
#
# SCFI publishes its per-lane rates as null on the free endpoint (Korea 20ft Pusan included -
# those are subscriber-only), so from SCFI only the composite is usable. CCFI carries values for
# all 13 lanes, which is the reason both are fetched: the composite is a Shanghai-to-world
# average weighted toward Europe and the Americas, lanes this cargo never touches.
function Get-SseIndex {
    param($indexName, $itemType, $id, $displayName, $note)

    try {
        $sseHeaders = $headers.Clone()
        $sseHeaders["Referer"] = "https://en.sse.net.cn/indices/scfinew.jsp"
        $sseHeaders["X-Requested-With"] = "XMLHttpRequest"
        # CCFI 항로가 간헐적으로 시간 초과·SSL 오류로 빠져(10월 12회 중 3회) 한 번 더 시도한다.
        $resp = $null
        for ($try = 1; $try -le 2 -and -not $resp; $try++) {
            try { $resp = Invoke-RestMethod -Uri "https://en.sse.net.cn/currentIndex?indexName=$indexName" -Headers $sseHeaders }
            catch { if ($try -eq 2) { throw }; Start-Sleep -Seconds 3 }
        }

        $data = $resp.data
        if (-not $data) { throw "no data node in response" }
        $row = $data.lineDataList | Where-Object { $_.dataItemTypeName -eq $itemType } | Select-Object -First 1
        if (-not $row) { throw "row '$itemType' not found" }
        # Lane rows exist but come back null when the value is subscriber-only; a null would
        # otherwise round to a confident-looking 0.
        if ($null -eq $row.currentContent) { throw "row '$itemType' has no value (구독 전용일 수 있음)" }

        [PSCustomObject]@{
            id          = $id
            displayName = $displayName
            current     = [math]::Round([double]$row.currentContent, 1)
            previous    = [math]::Round([double]$row.lastContent, 1)
            change      = [math]::Round([double]$row.absolute, 1)
            changePct   = [math]::Round([double]$row.percentage, 2)
            currentDate = Format-DateOnly $data.currentDate
            lastDate    = Format-DateOnly $data.lastDate
            note        = $note
            source      = "Shanghai Shipping Exchange"
        }
    } catch {
        Write-Warning "SSE index fetch failed ($indexName/$itemType): $($_.Exception.Message)"
        $null
    }
}

# --- 국내 경유가 (Opinet) -------------------------------------------------------------------
# Opinet's public API is free but key-gated (signup at opinet.co.kr, 1,500 calls/day). Without
# a key the endpoint answers with an empty OIL array rather than an error, so this returns
# $null and the dashboard shows a "키 필요" placeholder instead of a broken card.
# --- 산업용 전기 판매단가 -------------------------------------------------------------------
# Electrolysis is how KOH comes out of KCl brine, so power is a first-order input cost here.
#
# This is what industrial customers are actually billed per kWh - KEPCO's revenue divided by
# industrial sales - not SMP. SMP is the wholesale clearing price generators are paid; a plant
# never sees it. An earlier version charted SMP because it moves daily and the tariff does not,
# but a daily line of the wrong number is worse than an annual line of the right one: the
# series below shows 105.48 in 2021 becoming 181.90 in 2025, a 72% step-change in the cost of
# running a cell room, which SMP's daily wobble said nothing about.
#
# Caveat kept on the card: it is the industry-wide average, so a specific 계약종별·전압·시간대
# contract will differ in level - the trend is what transfers, not the absolute number.
#
# EPSIS renders the series straight into its page as chart rows, so no key is needed. The
# data.go.kr equivalent needs a second signup on 전력데이터개방포털 on top of the portal key.
function Get-IndustrialPowerPrice {
    param($years = 16)

    try {
        $resp = Invoke-WebRequest -Uri "https://epsis.kpx.or.kr/epsisnew/selectEksaScfChart.do?menuId=060600" `
            -Headers $headers -UseBasicParsing -TimeoutSec 30

        # Series order is fixed by the chart legend: 주택용/일반용/교육용/산업용/농사용/가로등/심야,
        # mapping onto Value, Value2 .. Value7 - so 산업용 is Value4. Verified against the
        # published table: 2025 reads 농사용 88.55 (lowest, subsidised) and 산업용 181.90.
        $legend = [regex]::Match($resp.Content, 'lineChartLayoutMake\("Date","([^"]+)"')
        if ($legend.Success) {
            $names = $legend.Groups[1].Value -split '/'
            $idx = [array]::IndexOf($names, "산업용")
            if ($idx -lt 0) { throw "범례에 산업용이 없습니다: $($legend.Groups[1].Value)" }
            $valueKey = if ($idx -eq 0) { "Value" } else { "Value$($idx + 1)" }
        } else {
            $valueKey = "Value4"
        }

        $points = foreach ($m in [regex]::Matches($resp.Content, 'chartData\.push\(\{([^}]*)\}\)')) {
            $blob = $m.Groups[1].Value
            $year = [regex]::Match($blob, '"Date"\s*:\s*"(\d{4})"')
            $val  = [regex]::Match($blob, "`"$valueKey`"\s*:\s*`"([0-9.]+)`"")
            if (-not $year.Success -or -not $val.Success) { continue }
            $v = [double]$val.Groups[1].Value
            if ($v -le 0) { continue }   # pre-1973 rows are zero-filled placeholders
            [PSCustomObject]@{ label = $year.Groups[1].Value; value = [math]::Round($v, 2) }
        }

        # the page repeats each year across chart and grid blocks - keep one row per year
        $points = @($points | Group-Object label | ForEach-Object { $_.Group[0] } |
            Sort-Object label | Select-Object -Last $years)
        if ($points.Count -eq 0) { throw "산업용 판매단가를 파싱하지 못했습니다" }

        [PSCustomObject]@{
            id          = "power"
            displayName = "산업용 전기요금"
            unit        = "원/kWh"
            currency    = ""
            note        = "한전 산업용 평균 판매단가(연 1회 갱신, 개별 계약 단가와 차이 있음)"
            source      = "전력거래소 EPSIS"
            points      = $points
        }
    } catch {
        Write-Warning "산업용 전기요금 fetch failed: $($_.Exception.Message)"
        $null
    }
}

function Get-DomesticFuelPrices {
    $apiKey = $env:OPINET_API_KEY
    if (-not $apiKey) {
        Write-Host "  (OPINET_API_KEY 미설정 - 국내 유가 건너뜀)"
        return $null
    }

    try {
        # avgRecentPrice returns the last 7 days of nationwide averages per product code,
        # which gives the card a small trend line instead of just today's number.
        $uri = "https://www.opinet.co.kr/api/avgRecentPrice.do?out=json&code=$apiKey"
        $resp = Invoke-RestMethod -Uri $uri -Headers $headers
        $rows = @($resp.RESULT.OIL)
        if ($rows.Count -eq 0) { throw "empty OIL array (키가 유효하지 않을 수 있음)" }

        # PRODCD: D047 = 자동차용 경유. 휘발유(B027)는 물류비와 직접 관계가 없어 2026-12-11 에 뺐다(경유와 같이 움직여 겹쳤음).
        $products = @(
            @{ code = "D047"; name = "국내 경유 (전국평균)" }
        )

        $out = foreach ($p in $products) {
            $series = @($rows | Where-Object { $_.PRODCD -eq $p.code } | Sort-Object DATE)
            if ($series.Count -eq 0) { continue }
            $points = foreach ($r in $series) {
                [PSCustomObject]@{
                    label = ([string]$r.DATE -replace '^(\d{4})(\d{2})(\d{2})$', '$1-$2-$3')
                    value = [math]::Round([double]$r.PRICE, 1)
                }
            }
            [PSCustomObject]@{
                id          = $p.code
                displayName = $p.name
                unit        = "원/L"
                currency    = ""
                note        = "전국 주유소 평균(최근 7일)"
                source      = "한국석유공사 오피넷"
                points      = @($points)
            }
        }
        @($out)
    } catch {
        Write-Warning "Opinet fuel price fetch failed: $($_.Exception.Message)"
        $null
    }
}

# --- 경향성 분석 ---------------------------------------------------------------------------
# 물류팀 운영 참고지표의 '추이와 경향성 분석' 부분. 카드마다 숫자와 차트는 있었지만, 지금이 오름세인지
# 내림세인지, 1년 중 어디쯤인지는 보는 사람이 차트를 보고 판단해야 했다. 판단 근거로 쓰려면 같은
# 규칙으로 매일 똑같이 매겨진 판정이 있어야 하므로, 간단하고 설명 가능한 규칙으로 계산한다.
#
#   짧은 창(주간·일간 계열 4주, 월간 계열 1개월)과 긴 창(13주 / 3개월) 변화율을,
#   그 지표의 평소 흔들림(과거 짧은 창 변화율 표준편차의 절반, 최소 0.5%)과 비교한다.
#   환율은 한 달에 1~2%, 벌크 운임 ETF 는 10% 넘게 움직이므로 같은 2% 를 쓰면 한쪽은 늘 보합,
#   다른 쪽은 늘 급변이 된다. 긴 창 기준은 짧은 창 기준 × √(긴 창/짧은 창).
#   1년(기록이 짧으면 관측 기간) 안에서 지금 값이 몇 번째인지로 위치를 붙인다.
#
# 연간 계열(산업용 전기요금)은 정책으로 계단식으로 바뀌어 경향 판정이 맞지 않아 뺀다.
# --- KCCI (해양진흥공사 컨테이너 운임지수, 부산 출발) ------------------------------------
# SCFI·CCFI 는 상하이 출발이라 국내 수출 물류비와 거리가 있다. KCCI 는 부산항 출발 13개 항로 지수이고,
# 해양진흥공사 해운정보 사이트의 시계열 화면이 값을 표로 그려 주므로 인증키 없이 2년치를 받는다.
# 표의 열 순서: 날짜, KCCI(종합), KUWI, KUEI, KNEI, KMDI, KMEI, KAUI, KLEI, KLWI, KSAI, KWAI, KCI, KJI, KSEI.
# 매주 월요일 14시 발표. 단위는 사이트 표기대로 종합 pt, 항로 $/FEU.
function Get-KcciSeries {
    param($cfgList, [DateTime]$today)
    $codes = @("KCCI", "KUWI", "KUEI", "KNEI", "KMDI", "KMEI", "KAUI", "KLEI", "KLWI", "KSAI", "KWAI", "KCI", "KJI", "KSEI")
    try {
        $body = "sDay=$($today.AddYears(-5).ToString('yyyy-MM-dd'))&eDay=$($today.ToString('yyyy-MM-dd'))"
        $resp = $null
        for ($try = 1; $try -le 2; $try++) {
            try {
                $resp = Invoke-WebRequest -Uri "https://www.kobc.or.kr/ebz/shippinginfo/timeseries/gridList.do?mId=0304000000" `
                    -Method Post -Body $body -ContentType "application/x-www-form-urlencoded" `
                    -Headers $headers -UseBasicParsing -TimeoutSec 60
                break
            } catch {
                if ($try -eq 2) { throw }
                Start-Sleep -Seconds 3
            }
        }
        $byCode = @{}
        foreach ($c in $codes) { $byCode[$c] = New-Object System.Collections.ArrayList }
        foreach ($m in [regex]::Matches($resp.Content, '<tr[^>]*>(.*?)</tr>', 'Singleline')) {
            $cells = @([regex]::Matches($m.Groups[1].Value, '<td[^>]*>(.*?)</td>', 'Singleline') |
                ForEach-Object { $_.Groups[1].Value -replace '<[^>]+>|\s+', '' })
            if ($cells.Count -lt ($codes.Count + 1) -or $cells[0] -notmatch '^\d{4}-\d{2}-\d{2}$') { continue }
            for ($k = 0; $k -lt $codes.Count; $k++) {
                $v = $cells[$k + 1] -replace ',', ''
                if ($v -match '^-?[\d.]+$') {
                    [void]$byCode[$codes[$k]].Add([PSCustomObject]@{ label = $cells[0]; value = [double]$v })
                }
            }
        }
        if ($byCode["KCCI"].Count -lt 10) { throw "표 행이 너무 적습니다($($byCode['KCCI'].Count)행)" }
        $laneInfo = @(
            @{ c = "KUWI"; n = "미주 서안"; g = "원양 주요" }, @{ c = "KUEI"; n = "미주 동안"; g = "원양 주요" },
            @{ c = "KNEI"; n = "북유럽"; g = "원양 주요" }, @{ c = "KMDI"; n = "지중해"; g = "원양 주요" },
            @{ c = "KMEI"; n = "중동"; g = "원양 기타" }, @{ c = "KAUI"; n = "호주"; g = "원양 기타" },
            @{ c = "KLEI"; n = "남미 동안"; g = "원양 기타" }, @{ c = "KLWI"; n = "남미 서안"; g = "원양 기타" },
            @{ c = "KSAI"; n = "남아프리카"; g = "원양 기타" }, @{ c = "KWAI"; n = "서아프리카"; g = "원양 기타" },
            @{ c = "KCI"; n = "중국"; g = "근해(아시아)" }, @{ c = "KJI"; n = "일본"; g = "근해(아시아)" },
            @{ c = "KSEI"; n = "동남아"; g = "근해(아시아)" }
        )
        $kcciLanes = @(foreach ($li in $laneInfo) {
            $pts = @($byCode[$li.c] | Sort-Object label -Unique)
            if ($pts.Count -lt 2) { continue }
            $rows = @($pts | ForEach-Object { [PSCustomObject]@{ d = (ConvertTo-LabelDate $_.label); v = $_.value } })
            $n = $rows.Count - 1
            $pctOf = {
                param($from)
                if ($null -eq $from -or $from.v -eq 0) { return $null }
                [math]::Round(($rows[$n].v - $from.v) / [math]::Abs($from.v) * 100, 1)
            }
            [PSCustomObject]@{
                code = $li.c; name = $li.n; group = $li.g
                current = $rows[$n].v; previous = $rows[$n - 1].v; label = $pts[-1].label
                weekPct = & $pctOf $rows[$n - 1]
                q13Pct = & $pctOf (Find-PointBefore $rows $n 91)
                yoyPct = & $pctOf (Find-PointBefore $rows $n 365)
                # 상세 화면 추이선용으로 최근 1년만 싣는다(페이지 용량).
                points = @($pts | Where-Object { (ConvertTo-LabelDate $_.label) -ge $rows[$n].d.AddDays(-366) } | ForEach-Object { $_.value })
            }
        })
        @(foreach ($cfg in @($cfgList)) {
            $pts = @($byCode[[string]$cfg.Code] | Sort-Object label -Unique)
            if ($pts.Count -lt 3) { Write-Warning "KCCI $($cfg.Code) 자료 부족"; continue }
            [PSCustomObject]@{
                id          = $cfg.Id
                displayName = $cfg.DisplayName
                unit        = $cfg.Unit
                currency    = [string]$cfg.Currency
                note        = $cfg.Note
                source      = "한국해양진흥공사(KOBC)"
                points      = $pts
                newsQuery   = $cfg.NewsQuery
                kcciLanes   = $(if ([string]$cfg.Code -eq "KCCI") { $kcciLanes } else { $null })
                # 첫 화면 'KCCI 항로별 운임' 카드에 보일 항로(config.kcciLaneCard 순서). 1년 추이는 [상세]에만 있어 뺀다(2026-11-27).
                kcciCardLanes = $(if ([string]$cfg.Code -eq "KCCI") { @(foreach ($cc in @($config.kcciLaneCard)) { $kcciLanes | Where-Object { $_.code -eq [string]$cc } | Select-Object -First 1 code, name, group, current, previous, label, weekPct, q13Pct, yoyPct }) } else { $null })
            }
        })
    } catch {
        Write-Warning "KCCI 조회 실패: $($_.Exception.Message)"
        @()
    }
}

# --- 앞바다 파고·풍속(Open-Meteo 해상·일반 예보, 인증키 없음) -------------------------------------
# 기상청 풍랑주의보 기준(유의파고 3m 초과, 또는 풍속 14m/s 이상이 3시간 이상)에 닿을 수 있는 날을 미리 본다.
# 특보가 아니라 예보다. 선적·입항 일정을 미리 살피는 용도(2026-11-27).
function Get-SeaForecast {
    param($sp)
    try {
        $q = "latitude=$($sp.Lat)&longitude=$($sp.Lon)&timezone=Asia%2FSeoul&forecast_days=7"
        $m = $null; $w = $null
        for ($try = 1; $try -le 3 -and -not ($m -and $w); $try++) {
            try {
                if (-not $m) { $m = Invoke-RestMethod -Uri "https://marine-api.open-meteo.com/v1/marine?$q&hourly=wave_height" -Headers $headers -TimeoutSec 30 }
                if (-not $w) { $w = Invoke-RestMethod -Uri "https://api.open-meteo.com/v1/forecast?$q&hourly=wind_speed_10m&wind_speed_unit=ms" -Headers $headers -TimeoutSec 30 }
            } catch { if ($try -eq 3) { throw }; Start-Sleep -Seconds (3 * $try) }
        }
        $byDay = [ordered]@{}
        $mt = @($m.hourly.time); $mv = @($m.hourly.wave_height)
        for ($i = 0; $i -lt $mt.Count; $i++) {
            $d = ([string]$mt[$i]).Substring(0, 10)
            if (-not $byDay.Contains($d)) { $byDay[$d] = @{ wave = $null; wind = $null } }
            if ($null -ne $mv[$i] -and ($null -eq $byDay[$d].wave -or [double]$mv[$i] -gt $byDay[$d].wave)) { $byDay[$d].wave = [double]$mv[$i] }
        }
        # 풍속은 3시간 이어진 값으로 본다(연속 3시간 중 가장 약한 값의 그날 최댓값).
        $wt = @($w.hourly.time); $wv = @($w.hourly.wind_speed_10m)
        for ($i = 2; $i -lt $wt.Count; $i++) {
            if ($null -eq $wv[$i] -or $null -eq $wv[$i - 1] -or $null -eq $wv[$i - 2]) { continue }
            $d = ([string]$wt[$i]).Substring(0, 10)
            if (-not $byDay.Contains($d)) { $byDay[$d] = @{ wave = $null; wind = $null } }
            $sus = [math]::Min([double]$wv[$i], [math]::Min([double]$wv[$i - 1], [double]$wv[$i - 2]))
            if ($null -eq $byDay[$d].wind -or $sus -gt $byDay[$d].wind) { $byDay[$d].wind = $sus }
        }
        $days = @(foreach ($k in @($byDay.Keys)) {
            $e = $byDay[$k]
            $warn = ($null -ne $e.wave -and $e.wave -gt 3) -or ($null -ne $e.wind -and $e.wind -ge 14)
            [PSCustomObject]@{
                date = [string]$k
                wave = $(if ($null -ne $e.wave) { [math]::Round($e.wave, 1) } else { $null })
                wind = $(if ($null -ne $e.wind) { [math]::Round($e.wind, 1) } else { $null })
                warn = [bool]$warn
            }
        })
        [PSCustomObject]@{ name = [string]$sp.DisplayName; short = [string]$sp.Short; days = $days }
    } catch {
        Write-Warning "앞바다 예보 조회 실패 ($($sp.DisplayName)): $($_.Exception.Message)"
        $null
    }
}

# --- 주요 해협 통항(IMF PortWatch, 인증키 없음) -------------------------------------------------
# 선박 위치 신호(AIS)로 센 해협별 하루 통항 척수 중 컨테이너선. 수출 항로가 지나는 해협의 통항이 줄고 희망봉 통항이 늘면
# 배가 돌아가고 있다는 뜻이라 운항 일수와 운임이 늘 수 있다. 며칠 늦게 반영된다(2026-11-27 기준 마지막 자료 11/22).
function Get-Chokepoints {
    param($cfgList)
    $base = "https://services9.arcgis.com/weJ1QsnbMYJlCHdG/arcgis/rest/services/Daily_Chokepoints_Data/FeatureServer/0/query"
    $since = (Get-Date).AddDays(-400).ToString("yyyy-MM-dd")
    $ci = [Globalization.CultureInfo]::InvariantCulture
    $out = @(foreach ($cp in @($cfgList)) {
        try {
            $where = [uri]::EscapeDataString("portid='$($cp.PortId)' AND date >= '$since'")
            $uri = "${base}?where=$where&outFields=date,n_container&orderByFields=date&resultRecordCount=1000&f=json"
            $resp = $null
            for ($try = 1; $try -le 2 -and -not $resp; $try++) {
                try { $resp = Invoke-RestMethod -Uri $uri -Headers $headers -TimeoutSec 45 }
                catch { if ($try -eq 2) { throw }; Start-Sleep -Seconds 3 }
            }
            if ($resp.error) { throw [string]$resp.error.message }
            $rows = @($resp.features | ForEach-Object { [PSCustomObject]@{ d = ([string]$_.attributes.date).Substring(0, 10); v = [double]$_.attributes.n_container } } | Sort-Object d)
            if ($rows.Count -lt 60) { throw "자료가 $($rows.Count)일뿐입니다" }
            $last = [DateTime]::ParseExact($rows[-1].d, "yyyy-MM-dd", $ci)
            $avg7 = (@($rows | Select-Object -Last 7) | Measure-Object v -Average).Average
            # 1년 전 같은 때의 7일
            $a0 = $last.AddDays(-371).ToString("yyyy-MM-dd"); $a1 = $last.AddDays(-365).ToString("yyyy-MM-dd")
            $ago = @($rows | Where-Object { $_.d -ge $a0 -and $_.d -le $a1 })
            $yoy = $null
            if ($ago.Count -ge 5) {
                $avgAgo = ($ago | Measure-Object v -Average).Average
                if ($avgAgo -gt 0) { $yoy = [math]::Round(($avg7 - $avgAgo) / $avgAgo * 100, 1) }
            }
            # 작은 그림용 주 평균(최근 52주)
            $tail = @($rows | Select-Object -Last 364)
            $weeks = @(for ($i = 0; $i + 7 -le $tail.Count; $i += 7) { [math]::Round((@($tail[$i..($i + 6)]) | Measure-Object v -Average).Average, 1) })
            [PSCustomObject]@{ id = [string]$cp.PortId; name = [string]$cp.DisplayName; last = $last.ToString("yyyy-MM-dd")
                avg7 = [math]::Round($avg7, 1); yoyPct = $yoy; points = $weeks }
        } catch {
            Write-Warning "해협 통항 조회 실패 ($($cp.DisplayName)): $($_.Exception.Message)"
            $null
        }
        Start-Sleep -Milliseconds 200
    })
    @($out | Where-Object { $_ })
}

function ConvertTo-LabelDate {
    param($label)
    $s = [string]$label
    $ci = [Globalization.CultureInfo]::InvariantCulture
    if ($s -match '^\d{4}-\d{2}-\d{2}') { return [DateTime]::ParseExact($s.Substring(0, 10), "yyyy-MM-dd", $ci) }
    if ($s -match '^\d{4}-\d{2}$') { return [DateTime]::ParseExact("$s-01", "yyyy-MM-dd", $ci) }
    $null
}

function Find-PointBefore {
    # rows[0..idx-1] 가운데 rows[idx] 보다 $days 앞에 가장 가까운 점. 창의 1/3 넘게 벗어나면 없음.
    param($rows, [int]$idx, [double]$days)
    if ($idx -lt 1) { return $null }
    $target = $rows[$idx].d.AddDays(-$days)
    $lo = 0; $hi = $idx - 1
    while ($lo -lt $hi) {
        $mid = [int][math]::Floor(($lo + $hi) / 2)
        if ($rows[$mid].d -lt $target) { $lo = $mid + 1 } else { $hi = $mid }
    }
    $best = $null; $bestDist = [double]::MaxValue
    foreach ($j in @(($lo - 1), $lo)) {
        if ($j -lt 0 -or $j -ge $idx) { continue }
        $dist = [math]::Abs(($rows[$j].d - $target).TotalDays)
        if ($dist -lt $bestDist) { $bestDist = $dist; $best = $rows[$j] }
    }
    if ($null -eq $best -or $bestDist -gt $days / 3) { return $null }
    $best
}

function Get-TrendStats {
    param($points)
    $rows = @(foreach ($p in @($points)) {
        if ($null -eq $p -or $null -eq $p.value) { continue }
        $d = ConvertTo-LabelDate $p.label
        if ($d) { [PSCustomObject]@{ d = $d; v = [double]$p.value } }
    })
    $rows = @($rows | Sort-Object d)
    if ($rows.Count -lt 3) { return $null }
    $gaps = @(for ($i = 1; $i -lt $rows.Count; $i++) { ($rows[$i].d - $rows[$i - 1].d).TotalDays }) | Sort-Object
    $gap = @($gaps)[[int][math]::Floor(@($gaps).Count / 2)]
    if ($gap -ge 200) { return $null }
    $monthly = $gap -ge 25
    $sDays = if ($monthly) { 31 } else { 28 }
    $lDays = if ($monthly) { 92 } else { 91 }

    $n = $rows.Count - 1
    $last = $rows[$n]
    $chg = {
        param($from)
        if ($null -eq $from -or $from.v -eq 0) { return $null }
        [math]::Round(($last.v - $from.v) / [math]::Abs($from.v) * 100, 1)
    }
    $chS = & $chg (Find-PointBefore $rows $n $sDays)
    $chL = & $chg (Find-PointBefore $rows $n $lDays)
    $chY = & $chg (Find-PointBefore $rows $n 365)

    $hist = @(for ($i = 1; $i -le $n; $i++) {
        $f = Find-PointBefore $rows $i $sDays
        if ($f -and $f.v -ne 0) { ($rows[$i].v - $f.v) / [math]::Abs($f.v) * 100 }
    })
    $sd = $null
    if ($hist.Count -ge 6) {
        $mean = ($hist | Measure-Object -Average).Average
        $sd = [math]::Sqrt((($hist | ForEach-Object { ($_ - $mean) * ($_ - $mean) }) | Measure-Object -Sum).Sum / ($hist.Count - 1))
    }
    $thrS = if ($sd) { [math]::Max(0.5, 0.5 * $sd) } else { 2.0 }
    $thrL = [math]::Max(1.0, $thrS * [math]::Sqrt($lDays / $sDays))

    $upS = ($null -ne $chS) -and ($chS -ge $thrS); $dnS = ($null -ne $chS) -and ($chS -le -$thrS)
    $upL = ($null -ne $chL) -and ($chL -ge $thrL); $dnL = ($null -ne $chL) -and ($chL -le -$thrL)
    if ($upL -and $dnS)     { $trend = "상승 후 조정"; $tone = "mixed" }
    elseif ($dnL -and $upS) { $trend = "하락 후 반등"; $tone = "mixed" }
    elseif ($upL -and $upS) { $trend = "상승 추세"; $tone = "up" }
    elseif ($dnL -and $dnS) { $trend = "하락 추세"; $tone = "down" }
    elseif ($upL -or $upS)  { $trend = "상승"; $tone = "up" }
    elseif ($dnL -or $dnS)  { $trend = "하락"; $tone = "down" }
    else                    { $trend = "보합"; $tone = "flat" }

    $yr = @($rows | Where-Object { $_.d -ge $last.d.AddDays(-365) })
    $span = ($last.d - $yr[0].d).TotalDays
    # 첫날을 넣어 센다(카드 그래프의 '기록 105일'과 같게, 전에는 같은 지표가 '최근 104일 중'으로 하루 어긋났음, 2026-12-04).
    # 1년이 안 되는 자료는 '최근 109일 중'처럼 날 수로 적으면 숫자가 매일 바뀌고 왜 그 날 수인지 알 수 없어, 기록을 시작한 날로 적는다(2026-12-08).
    $rangeName = if ($span -ge 300) { "1년" } else { "$($yr[0].d.Month)/$($yr[0].d.Day) 이후" }
    $vals = @($yr | ForEach-Object { $_.v })
    $max = ($vals | Measure-Object -Maximum).Maximum
    $min = ($vals | Measure-Object -Minimum).Minimum
    $pctile = [int][math]::Round(@($vals | Where-Object { $_ -le $last.v }).Count / $vals.Count * 100)
    $band = if ($vals.Count -lt 3 -or $max -eq $min) { "중간" }
            elseif ($last.v -ge $max) { "최고" } elseif ($last.v -le $min) { "최저" }
            elseif ($pctile -ge 80) { "상단" } elseif ($pctile -ge 60) { "중상단" }
            elseif ($pctile -ge 40) { "중간" } elseif ($pctile -ge 20) { "중하단" } else { "하단" }

    # 언제 이후 최고·최저인지. 해운 지수 발표문("2023년 12월 이후 최고")처럼 지금 값 이상(최저는 이하)이었던
    # 가장 최근 날을 찾는다. 120일 안이면 흔한 일이라 말하지 않고, 기록 전체에서 처음이면 기록 기간을 적는다
    # (기록이 1년 이상일 때만. 70일 기록에서 최고는 뜻이 없다).
    # 지금이 최근 120일 고점(저점)이거나 그 근처(평소 한 달 움직임의 4분의 1, 최대 2% 안)일 때만 본다. 정확히 고점이면
    # '가장 높습니다', 근처면 '가장 높은 수준입니다'. 그 앞에서 지금 값 이상이었던 날이 반년보다 가까우면 말하지 않는다.
    $since = $null
    $spanAll = ($last.d - $rows[0].d).TotalDays
    $cutD = $last.d.AddDays(-120)
    $tol = [math]::Min(2.0, 0.5 * $thrS) / 100
    $recent = @(for ($i = 0; $i -lt $n; $i++) { if ($rows[$i].d -ge $cutD) { $rows[$i].v } })
    foreach ($dir in @("high", "low")) {
        $exact = $true
        if ($recent.Count) {
            if ($dir -eq "high") {
                $rm = ($recent | Measure-Object -Maximum).Maximum
                if ($rm -gt $last.v * (1 + $tol)) { continue }
                $exact = ($rm -le $last.v)
            } else {
                $rm = ($recent | Measure-Object -Minimum).Minimum
                if ($rm -lt $last.v * (1 - $tol)) { continue }
                $exact = ($rm -ge $last.v)
            }
        }
        $j = -1
        for ($i = $n - 1; $i -ge 0; $i--) {
            if ($rows[$i].d -ge $cutD) { continue }
            if (($dir -eq "high" -and $rows[$i].v -ge $last.v) -or ($dir -eq "low" -and $rows[$i].v -le $last.v)) { $j = $i; break }
        }
        $word = if ($dir -eq "high") { "높" } else { "낮" }
        $wordS = if ($dir -eq "high") { "최고" } else { "최저" }
        $lvl = if ($exact) { "가장 ${word}습니다" } else { "가장 ${word}은 수준입니다" }
        $lvlS = if ($exact) { $wordS } else { "$wordS 수준" }
        # 기록 첫 두 달 안의 날이면 '그때 이후'가 곧 '기록 시작 이후'라 기록 기간으로 적는다(KCCI 는 2022년 11월부터).
        if ($j -ge 0 -and ($rows[$j].d - $rows[0].d).TotalDays -lt 60) { $j = -1 }
        if ($j -lt 0) {
            if ($spanAll -ge 365) {
                $yrs = [int][math]::Floor(($spanAll + 30) / 365)
                $since = [PSCustomObject]@{ dir = $dir; text = "최근 ${yrs}년 중 $lvl"; short = "${yrs}년 중 $lvlS" }
                break
            }
        } elseif (($last.d - $rows[$j].d).TotalDays -ge 180) {
            $ym = "$($rows[$j].d.Year)년 $($rows[$j].d.Month)월"
            $since = [PSCustomObject]@{ dir = $dir; text = "$ym 이후 $lvl"; short = "$ym 이후 $lvlS" }
            break
        }
    }
    # 몇 주째 이어지는지(주간 계열은 주, 월간 계열은 개월). 국내 해운 기사("3주째 하락", "10주 상승세가 끝난 뒤")와
    # 같은 셈이다. 한 번의 변화가 ±0.5% 안이면 보합으로 센다. 일간 계열은 하루하루 오르내림이 잦아 세지 않는다.
    $streak = $null
    if ($monthly -or ($gap -ge 5 -and $gap -le 9)) {
        $dirs = @(for ($i = $n; $i -ge 1; $i--) {
            $a = $rows[$i - 1].v
            if ($a -eq 0) { "flat"; continue }
            $pc = ($rows[$i].v - $a) / [math]::Abs($a) * 100
            if ($pc -ge 0.5) { "up" } elseif ($pc -le -0.5) { "down" } else { "flat" }
        })
        if ($dirs.Count -ge 2) {
            $k = 1
            while ($k -lt $dirs.Count -and $dirs[$k] -eq $dirs[0]) { $k++ }
            $k2 = 0
            if ($k -lt $dirs.Count) { $m = $k; while ($m -lt $dirs.Count -and $dirs[$m] -eq $dirs[$k]) { $m++ }; $k2 = $m - $k }
            $unitW = if ($monthly) { "개월" } else { "주" }
            $thisW = if ($monthly) { "이번 달" } else { "이번 주" }
            $prevDir = if ($k -lt $dirs.Count) { $dirs[$k] } else { "" }
            $sShort = ""; $sText = ""
            if ($k -ge 3) {
                $sShort = switch ($dirs[0]) { "up" { "${k}${unitW}째 상승" } "down" { "${k}${unitW}째 하락" } default { "${k}${unitW} 연속 보합" } }
                $sText = switch ($dirs[0]) { "up" { "${k}${unitW}째 오르고 있습니다" } "down" { "${k}${unitW}째 내리고 있습니다" } default { "${k}${unitW}째 큰 변화가 없습니다" } }
            } elseif ($k -eq 1 -and $k2 -ge 4 -and ($prevDir -eq "up" -or $prevDir -eq "down")) {
                $sShort = "${k2}${unitW} 이어진 $(if ($prevDir -eq 'up') { '상승' } else { '하락' })이 멈춤"
                $sText = "${k2}${unitW} 이어진 $(if ($prevDir -eq 'up') { '오름세' } else { '내림세' })가 $thisW 멈췄습니다"
            }
            $streak = [PSCustomObject]@{ dir = $dirs[0]; count = $k; unit = $unitW; prevDir = $prevDir; prevCount = $k2; short = $sShort; text = $sText }
        }
    }

    [PSCustomObject]@{
        # 주간·일간 계열도 28일·91일 창이라 '1개월', '3개월'로 부른다(2026-11-06, '4주·13주'가 경영진에게 낯설다는 의견).
        shortLabel = "1개월"
        shortPct   = $chS
        longLabel  = "3개월"
        longPct    = $chL
        normalMove = [math]::Round($thrS * 2, 1)    # 평소 짧은 창 변동폭(표준편차)
        yoyPct     = $chY
        # 판정 기준폭(요약표 칸 색칠에 쓴다). 1년 기준폭은 짧은 창 기준폭 × √(365/짧은 창).
        thrShort   = [math]::Round($thrS, 2)
        thrLong    = [math]::Round($thrL, 2)
        thrYear    = [math]::Round([math]::Max(1.0, $thrS * [math]::Sqrt(365 / $sDays)), 2)
        trend      = $trend
        tone       = $tone
        rangeName  = $rangeName
        percentile = $pctile
        band       = $band
        # 화면 문구용 위치. band(최고·상단 등)는 판정에 쓰는 내부 값이라 그대로 두고 읽는 말로 바꿔 적는다.
        position   = "$rangeName$(if ($rangeName -eq '1년') { ' 중' }) $(@{ '최고' = '가장 높음'; '최저' = '가장 낮음'; '상단' = '높은 편'; '중상단' = '중간보다 높음'; '중간' = '중간쯤'; '중하단' = '중간보다 낮음'; '하단' = '낮은 편' }[$band])"
        longPosition = $(
            $spanAll = ($last.d - $rows[0].d).TotalDays
            if ($spanAll -ge 900) {
                $allVals = @($rows | ForEach-Object { $_.v })
                $pAll = [int][math]::Round(@($allVals | Where-Object { $_ -le $last.v }).Count / $allVals.Count * 100)
                $yrs = [int][math]::Floor(($spanAll + 30) / 365)
                if ($pAll -ge 90) { "${yrs}년 중 상위권" } elseif ($pAll -le 10) { "${yrs}년 중 하위권" } elseif ($pAll -ge 50) { "${yrs}년 중 중간보다 높음" } else { "${yrs}년 중 중간보다 낮음" }
            } else { "" })
        points     = $rows.Count
        since      = $since
        streak     = $streak
        # 평소 움직임(같은 길이 변화율의 표준편차) 대비 몇 배인지. 2.5배 이상이면 '급등·급락'으로 쓴다.
        ratioS     = $(if ($null -ne $chS -and $thrS -gt 0) { [math]::Round([math]::Abs($chS) / (2 * $thrS), 1) } else { $null })
        ratioL     = $(if ($null -ne $chL -and $thrL -gt 0) { [math]::Round([math]::Abs($chL) / (2 * $thrL), 1) } else { $null })
    }
}

# --- 앞으로의 예상치 (통계적 예측) -----------------------------------------------------------
# 경향은 지난 흐름이라 "그래서 다음 달은?"에 답하지 못한다. 그렇다고 그럴듯한 숫자 하나를 내면 판단 근거로서
# 위험하다. 환율·유가·운임은 사건 하나에 크게 움직이고, 짧은 기간에는 '지금 값 유지'가 정교한 모형보다
# 잘 맞는 경우가 많다. 그래서 예상치에는 항상 범위와 그 방법의 과거 성적을 함께 붙인다.
#
#   1) 감쇠 추세 지수평활(Damped Holt): 최근 수준과 추세를 따라가되 먼 미래일수록 추세를 줄인다.
#      수요예측에서 널리 쓰이고, 추세를 끝없이 뻗지 않아 과한 예측을 막는다.
#   2) 롤링 백테스트: 과거 각 시점에서 그때까지 자료만으로 h 기간 뒤를 예측해 실제와 비교한다.
#      앞쪽 절반 시점으로 계수(α, β, φ)를 고르고, 뒤쪽 절반으로 채점한다(고른 자료로 채점하면 성적이 부풀려진다).
#      '지금 값 유지'보다 평균 오차가 3% 이상 작을 때만 추세 방법을 쓰고, 아니면 '지금 값 유지'를 쓴다.
#   3) 예상 범위: 뒤쪽 절반 시험에서 실제로 난 오차의 10~90% 구간(80% 범위). 정규분포를 가정하지 않는다.
#   방향은 80% 범위가 지금 값을 벗어날 때만 '상승 예상'·'하락 예상'이라 하고, 아니면 '보합권'이다.
#   범위 폭이 현재 값의 30%를 넘는 보합권은 '예측 어려움'으로 바꾼다.
#
# 로그값으로 계산해 오르내림을 비율로 다룬다. 사건·정책(유류세, 관세, 전쟁 등)은 반영하지 않는다.
function Get-ForecastPath {
    # 로그값 y 를 한 번 훑으며 각 시점의 수준 L, 추세 B 를 남긴다.
    # 주의: PowerShell 변수는 대소문자를 가리지 않는다. 계수를 $b, 추세 배열을 $B 로 두면 같은 변수가 된다.
    param([double[]]$y, [double]$alpha, [double]$beta, [double]$phi)
    $n = $y.Count
    $lv = New-Object double[] $n
    $tr = New-Object double[] $n
    $lv[0] = $y[0]; $tr[0] = 0.0
    for ($t = 1; $t -lt $n; $t++) {
        $pl = $lv[$t - 1]; $pb = $tr[$t - 1]
        $lv[$t] = $alpha * $y[$t] + (1 - $alpha) * ($pl + $phi * $pb)
        $tr[$t] = $beta * ($lv[$t] - $pl) + (1 - $beta) * $phi * $pb
    }
    , @($lv, $tr)
}

function Get-Quantile {
    param([double[]]$arr, [double]$q)
    $sorted = [double[]]@($arr | Sort-Object)
    if ($sorted.Count -eq 0) { return 0.0 }
    $pos = ($sorted.Count - 1) * $q
    $lo = [int][math]::Floor($pos); $hi = [int][math]::Ceiling($pos)
    if ($lo -eq $hi) { return $sorted[$lo] }
    $sorted[$lo] + ($sorted[$hi] - $sorted[$lo]) * ($pos - $lo)
}

function Get-Forecast {
    param($points)
    $rows = @(foreach ($p in @($points)) {
        if ($null -eq $p -or $null -eq $p.value) { continue }
        $d = ConvertTo-LabelDate $p.label
        if ($d -and [double]$p.value -gt 0) { [PSCustomObject]@{ d = $d; v = [double]$p.value } }
    })
    $rows = @($rows | Sort-Object d)
    if ($rows.Count -lt 30) { return $null }
    $gaps = @(for ($i = 1; $i -lt $rows.Count; $i++) { ($rows[$i].d - $rows[$i - 1].d).TotalDays }) | Sort-Object
    $gap = @($gaps)[[int][math]::Floor(@($gaps).Count / 2)]
    if ($gap -le 2) {
        $unit = "day";   $hs = @(@{ h = 28; label = "1개월 뒤" }, @{ h = 91; label = "3개월 뒤" })
    } elseif ($gap -le 10) {
        $unit = "week";  $hs = @(@{ h = 4; label = "1개월 뒤" }, @{ h = 13; label = "3개월 뒤" })
    } elseif ($gap -le 40) {
        $unit = "month"; $hs = @(@{ h = 1; label = "1개월 뒤" }, @{ h = 3; label = "3개월 뒤" })
    } else { return $null }

    $n = $rows.Count
    $y = [double[]]@($rows | ForEach-Object { [math]::Log($_.v) })
    $minTrain = 20
    $grid = @(foreach ($ga in 0.2, 0.4, 0.6, 0.8, 1.0) { foreach ($gb in 0.0, 0.05, 0.15, 0.3) { foreach ($gp in 0.8, 0.9, 0.98) {
        $path = Get-ForecastPath -y $y -alpha $ga -beta $gb -phi $gp
        [PSCustomObject]@{ a = $ga; b = $gb; phi = $gp; lv = $path[0]; tr = $path[1] }
    } } })
    $last = $rows[$n - 1]
    # 한 기간(하루·한 주·한 달) 로그 변화의 표준편차. 범위 하한을 정하는 데 쓴다.
    $d1 = [double[]]@(for ($i = 1; $i -lt $n; $i++) { $y[$i] - $y[$i - 1] })
    $m1 = ($d1 | Measure-Object -Average).Average
    $sig1 = [math]::Sqrt((($d1 | ForEach-Object { ($_ - $m1) * ($_ - $m1) }) | Measure-Object -Sum).Sum / [math]::Max(1, $d1.Count - 1))

    $out = @(foreach ($hz in $hs) {
        $h = [int]$hz.h
        $firstO = $minTrain - 1; $lastO = $n - 1 - $h
        if ($lastO - $firstO + 1 -lt 10) { continue }       # 시험할 시점이 10개 미만이면 예측하지 않는다
        $origins = @($firstO..$lastO)
        $half = [int][math]::Floor($origins.Count / 2)
        $sel = @($origins[0..($half - 1)])
        $ev = @($origins[$half..($origins.Count - 1)])

        $best = $null; $bestErr = [double]::MaxValue
        foreach ($g in $grid) {
            $S = 0.0; for ($k = 1; $k -le $h; $k++) { $S += [math]::Pow($g.phi, $k) }
            $sum = 0.0
            foreach ($t in $sel) { $sum += [math]::Abs($y[$t + $h] - ($g.lv[$t] + $S * $g.tr[$t])) }
            if ($sum -lt $bestErr) { $bestErr = $sum; $best = $g; $bestS = $S }
        }
        $eH = [double[]]@(foreach ($t in $ev) { $y[$t + $h] - ($best.lv[$t] + $bestS * $best.tr[$t]) })
        $eN = [double[]]@(foreach ($t in $ev) { $y[$t + $h] - $y[$t] })
        $maeH = ($eH | ForEach-Object { [math]::Abs($_) } | Measure-Object -Average).Average
        $maeN = ($eN | ForEach-Object { [math]::Abs($_) } | Measure-Object -Average).Average
        $useHolt = $maeH -lt 0.97 * $maeN
        $errs = if ($useHolt) { $eH } else { $eN }
        $f = if ($useHolt) { $best.lv[$n - 1] + $bestS * $best.tr[$n - 1] } else { $y[$n - 1] }
        # 80% 범위의 반폭 = max(과거 실제 오차의 10~90% 구간 반폭, 한 기간 변동폭 × √h × 1.28).
        # 먼 기간(13주)은 겹치는 시험 구간이 많아 독립 사례가 적고, 그 구간에 마침 한쪽으로 흐른 시기만
        # 있으면 범위가 4주보다 좁게 잡히기도 했다. 시간이 길수록 불확실성이 커진다는 하한을 둔다.
        # 중간값 기준으로 실제 오차의 80% 가 들어오는 폭(|오차|의 80번째 백분위). 오차가 한쪽으로 쏠린 시기에도
        # '80% 이상'이라는 화면 설명과 실제 적중률이 어긋나지 않게 한다(원/달러: 10~90% 구간 반폭이면 71%).
        if ($errs.Count -ge 6) {
            $hwEmp = Get-Quantile ([double[]]@($errs | ForEach-Object { [math]::Abs($_) })) 0.8
        } else {
            $hwEmp = 1.2816 * [math]::Sqrt((($errs | ForEach-Object { $_ * $_ }) | Measure-Object -Sum).Sum / $errs.Count)
        }
        $hw = [math]::Max($hwEmp, 1.2816 * $sig1 * [math]::Sqrt($h))
        # 과거 시험(뒤쪽 절반)에서 실제값이 이 범위 안에 든 비율. 화면에 그대로 보여 준다.
        $cov = [int][math]::Round(@($errs | Where-Object { [math]::Abs($_) -le $hw }).Count / $errs.Count * 100)
        $mid = [math]::Exp($f)
        $low = [math]::Exp($f - $hw)
        $high = [math]::Exp($f + $hw)
        $dir = if ($low -gt $last.v) { "상승 예상" } elseif ($high -lt $last.v) { "하락 예상" } else { "지금과 비슷" }
        # 범위 폭이 현재 값의 30%를 넘으면(2026-10-30 KCCI 종합 4주 뒤 −20%~+26%) 방향을 말할 수 없는데 '보합권'이라 하면
        # 좁은 범위와 같은 무게로 읽힌다. 화면(template.html 의 FC_WIDE_PCT)도 같은 기준으로 흐리게 적는다.
        if ($dir -eq "지금과 비슷" -and (($high - $low) / $last.v) * 100 -gt 30) { $dir = "예측 어려움" }
        $when = switch ($unit) {
            "day"   { $last.d.AddDays($h).ToString("yyyy-MM-dd") }
            "week"  { $last.d.AddDays(7 * $h).ToString("yyyy-MM-dd") }
            "month" { $last.d.AddMonths($h).ToString("yyyy-MM") }
        }
        $pc = { param($v) [math]::Round(($v / $last.v - 1) * 100, 1) }
        # 값 크기에 맞춰 반올림한다(환율 1,271.8~1,376.14 → 1,272~1,376). 변화율은 반올림 전 값으로 낸다.
        $dg = if ($last.v -ge 1000) { 0 } elseif ($last.v -ge 100) { 1 } elseif ($last.v -ge 10) { 2 } else { 3 }
        # 원자료보다 자세하게 적지 않는다. 관세청 단가는 정수인데 예상 범위가 '$741.4~$865.4'로 나갔다(2026-11-28).
        $srcDg = 0
        foreach ($sr in @($rows | Select-Object -Last 12)) {
            $sv = $sr.v.ToString("R", [Globalization.CultureInfo]::InvariantCulture)
            if ($sv -match '\.(\d+)$') { $srcDg = [math]::Max($srcDg, $Matches[1].Length) }
        }
        $dg = [math]::Min($dg, $srcDg)
        [PSCustomObject]@{
            label     = $hz.label
            steps     = $h
            date      = $when
            mid       = [math]::Round($mid, $dg)
            low       = [math]::Round($low, $dg)
            high      = [math]::Round($high, $dg)
            pct       = & $pc $mid
            lowPct    = & $pc $low
            highPct   = & $pc $high
            direction = $dir
            method    = if ($useHolt) { "감쇠 추세" } else { "현재 유지" }
            params    = if ($useHolt) { "α $($best.a) · β $($best.b) · φ $($best.phi)" } else { "" }
            mae       = [math]::Round($(if ($useHolt) { $maeH } else { $maeN }) * 100, 1)
            naiveMae  = [math]::Round($maeN * 100, 1)
            trendMae  = [math]::Round($maeH * 100, 1)
            tests     = $ev.Count
            coverage  = $cov
        }
    })
    if ($out.Count -eq 0) { return $null }
    [PSCustomObject]@{
        unit      = $unit
        lastLabel = $last.d.ToString($(if ($unit -eq "month") { "yyyy-MM" } else { "yyyy-MM-dd" }))
        lastValue = $last.v
        horizons  = $out
        note      = "과거 흐름만으로 계산한 통계적 예상입니다. 유류세, 관세, 전쟁, 파업 같은 사건과 정책 변화는 반영하지 않습니다."
    }
}

# --- 컨테이너 내륙운송료 (화물자동차 안전운임 유가연동) 전망 --------------------------------
# 수출입 컨테이너의 내륙운송은 2026~2028년 다시 시행된 안전운임제 대상이라, 화주가 내는 최저
# 운임(안전운송운임)이 고시로 정해진다. 고시는 유가에 연동된다: 분기(3개월) 경유 평균이 현재
# 운임표에 반영된 유가보다 50원 이상 오르거나 내리면 그 평균으로 운임을 다시 고시하고, 분기가
# 끝난 뒤 둘째 달 1일부터 반영한다(7~9월 → 11/1, 2026-578호 행정예고가 이 모양이다).
#
# 규칙이 정해져 있고 재료가 이미 여기 쌓이고 있으므로(오피넷 일별 경유가) 행정예고가 나오기 전에
# 판정을 미리 계산할 수 있다. 이 블록이 그 계산이다. 실제 고시와 어긋날 수 있는 지점은 카드에
# 그대로 적는다 - 기준 유가가 추정이면 '추정', 남은 날짜를 채운 가정이 무엇인지까지.
#
# 2026-11-08 고시 원문으로 다시 확인한 것(국토교통부고시 제2026-55호, 8/1 개정 제2026-402호, 11/1 개정 제2026-595호):
# - 평균유가는 한국석유공사 공시 경유 판매가격(부가세 포함)의 산정 기간 평균이다. 공식 값은 2025년 10~12월 1,601.96원,
#   2026년 4~6월 1,994.68원, 7~9월 1,852.78원(안전운송원가 고시에 적혀 있다). 이 계산의 7~9월 잠정치 1,853원과 0.22원 차이였다.
# - 연동 조항은 산정 기간별로 고시에 적혀 있고(1~3월 → 5~7월, 4~6월 → 8~10월, 7~9월 → 11월~2027년 1월), 10~12월 조항은
#   8/1 개정에서 빠졌다. 그래서 적용 시기는 공식(분기 + 4개월)이 아니라 config 의 linkage 로 정하고, 없는 기간은 '참고 판정'으로 표시한다.
# - 1~3월은 규칙상 인상 요건(+72.96원)이었는데 위원회가 반영하지 않았다(override). 판정은 규칙 그대로 계산하되 이 선례를 함께 보인다.
#
# 운임 변동액은 연료 몫만 움직인다고 보고, 11/1 고시에서 그 노선이 실제 바뀐 금액(refChange, 경유 −141.90원)을 유가 변동 비율대로
# 늘리거나 줄인다. 세 고시의 거리별 운임표를 비교하면 유가 때문에 바뀐 금액은 거리에 비례하지 않고(10km −1,000원, 89km −6,900원,
# 400km −15,400원) 모양은 같다(8/1 인상분 대비 11/1 인하분이 1~550km 모두 −0.237배). 예전 방식(왕복 km ÷ 3.675 × 유가 변동)은
# 89km 구간 하나에만 맞아 62km 는 −4,800원(실제 −5,300원), 10km 는 −800원(실제 −1,000원)으로 작게 나왔다. 그 방식은 refChange 가 없는
# 노선에만 남긴다. 8/1 인상(경유 +392.72원)은 같은 1원에 운임이 약 1.5배 움직였다. 경유가 1,700원을 넘는 몫은 화물차
# 유가연동보조금(초과분의 70%)이 메워 주므로, 1,700원 아래 구간까지 걸친 변동은 운임이 더 크게 움직인다.
function Format-MonthSpan {
    # 읽기 쉬운 표기: "2026년 7~9월", 해를 넘기면 "2026년 11월~2027년 1월". 2026-10-30 에 업무 표 표기("26년 07월~09월")에서
    # 바꿨고, 같은 날 두 자리 연도('27년 2~4월')가 숫자 범위로 읽혀 헷갈린다는 점검 결과로 네 자리로 바꿨다.
    # 메일 제목 상태 비교는 window.key(2026-Q4)를 쓰므로 표기와 무관하다.
    param([DateTime]$first)
    $last = $first.AddMonths(2)
    if ($last.Year -eq $first.Year) { return "$($first.Year)년 $($first.Month)~$($last.Month)월" }
    "$($first.Year)년 $($first.Month)월~$($last.Year)년 $($last.Month)월"
}

function Get-QuarterInfo {
    param([DateTime]$date)
    $q = [int][math]::Floor(($date.Month - 1) / 3)
    $start = New-Object DateTime $date.Year, ($q * 3 + 1), 1
    [PSCustomObject]@{
        key        = "$($date.Year)-Q$($q + 1)"
        start      = $start
        end        = $start.AddMonths(3).AddDays(-1)
        # 기본값: 산정 기간이 끝난 뒤 두 달째부터 3개월 적용(1~3월 → 5~7월, 4~6월 → 8~10월, 7~9월 → 11~1월).
        # 고시에 조항이 있는 기간은 Set-NoticeWindow 가 조항의 적용 시작 월로 덮어쓴다.
        effective  = $start.AddMonths(4)
        label      = Format-MonthSpan $start                  # 평균유가 산정 기간
        applyLabel = Format-MonthSpan $start.AddMonths(4)     # 안전운임 적용 기간
    }
}

function Set-NoticeWindow {
    # config linkage 에 있는 산정 기간이면 적용 시작 월을 고시 조항대로 두고 inNotice 를 붙인다. linkage 가 아예 없으면
    # 예전처럼 모든 기간을 조항이 있는 것으로 본다. 조항이 없는 기간(2026년 10~12월)은 판정이 '참고'라는 뜻이다.
    param($q, $cfg)
    $list = @($cfg.linkage | Where-Object { $_ })
    $lk = @($list | Where-Object { [string]$_.window -eq $q.key })[0]
    if ($lk -and [string]$lk.apply -match '^(\d{4})-(\d{2})$') {
        $eff = New-Object DateTime ([int]$matches[1]), ([int]$matches[2]), 1
        $q.effective = $eff
        $q.applyLabel = Format-MonthSpan $eff
    }
    $q | Add-Member -NotePropertyName inNotice -NotePropertyValue ([bool]($lk -or $list.Count -eq 0)) -Force
    $q
}

function Get-FuelWindowAverage {
    # 분기 평균 = 월평균 3개의 단순평균(행정예고와 엑셀 Tool 이 쓰는 방식). 월평균은 그달에 쌓인
    # 일별 전국 평균의 평균이다. 아직 오지 않은 날은 가정값으로 채운다: 기본은 마지막 값 유지,
    # $stepAfter 다음 날부터는 $stepWon 만큼 더한 값(유류세 인하 종료 같은 계단).
    # 지나간 날인데 값이 없으면(수집 공백) 그날은 평균에서 뺀다.
    param($daily, $quarter, [DateTime]$today, [double]$projBase, $stepAfter = $null, [double]$stepWon = 0)
    $months = @()
    $actualDays = 0; $projDays = 0; $pastDays = 0
    for ($i = 0; $i -lt 3; $i++) {
        $mStart = $quarter.start.AddMonths($i)
        $mEnd = $mStart.AddMonths(1).AddDays(-1)
        $sum = 0.0; $n = 0; $act = 0; $proj = 0
        for ($d = $mStart; $d -le $mEnd; $d = $d.AddDays(1)) {
            $k = $d.ToString("yyyy-MM-dd")
            if ($d -le $today) { $pastDays++ }
            if ($daily.ContainsKey($k)) {
                $sum += [double]$daily[$k]; $n++; $act++
            } elseif ($d -gt $today) {
                $v = $projBase
                if ($null -ne $stepAfter -and $d -gt $stepAfter) { $v += $stepWon }
                $sum += $v; $n++; $proj++
            }
        }
        $actualDays += $act; $projDays += $proj
        $months += [PSCustomObject]@{
            label         = "$($mStart.Month)월"
            # 소수 둘째 자리까지(고시 금액 1,994.68 처럼). 첫째 자리로 자르면 경계(±50원)에서 판정이 뒤집힐 수 있다.
            avg           = if ($n -gt 0) { [math]::Round($sum / $n, 2) } else { $null }
            actualDays    = $act
            projectedDays = $proj
            days          = ($mEnd - $mStart).Days + 1
        }
    }
    $valid = @($months | Where-Object { $null -ne $_.avg })
    [PSCustomObject]@{
        months        = $months
        avg           = if ($valid.Count -eq 3) { [math]::Round((($valid | Measure-Object -Property avg -Sum).Sum) / 3, 2) } else { $null }
        actualDays    = $actualDays
        projectedDays = $projDays
        pastDays      = $pastDays
    }
}

function Get-FuelVerdict {
    param($avg, [double]$baseFuel, [double]$threshold)
    $diff = [math]::Round([double]$avg - $baseFuel, 2)
    $verdict = if ($diff -ge $threshold) { "인상" } elseif ($diff -le -$threshold) { "인하" } else { "동결" }
    [PSCustomObject]@{ avg = [double]$avg; base = $baseFuel; diff = $diff; verdict = $verdict }
}

function Get-FuelThresholdPrice {
    # 판정이 바뀌는 '남은 날의 평균 경유가'. 월평균이 실측한 날과 남은 날의 평균이라 산정 기간 평균은 남은 날 가격 P 의
    # 일차식이다: 평균(P) = 기본 가정 평균 + k × (P − 가정값), k = Σ(그달 남은 일수 ÷ 그달 일수) ÷ 3.
    # 인하는 '이 값 이하', 인상은 '이 값 이상'이 되도록 원 단위로 안쪽으로 맞춘다. 남은 날이 없으면 null.
    param($w, [double]$projBase, [double]$baseFuel, [double]$threshold)
    if ($null -eq $w.avg) { return $null }
    $k = 0.0
    foreach ($m in @($w.months)) {
        $n = [double]$m.actualDays + [double]$m.projectedDays
        if ($n -gt 0 -and $m.projectedDays -gt 0) { $k += [double]$m.projectedDays / $n }
    }
    $k = $k / 3
    if ($k -le 0) { return $null }
    [PSCustomObject]@{
        downAt = [math]::Floor($projBase + ($baseFuel - $threshold - [double]$w.avg) / $k)
        upAt   = [math]::Ceiling($projBase + ($baseFuel + $threshold - [double]$w.avg) / $k)
        slope  = [math]::Round($k, 4)
    }
}

function Get-RouteImpacts {
    # 고시 운임은 100원 단위라 같은 단위로 맞춘다(부대조항 7: 십 원 단위에서 반올림).
    # refChange(11/1 고시에서 실제 바뀐 금액)가 있으면 그 금액을 유가 변동 비율대로 늘린다. 없으면 왕복 km ÷ 계수로 근사한다.
    param($routes, [double]$fuelDelta, [double]$kmPerLiter, $fuelRef = $null)
    $refDelta = if ($fuelRef -and $fuelRef.delta) { [double]$fuelRef.delta } else { 0 }
    @(foreach ($r in @($routes)) {
        $rate = [double]$r.rate
        $raw = if ($refDelta -ne 0 -and $null -ne $r.refChange) { $rate + [double]$r.refChange * $fuelDelta / $refDelta }
               else { $rate + ([double]$r.km / $kmPerLiter) * $fuelDelta }
        $newRate = [math]::Round($raw / 100, [MidpointRounding]::AwayFromZero) * 100
        $chg = $newRate - $rate
        [PSCustomObject]@{
            name      = $r.name
            km        = [double]$r.km
            rate      = $rate
            newRate   = $newRate
            change    = $chg
            changePct = if ($rate -gt 0) { [math]::Round($chg / $rate * 100, 2) } else { 0 }
        }
    })
}

function Get-SafeFreightOutlook {
    param($cfg, $daily, [DateTime]$today)

    if (-not $cfg -or -not $daily -or $daily.Count -eq 0) { return $null }
    try {
        $threshold = if ($cfg.threshold) { [double]$cfg.threshold } else { 50 }
        $kmPerLiter = if ($cfg.kmPerLiter) { [double]$cfg.kmPerLiter } else { 3.65 }

        $keys = @($daily.Keys | Sort-Object)
        $latestLabel = $keys[-1]
        $latest = [double]$daily[$latestLabel]

        # 산정 이력: config 의 history(확인된 산정 결과)에, 그 뒤로 끝난 분기를 쌓인 값으로 이어 붙인다.
        # 판정 기준은 "지금 운임에 반영된 산정 기간의 유가", 곧 마지막으로 인상·인하된 산정 기간의
        # 평균이다. 동결된 분기(26년 1~3월)는 기준을 바꾸지 않는다.
        $rows = @(foreach ($h in @($cfg.history)) {
            if ([string]$h.window -notmatch '^(\d{4})-Q([1-4])$') { continue }
            $hq = Set-NoticeWindow (Get-QuarterInfo (New-Object DateTime ([int]$matches[1]), (([int]$matches[2] - 1) * 3 + 1), 1)) $cfg
            [PSCustomObject]@{ q = $hq; avg = [double]$h.avg; verdict = [string]$h.verdict
                note = [string]$h.note; provisional = [bool]$h.provisional; override = [bool]$h.override; computed = $false }
        })
        if (@($rows | Where-Object { $_.verdict -ne "동결" }).Count -eq 0) { throw "history 에 인상·인하된 산정 기간이 없습니다" }

        # 자체 점검: 고시로 확인된 이력을 규칙(±기준, 동결이면 기준 유지)으로 다시 판정한다. 규칙과 다른 기록은 override 로
        # 적어 둔 것(26년 1~3월)만 통과시키고, 나머지는 config 를 잘못 적은 것으로 보고 경고한다.
        $checks = @()
        $ruleBase = $null
        foreach ($r in $rows) {
            if ($null -ne $ruleBase -and $r.verdict -ne "새 고시") {
                $rv = Get-FuelVerdict $r.avg $ruleBase $threshold
                $checks += [PSCustomObject]@{ window = $r.q.label; avg = $r.avg; base = $ruleBase; diff = $rv.diff
                    rule = $rv.verdict; actual = $r.verdict; match = ($rv.verdict -eq $r.verdict); override = $r.override }
                if ($rv.verdict -ne $r.verdict -and -not $r.override) {
                    Write-Warning "안전운임 이력 점검: $($r.q.label) 규칙 판정은 $($rv.verdict)인데 기록은 $($r.verdict)입니다. config history 를 확인하세요."
                }
            }
            if ($r.verdict -ne "동결") { $ruleBase = $r.avg }
        }

        $q = Set-NoticeWindow (Get-QuarterInfo $rows[-1].q.start.AddMonths(3)) $cfg
        while ($q.end -lt $today) {
            $w = Get-FuelWindowAverage -daily $daily -quarter $q -today $today -projBase $latest
            # 하루라도 크게 비면 평균이 틀어지므로, 80% 이상 모인 분기만 이어 계산한다.
            if ($null -eq $w.avg -or $w.actualDays -lt [math]::Ceiling($w.pastDays * 0.8)) { break }
            $baseNow = @($rows | Where-Object { $_.verdict -ne "동결" })[-1].avg
            $vd = Get-FuelVerdict $w.avg $baseNow $threshold
            $rows += [PSCustomObject]@{ q = $q; avg = $w.avg; verdict = $vd.verdict
                note = "대시보드 계산(오피넷 일별 평균의 월평균)"; provisional = $true; override = $false; computed = $true }
            $q = Set-NoticeWindow (Get-QuarterInfo $q.start.AddMonths(3)) $cfg
        }

        $changes = @($rows | Where-Object { $_.verdict -ne "동결" })
        $last = $changes[-1]
        $baseFuel = $last.avg
        # 적용 시작일이 아직 안 온 조정은 '적용 예정'으로 따로 둔다. 10/22 현재 7~9월 인하분이 11/1 부터
        # 적용될 예정이고, 지금 시행 중인 것은 4~6월 인상분이다. 다음 판정의 기준은 예정분(7~9월)이다.
        $inForceList = @($changes | Where-Object { $_.q.effective -le $today })
        $inForce = if ($inForceList.Count) { $inForceList[-1] } else { $null }
        $applied = if ($inForce) {
            [PSCustomObject]@{ fuel = $inForce.avg; window = $inForce.q.label; applyLabel = $inForce.q.applyLabel
                since = $inForce.q.effective.ToString("yyyy-MM-dd"); estimated = $inForce.provisional }
        } else { $null }
        $pending = if ($last.q.effective -gt $today) {
            [PSCustomObject]@{ fuel = $last.avg; verdict = $last.verdict; window = $last.q.label; applyLabel = $last.q.applyLabel
                effective = $last.q.effective.ToString("yyyy-MM-dd"); provisional = $last.provisional }
        } else { $null }
        $historyOut = @($rows | ForEach-Object {
            [PSCustomObject]@{ window = $_.q.label; applyLabel = $_.q.applyLabel; avg = $_.avg; verdict = $_.verdict
                note = $_.note; provisional = $_.provisional; override = $_.override; computed = $_.computed
                inNotice = $_.q.inNotice; effective = $_.q.effective.ToString("yyyy-MM-dd") }
        })

        # 진행 중인 분기 (기본 가정: 남은 날은 마지막 값 유지)
        $cur = Set-NoticeWindow (Get-QuarterInfo $today) $cfg
        $wBase = Get-FuelWindowAverage -daily $daily -quarter $cur -today $today -projBase $latest
        $base = Get-FuelVerdict $wBase.avg $baseFuel $threshold
        $turn = Get-FuelThresholdPrice $wBase $latest $baseFuel $threshold
        # 판정 추이(GDPNow 방식). 그날까지 쌓인 값만 넣은 표로 다시 계산해야 하므로 날마다 표를 늘려 간다.
        $evolution = @()
        $partial = @{}
        for ($d = $cur.start; $d -le $today; $d = $d.AddDays(1)) {
            $k = $d.ToString("yyyy-MM-dd")
            if (-not $daily.ContainsKey($k)) { continue }
            $partial[$k] = $daily[$k]
            $we = Get-FuelWindowAverage -daily $partial -quarter $cur -today $d -projBase ([double]$daily[$k])
            if ($null -ne $we.avg) {
                $evolution += [PSCustomObject]@{ date = $k; avg = $we.avg; diff = [math]::Round($we.avg - $baseFuel, 2) }
            }
        }
        $baseImpact = if ($base.verdict -ne "동결") { Get-RouteImpacts $cfg.routes $base.diff $kmPerLiter $cfg.fuelRef } else { @() }
        # 고시에 조항이 없는 기간(새 연간 고시로 정해질 기간)은 ±기준 없이 평균이 그대로 기준 유가가 될 수 있어,
        # 연료 몫만 본 운임 변동을 함께 낸다(인건비 등 다른 원가 재산정은 모름).
        $fuelOnly = if (-not $cur.inNotice -and $null -ne $base.diff) { Get-RouteImpacts $cfg.routes $base.diff $kmPerLiter $cfg.fuelRef } else { @() }

        # 시나리오: 유류세 인하가 예정일에 끝나면 다음 날부터 경유가 그만큼 오른다고 본다.
        # 이번 분기에 다 반영되지 않으면(12월 한 달만 오르는 식) 다음 분기 판정까지 이어 본다.
        $scenario = $null
        $tc = $cfg.fuelTaxCut
        if ($tc -and $tc.until -and $tc.dieselWon) {
            $until = [DateTime]::ParseExact([string]$tc.until, "yyyy-MM-dd", [Globalization.CultureInfo]::InvariantCulture)
            if ($until -ge $today) {
                # dieselWon 은 판매가격이 오르는 폭이다. 정부 발표 인하폭(경유 145원)은 이미 부가세를 포함한 금액이라 그대로 쓴다.
                # 부가세가 빠진 세액을 넣었을 때만 addVat 으로 1.1배 한다(2026-11-08 까지 145원에 또 1.1배를 해 159.5원으로 셌다).
                $taxWon = [double]$tc.dieselWon
                $won = if ($tc.addVat) { [math]::Round($taxWon * 1.1, 1) } else { $taxWon }
                $sCur = Get-FuelWindowAverage -daily $daily -quarter $cur -today $today -projBase $latest -stepAfter $until -stepWon $won
                $sv = Get-FuelVerdict $sCur.avg $baseFuel $threshold
                $nxt = Set-NoticeWindow (Get-QuarterInfo $cur.start.AddMonths(3)) $cfg
                $sNext = Get-FuelWindowAverage -daily $daily -quarter $nxt -today $today -projBase $latest -stepAfter $until -stepWon $won
                $nextBase = if ($sv.verdict -ne "동결") { $sCur.avg } else { $baseFuel }
                $svNext = Get-FuelVerdict $sNext.avg $nextBase $threshold
                # 처음 걸리는 조정의 운임 영향을 보여 준다.
                $trigger = $null
                if ($sv.verdict -ne "동결") {
                    $trigger = [PSCustomObject]@{ window = $cur.label; applyLabel = $cur.applyLabel; effective = $cur.effective.ToString("yyyy-MM-dd")
                        verdict = $sv.verdict; diff = $sv.diff; inNotice = $cur.inNotice; impact = (Get-RouteImpacts $cfg.routes $sv.diff $kmPerLiter $cfg.fuelRef) }
                } elseif ($svNext.verdict -ne "동결") {
                    $trigger = [PSCustomObject]@{ window = $nxt.label; applyLabel = $nxt.applyLabel; effective = $nxt.effective.ToString("yyyy-MM-dd")
                        verdict = $svNext.verdict; diff = $svNext.diff; inNotice = $nxt.inNotice; impact = (Get-RouteImpacts $cfg.routes $svNext.diff $kmPerLiter $cfg.fuelRef) }
                }
                $scenario = [PSCustomObject]@{
                    label     = "$($tc.label) $($until.ToString('M/d', [Globalization.CultureInfo]::InvariantCulture)) 종료 시"
                    until     = $until.ToString("yyyy-MM-dd")
                    dDay      = ($until - $today).Days
                    won       = $won
                    taxWon    = $taxWon
                    current   = [PSCustomObject]@{ window = $cur.label; applyLabel = $cur.applyLabel; avg = $sv.avg; diff = $sv.diff; verdict = $sv.verdict
                        effective = $cur.effective.ToString("yyyy-MM-dd"); months = $sCur.months; inNotice = $cur.inNotice }
                    next      = [PSCustomObject]@{ window = $nxt.label; applyLabel = $nxt.applyLabel; avg = $svNext.avg; diff = $svNext.diff; verdict = $svNext.verdict
                        effective = $nxt.effective.ToString("yyyy-MM-dd"); base = $nextBase; inNotice = $nxt.inNotice }
                    trigger   = $trigger
                }
            }
        }

        [PSCustomObject]@{
            id          = "safe-freight"
            displayName = "컨테이너 내륙운송료 (안전운임 유가연동)"
            threshold   = $threshold
            kmPerLiter  = $kmPerLiter
            rateBasis   = $cfg.rateBasis
            rateFrom    = $cfg.rateFrom
            notice      = $cfg.notice
            fuelRef     = $cfg.fuelRef
            checks      = @($checks)
            applied     = $applied
            pending     = $pending
            baseFuel    = $baseFuel
            baseWindow  = $last.q.label
            baseProvisional = $last.provisional
            history     = $historyOut
            latest      = [PSCustomObject]@{ label = $latestLabel; value = $latest }
            window      = [PSCustomObject]@{ key = $cur.key; label = $cur.label; applyLabel = $cur.applyLabel
                months = $wBase.months; actualDays = $wBase.actualDays; projectedDays = $wBase.projectedDays
                effective = $cur.effective.ToString("yyyy-MM-dd"); inNotice = $cur.inNotice
                noticeNote = if (-not $cur.inNotice) { [string]$cfg.noLinkageNote } else { "" } }
            evolution   = @($evolution)
            base        = [PSCustomObject]@{ avg = $base.avg; diff = $base.diff; verdict = $base.verdict
                assumption = "남은 기간은 마지막 값($(Format-Won $latest)원/L)이 유지된다고 가정"; impact = $baseImpact
                downAt = if ($turn) { $turn.downAt } else { $null }; upAt = if ($turn) { $turn.upAt } else { $null }
                fuelOnlyImpact = @($fuelOnly) }
            scenario    = $scenario
            routes      = @($cfg.routes | ForEach-Object { [PSCustomObject]@{ name = $_.name; km = [double]$_.km; rate = [double]$_.rate
                refChange = if ($null -ne $_.refChange) { [double]$_.refChange } else { $null } } })
            source      = "한국석유공사 오피넷(경유 전국평균), 국토교통부 안전운임 고시"
        }
    } catch {
        Write-Warning "안전운임 전망 계산 실패: $($_.Exception.Message)"
        $null
    }
}

function Format-Won {
    param($v)
    if ($null -eq $v) { return "" }
    $d = [double]$v
    if ($d -eq [math]::Round($d)) { return $d.ToString("N0") }
    # 1,994.68 처럼 확정 평균유가는 소수 둘째 자리까지 그대로 보여 준다(업무 표와 같은 표기).
    if ($d -eq [math]::Round($d, 1)) { return $d.ToString("N1") }
    $d.ToString("N2")
}

# 메일·보고서 글의 부호 붙은 변화율. 화면(pctSigned)과 같게 빼기는 −, 10% 이상은 정수, 그 아래는 소수 첫째 자리.
# 'ToString(N1)'로 찍던 곳은 음수가 하이픈(-3.2%)으로 나갔다(2026-11-28).
function Format-SignedPct {
    param($v)
    if ($null -eq $v) { return "–" }
    $d = [double]$v; $a = [math]::Abs($d)
    $s = if ($d -gt 0 -and $a -ge 0.05) { "+" } elseif ($d -lt 0 -and $a -ge 0.05) { "−" } else { "" }
    $n = if ($a -ge 9.95) { [math]::Round($a).ToString("#,0") } else { $a.ToString("0.0", [Globalization.CultureInfo]::InvariantCulture) }
    "$s$n%"
}

# --- News (materials) -------------------------------------------------------------------
# Google News indexes SEO spam farms that publish Korean gambling copy on foreign domains, and
# they match on almost any query - "엠카지노 도메인에 대한 궁금증을 해소하는 완벽한 가이드" from
# an Italian site surfaced on both fuel cards at once. This digest is mailed to a work address
# every morning, so a gambling link in it is not merely noise.
#
# Two checks, because either alone leaks. Keywords catch a new domain running the same copy;
# the source list catches a farm that drops the obvious words. Both are in config.json so a
# newly seen farm is one line, not a code change.
#
# Chosen to avoid false positives on this dashboard's actual subjects: "슬롯" is left out
# because 선복 슬롯 is ordinary shipping vocabulary and the 해상운임 card would lose real
# headlines to it; "슬롯머신" carries the meaning without the collision.
#
# The entries are regular expressions since 2026-10-29. Plain substrings were blocking real news
# that day: "포커" matched the outlet 포커스온경제 on a 국제유가 headline, and "베팅" matched KB
# Think's 환율 전망 ("거세질 역외 베팅"). 베팅/배팅 are gone; words that sit inside ordinary words
# carry a lookaround instead (포커(?!스), (?<!포)토토, (?<!분)야동, 머니상(?!승)). The same day a
# Calgary Roughnecks casino page with no keyword in its title was live on the page - that is
# what the source list is for. Each blocked title is logged so a wrong block shows up in the run.
# Test-SpamHeadline 은 work-dashboard·stockdashboard 가 함께 쓰는 news-filter.ps1 에 있다(위 목록을 그대로 쓴다).
. (Join-Path $PSScriptRoot "news-filter.ps1")
# 두 저장소가 함께 쓰는 함수(선조회, 제목 단어 찾기, 메일 구역 제목, 조사 '로/으로')는 dashboard-common.ps1 에 있다(2026-12-04).
. (Join-Path $PSScriptRoot "dashboard-common.ps1")

# Scores a headline for "is this worth stopping on today".
#
# The scoring exists because the company's own name is a weak signal on its own: 유니드 appears
# in auto-generated stock write-ups and in 조직문화 press releases as readily as in the piece
# reporting 가동률 90%대 and 영업익 -44.6%. Name alone would rank those equally, so the noise
# term is what does the real work - a headline can carry the company and still finish below
# threshold.
#
# Impact keywords are events, not topics, deliberately. Every item on the 해상운임 card is about
# freight, so "운임" separates nothing there; 급등·봉쇄·차질 do.
#
# Returns the score and the labels behind it, because the badge shown to the reader says what
# they would get by clicking - "유니드 직접 · 실적" - rather than asserting "중요", which is a
# claim with nothing in it.
function Get-NewsImportance {
    param([string]$title, [string]$source)

    $cfg = $config.newsScoring
    if (-not $cfg) { return $null }

    $score = 0
    $labels = New-Object System.Collections.Generic.List[string]

    $hit = $false
    foreach ($w in @($cfg.companyWords)) { if ($title -like "*$w*") { $hit = $true; break } }
    if ($hit) { $score += $cfg.companyScore; $labels.Add($cfg.companyLabel) }
    else {
        foreach ($w in @($cfg.peerWords)) {
            if ($title -like "*$w*") { $score += $cfg.peerScore; $labels.Add($cfg.peerLabel); break }
        }
    }

    foreach ($grp in @($cfg.impactGroups)) {
        foreach ($w in @($grp.words)) {
            if ($title -like "*$w*") { $score += $grp.score; $labels.Add($grp.label); break }
        }
    }

    # A figure in the headline usually means it reports something rather than describes it.
    if ($title -match '\d') { $score += $cfg.numberScore }

    foreach ($w in @($cfg.noiseWords)) {
        if ("$title $source" -like "*$w*") { $score += $cfg.noiseScore; break }
    }

    [PSCustomObject]@{
        score  = $score
        flag   = ($score -ge $cfg.threshold)
        reason = (($labels | Select-Object -Unique) -join "·")
    }
}

# --- 동시 선조회 ------------------------------------------------------------------------
# 뉴스 23건을 하나씩 받고 사이마다 쉬던 것이 실행 시간의 4분의 1 이었다. 주소는 설정에서 미리
# 다 알 수 있으므로 몇 건씩 동시에 받아 두고, 아래 함수들은 받아 둔 것이 있으면 그것을 쓴다.
# 동시 조회에서 실패한 주소(429/503 포함)는 받아 두지 않으므로 원래의 순차 경로가 재시도와
# 함께 그대로 처리한다 - 이 층이 망가져도 느려질 뿐 결과가 비지는 않는다.
# 동시 3건으로 묶는 이유: 러너 IP 는 Google 이 집 회선보다 빡빡하게 조이고, 한꺼번에 다 보내면
# 오늘 아낀 시간을 503 재시도로 도로 잃는다.
Add-Type -AssemblyName System.Net.Http
$script:prefetched = @{}
# 구글 뉴스 차단기. 구글이 러너 IP 를 막은 날은 쿼리마다 세 번씩 기다리느라 실행이 16분까지 늘고
# (10-18), 결국 뉴스 0건 점검에 걸려 가격·날씨·태풍까지 그날 배포가 멈췄다(10-18, 10-25).
$script:newsThrottleFails = 0     # 503/429 로 끝내 실패한 쿼리 수
$script:newsConsecThrottle = 0    # 연달아 막힌 쿼리 수
$script:newsBreaker = $false      # true 면 남은 쿼리는 네트워크를 타지 않는다



function Get-NewsUri {
    param($query, $withinDays = 21)
    $scoped = if ($withinDays -gt 0) { "$query when:${withinDays}d" } else { $query }
    "https://news.google.com/rss/search?q=" + [uri]::EscapeDataString($scoped) + "&hl=ko&gl=KR&ceid=KR:ko"
}

function Get-NewsHeadlines {
    # Google News RSS ranks by relevance, not date, and honours no recency unless the query
    # says so. Taking the first N items therefore returned whatever matched best across all
    # time: the 수급 뉴스 cards were showing headlines 322 and even 1,569 days old, with the
    # freshest item on the page a month behind. Asking for a window and then sorting and
    # filtering by date is what makes "오늘의 뉴스" actually mean today's.
    param($query, $max = 4, $withinDays = 21)

    $uri = Get-NewsUri -query $query -withinDays $withinDays
    # 호출한 쪽이 요청 사이 쉬는 시간을 건너뛸 수 있게, 네트워크를 탔는지 남겨 둔다.
    $content = Get-Prefetched $uri
    $script:newsFromPrefetch = [bool]$content
    # 연달아 세 쿼리가 막혔으면 남은 검색은 기다리지 않고 건너뛴다(호출한 쪽의 쉬는 시간도 건너뛰게 한다).
    if (-not $content -and $script:newsBreaker) { $script:newsFromPrefetch = $true; return @() }
    # 러너 IP 에서 Google 이 503 을 뿌리는 구간이 있다. 2026-09-10 에만 두 번, 모든 쿼리가 통째로
    # 503 이었고 그때마다 "수급 뉴스 0건"으로 생성물 점검이 배포와 메일을 막았다. 점검은 제 일을
    # 한 것이지만, 한 번 튕겼다고 그날 요약을 통째로 포기할 이유는 없다 — 재시도가 없어서 503
    # 한 번에 그 쿼리가 통째로 사라지고 있었다.
    #
    # 번역 엔드포인트의 429 와 같은 계열이다. 러너는 수많은 워크플로가 공유하는 클라우드 IP 를
    # 쓰고, Google 은 그 IP 를 집 회선보다 훨씬 빡빡하게 조인다.
    for ($try = 1; $try -le 3 -and -not $content; $try++) {
        try {
            $content = (Invoke-WebRequest -Uri $uri -Headers $headers -UseBasicParsing -TimeoutSec 25).Content
        } catch {
            $status = if ($_.Exception.Response) { [int]$_.Exception.Response.StatusCode } else { 0 }
            # 스로틀이 아닌 오류는 다시 물어도 나아지지 않는다.
            if (($status -ne 503 -and $status -ne 429) -or $try -eq 3) {
                if ($status -eq 503 -or $status -eq 429) {
                    $script:newsThrottleFails++
                    $script:newsConsecThrottle++
                    if ($script:newsConsecThrottle -ge 3 -and -not $script:newsBreaker) {
                        $script:newsBreaker = $true
                        Write-Warning "구글 뉴스가 연달아 응답하지 않아(HTTP $status) 남은 뉴스 검색을 건너뜁니다."
                    }
                }
                Write-Warning "News fetch failed for '$query' (HTTP $status): $($_.Exception.Message)"
                return @()
            }
            Start-Sleep -Seconds ($try * 4)
        }
    }
    if ($content) { $script:newsConsecThrottle = 0 }

    try {
        [xml]$rss = $content
        $cutoff = (Get-Date).ToUniversalTime().AddDays(-$withinDays)

        $parsed = @(foreach ($it in $rss.rss.channel.item) {
            $title = $it.title
            $source = $null
            if ($title -match '^(.*) - ([^-]{1,40})$') {
                $title = $matches[1].Trim(); $source = $matches[2].Trim()
            }
            # 제목 맨 앞의 '- '(언론사 RSS 가 붙인 글머리)는 뗀다(2026-12-14 표현 점검: '· - 선박 해체 시장에…'로 보였음).
            $title = ([string]$title) -replace '^[-–·\s]+', ''
            # RSS pubDate is RFC-822 with English month/day names ("Tue, 26 Aug 2026 ..."), which
            # a non-English culture can't parse - and an unguarded throw here loses every headline
            # from the whole feed, not just the one bad item. Parse invariantly, skip on failure.
            $when = $null
            try {
                $when = [System.DateTimeOffset]::Parse(
                    $it.pubDate, [System.Globalization.CultureInfo]::InvariantCulture
                )
            } catch {
                Write-Warning "  (pubDate 파싱 실패, 날짜 생략: '$($it.pubDate)')"
            }
            # An item whose date won't parse can't be shown to be recent, and the whole point
            # here is recency - drop it rather than let an undateable headline pose as today's.
            if ($null -eq $when -or $when.UtcDateTime -lt $cutoff) { continue }

            if (Test-SpamHeadline -title $title -source $source) { continue }

            $rank = Get-NewsImportance -title $title -source $source
            [PSCustomObject]@{
                title  = $title
                source = $source
                date   = $when.ToString("yyyy-MM-dd")
                sortAt = $when.UtcDateTime
                link   = $it.link
                score  = if ($rank) { $rank.score } else { 0 }
                flag   = if ($rank) { $rank.flag } else { $false }
                reason = if ($rank) { $rank.reason } else { "" }
            }
        })

        # Still newest-first inside the card - recency is what this feed is for. Selection of
        # the few items shown is by date; the flagged ones get pulled up afterwards so a
        # 9-point headline from three days ago does not sit under today's filler.
        $fresh = @($parsed | Sort-Object sortAt -Descending | Select-Object -First $max |
                   Sort-Object @{Expression={[int]$_.flag}; Descending=$true},
                               @{Expression="sortAt"; Descending=$true})
        if ($fresh.Count -eq 0) {
            # ${} braces required: PowerShell would otherwise read the trailing Korean
            # character as part of the variable name and print an empty number.
            Write-Host "    (최근 ${withinDays}일 내 '$query' 기사 없음)"
        }
        # sortAt is dropped (a DateTime the page has no use for); score/flag/reason are what
        # the badge and the mail's "눈여겨볼 기사" block read.
        @($fresh | Select-Object title, source, date, link, score, flag, reason)
    } catch {
        Write-Warning "News fetch failed for '$query': $($_.Exception.Message)"
        @()
    }
}

function Get-MaterialSnapshot {
    param($mat)

    $news = @()
    foreach ($q in $mat.NewsQueries) {
        $news += Get-NewsHeadlines -query $q -max 3
        if (-not $script:newsFromPrefetch) { Start-Sleep -Milliseconds 300 }
    }
    # 검색어만으로는 '반도체 성장 전망', '상수도 급수공사 중지' 같은 엉뚱한 기사가 섞였다(2026-11-27, 공통 규칙 5).
    # config.materials 의 TitleWords 중 하나가 제목에 있어야 남기고, ExcludeWords 가 있으면 뺀다.
    if ($mat.TitleWords) {
        $twRx = (@($mat.TitleWords) | ForEach-Object { [regex]::Escape([string]$_) }) -join '|'
        $news = @($news | Where-Object { [string]$_.title -match $twRx })
    }
    if ($mat.ExcludeWords) {
        $xwRx = (@($mat.ExcludeWords) | ForEach-Object { [regex]::Escape([string]$_) }) -join '|'
        $news = @($news | Where-Object { [string]$_.title -notmatch $xwRx })
    }
    # de-dup by link
    $seen = New-Object System.Collections.Generic.HashSet[string]
    $deduped = @(foreach ($n in $news) {
        if ($seen.Add($n.link)) { $n }
    })
    # 같은 사건을 여러 매체가 쓴 기사는 하나만 남긴다(2026-11-11 '온코런 2년 연속 후원' 기사 세 건이 유니드 칸 맨 위를 차지).
    # 제목에서 두 글자씩 끊은 묶음이 짧은 쪽의 40% 넘게 겹치면 같은 기사로 본다.
    $keptGrams = New-Object System.Collections.ArrayList
    $deduped = @(foreach ($n in $deduped) {
        $tt = ([string]$n.title -replace '[^가-힣A-Za-z0-9]', '')
        $gs = New-Object System.Collections.Generic.HashSet[string]
        for ($i = 0; $i -lt $tt.Length - 1; $i++) { [void]$gs.Add($tt.Substring($i, 2)) }
        $isDup = $false
        foreach ($k in $keptGrams) {
            $inter = 0
            foreach ($x in $gs) { if ($k.Contains($x)) { $inter++ } }
            $den = [math]::Min($gs.Count, $k.Count)
            if ($den -gt 0 -and $inter / $den -ge 0.4) { $isDup = $true; break }
        }
        if (-not $isDup) { [void]$keptGrams.Add($gs); $n }
    })

    # Order across the merged queries, not within each one. Keeping first-seen order meant a
    # flagged headline from the third query sat behind everything the first query returned -
    # invisible on the page's 8-item list, but the mail only prints the top 3 and was dropping
    # it entirely. Sort once here so both surfaces slice the same ranking.
    $ordered = @($deduped | Sort-Object @{Expression={[int]$_.flag}; Descending=$true},
                                        @{Expression="date"; Descending=$true})

    [PSCustomObject]@{
        id          = $mat.Id
        displayName = $mat.DisplayName
        news        = @($ordered | Select-Object -First 8)
    }
}

# Korea has no DST, so UTC+9 is always correct - avoids TimeZoneInfo id mismatches between
# Windows PowerShell 5.1 locally and pwsh on the Linux Actions runner.
$nowKst = (Get-Date).ToUniversalTime().AddHours(9)

Write-Host "Fetching weather..."
$weatherFailed = New-Object System.Collections.Generic.List[string]
$weather = @(foreach ($loc in $config.weatherLocations) {
    Write-Host "  - $($loc.DisplayName)"
    $snap = Get-WeatherSnapshot $loc
    if ($snap) { $snap } else { $weatherFailed.Add([string]$loc.DisplayName) }
    Start-Sleep -Milliseconds 300
})
$weather = @($weather | Where-Object { $_ })

Write-Host "Fetching holiday info..."
$holiday = Get-HolidayBlock -todayKst $nowKst

Write-Host "Fetching Vietnam/China holidays..."
$foreignHolidays = @(Get-ForeignHolidays -calendars $config.foreignHolidayCalendars -todayKst $nowKst)
Write-Host "  $($foreignHolidays.Count)건"

Write-Host "Fetching Vietnam typhoon watch..."
$typhoon = Get-TyphoonWatch -hubs $config.typhoonWatchHubs -transshipHubs $config.typhoonTransshipHubs -arrivalHubs $config.typhoonArrivalHubs
# GDACS 는 가끔 응답하지 않는다(2026-12-02~04 실행 16번 중 1번). 받으면 typhoon-last.json 에 날짜와 함께 남기고(봇이 커밋, 하루 한 번 바뀜),
# 받지 못한 실행은 3일 안의 그 정보를 받은 날과 함께 쓴다. 3일이 넘으면 예전처럼 '받지 못했습니다'로 적는다(2026-12-04).
$typhoonLastPath = Join-Path $root "typhoon-last.json"
if ($typhoon) {
    $tlJson = ConvertTo-Json -InputObject ([ordered]@{ fetched = $nowKst.ToString("yyyy-MM-dd"); data = $typhoon }) -Depth 8 -Compress
    $tlOld = if (Test-Path $typhoonLastPath) { [System.IO.File]::ReadAllText($typhoonLastPath) } else { "" }
    if ($tlJson -ne $tlOld) { [System.IO.File]::WriteAllText($typhoonLastPath, $tlJson, (New-Object System.Text.UTF8Encoding $false)) }
} elseif (Test-Path $typhoonLastPath) {
    try {
        $tl = Get-Content -Path $typhoonLastPath -Raw -Encoding UTF8 | ConvertFrom-Json
        $tlDate = [datetime]::ParseExact([string]$tl.fetched, "yyyy-MM-dd", [Globalization.CultureInfo]::InvariantCulture)
        if (($nowKst.Date - $tlDate).TotalDays -le 3 -and $tl.data) {
            $typhoon = $tl.data
            $typhoon | Add-Member -NotePropertyName stale -NotePropertyValue "$($tlDate.Month)/$($tlDate.Day)($("일월화수목금토"[[int]$tlDate.DayOfWeek]))" -Force
            $typhoon.active = @($typhoon.active); $typhoon.past = @($typhoon.past)
            Write-Host "  GDACS 가 응답하지 않아 $($typhoon.stale)에 받은 태풍 정보를 씁니다."
        }
    } catch { Write-Warning "typhoon-last.json 을 읽지 못했습니다: $($_.Exception.Message)" }
}

Write-Host "Fetching KCl price history..."
$kcl = Get-KclPriceHistory
if ($kcl) {
    $kcl = [PSCustomObject]@{
        id          = "kcl"
        displayName = "KCl (염화칼륨)"
        unit        = "/mt"
        currency    = "$"
        # KCl is the feedstock for both KOH (KCl brine electrolysis) and K2CO3 (KOH + CO2),
        # neither of which has a free price series - so this doubles as their cost indicator.
        note        = "월간 국제가격, 브라질 도착 기준(KOH, K2CO3 원료)"
        source      = $kcl.source
        points      = $kcl.points
    }
}

Write-Host "Fetching commodity series (FX, oil)..."
$yahooSeries = @(foreach ($cfg in $config.yahooSeries) {
    Write-Host "  - $($cfg.DisplayName)"
    Get-YahooSeries $cfg
    Start-Sleep -Milliseconds 400
})
$yahooSeries = @($yahooSeries | Where-Object { $_ })

Write-Host "Fetching DCE resin futures (PP/PE)..."
$resinSeries = @(foreach ($cfg in $config.dceSeries) {
    Write-Host "  - $($cfg.DisplayName)"
    Get-DceResinSeries $cfg
    Start-Sleep -Milliseconds 400
})
$resinSeries = @($resinSeries | Where-Object { $_ })

# Empty by default - the plumbing is here so a future material is a config entry, not a code
# change. Skips silently without a key, exactly like the Opinet card.
$ecosSeries = @()
if ($config.ecosSeries -and @($config.ecosSeries).Count -gt 0) {
    Write-Host "Fetching 한국은행 물가지수..."
    $ecosSeries = @(foreach ($cfg in $config.ecosSeries) {
        Write-Host "  - $($cfg.DisplayName)"
        Get-EcosSeries $cfg
        Start-Sleep -Milliseconds 300
    })
    $ecosSeries = @($ecosSeries | Where-Object { $_ })
}

$customsSeries = @()
if ($config.customsSeries -and @($config.customsSeries).Count -gt 0) {
    if ($env:DATA_GO_KR_KEY) {
        Write-Host "Fetching 관세청 수출입 통계..."
        $customsSeries = @(foreach ($cfg in $config.customsSeries) {
            Write-Host "  - $($cfg.DisplayName)"
            Get-CustomsImportSeries $cfg
            Start-Sleep -Milliseconds 400
        })
        $customsSeries = @($customsSeries | Where-Object { $_ })
    } else {
        Write-Warning "DATA_GO_KR_KEY 미설정 - 관세청 수입 단가 카드를 건너뜁니다."
    }
}

Write-Host "Fetching SCFI..."
$scfi = Get-SseIndex -indexName "scfi" -itemType "SCFI_T" -id "scfi" `
    -displayName "컨테이너 운임지수 (SCFI)" -note "상하이발 세계 13개 항로 수출 컨테이너 현물 운임"

# Lane-level rates, which the SCFI composite above averages away - it is weighted toward Europe
# and the Americas, so a move on the lanes this cargo actually uses barely registers in it.
Write-Host "Fetching CCFI 항로별 운임..."
$sseLanes = @(foreach ($lane in $config.sseLanes) {
    Write-Host "  - $($lane.Label)"
    Get-SseIndex -indexName $lane.IndexName -itemType $lane.ItemType -id $lane.Id `
        -displayName $lane.Label -note $null
    Start-Sleep -Milliseconds 300
})
$sseLanes = @($sseLanes | Where-Object { $_ })

# 원/위안 환율. 야후의 CNYKRW=X 는 과거 자료가 없어 원/달러 ÷ 위안/달러로 계산한다(최신값만 쓴다).
$krwPerCny = $null
try {
    $cnyResp = Invoke-RestMethod -Uri "https://query1.finance.yahoo.com/v8/finance/chart/CNY%3DX?interval=1d&range=5d" -Headers $headers
    $cnyVals = @($cnyResp.chart.result[0].indicators.quote[0].close | Where-Object { $null -ne $_ })
    $usdkrwCard = @($yahooSeries | Where-Object { $_.id -eq "usdkrw" })[0]
    if ($cnyVals.Count -and $usdkrwCard -and @($usdkrwCard.points).Count) {
        $krwPerCny = [math]::Round([double]@($usdkrwCard.points)[-1].value / [double]$cnyVals[-1], 2)
    }
} catch { Write-Warning "위안화 환율 조회 실패: $($_.Exception.Message)" }
if ($krwPerCny) {
    foreach ($rc in @($resinSeries)) {
        if ([string]$rc.currency -ne "¥" -or @($rc.points).Count -eq 0) { continue }
        $rc | Add-Member -NotePropertyName krwPerUnit -NotePropertyValue ([math]::Round([double]@($rc.points)[-1].value * $krwPerCny / 100) * 100) -Force
        $rc | Add-Member -NotePropertyName krwRate -NotePropertyValue $krwPerCny -Force
    }
}

# 환율 계산칸(페이지). 금액을 넣으면 오늘, 1주 전, 1개월 전, 3개월 전, 1년 전 환율로 바꾼 원화 금액을 나란히 보여 준다.
# 카드의 원/달러는 주간 자료라 일별 1년치를 따로 받는다. 원/위안은 같은 날의 원/달러 ÷ 위안/달러다(그날 위안 값이
# 없으면 그 전 마지막 값). 금액은 페이지 안에서만 계산하고 어디에도 보내거나 저장하지 않는다.
function Get-YahooDaily {
    param($sym)
    $r = (Invoke-RestMethod -Uri "https://query1.finance.yahoo.com/v8/finance/chart/$([uri]::EscapeDataString($sym))?interval=1d&range=1y" -Headers $headers).chart.result[0]
    $off = [TimeSpan]::FromSeconds([int]$r.meta.gmtoffset)
    $cl = $r.indicators.quote[0].close
    $ts = $r.timestamp
    $m = [ordered]@{}
    for ($i = 0; $i -lt $cl.Count; $i++) {
        if ($null -ne $cl[$i]) { $m[[DateTimeOffset]::FromUnixTimeSeconds($ts[$i]).ToOffset($off).ToString("yyyy-MM-dd")] = [double]$cl[$i] }
    }
    $m
}
$fxCalc = $null
try {
    $usdD = Get-YahooDaily "KRW=X"
    $cnyD = $null
    try { $cnyD = Get-YahooDaily "CNY=X" } catch { Write-Warning "환율 계산칸: 위안 환율을 받지 못해 달러만 보여 줍니다: $($_.Exception.Message)" }
    $uDates = @($usdD.Keys)
    $cDates = if ($cnyD) { @($cnyD.Keys) } else { @() }
    if ($uDates.Count -ge 30) {
        $lastD = [datetime]::ParseExact([string]$uDates[-1], "yyyy-MM-dd", [Globalization.CultureInfo]::InvariantCulture)
        $pick = {
            param($dates, [string]$cut)
            $k = $dates.Count - 1
            while ($k -gt 0 -and [string]$dates[$k] -gt $cut) { $k-- }
            $k
        }
        $usdRefs = @(); $cnyRefs = @()
        foreach ($rf in @(@{ l = "최근"; d = 0 }, @{ l = "1주 전"; d = 7 }, @{ l = "1개월 전"; d = 30 }, @{ l = "3개월 전"; d = 91 }, @{ l = "1년 전"; d = 365 })) {
            $cut = $lastD.AddDays(-[int]$rf.d).ToString("yyyy-MM-dd")
            $ku = & $pick $uDates $cut
            if ([string]$uDates[$ku] -gt $cut) { continue }   # 그만큼 오래된 자료가 없으면 뺀다
            $du = [string]$uDates[$ku]
            $vu = [double]$usdD[$du]
            $usdRefs += [PSCustomObject]@{ label = $rf.l; date = $du; rate = [math]::Round($vu, 2) }
            if ($cDates.Count) {
                $kc = & $pick $cDates $du
                $dc = [string]$cDates[$kc]
                if ($dc -le $du -and [double]$cnyD[$dc] -gt 0) {
                    $cnyRefs += [PSCustomObject]@{ label = $rf.l; date = $du; rate = [math]::Round($vu / [double]$cnyD[$dc], 2) }
                }
            }
        }
        $fxCalc = [PSCustomObject]@{
            currencies = @(
                [PSCustomObject]@{ code = "USD"; name = "달러"; refs = @($usdRefs) }
                if ($cnyRefs.Count) { [PSCustomObject]@{ code = "CNY"; name = "위안"; refs = @($cnyRefs) } }
            )
            source = "Yahoo Finance 일별 종가(원/위안은 원/달러 ÷ 위안/달러)"
        }
        # '최근' 줄은 원/달러 카드와 같은 날이면 카드 값을 쓴다(일별 종가 1,321.88원과 카드 1,322.08원이 함께 보였음, 2026-12-04).
        $ucard = @($yahooSeries | Where-Object { $_.id -eq "usdkrw" })[0]
        if ($ucard -and @($ucard.points).Count -and $usdRefs.Count) {
            $lp = @($ucard.points)[-1]
            if ([string]$lp.label -eq [string]$usdRefs[0].date) { $usdRefs[0].rate = [math]::Round([double]$lp.value, 2) }
        }
        Write-Host "  환율 계산칸: 달러 $($usdRefs.Count)개, 위안 $($cnyRefs.Count)개 기준일"
    }
} catch { Write-Warning "환율 계산칸 자료를 받지 못했습니다: $($_.Exception.Message)" }

$kcciSeries = @()
if ($config.kcciSeries -and @($config.kcciSeries).Count -gt 0) {
    Write-Host "Fetching KCCI (부산 출발 컨테이너 운임)..."
    $kcciSeries = @(Get-KcciSeries $config.kcciSeries $nowKst.Date | Where-Object { $_ })
}

Write-Host "Fetching domestic fuel prices..."
$fuel = @(Get-DomesticFuelPrices | Where-Object { $_ })

# Both of these upstreams serve only a short window, so merge into (and read back from) the
# accumulated store - that is what turns 7 days of pump prices and 2 weeks of SCFI into a
# series worth charting over months.
$historyStore = Read-HistoryStore
# 예전 SMP 카드가 남긴 기록. 카드를 산업용 전기요금으로 바꾼 뒤로 아무도 읽지 않는다.
[void]$historyStore.Remove("smp")
foreach ($f in $fuel) {
    # @() at the call site, not just inside the function: a function returning a one-element
    # collection has it unrolled to a bare object on capture, and ConvertTo-Json then writes
    # an object where the page expects an array - points.length goes undefined and the chart
    # renders nothing. Only bites a series on its very first day, which is exactly when
    # nobody is looking closely.
    $merged = @(Merge-HistorySeries -store $historyStore -key "fuel-$($f.id)" -points $f.points)
    $f.points = $merged
    $f.note = "전국 주유소 평균(누적 $($merged.Count)일)"
}
if ($scfi) {
    $scfiPoints = @(
        [PSCustomObject]@{ label = $scfi.lastDate;    value = $scfi.previous }
        [PSCustomObject]@{ label = $scfi.currentDate; value = $scfi.current }
    ) | Where-Object { $_.label }
    $scfiHistory = @(Merge-HistorySeries -store $historyStore -key "scfi" -points $scfiPoints)
    $scfi | Add-Member -NotePropertyName points -NotePropertyValue $scfiHistory -Force
}
# The lanes have exactly SCFI's problem - this week and last, nothing older - and they are the
# numbers this cargo actually pays, where the composite averages Europe and the Americas in.
# Only SCFI was being kept, so the lane card could never show more than one week's move.
foreach ($l in $sseLanes) {
    $lanePoints = @(
        [PSCustomObject]@{ label = $l.lastDate;    value = $l.previous }
        [PSCustomObject]@{ label = $l.currentDate; value = $l.current }
    ) | Where-Object { $_.label }
    $laneHistory = @(Merge-HistorySeries -store $historyStore -key $l.id -points $lanePoints)
    $l | Add-Member -NotePropertyName points -NotePropertyValue $laneHistory -Force
}

# 한국은행 물가지수(월 1회 발표)는 받은 계열을 통째로 'ecos-<id>' 에 남겨 두고, 조회가 실패한 날은 그 기록으로 카드를 만든다.
# 2026-10-31(토)·11-08(일) 오전 회차에서 ECOS 가 다섯 계열 모두 30초 시간 초과로 끝나 '수집 실패 카드 3개 초과' 점검이
# 그 회차 배포를 막았다. 한 달에 한 번 바뀌는 값이라 어제 받은 계열을 그대로 써도 화면이 틀리지 않는다.
# Merge-HistorySeries 의 2년 자르기를 거치지 않도록 직접 넣는다(평년 비교에 5년치가 필요하다).
foreach ($e in @($ecosSeries)) {
    $kept = @{}
    foreach ($p in @($e.points)) { $kept[[string]$p.label] = $p.value }
    $historyStore["ecos-$($e.id)"] = $kept
}
$ecosArrived = @($ecosSeries | ForEach-Object { [string]$_.id })
foreach ($cfg in @($config.ecosSeries)) {
    if (-not $cfg -or $ecosArrived -contains [string]$cfg.Id) { continue }
    $cached = $historyStore["ecos-$($cfg.Id)"]
    if (-not $cached -or $cached.Keys.Count -lt 2) { continue }
    $pts = @($cached.Keys | Sort-Object | ForEach-Object { [PSCustomObject]@{ label = $_; value = $cached[$_] } })
    Write-Warning "ECOS $($cfg.Id): 오늘 조회 실패 - 저장해 둔 계열($($pts.Count)개월, 마지막 $($pts[-1].label))로 표시"
    $ecosSeries += [PSCustomObject]@{
        id          = $cfg.Id
        displayName = $cfg.DisplayName
        unit        = $cfg.Unit
        note        = $cfg.Note
        source      = "한국은행 ECOS (오늘 응답이 없어 저장해 둔 값)"
        currency    = ""
        points      = $pts
        newsQuery   = $cfg.NewsQuery
        cached      = $true
    }
}

# 관세청 수입 단가(월 1회)도 같은 방식으로 'customs-<id>' 에 남겨 두고, 조회가 실패한 날은 그 기록으로 카드를 만든다(2026-11-24).
# KCl 수입 단가가 더해져 관세청 카드가 3장이 되었다. 관세청이 한 번 응답하지 않는 날 3장이 한꺼번에 빠지면 다른 카드 하나만
# 더 실패해도 '수집 실패 카드 3개 초과' 점검이 그 회차 배포를 막는다. 키가 없는 로컬 실행도 저장된 값으로 같은 화면을 본다.
foreach ($u in @($customsSeries)) {
    $kept = @{}
    foreach ($p in @($u.points)) { $kept[[string]$p.label] = $p.value }
    $historyStore["customs-$($u.id)"] = $kept
}
$customsArrived = @($customsSeries | ForEach-Object { [string]$_.id })
foreach ($cfg in @($config.customsSeries)) {
    if (-not $cfg -or $customsArrived -contains [string]$cfg.Id) { continue }
    $cached = $historyStore["customs-$($cfg.Id)"]
    if (-not $cached -or $cached.Keys.Count -lt 2) { continue }
    $pts = @($cached.Keys | Sort-Object | ForEach-Object { [PSCustomObject]@{ label = $_; value = $cached[$_] } })
    Write-Warning "관세청 $($cfg.Id): 오늘 조회 실패 - 저장해 둔 계열($($pts.Count)개월, 마지막 $($pts[-1].label))로 표시"
    $customsSeries += [PSCustomObject]@{
        id          = $cfg.Id
        displayName = $cfg.DisplayName
        unit        = $(if ($cfg.Unit) { $cfg.Unit } else { "USD/톤" })
        note        = $cfg.Note
        source      = "관세청 수출입무역통계 (오늘 응답이 없어 저장해 둔 값)"
        currency    = $(if ([string]$cfg.Measure -eq "weight") { "" } else { "$" })
        points      = $pts
        newsQuery   = $cfg.NewsQuery
        cached      = $true
    }
}

Write-HistoryStore -store $historyStore

# 안전운임 유가연동 전망. 오피넷 키가 없는 로컬 실행에서도 저장소에 쌓인 경유 기록으로 계산된다.
$safeFreight = $null
if ($config.safeFreight) {
    Write-Host "Computing 안전운임 유가연동 전망..."
    $safeFreight = Get-SafeFreightOutlook -cfg $config.safeFreight -daily $historyStore["fuel-D047"] -today $nowKst.Date
    if ($safeFreight) {
        $sc = if ($safeFreight.scenario -and $safeFreight.scenario.trigger) { " / 시나리오: $($safeFreight.scenario.trigger.window) $($safeFreight.scenario.trigger.verdict)" } else { "" }
        $ref = if ($safeFreight.window.inNotice) { "" } else { " (고시에 조항 없음, 참고)" }
        Write-Host "  $($safeFreight.window.label) 평균 $($safeFreight.base.avg)원, 기준 $($safeFreight.baseFuel)원 대비 $($safeFreight.base.diff)원 → $($safeFreight.base.verdict)$ref$sc"
        if ($null -ne $safeFreight.base.downAt) { Write-Host "  남은 $($safeFreight.window.projectedDays)일 평균이 $($safeFreight.base.downAt)원 이하면 인하, $($safeFreight.base.upAt)원 이상이면 인상" }
        foreach ($ck in @($safeFreight.checks)) {
            $tag = if ($ck.match) { "규칙대로" } elseif ($ck.override) { "위원회 판단(기록됨)" } else { "불일치!" }
            Write-Host "  이력 점검 $($ck.window): $($ck.avg) vs $($ck.base) = $($ck.diff) → 규칙 $($ck.rule) / 고시 $($ck.actual) ($tag)"
        }
        # 고시에 조항이 없는 기간의 판정·시나리오에는 '(참고)'를 붙인다. 메일·요약·타일 문장이 같은 표시를 쓰도록 여기서 한 번 정한다.
        $safeFreight | Add-Member -NotePropertyName refTag -NotePropertyValue $(if ($safeFreight.window.inNotice) { "" } else { "(참고)" }) -Force
        if ($safeFreight.scenario -and $safeFreight.scenario.trigger) {
            $safeFreight.scenario.trigger | Add-Member -NotePropertyName refTag -NotePropertyValue $(if ($safeFreight.scenario.trigger.inNotice) { "" } else { "(참고)" }) -Force
        }
    }
}

# Published annually and already carrying its own decades of history, so unlike pump prices or
# SCFI this one needs no accumulation - it comes back whole on every fetch.
Write-Host "Fetching 산업용 전기요금..."
$power = Get-IndustrialPowerPrice
if ($power) {
    $latest = $power.points[-1]
    Write-Host "  $($latest.label)년 $($latest.value)원/kWh (최근 $($power.points.Count)개년)"
}

# One flat list so the dashboard/email render every price card the same way regardless of
# which upstream it came from. Order here is the display order.
$priceCards = @()
# FX leads: every imported packaging input and the whole ocean-freight bill is quoted in
# dollars, so a won move resets the landed cost of every other card below it. Note this list
# selects Yahoo series by explicit id - a series added to config.json is dropped silently
# unless it is named here too.
$priceCards += @($yahooSeries | Where-Object { $_.id -eq "usdkrw" })
$priceCards += @($yahooSeries | Where-Object { $_.id -eq "wti" -or $_.id -eq "brent" })
# 벌크 운임. SCFI·CCFI 는 전부 컨테이너라, 벌크선으로 들어오는 KCl 의 인바운드 운임은 지금까지
# 어느 카드에도 없었다. 최종 자리는 cardOrder 가 정하므로 여기서는 그냥 목록에 넣기만 한다.
$priceCards += @($yahooSeries | Where-Object { $_.id -eq "drybulk" })
# Resin sits next to crude deliberately: PP/PE are naphtha derivatives, so the oil cards above
# are the upstream half of the same story the film and strapping prices below tell.
$priceCards += @($resinSeries)
$priceCards += @($fuel)
# Power sits after the fuels because it is the same question - what energy costs this month -
# but the one that lands hardest here: KOH comes out of an electrolysis cell.
if ($power) { $priceCards += $power }
# Right after the caustic-soda card: NaOH is the Chinese futures read on where the caustic pair
# is heading, this is what Korean producers actually realised on the same shelf of chemicals.
$priceCards += @($ecosSeries)
$priceCards += @($customsSeries)
$priceCards += @($kcciSeries)
if ($kcl) { $priceCards += $kcl }
# Any Yahoo series in config.json that the explicit picks above do not name. Those picks exist to
# place a card, not to decide whether it exists - but that is what they did: a series added only
# to config was fetched, then dropped here, then reported as "수집 실패" by the missing-card pass
# below although its data had arrived fine (drybulk, 2026-09). Final order comes from cardOrder,
# so appending is enough.
$placedIds = @($priceCards | ForEach-Object { [string]$_.id })
$priceCards += @($yahooSeries | Where-Object { $placedIds -notcontains [string]$_.id })
$priceCards = @($priceCards)

# 계산(기간별 등락, 지금 주목할 점, 일정, 브리핑, 화면 파일)과 메일은 scripts/ 아래 두 파일에 나눠 두었다(2026-12-04).
# 점(.)으로 불러 이 파일과 같은 범위에서 그대로 이어 실행된다.
. (Join-Path $root "scripts/work-analysis.ps1")
. (Join-Path $root "scripts/work-mail.ps1")

# --- Output checks -------------------------------------------------------------------------
# Everything above was verified by running it and reading the result. That worked while
# someone was watching; on a schedule nobody is. These are the checks that were being made by
# eye - and each one here is a mistake that actually shipped: a single-point series rendering
# as a JSON object instead of an array and blanking its chart, headlines years old passing as
# today's, a gambling link reaching the mail.
#
# Failing is the point. The workflow stops before the deploy step, so a bad page is never
# published and yesterday's good one stays up. Losing a day of freshness beats publishing
# something wrong to people who trust it.
$problems = New-Object System.Collections.Generic.List[string]

$renderedHtml = Get-Content -Path $outPath -Raw -Encoding UTF8

foreach ($token in @("__WEATHER_JSON__", "__PRICES_JSON__", "__MATERIALS_JSON__", "__FETCHED_AT__", "__FX_CALC_JSON__")) {
    if ($renderedHtml -like "*$token*") { $problems.Add("템플릿 치환 누락: $token") }
}

# A page with almost no cards means the run half-failed; publishing it looks like the sources
# went away rather than that this run did.
$liveCards = @($priceCards | Where-Object { -not $_.failed })
if ($liveCards.Count -lt 5) {
    $problems.Add("정상 가격 카드가 $($liveCards.Count)개뿐입니다 (최소 5개 기대)")
}
# 관세청 카드는 한 출처라 몇 장이 빠져도 하나로 센다. 카드가 8장으로 늘어 관세청이 한 번 응답하지 않으면 배포가 막힐 수 있었다(2026-11-27).
$customsIds = @($config.customsSeries | ForEach-Object { [string]$_.Id })
$missCount = @($missingCards | Where-Object { $customsIds -notcontains [string]$_.id }).Count + $(if (@($missingCards | Where-Object { $customsIds -contains [string]$_.id }).Count) { 1 } else { 0 })
if ($missCount -gt 3) {
    $problems.Add("수집 실패 카드가 $($missingCards.Count)개입니다 (관세청 카드는 하나로 세어 ${missCount}개, 3개 초과)")
}

# Every chartable card must carry a real array. The one-element-array collapse produced a
# JSON object here and left the chart blank without erroring.
foreach ($c in $liveCards) {
    if (@($c.points).Count -eq 0) { $problems.Add("$($c.displayName): 시계열이 비어 있습니다") }
}

# Recency is the whole claim of the news cards, and spam is the thing that must never reach
# the mail - both are cheap to assert and both have been wrong before.
$allNews = @($materials | ForEach-Object { $_.news } | Where-Object { $_ })
$staleCut = $nowKst.Date.AddDays(-45)
foreach ($n in $allNews) {
    [DateTime]$nd = Get-Date
    if ([DateTime]::TryParse($n.date, [ref]$nd) -and $nd -lt $staleCut) {
        $problems.Add("오래된 기사가 남아 있습니다 ($($n.date)): $($n.title)")
    }
    if (Test-SpamHeadline -title $n.title -source $n.source) {
        $problems.Add("차단 대상 기사가 통과했습니다: $($n.title)")
    }
}
if ($allNews.Count -eq 0 -and -not $newsOutage) { $problems.Add("수급 뉴스가 한 건도 없습니다") }

if ($problems.Count -gt 0) {
    Write-Host ""
    Write-Host "생성물 점검 실패 - 배포를 중단합니다:" -ForegroundColor Red
    foreach ($p in $problems) { Write-Host "  · $p" -ForegroundColor Red }
    if ($env:CI) { Write-Host "::error::생성물 점검 실패 $($problems.Count)건" }
    throw "생성물 점검 $($problems.Count)건 실패 - 이전 배포본을 유지합니다."
}
Write-Host "생성물 점검 통과 (카드 $($liveCards.Count)개 · 뉴스 $($allNews.Count)건)"
