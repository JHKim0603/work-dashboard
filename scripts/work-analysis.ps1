# work-analysis.ps1 - Update-WorkDashboard.ps1 이 점(.)으로 불러 쓰는 계산·화면 부분(2026-12-04, 점검 뒤 4번 구조 정리로 본 파일에서 나눔).
# 혼자 실행하지 않는다. 변수와 함수는 본 파일과 같은 범위에 있고, 파일 경로는 본 파일의 $root 를 쓴다.

# --- Cards that were expected but did not arrive ------------------------------------------
# Every fetcher returns $null on failure and the callers filter those out, so a card that
# fails simply vanishes: eleven become ten, and nothing on the page says which one left or
# whether it was ever meant to be there. That is the worst failure mode here, because the
# page still looks complete.
#
# The staleness tag already established the principle - a figure two months old says so in
# amber rather than passing as this morning's. Absence deserves the same treatment, so a
# missing card keeps its slot and says it failed, carrying the last value seen on a previous
# run so the reader is not left with nothing.
$expectedCards = [ordered]@{}
foreach ($y in @($config.yahooSeries))  { $expectedCards[[string]$y.Id] = $y.DisplayName }
foreach ($d in @($config.dceSeries))    { $expectedCards[[string]$d.Id] = $d.DisplayName }
foreach ($e in @($config.ecosSeries))   { $expectedCards[[string]$e.Id] = $e.DisplayName }
foreach ($u in @($config.customsSeries)){ $expectedCards[[string]$u.Id] = $u.DisplayName }
foreach ($k in @($config.kcciSeries))   { $expectedCards[[string]$k.Id] = $k.DisplayName }
$expectedCards["kcl"]   = "KCl (염화칼륨)"
$expectedCards["power"] = "산업용 전기요금"
# Opinet's two only count as expected when a key exists - without one they are deliberately
# skipped, and calling that a failure would cry wolf on every keyless run.
if ($env:OPINET_API_KEY) {
    $expectedCards["D047"] = "국내 경유 (전국평균)"
}

# 덮어쓰기 전의 라벨을 떠 둔다. 메일 제목의 특이사항이 "이번 실행에 새로 들어온 값"만 고르는 데
# 쓴다. 라벨을 보지 않고 직전 대비 변화폭만 보면 갱신 주기가 긴 계열이 영구히 눌러앉는다 —
# 산업용 전기요금은 연간 시계열이라 '직전 대비'가 곧 '작년 대비'이고, 2025년의 +8.2% 가 다음
# 연간치가 나올 때까지 1년 내내 매일 제목에 붙는다. 그러면 예외를 알리는 표시가 상수가 되고,
# 세 자리뿐인 제목에서 정작 오늘 새로 생긴 소식을 밀어낸다.
$prevSeenLabels = @{}
foreach ($key in @($historyStore.Keys | Where-Object { $_ -like "lastSeen-*" })) {
    $entry = $historyStore[$key]
    if ($entry -and $entry.Keys.Count -gt 0) { $prevSeenLabels[$key] = [string]@($entry.Keys)[0] }
}

# 다만 '새로 들어온 값'의 기준은 직전 실행이 아니라 마지막으로 실제 나간 메일이다. 실행은 하루
# 여섯 번이고 메일은 그중 한 번뿐이라, 메일이 아닌 실행에 들어온 새 값은 그 실행이 lastSeen 을
# 덮어써 버려 어떤 메일에도 실리지 못했다 — 월간 KCl 이 11:23 실행에 들어오면 이튿날 아침 메일은
# 그것을 '이미 본 값'으로 건너뛴다. 워크플로가 발송 성공 직후에 mailed-labels.next.json 을
# mailed-labels.json 으로 승격한다(.last-digest 와 같은 방식). 파일이 없거나 거기 없는 카드는
# 예전처럼 직전 실행 기준으로 떨어진다.
$mailedLabelsPath = Join-Path $root "mailed-labels.json"
$mailedLabels = @{}
if (Test-Path $mailedLabelsPath) {
    try {
        $rawMailed = Get-Content -Path $mailedLabelsPath -Raw -Encoding UTF8 | ConvertFrom-Json
        foreach ($p in $rawMailed.PSObject.Properties) { $mailedLabels[$p.Name] = [string]$p.Value }
    } catch {
        Write-Warning "mailed-labels.json을 읽지 못해 직전 실행 기준으로 판정합니다: $($_.Exception.Message)"
    }
}
function Get-BaselineLabel {
    param($id)
    if ($mailedLabels.ContainsKey([string]$id)) { return $mailedLabels[[string]$id] }
    $prevSeenLabels["lastSeen-$id"]
}

# Remember what each card last looked like, so tomorrow's failure can still show a number.
#
# Rewritten only when the label moves. The FX and oil cards end on an intraday point whose value
# shifts every run while its date stays put, so rewriting unconditionally changed this file on
# all six runs a day and each one became a commit - a history of 'accumulate price history'
# with the actual work buried in it. The fallback shows the first reading of that date instead
# of the last, a few tenths of a percent apart, beside a label saying which date it is.
function Set-LastSeen {
    param($id, $label, $value)
    $key = "lastSeen-$id"
    $prev = $historyStore[$key]
    if ($prev -and $prev.ContainsKey([string]$label)) { return }
    $historyStore[$key] = @{ [string]$label = $value }
}
foreach ($c in $priceCards) {
    $pts = @($c.points)
    if ($pts.Count -eq 0) { continue }
    Set-LastSeen $c.id $pts[-1].label $pts[-1].value
}
# SCFI 는 $priceCards 밖에서 따로 조립되므로 같은 기록을 여기서 남긴다 - 주간 지수라 위 문제를
# 그대로 안고 있다(새 주차가 나오지 않은 날에도 지난주 변동률이 계속 잡힌다).
if ($scfi -and $scfi.currentDate) {
    Set-LastSeen "scfi" $scfi.currentDate $scfi.current
}

$arrived = @($priceCards | ForEach-Object { [string]$_.id })
$missingCards = @(foreach ($id in $expectedCards.Keys) {
    if ($arrived -contains [string]$id) { continue }
    $last = $historyStore["lastSeen-$id"]
    $lastLabel = $null; $lastValue = $null
    if ($last -and $last.Keys.Count -gt 0) {
        $lastLabel = @($last.Keys)[0]
        $lastValue = $last[$lastLabel]
    }
    [PSCustomObject]@{
        id          = $id
        displayName = $expectedCards[$id]
        failed      = $true
        lastLabel   = $lastLabel
        lastValue   = $lastValue
        points      = @()
        note        = "오늘 데이터를 가져오지 못했습니다"
        source      = ""
        unit        = ""
        currency    = ""
    }
})
if ($missingCards.Count -gt 0) {
    Write-Warning "수집 실패 카드 $($missingCards.Count)개: $(($missingCards | ForEach-Object { $_.displayName }) -join ', ')"
    $priceCards = @($priceCards) + $missingCards
}
Write-HistoryStore -store $historyStore

# Attach the long-form explanations by card id, after the list is assembled rather than inside
# each fetcher. The cards arrive from six different sources - Yahoo, DCE, ECOS, Opinet, EPSIS,
# World Bank - and half of them are built in code rather than from config, so keying off id here
# is the one place that reaches all of them and keeps the prose in config.json.
foreach ($c in $priceCards) {
    $about = $config.cardAbout.($c.id)
    if ($about) { $c | Add-Member -NotePropertyName about -NotePropertyValue $about -Force }
}

# 공개 기준가 점선(config.refLines, 2026-11-24). 중국 KCl 수입 계약가처럼 해마다 한 번 공표되는 가격을 카드 그래프에
# 계단 모양 점선으로 긋고, 최근 값이 그 기준과 얼마나 다른지 한 문장으로 적는다(카드와 [상세]가 같은 문장을 쓴다).
# 메일에는 가격 카드 목록이 없어(2026-11-12 결정) 싣지 않는다. 사내 계약가는 여기 두지 않는다(공개 저장소). 그것은 메일 전용 $cardTargets 다.
$refCi = [Globalization.CultureInfo]::InvariantCulture
$refDow = @("일", "월", "화", "수", "목", "금", "토")
foreach ($rl in @($config.refLines)) {
    if (-not $rl -or -not $rl.label) { continue }
    $refPeriods = @(foreach ($p in @($rl.periods)) {
        if (-not $p -or -not $p.year -or -not $p.value) { continue }
        $y = [int]$p.year
        $jan1 = New-Object DateTime $y, 1, 1
        $agreedStr = Format-DateOnly $p.agreed
        $agreed = [DateTime]::MinValue
        $hasAgreed = $agreedStr -and [DateTime]::TryParseExact($agreedStr, "yyyy-MM-dd", $refCi, 'None', [ref]$agreed)
        # 전년 계약이 그해 말까지 가고 새 계약은 합의한 뒤부터 적용되므로, 선은 합의일과 1/1 가운데 늦은 날부터 긋는다.
        $from = if ($hasAgreed -and $agreed -gt $jan1) { $agreed } else { $jan1 }
        [PSCustomObject]@{
            year   = $y
            value  = [double]$p.value
            agreed = $(if ($hasAgreed) { $agreedStr } else { "" })
            from   = $from.ToString("yyyy-MM-dd")
            to     = "$y-12-31"
        }
    })
    $refPeriods = @($refPeriods | Sort-Object year)
    if ($refPeriods.Count -eq 0) { continue }
    # 다음 해 계약가 문장은 같은 기준선을 쓰는 카드 가운데 config 의 ids 순서로 첫 카드(자료가 있는 것)에만 붙인다(KCl 두 카드에 같은 문장이 나왔음, 2026-12-04).
    $nextOwner = @(@($rl.ids | ForEach-Object { [string]$_ }) | Where-Object { $oid = $_; @($priceCards | Where-Object { [string]$_.id -eq $oid -and @($_.points).Count }).Count })[0]
    foreach ($c in $priceCards) {
        if (@($rl.ids | ForEach-Object { [string]$_ }) -notcontains [string]$c.id) { continue }
        $pts = @($c.points)
        if ($pts.Count -eq 0) { continue }   # 수집 실패 카드
        $last = $pts[-1]
        $ld = ConvertTo-LabelDate $last.label
        if (-not $ld) { continue }
        $isMonth = ([string]$last.label) -match '^\d{4}-\d{2}$'
        $pEnd = if ($isMonth) { $ld.AddMonths(1).AddDays(-1) } else { $ld }
        # 최근 값의 날(월간 계열은 그달)에 적용되던 계약. 그달 안에 새 계약이 시작됐으면 새 것을 쓴다.
        $cur = @($refPeriods | Where-Object {
            [DateTime]::ParseExact($_.from, "yyyy-MM-dd", $refCi) -le $pEnd -and [DateTime]::ParseExact($_.to, "yyyy-MM-dd", $refCi) -ge $ld
        }) | Select-Object -Last 1
        $cmpText = ""; $cmpPct = $null
        if ($cur) {
            $cmpPct = [math]::Round(([double]$last.value - $cur.value) / $cur.value * 100, 1)
            $when = if ($isMonth) { "$($ld.Month)월 값은" } else { "$($ld.Month)/$($ld.Day) 값은" }
            # 카드에서는 바로 위 점선 이름표(중국 수입 계약가)가 주어 노릇을 하므로 짧게 쓴다.
            $base = "$($cur.year)년 계약가 `$$($cur.value.ToString('#,0.##', $refCi))"
            $a = [math]::Abs($cmpPct)
            $pw = if ($a -ge 10) { [math]::Round($a).ToString("0") } else { $a.ToString("0.0", $refCi) }
            $cmpText = if ($a -lt 0.05) { "$when $base 수준입니다." }
                       elseif ($cmpPct -gt 0) { "$when ${base}보다 $pw% 높습니다." }
                       else { "$when ${base}보다 $pw% 낮습니다." }
        }
        # 그래프 끝보다 뒤에 시작하는 계약(예: 11월에 정해진 이듬해 계약)은 선으로 보이지 않으므로 문장으로 알린다.
        $next = @($refPeriods | Where-Object { [DateTime]::ParseExact($_.from, "yyyy-MM-dd", $refCi) -gt $pEnd }) | Select-Object -Last 1
        $nextText = ""
        if ($next) {
            $nv = $next.value.ToString('#,0.##', $refCi)
            if ($next.agreed) {
                $ad = [DateTime]::ParseExact($next.agreed, "yyyy-MM-dd", $refCi)
                $adTxt = "$($ad.Month)/$($ad.Day)($($refDow[[int]$ad.DayOfWeek]))"
                if ($ad.Year -ne $nowKst.Year) { $adTxt = "$($ad.ToString('yy'))년 $adTxt" }
                $nextText = "${adTxt}에 정해진 $($next.year)년 계약가는 `$${nv}입니다."
            } else {
                $nextText = "$($next.year)년 계약가는 `$${nv}입니다."
            }
        }
        if ($nextText -and [string]$c.id -ne [string]$nextOwner) { $nextText = "" }
        $c | Add-Member -NotePropertyName refLine -NotePropertyValue ([PSCustomObject]@{
            label    = [string]$rl.label
            basis    = [string]$rl.basis
            about    = [string]$rl.about
            source   = [string]$rl.source
            periods  = $refPeriods
            cmpPct   = $cmpPct
            cmpText  = $cmpText
            nextText = $nextText
        }) -Force
    }
}

# Sort key rather than a fixed assembly order, because the freight cards are built in the page
# rather than here - ordering by hand would mean keeping two lists in step, and they had already
# drifted: KCl, the feedstock this company converts, was rendering last.
$orderList = @($config.cardOrder)
# 카드 구역(config.cardGroups). 정렬 키 = 구역 번호 × 100 + cardOrder 순서. 구역에 없는 카드는 900번대로 맨 뒤.
$cardGroups = @($config.cardGroups | Where-Object { $_ -and $_.title })
function Get-CardSort {
    param($id)
    $i = [array]::IndexOf($orderList, [string]$id)
    if ($i -lt 0) { $i = 99 }
    if ($cardGroups.Count -eq 0) { return $(if ($i -eq 99) { 900 } else { $i }) }
    for ($g = 0; $g -lt $cardGroups.Count; $g++) {
        if (@($cardGroups[$g].items) -contains [string]$id) { return $g * 100 + $i }
    }
    900 + $i
}
foreach ($c in $priceCards) {
    $c | Add-Member -NotePropertyName sort -NotePropertyValue (Get-CardSort $c.id) -Force
}
$priceCards = @($priceCards | Sort-Object sort)

# 경향성: 시계열이 있는 카드마다 붙인다. 페이지 카드·상세 팝업·핵심 지표 요약·메일이 모두 이 값을 읽는다.
foreach ($c in $priceCards) {
    if ($c.failed) { continue }
    $t = Get-TrendStats $c.points
    if ($t) { $c | Add-Member -NotePropertyName trend -NotePropertyValue $t -Force }
    # 예상치. 기록이 30개 미만이거나 시험할 시점이 모자라면(SCFI·CCFI 처럼 쌓는 중인 계열) 붙지 않는다.
    $fc = Get-Forecast $c.points
    if ($fc) { $c | Add-Member -NotePropertyName forecast -NotePropertyValue $fc -Force }
}
if ($scfi -and $scfi.points) {
    $t = Get-TrendStats $scfi.points
    if ($t) { $scfi | Add-Member -NotePropertyName trend -NotePropertyValue $t -Force }
    $fc = Get-Forecast $scfi.points
    if ($fc) { $scfi | Add-Member -NotePropertyName forecast -NotePropertyValue $fc -Force }
}
foreach ($l in $sseLanes) {
    $t = Get-TrendStats $l.points
    if ($t) { $l | Add-Member -NotePropertyName trend -NotePropertyValue $t -Force }
}

# 물류 운영 핵심 지표 요약. 카드가 열 개 넘게 흩어져 있으면 운임·환율·유가·내륙운송료를 서로 비교하려고
# 화면을 오르내려야 한다. 물류팀이 판단에 쓰는 지표만 config.opsSummary.items 순서대로 한 표에 모은다.
function Get-OpsSummaryRow {
    param([string]$id)
    $row = [ordered]@{ id = $id; detail = $id; name = $id; value = $null; currency = ""; unit = ""; label = ""
        shortLabel = ""; shortPct = $null; longLabel = ""; longPct = $null; trend = ""; tone = "flat"; position = ""; note = ""
        fc = $null; yoyPct = $null; thrS = $null; thrL = $null; thrY = $null; band = ""; rangeName = ""; short = ""
        prevTrend = ""; prevTone = ""; changed = $false; longPosition = ""; krw = $null
        since = $null; streak = $null; ratioS = $null; ratioL = $null; context = "" }
    $series = $null
    $t = $null
    $fcSrc = $null
    if ($id -eq "safe-freight") {
        if (-not $safeFreight) { return $null }
        $sf = $safeFreight
        $row.name = "컨테이너 내륙운송료"
        $row.label = "적용 $($sf.window.applyLabel)"
        $row.trend = "$($sf.base.verdict) 예상$($sf.refTag)"
        $row.tone = if ($sf.base.verdict -eq "인상") { "up" } elseif ($sf.base.verdict -eq "인하") { "down" } else { "flat" }
        $sign = if ($sf.base.diff -gt 0) { "+" } elseif ($sf.base.diff -lt 0) { "−" } else { "" }
        $row.note = "산정 $($sf.window.label) 평균 $(Format-Won $sf.base.avg)원(기준 대비 $sign$(Format-Won ([math]::Abs([double]$sf.base.diff)))원)"
        if ($sf.scenario -and $sf.scenario.trigger) {
            $row.note += ", 유류세 인하 종료 시 $($sf.scenario.trigger.applyLabel) $($sf.scenario.trigger.verdict) 예상$($sf.scenario.trigger.refTag)"
        }
        return [PSCustomObject]$row
    }
    if ($id -eq "scfi") {
        if (-not $scfi) { return $null }
        $row.name = "SCFI 컨테이너 운임"; $row.value = $scfi.current; $row.unit = "pt"; $row.label = $scfi.currentDate
        $t = $scfi.trend; $fcSrc = $scfi.forecast; $series = $scfi.points
    } elseif ($id -like "ccfi-*") {
        $l = @($sseLanes | Where-Object { $_.id -eq $id })[0]
        if (-not $l) { return $null }
        $row.name = "CCFI $($l.displayName)"; $row.value = $l.current; $row.unit = "pt"; $row.label = $l.currentDate
        $row.detail = "ccfi-lanes"; $t = $l.trend; $series = $l.points
    } else {
        $c = @($priceCards | Where-Object { [string]$_.id -eq $id })[0]
        if (-not $c) { return $null }
        $row.name = $c.displayName
        if ($c.failed) {
            $row.trend = "수집 실패"; $row.note = "오늘 데이터를 가져오지 못했습니다"
            return [PSCustomObject]$row
        }
        $pts = @($c.points)
        $row.value = $pts[-1].value; $row.currency = [string]$c.currency; $row.unit = [string]$c.unit; $row.label = $pts[-1].label
        # 위안 선물(PP·PE)은 원화로 바꾼 톤당 값을 함께 둔다(경영진 화면은 원화를 앞에 보인다).
        if ($c.krwPerUnit) { $row.krw = [double]$c.krwPerUnit }
        $t = $c.trend; $fcSrc = $c.forecast; $series = $pts
    }
    if ($t) {
        $row.shortLabel = $t.shortLabel; $row.shortPct = $t.shortPct; $row.longLabel = $t.longLabel; $row.longPct = $t.longPct
        $row.trend = $t.trend; $row.tone = $t.tone; $row.position = $t.position
        $row.yoyPct = $t.yoyPct; $row.thrS = $t.thrShort; $row.thrL = $t.thrLong; $row.thrY = $t.thrYear
        $row.band = $t.band; $row.rangeName = $t.rangeName; $row.longPosition = [string]$t.longPosition
        $row.since = $t.since; $row.streak = $t.streak; $row.ratioS = $t.ratioS; $row.ratioL = $t.ratioL
        # 표와 메일의 이름 아래 작은 글씨: '2022년 10월 이후 최고'가 있으면 위치 대신 그것을, 이어서 '3주째 상승'.
        $ctx = @()
        # 위치는 눈여겨볼 만할 때만 적는다(1년 중 최고·최저·높은 편·낮은 편, 몇 년 중 상위권·하위권 = 위·아래 10% 안).
        # '최근 77일 중 중간보다 낮음', '1년 중 중간, 5년 중 상위 49%'처럼 읽을 거리가 없는 위치는 뺐다(2026-11-12).
        if ($t.since) { $ctx += $t.since.short }
        else {
            if ($t.rangeName -eq "1년" -and @("최고", "최저", "상단", "하단") -contains [string]$t.band) { $ctx += $t.position }
            if ($t.longPosition -and ([string]$t.longPosition -match '(상위|하위)권$')) { $ctx += [string]$t.longPosition }
        }
        if ($t.streak -and $t.streak.short) { $ctx += $t.streak.short }
        $row.context = ($ctx -join ", ")
        # 1주 전(마지막 점에서 6일 넘게 앞선 자료까지)으로 다시 판정. 월간 계열은 지난달 자료까지가 된다.
        $ptsArr = @($series)
        if ($ptsArr.Count -ge 4) {
            $lastD = ConvertTo-LabelDate $ptsArr[-1].label
            if ($lastD) {
                $cut = $lastD.AddDays(-6)
                $prevPts = @($ptsArr | Where-Object { $dd = ConvertTo-LabelDate $_.label; $dd -and $dd -le $cut })
                $pt = if ($prevPts.Count -ge 3) { Get-TrendStats $prevPts } else { $null }
                if ($pt) {
                    $row.prevTrend = $pt.trend; $row.prevTone = $pt.tone
                    $row.changed = ($pt.tone -ne $t.tone)
                }
            }
        }
    } else {
        $row.trend = "기록 부족"
    }
    if ($fcSrc -and @($fcSrc.horizons).Count -gt 0) { $row.fc = @($fcSrc.horizons)[0] }
    [PSCustomObject]$row
}

$opsSummary = $null
if ($config.opsSummary -and @($config.opsSummary.items).Count -gt 0) {
    $opsRows = @(@(foreach ($id in @($config.opsSummary.items)) { Get-OpsSummaryRow ([string]$id) }) | Where-Object { $_ })
    foreach ($r in $opsRows) {
        $sn = if ($config.opsSummary.shortNames) { $config.opsSummary.shortNames.($r.id) } else { $null }
        $r.short = if ($sn) { [string]$sn } else { [string]$r.name }
    }
    # 판정별로 지표 이름을 묶는다(페이지 요약판 머리, 메일, 보고용 글이 함께 쓴다).
    $groups = [ordered]@{ up = @(); down = @(); mixed = @(); flat = @() }
    $groupLabel = @{ up = "상승"; down = "하락"; mixed = "방향 전환"; flat = "보합" }
    foreach ($r in $opsRows) {
        if ($r.trend -eq "수집 실패" -or $r.trend -eq "기록 부족") { continue }
        $k = if ($groups.Contains([string]$r.tone)) { [string]$r.tone } else { "flat" }
        $groups[$k] += $r.name
    }
    $opsGroups = @(foreach ($k in $groups.Keys) {
        if ($groups[$k].Count) { [PSCustomObject]@{ tone = $k; label = $groupLabel[$k]; names = @($groups[$k]) } }
    })
    $sentence = (@($opsGroups | ForEach-Object { "$($_.label): $($_.names -join ', ')" }) -join " / ")

    # 받침 유무로 조사를 고른다. 영문·숫자로 끝나면 읽는 소리로 판단한다(KCl → 엘 → 받침 있음).
    function Get-Josa {
        param([string]$word, [string]$withFinal, [string]$withoutFinal)
        # 끝의 괄호 묶음은 떼고 그 앞 말로 고른다: "부산발 운임 종합(KCCI)이"(괄호 앞 말 기준).
        $w = ($word -replace '(\s*[\(\[][^\(\)\[\]]*[\)\]])+\s*$', '') -replace '\s+$', ''
        if (-not $w) { return $withoutFinal }
        $ch = $w[$w.Length - 1]
        $code = [int]$ch
        if ($code -ge 0xAC00 -and $code -le 0xD7A3) {
            if ((($code - 0xAC00) % 28) -ne 0) { return $withFinal } else { return $withoutFinal }
        }
        if ("LMNRlmnr0136783".Contains([string]$ch)) { return $withFinal }
        $withoutFinal
    }
    # 변화율 숫자: 10% 이상은 정수, 그 아래는 소수 첫째 자리(결론, 설명, 주목할 점이 같은 규칙).
    function Format-PctWord {
        param([double]$p)
        $a = [math]::Abs($p)
        if ($a -ge 10) { [math]::Round($a).ToString("0") } else { $a.ToString("0.0", [Globalization.CultureInfo]::InvariantCulture) }
    }
    # 두 값을 '각각 a%, b%'로 나란히 적을 때는 자릿수를 맞춘다. 둘 다 10% 이상이면 정수, 아니면 둘 다 소수 첫째 자리.
    # '각각 10%, 7.2%'처럼 섞여 나갔다(2026-11-13 점검).
    function Format-PctPair {
        param([double]$a, [double]$b)
        $ci = [Globalization.CultureInfo]::InvariantCulture
        if ([math]::Abs($a) -ge 10 -and [math]::Abs($b) -ge 10) { @([math]::Round([math]::Abs($a)).ToString("0"), [math]::Round([math]::Abs($b)).ToString("0")) }
        else { @([math]::Abs($a).ToString("0.0", $ci), [math]::Abs($b).ToString("0.0", $ci)) }
    }
    # 움직임의 크기를 말로. 평소 움직임의 2.5배 이상이면 급등·급락, 아니면 올라·내려. mid 는 문장 가운데 꼴(…해, …라).
    function Get-MoveVerb {
        param([double]$p, $ratio, [bool]$mid)
        $big = ($null -ne $ratio) -and ([double]$ratio -ge 2.5)
        if ($p -ge 0) { if ($big) { if ($mid) { "급등해" } else { "급등했습니다" } } elseif ($mid) { "올라" } else { "올랐습니다" } }
        else { if ($big) { if ($mid) { "급락해" } else { "급락했습니다" } } elseif ($mid) { "내려" } else { "내렸습니다" } }
    }
    # "3개월 사이 44% 급등해 2022년 10월 이후 가장 높습니다." 처럼 변화와 '언제 이후'를 한 문장으로. 주어는 붙이지 않는다.
    function Get-PctMove {
        param($r, [string]$which = "long", [bool]$withSince = $true)
        $p = if ($which -eq "short") { $r.shortPct } else { $r.longPct }
        if ($null -eq $p) { return "" }
        $p = [double]$p
        $ratio = if ($which -eq "short") { $r.ratioS } else { $r.ratioL }
        $span = if ($which -eq "short") { $r.shortLabel } else { $r.longLabel }
        $sinceOk = $withSince -and $r.since -and (($p -ge 0 -and $r.since.dir -eq "high") -or ($p -lt 0 -and $r.since.dir -eq "low"))
        if ($sinceOk) { "$span 동안 $(Format-PctWord $p)% $(Get-MoveVerb $p $ratio $true) $($r.since.text)." }
        else { "$span 동안 $(Format-PctWord $p)% $(Get-MoveVerb $p $ratio $false)." }
    }
    # 평소의 몇 배인지(2배 이상일 때만). "평소 석 달 움직임의 3.1배입니다."
    function Get-RatioSentence {
        param($r, [string]$which = "long")
        $ratio = if ($which -eq "short") { $r.ratioS } else { $r.ratioL }
        if ($null -eq $ratio -or [double]$ratio -lt 2) { return "" }
        "평소 $(if ($which -eq 'short') { '한 달' } else { '석 달' }) 움직임의 $(([double]$ratio).ToString('0.0', [Globalization.CultureInfo]::InvariantCulture))배입니다."
    }
    # "부산발 운임 종합(KCCI)이 3주째 오르고 있습니다." / "…은 4주 이어진 오름세가 이번 주 멈췄습니다."
    function Get-StreakSentence {
        param($r, [string]$name)
        if (-not $r.streak -or -not $r.streak.text) { return "" }
        if ($r.streak.count -eq 1) { "$name$(Get-Josa $name '은' '는') $($r.streak.text)." }
        else { "$name$(Get-Josa $name '이' '가') $($r.streak.text)." }
    }
    $opsHighlights = New-Object System.Collections.ArrayList
    # 분야 표시. config.opsSummary.categories 의 분야 이름을 지표 id 로 찾는다.
    $catOf = @{}
    foreach ($cat in @($config.opsSummary.categories)) { foreach ($i in @($cat.items)) { $catOf[[string]$i] = [string]$cat.title } }
    function Add-Highlight {
        # id 는 그 줄의 지표. 가격 카드 뉴스를 받은 뒤 관련 기사 한 줄을 붙일 때 쓴다(아래 '왜 움직였나').
        # dir 은 그 줄이 말하는 방향(1 오름, -1 내림). 관련 기사를 고를 때 반대 방향 제목을 거른다.
        param([string]$tag, [string]$text, [string]$id = "", [int]$dir = 0)
        [void]$opsHighlights.Add([PSCustomObject]@{ tag = $tag; text = $text; id = $id; dir = $dir })
    }
    $moves = @(foreach ($r in $opsRows) {
        if (-not $r.trend -or $r.trend -eq "수집 실패" -or $r.trend -eq "기록 부족" -or $r.id -eq "safe-freight") { continue }
        $sS = if ($null -ne $r.shortPct -and $r.thrS) { [math]::Abs([double]$r.shortPct) / [double]$r.thrS } else { 0 }
        $sL = if ($null -ne $r.longPct -and $r.thrL) { [math]::Abs([double]$r.longPct) / [double]$r.thrL } else { 0 }
        $extreme = ($r.rangeName -eq "1년") -and ($r.band -eq "최고" -or $r.band -eq "최저")
        $score = [math]::Max($sS, $sL) + $(if ($extreme) { 1 } else { 0 })
        if ($score -lt 2) { continue }
        [PSCustomObject]@{ r = $r; score = $score; useShort = ($sS -ge $sL) }
    })
    foreach ($m in @($moves | Sort-Object score -Descending | Select-Object -First 3)) {
        $r = $m.r
        $pct = if ($m.useShort) { [double]$r.shortPct } else { [double]$r.longPct }
        $span = if ($m.useShort) { $r.shortLabel } else { $r.longLabel }
        $ratio = if ($m.useShort) { $r.ratioS } else { $r.ratioL }
        $verb = Get-MoveVerb $pct $ratio $true
        $verbEnd = Get-MoveVerb $pct $ratio $false
        $pctTxt = Format-PctWord $pct
        $topic = "$($r.short)$(Get-Josa $r.short '이' '가')"
        # '2022년 10월 이후 가장 높습니다'가 있으면 그것을, 없으면 1년 안 위치를 쓴다.
        $sinceOk = $r.since -and (($pct -ge 0 -and $r.since.dir -eq "high") -or ($pct -lt 0 -and $r.since.dir -eq "low"))
        $where = if ($sinceOk) { $r.since.text } elseif ($r.rangeName -ne "1년") { "" } else { switch ($r.band) {
            "최고" { "$($r.rangeName) 중 가장 높습니다" }
            "최저" { "$($r.rangeName) 중 가장 낮습니다" }
            "상단" { "$($r.rangeName) 중 높은 편입니다" }
            "하단" { "$($r.rangeName) 중 낮은 편입니다" }
            default { "" }
        } }
        $tag = if ($catOf.ContainsKey([string]$r.id)) { $catOf[[string]$r.id] } else { "지표" }
        $hdir = if ($pct -ge 0) { 1 } else { -1 }
        # 내렸는데 1년 중 높은 편이면 '14% 급락해 1년 중 높은 편입니다'가 앞뒤가 맞지 않아 '급락했지만 아직 …'으로 잇는다(2026-11-27).
        $against = (-not $sinceOk) -and (($pct -lt 0 -and @("최고", "상단") -contains [string]$r.band) -or ($pct -ge 0 -and @("최저", "하단") -contains [string]$r.band))
        if ($where -and $against) { Add-Highlight $tag "$topic 최근 $span 동안 $pctTxt% $($verbEnd -replace '습니다$', '지만') 아직 ${where}." ([string]$r.id) $hdir }
        elseif ($where) { Add-Highlight $tag "$topic 최근 $span 동안 $pctTxt% $verb ${where}." ([string]$r.id) $hdir }
        else { Add-Highlight $tag "$topic 최근 $span 동안 $pctTxt% $verbEnd." ([string]$r.id) $hdir }
    }
    $movedIds = @($moves | Sort-Object score -Descending | Select-Object -First 3 | ForEach-Object { [string]$_.r.id })
    foreach ($r in @($opsRows | Where-Object { $_.changed -and $movedIds -notcontains [string]$_.id } | Select-Object -First 1)) {
        $tag = if ($catOf.ContainsKey([string]$r.id)) { $catOf[[string]$r.id] } else { "지표" }
        # 판정 이름('상승 추세', '상승 후 조정')을 그대로 옮기면 기계가 쓴 글처럼 읽혀 흐름을 말로 쓴다(2026-11-12).
        $sp = if ($null -ne $r.shortPct) { Format-PctWord ([double]$r.shortPct) } else { "" }
        $sl = [string]$r.shortLabel
        $topicN = "$($r.short)$(Get-Josa $r.short '은' '는')"
        $topicS = "$($r.short)$(Get-Josa $r.short '이' '가')"
        $hdir = 0
        $txt = switch ([string]$r.trend) {
            "상승 후 조정" { $hdir = -1; if ($sp) { "$topicN 오름세가 꺾여 최근 $sl 동안 $sp% 내렸습니다." } else { "$topicN 오름세가 꺾였습니다." } }
            "하락 후 반등" { $hdir = 1; if ($sp) { "$topicN 내림세를 멈추고 최근 $sl 동안 $sp% 올랐습니다." } else { "$topicN 내림세를 멈추고 반등했습니다." } }
            default {
                if ($r.tone -eq "up") { $hdir = 1; "$topicS 오름세로 돌아섰습니다." }
                elseif ($r.tone -eq "down") { $hdir = -1; "$topicS 내림세로 돌아섰습니다." }
                else { "$topicN 등락 폭이 줄었습니다." }
            }
        }
        Add-Highlight $tag $txt ([string]$r.id) $hdir
    }
    # 연속 기록: 4주(4개월) 이상 같은 방향으로 움직였거나, 그렇게 이어지던 흐름이 이번에 멈춘 주간·월간 지표. 두 줄까지.
    $streakRows = @($opsRows | Where-Object { $_.streak -and $_.streak.text -and $movedIds -notcontains [string]$_.id -and
        (($_.streak.count -ge 4 -and $_.streak.dir -ne "flat") -or $_.streak.count -eq 1) } |
        Sort-Object { if ($_.streak.count -eq 1) { $_.streak.prevCount } else { $_.streak.count } } -Descending | Select-Object -First 2)
    foreach ($r in $streakRows) {
        $tag = if ($catOf.ContainsKey([string]$r.id)) { $catOf[[string]$r.id] } else { "지표" }
        $hdir = if ($r.streak.dir -eq "up") { 1 } elseif ($r.streak.dir -eq "down") { -1 } else { 0 }
        Add-Highlight $tag (Get-StreakSentence $r $r.short) ([string]$r.id) $hdir
    }
    if ($opsHighlights.Count -eq 0) { Add-Highlight "지표" "평소보다 크게 움직인 지표는 없습니다." }
    if ($safeFreight) {
        $sf = $safeFreight
        if ($sf.pending -and $sf.pending.effective) {
            $pe = [DateTime]$sf.pending.effective
            $pdd = ($pe - $nowKst.Date).Days
            if ($pdd -ge 0 -and $pdd -le 14) {
                Add-Highlight "내륙운송료" "$($pe.Month)/$($pe.Day)부터 컨테이너 내륙운송료가 $($sf.pending.verdict)된 운임으로 적용됩니다."
            }
        }
        if ($sf.base.verdict -ne "동결") {
            Add-Highlight "내륙운송료" "내륙운송료 다음 조정($($sf.window.applyLabel)분)은 $($sf.base.verdict)$(Get-Josa $sf.base.verdict '이' '가') 예상됩니다$($sf.refTag)."
        } elseif ($sf.scenario -and $sf.scenario.trigger -and $sf.scenario.dDay -le 45) {
            $u = [DateTime]$sf.scenario.until
            Add-Highlight "내륙운송료" "유류세 인하가 $($u.Month)/$($u.Day)에 끝나면 내륙운송료 $($sf.scenario.trigger.applyLabel)분은 $($sf.scenario.trigger.verdict)$(Get-Josa $sf.scenario.trigger.verdict '이' '가') 예상됩니다$($sf.scenario.trigger.refTag)."
        }
    }
    if ($typhoon -and @($typhoon.active).Count -gt 0) {
        $tn = (@($typhoon.active | ForEach-Object { $_.name }) -join ", ")
        $anyDirect = @($typhoon.active | Where-Object { $_.impact -eq "direct" }).Count -gt 0
        $zone = if ($anyDirect) { "베트남 인근" } else { "입고 항로" }
        Add-Highlight "태풍" "${zone}에 태풍 $tn$(Get-Josa $tn '이' '가') 있습니다. 부자재 입고 일정을 확인하시기 바랍니다."
    }

    # 분야별 한눈 요약 타일. "물류비가 오르는 중인가?"에 문장을 읽지 않고 답하기 위한 것이다.
    # 분야 판정: 상승 지표가 많으면 상승, 하락이 많으면 하락, 같으면 '항목별로 다름'. 대표 지표(lead)의 값과 3개월 변화를 함께 보인다.
    $opsTiles = @(foreach ($cat in @($config.opsSummary.categories)) {
        $items = @($cat.items | ForEach-Object { [string]$_ })
        if ($items -contains "safe-freight") {
            if (-not $safeFreight) { continue }
            $sf = $safeFreight
            $tone = if ($sf.base.verdict -eq "인상") { "up" } elseif ($sf.base.verdict -eq "인하") { "down" } else { "flat" }
            $lines = @()
            if ($sf.pending -and $sf.pending.effective) {
                $pe = [DateTime]$sf.pending.effective
                if ($pe -ge $nowKst.Date) { $lines += "$($pe.Month)/$($pe.Day)부터 $($sf.pending.verdict) 운임 적용" }
            }
            # 타일은 폭이 좁아 한 줄이 길면 '적용분'이 '적용/분'으로 갈렸다. 판정(동결 예상)은 큰 글자에 있으니 여기는 짧게.
            $lines += "다음 조정: $($sf.window.applyLabel)분$($sf.refTag)"
            if ($sf.scenario -and $sf.scenario.trigger) {
                $lines += "유류세 인하가 끝나면 $($sf.scenario.trigger.applyLabel)분 $($sf.scenario.trigger.verdict)$($sf.scenario.trigger.refTag)"
            }
            $sfMean = switch ($sf.base.verdict) { "인상" { "다음 조정에서 운임이 오를 것으로 보입니다." } "인하" { "다음 조정에서 운임이 내릴 것으로 보입니다." } default { "다음 조정에서 운임이 바뀌지 않을 것으로 보입니다." } }
            [PSCustomObject]@{ key = [string]$cat.key; title = [string]$cat.title; tone = $tone; word = "$($sf.base.verdict) 예상"
                detail = "safe-freight"; lead = $null; change = $null; count = ""; lines = @($lines); role = [string]$cat.role; meaning = $sfMean; second = $null }
            continue
        }
        $rows = @($opsRows | Where-Object { $items -contains [string]$_.id -and $_.trend -and $_.trend -ne "수집 실패" -and $_.trend -ne "기록 부족" })
        if ($rows.Count -eq 0) { continue }
        $nUp = @($rows | Where-Object { $_.tone -eq "up" }).Count
        $nDown = @($rows | Where-Object { $_.tone -eq "down" }).Count
        $nMixed = @($rows | Where-Object { $_.tone -eq "mixed" }).Count
        $nFlat = $rows.Count - $nUp - $nDown - $nMixed
        $leadId = [string]$cat.lead
        $lead = @($rows | Where-Object { [string]$_.id -eq $leadId })[0]
        if (-not $lead) { $lead = $rows[0] }
        # 분야 판정: 상승이 많으면 상승, 하락이 많으면 하락, 같으면 '항목별로 다름'. 오르내림(상승 후 조정 등)만 있으면 대표 지표의 말을 쓴다.
        if ($nUp -gt $nDown) { $word = "상승"; $tone = "up" }
        elseif ($nDown -gt $nUp) { $word = "하락"; $tone = "down" }
        elseif ($nUp -gt 0) { $word = "항목별로 다름"; $tone = "mixed" }
        elseif ($nMixed -gt 0) { $word = $(if ($lead.tone -eq "mixed") { [string]$lead.trend } else { "방향 전환" }); $tone = "mixed" }
        else { $word = "보합"; $tone = "flat" }
        # 대표 지표가 다수와 반대 방향이면 '항목별로 다름'으로 둔다. 타일에는 대표 지표의 값이 나오는데 분야는 다수결로 '하락'이라
        # "해상운임이 내리고 있습니다" 아래에 '부산→동남아 3개월 +43%, 4년 중 최고'가 붙었다(2026-11-27).
        if (($tone -eq "up" -and $lead.tone -eq "down") -or ($tone -eq "down" -and $lead.tone -eq "up")) { $word = "항목별로 다름"; $tone = "mixed" }
        $count = ""
        if ($rows.Count -gt 1) {
            $parts = @()
            if ($nUp) { $parts += "상승 $nUp" }
            if ($nDown) { $parts += "하락 $nDown" }
            if ($nMixed) { $parts += "방향 전환 ${nMixed}개" }
            if ($nFlat) { $parts += "보합 ${nFlat}개" }
            $count = "지표 $($rows.Count)개 중 $(($parts | ForEach-Object { $_ -replace '^(상승|하락) (\d+)$', '$1 $2개' }) -join ', ')"
        } elseif ($lead.position) {
            $count = [string]$lead.position
        }
        # 둘째 지표(대표 지표 다음 것) 한 줄. 경영진이 분야 안의 다른 숫자도 바로 보게 한다.
        $sec = @($rows | Where-Object { [string]$_.id -ne [string]$lead.id })[0]
        $second = if ($sec) { [PSCustomObject]@{ name = $sec.short; label = $sec.longLabel; pct = $sec.longPct } } else { $null }
        # 이 분야가 우리 비용에 주는 뜻(config.opsSummary.categories[].meaning 의 up·down·flat·mixed)
        # 대표 지표가 방향을 바꾸는 중이면(상승 후 조정, 하락 후 반등) 그 뜻을 그대로 쓴다. config 의 mixed 문장은
        # '항목별로 다름'(오르는 지표와 내리는 지표가 같은 수)일 때의 뜻이라 여기에 맞지 않는다.
        $mean = switch ($word) {
            "상승 후 조정" { "3개월 전보다 높지만 최근 1개월은 내리고 있습니다." }
            "하락 후 반등" { "3개월 전보다 낮지만 최근 1개월은 오르고 있습니다." }
            "방향 전환"    { "최근 1개월 들어 움직임의 방향이 바뀌고 있습니다." }
            default { if ($cat.meaning -and $cat.meaning.$tone) { [string]$cat.meaning.$tone } else { "" } }
        }
        [PSCustomObject]@{ key = [string]$cat.key; title = [string]$cat.title; tone = $tone; word = $word; detail = $lead.detail
            lead = [PSCustomObject]@{ id = $lead.id; name = $lead.short; value = $lead.value; currency = $lead.currency; unit = $lead.unit; label = $lead.label; krw = $lead.krw }
            change = $(
                # 타일 판정이 '하락'인데 3개월 변화가 +3.9%로 보이면 앞뒤가 어긋난다(국제유가, 2026-11-11). 판정 방향과
                # 3개월 변화의 부호가 다르면 판정을 만든 1개월 변화를 보인다.
                $cl = $lead.longLabel; $cp = $lead.longPct
                $td = if ($tone -eq "up") { 1 } elseif ($tone -eq "down") { -1 } else { 0 }
                if ($td -ne 0 -and $null -ne $cp -and [math]::Sign([double]$cp) -ne $td -and $null -ne $lead.shortPct -and [math]::Sign([double]$lead.shortPct) -eq $td) {
                    $cl = $lead.shortLabel; $cp = $lead.shortPct
                }
                [PSCustomObject]@{ label = $cl; pct = $cp })
            count = $count; lines = @(); role = [string]$cat.role; meaning = $mean; second = $second }
    })
    $opsCategories = @(foreach ($cat in @($config.opsSummary.categories)) {
        [PSCustomObject]@{ key = [string]$cat.key; title = [string]$cat.title; items = @($cat.items | ForEach-Object { [string]$_ }); role = [string]$cat.role }
    })
    $opsSummary = [PSCustomObject]@{
        title    = if ($config.opsSummary.title) { $config.opsSummary.title } else { "물류 운영 핵심 지표" }
        rows     = $opsRows
        sentence = $sentence
        groups   = $opsGroups
        highlights = @($opsHighlights)
        tiles    = @($opsTiles)
        categories = @($opsCategories)
        method   = "상승과 하락은 최근 1개월과 3개월 변화율을 지표마다 평소 움직임과 비교해 자동으로 정합니다."
        dashboardUrl = "https://jhkim0603.github.io/work-dashboard/"
    }
    Write-Host "  핵심 지표 요약 $($opsRows.Count)개 · $sentence"
}
# 다가오는 일정. 공휴일은 페이지가 따로 받은 목록과 합쳐서 그린다. 여기서는 발표일과 정책 일정만 만든다.
function Get-NextWeekday {
    param([DateTime]$from, [DayOfWeek]$dow)
    $d = $from.Date
    while ($d.DayOfWeek -ne $dow) { $d = $d.AddDays(1) }
    $d
}
function Get-NthBusinessDay {
    param([int]$year, [int]$month, [int]$n)
    $d = [DateTime]::new($year, $month, 1); $k = 0
    while ($true) {
        if ($d.DayOfWeek -ne [DayOfWeek]::Saturday -and $d.DayOfWeek -ne [DayOfWeek]::Sunday) { $k++; if ($k -eq $n) { return $d } }
        $d = $d.AddDays(1)
    }
}
$todayKst = $nowKst.Date
$schedule = New-Object System.Collections.ArrayList
function Add-Schedule {
    param([DateTime]$date, [string]$kind, [string]$title, [string]$note)
    if ($date -lt $todayKst) { return }
    [void]$schedule.Add([PSCustomObject]@{ date = $date.ToString("yyyy-MM-dd"); kind = $kind; title = $title; note = $note; dDay = ($date - $todayKst).Days })
}
if ($scfi -or $sseLanes.Count -gt 0) {
    Add-Schedule (Get-NextWeekday $todayKst ([DayOfWeek]::Friday)) "발표" "SCFI·CCFI 운임지수 발표" "매주 금요일"
}
if ($kcciSeries.Count -gt 0) {
    Add-Schedule (Get-NextWeekday $todayKst ([DayOfWeek]::Monday)) "발표" "KCCI 운임지수 발표" "매주 월요일 14시"
}
if ($kcl) {
    $pinkDay = Get-NthBusinessDay $todayKst.Year $todayKst.Month 2
    if ($pinkDay -lt $todayKst) { $nm = $todayKst.AddMonths(1); $pinkDay = Get-NthBusinessDay $nm.Year $nm.Month 2 }
    Add-Schedule $pinkDay "발표" "World Bank 월간 원자재 가격 발표(KCl)" "매월 둘째 영업일"
}
if ($safeFreight) {
    $sf = $safeFreight
    if ($sf.pending -and $sf.pending.effective) {
        Add-Schedule ([DateTime]$sf.pending.effective) "정책" "내륙운송료 $($sf.pending.verdict) 운임 시행" "안전운임 유가연동"
    }
    if ($sf.scenario -and $sf.scenario.until) {
        Add-Schedule ([DateTime]$sf.scenario.until) "정책" "유류세 인하 종료 예정" "경유 +$(Format-Won $sf.scenario.won)원 예상"
    }
    $wEnd = ([DateTime]$sf.window.effective).AddMonths(-1).AddDays(-1)
    # 설명은 일정 줄에서 괄호로 감싸므로 '(참고)'를 ', 참고'로 쓴다(괄호 안 괄호 방지, 2026-12-14 표현 점검).
    Add-Schedule $wEnd "정책" "내륙운송료 $($sf.window.label) 유가 산정 기간 종료" "$($sf.window.applyLabel) 적용분 $($sf.base.verdict) 예상$(if ($sf.refTag) { ', 참고' })"
}
foreach ($ev in @($config.scheduleEvents)) {
    if (-not $ev -or -not $ev.date -or -not $ev.title) { continue }
    $evd = [DateTime]::MinValue
    if ([DateTime]::TryParseExact([string]$ev.date, "yyyy-MM-dd", [Globalization.CultureInfo]::InvariantCulture, 'None', [ref]$evd)) {
        Add-Schedule $evd $(if ($ev.kind) { [string]$ev.kind } else { "일정" }) ([string]$ev.title) ([string]$ev.note)
    }
}
$schedule = @($schedule | Sort-Object date)

# 차트 사건 표시(Kiel 방식). config.chartEvents 의 사용자 사건에, 유류세 인하 종료를 국내 유가 차트에 자동으로 더한다.
# 앞으로 날짜는 상세 화면의 '향후 예상' 차트에, 지난 날짜는 가격 차트에 세로선으로 그린다.
$chartEvents = New-Object System.Collections.ArrayList
foreach ($ev in @($config.chartEvents)) {
    if (-not $ev -or -not $ev.date -or -not $ev.label) { continue }
    [void]$chartEvents.Add([PSCustomObject]@{ date = [string]$ev.date; label = [string]$ev.label; ids = @($ev.ids | ForEach-Object { [string]$_ }) })
}
if ($safeFreight -and $safeFreight.scenario -and $safeFreight.scenario.until) {
    [void]$chartEvents.Add([PSCustomObject]@{ date = [string]$safeFreight.scenario.until; label = "유류세 인하 종료 예정"; ids = @("D047") })
}
$chartEventsJson = ConvertTo-Json -InputObject @($chartEvents) -Depth 4 -Compress
if (-not $chartEventsJson -or $chartEventsJson -eq "null") { $chartEventsJson = "[]" }

# 지표별 다음 발표일(GDPNow 의 '다음 갱신' 방식). 규칙은 config.releaseSchedule: weekly:요일번호(일=0), bizday:N(매월 N번째 영업일), text:문구.
$dowKo = @("일", "월", "화", "수", "목", "금", "토")
$nextRelease = [ordered]@{}
if ($config.releaseSchedule) {
    foreach ($prop in $config.releaseSchedule.PSObject.Properties) {
        $rule = [string]$prop.Value
        $txt = ""
        if ($rule -match '^weekly:([0-6])$') {
            $nd = Get-NextWeekday $todayKst.AddDays(1) ([DayOfWeek][int]$matches[1])
            $txt = "다음 발표 $($nd.Month)/$($nd.Day)($($dowKo[[int]$nd.DayOfWeek]))"
        } elseif ($rule -match '^bizday:(\d+)$') {
            $nb = Get-NthBusinessDay $todayKst.Year $todayKst.Month ([int]$matches[1])
            if ($nb -le $todayKst) { $nm = $todayKst.AddMonths(1); $nb = Get-NthBusinessDay $nm.Year $nm.Month ([int]$matches[1]) }
            $txt = "다음 발표 $($nb.Month)/$($nb.Day)($($dowKo[[int]$nb.DayOfWeek]))"
        } elseif ($rule -match '^text:(.+)$') {
            $txt = $matches[1]
        }
        if ($txt) { $nextRelease[$prop.Name] = $txt }
    }
}
$nextReleaseJson = ConvertTo-Json -InputObject $nextRelease -Compress
if (-not $nextReleaseJson -or $nextReleaseJson -eq "null") { $nextReleaseJson = "{}" }
# 한 줄 결론과 브리핑(요약판 맨 위, 메일 맨 위, 주간 보고). 물류팀이 주로 보는 해상운임, 내륙운송료, 부자재(PP·PE)를 중심으로
# 쓰고, 환율과 유가는 이 셋에 영향을 주는 참고 지표로 짧게 붙인다(2026-11-06 의견: 원재료는 물류팀이 주로 볼 내용이 아님).
# AI 를 부르지 않고 계산한 값으로 문장을 만든다. 숫자는 10% 이상이면 정수, 그 아래는 소수 첫째 자리까지.
if ($opsSummary) {
    $rowOf = @{}
    foreach ($r in @($opsSummary.rows)) { $rowOf[[string]$r.id] = $r }
    $tileOf = @{}
    foreach ($t in @($opsSummary.tiles)) { $tileOf[[string]$t.key] = $t }
    # "3개월 사이 44% 올랐습니다" 꼴. 오르내림(상승 후 조정 등)과 보합은 따로 말한다.
    # 크기 말(급등·급락)과 '언제 이후 최고'는 Get-PctMove 가 붙인다. withSince 가 거짓이면 '언제 이후'는 빼고
    # 분야별 설명처럼 위치를 따로 한 문장으로 쓰는 곳에서 겹치지 않게 한다.
    function Get-MoveSentence {
        param($r, [string]$subject, [bool]$withSince = $true)
        if (-not $r -or $null -eq $r.longPct) { return "" }
        $p = [double]$r.longPct
        switch ([string]$r.trend) {
            "상승 후 조정" { return "$subject 오른 뒤 최근 1개월은 내려가고 있습니다." }
            "하락 후 반등" { return "$subject 내린 뒤 최근 1개월은 오르고 있습니다." }
        }
        if ($r.tone -eq "flat" -or [math]::Abs($p) -lt 0.5) { return "$subject $($r.longLabel) 사이 큰 변화가 없습니다." }
        "$subject $(Get-PctMove $r 'long' $withSince)"
    }
    # 판정과 같은 기간으로 쓰는 문장. 3개월로는 올랐는데 최근 1개월에 크게 내려 '하락'으로 본 지표를
    # "같은 기간 3.9% 올랐습니다"로 쓰면 타일의 '하락'과 어긋났다(국제유가, 2026-11-11 점검).
    function Get-TrendSentence {
        param($r, [string]$subject)
        if (-not $r -or $null -eq $r.longPct) { return "" }
        $lp = [double]$r.longPct
        switch ([string]$r.trend) {
            "상승 후 조정" { return "$subject $($r.longLabel) 동안 $(Format-PctWord $lp)% 올랐지만 최근 $($r.shortLabel)은 내리고 있습니다." }
            "하락 후 반등" { return "$subject $($r.longLabel) 동안 $(Format-PctWord $lp)% 내렸지만 최근 $($r.shortLabel)은 오르고 있습니다." }
        }
        $d = if ($r.tone -eq "up") { 1 } elseif ($r.tone -eq "down") { -1 } else { 0 }
        if ($d -eq 0) { return "$subject $($r.longLabel) 동안 큰 변화가 없습니다." }
        if ([math]::Sign($lp) -eq $d) { return "$subject $(Get-PctMove $r 'long' $true)" }
        if ($null -ne $r.shortPct -and [math]::Sign([double]$r.shortPct) -eq $d) { return "$subject 최근 $(Get-PctMove $r 'short' $true)" }
        "$subject $(Get-PctMove $r 'long' $true)"
    }
    # 연속 기록을 결론에 올릴 만한지: 3주(3개월) 이상 오르거나 내렸거나, 4주 넘게 이어지던 흐름이 멈췄을 때.
    $streakWorthy = { param($r) $r -and $r.streak -and $r.streak.text -and (($r.streak.count -ge 3 -and $r.streak.dir -ne "flat") -or $r.streak.count -eq 1) }
    $fr = $rowOf["kcci-sea"]; if (-not $fr) { $fr = $rowOf["scfi"] }
    $pp = $rowOf["pp"]; $pe = $rowOf["pe"]
    $fx = $rowOf["usdkrw"]; $br = $rowOf["brent"]
    $sf = $safeFreight

    # 한 줄 결론 제목: 오르거나 내리는 분야 이름을 그대로 쓴다. 예) "해상운임과 PP·PE 가격이 오르고 있습니다"
    # 해상운임과 부자재는 시장 가격이라 '오르고/내리고 있다', 내륙운송료는 고시 운임이라 '인상/인하가 예상된다'로 쓴다.
    # 오르거나 내리는 분야만 세면 '항목별로 다름', '상승 후 조정'인 분야가 빠져 "큰 변화가 없습니다"로 나갔다(2026-11-27).
    # 분야마다 [이어 쓰는 꼴, 끝맺는 꼴]을 만들어 둔다. 예) "해상운임은 항로마다 엇갈리고, PP·PE 가격은 오른 뒤 내리고 있습니다"
    $ups = @(); $downs = @(); $clauses = @()
    foreach ($pair in @(@{ k = "freight"; n = "해상운임"; split = "항로마다" }, @{ k = "packaging"; n = "PP·PE 가격"; split = "품목마다" })) {
        if (-not $tileOf.ContainsKey($pair.k)) { continue }
        $tt = $tileOf[$pair.k]
        if ($tt.tone -eq "up") { $ups += $pair.n } elseif ($tt.tone -eq "down") { $downs += $pair.n }
        $nm = "$($pair.n)$(Get-Josa $pair.n '은' '는')"
        $cl = switch ([string]$tt.word) {
            "상승"          { @("$nm 오르고", "$nm 오르고 있습니다") }
            "하락"          { @("$nm 내리고", "$nm 내리고 있습니다") }
            "항목별로 다름" { @("$nm $($pair.split) 엇갈리고", "$nm $($pair.split) 엇갈리고 있습니다") }
            "상승 후 조정"  { @("$nm 오른 뒤 내리고", "$nm 오른 뒤 내리고 있습니다") }
            "하락 후 반등"  { @("$nm 내린 뒤 오르고", "$nm 내린 뒤 오르고 있습니다") }
            "방향 전환"     { @("$nm 방향이 바뀌고", "$nm 방향이 바뀌고 있습니다") }
            default         { $null }
        }
        if ($cl) { $clauses += ,@($cl) }
    }
    function Join-Topic {
        param([string[]]$names, [string]$j1, [string]$j2)
        if ($names.Count -eq 2) { return "$($names[0])$(Get-Josa $names[0] '과' '와') $($names[1])$(Get-Josa $names[1] $j1 $j2)" }
        "$($names[0])$(Get-Josa $names[0] $j1 $j2)"
    }
    $sfVerdict = if ($sf -and $sf.base) { [string]$sf.base.verdict } else { "" }
    if (($clauses.Count - $ups.Count - $downs.Count) -gt 0) {
        # 엇갈림·상승 후 조정처럼 방향이 하나가 아닌 분야가 있으면 분야마다 한 마디씩 잇는다.
        $hlTone = "mixed"
        $hlTitle = if ($clauses.Count -ge 2) { "$($clauses[0][0]), $($clauses[1][1])" } else { [string]$clauses[0][1] }
    } elseif ($ups.Count -and $downs.Count) {
        $hlTone = "mixed"; $hlTitle = "$(Join-Topic $ups '은' '는') 오르고, $(Join-Topic $downs '은' '는') 내리고 있습니다"
    } elseif ($ups.Count) {
        $hlTone = "up"; $hlTitle = "$(Join-Topic $ups '이' '가') 오르고 있습니다"
    } elseif ($downs.Count) {
        $hlTone = "down"; $hlTitle = "$(Join-Topic $downs '이' '가') 내리고 있습니다"
    } elseif ($sfVerdict -eq "인상" -or $sfVerdict -eq "인하") {
        $hlTone = $(if ($sfVerdict -eq "인상") { "up" } else { "down" }); $hlTitle = "내륙운송료 ${sfVerdict}$(Get-Josa $sfVerdict '이' '가') 예상됩니다"
    } else {
        $hlTone = "flat"; $hlTitle = "운임과 부자재 가격에 큰 변화가 없습니다"
    }
    # 시장 가격은 오르는데 내륙운송료가 인하 예상이면(또는 그 반대) 결론 색은 '항목별로 다름'으로 둔다.
    if (($hlTone -eq "up" -and $sfVerdict -eq "인하") -or ($hlTone -eq "down" -and $sfVerdict -eq "인상")) { $hlTone = "mixed" }
    $hlText = @()
    if ($fr) {
        $hlText += (Get-TrendSentence $fr "부산→동남아 해상운임은")
        if (& $streakWorthy $fr) { $hlText += (Get-StreakSentence $fr $fr.short) }
    }
    if ($pp -and $pe -and $null -ne $pp.longPct -and $null -ne $pe.longPct) {
        $a = [double]$pp.longPct; $b = [double]$pe.longPct
        if ($pp.trend -eq $pe.trend -and ($pp.trend -eq "상승 후 조정" -or $pp.trend -eq "하락 후 반등")) {
            # 타일이 '상승 후 조정'인데 결론이 '3개월 동안 올랐습니다'로 끝나면 최근 흐름이 빠진다.
            $tail = if ($pp.trend -eq "상승 후 조정") { "올랐지만 최근 $($pp.shortLabel)은 내리고 있습니다" } else { "내렸지만 최근 $($pp.shortLabel)은 오르고 있습니다" }
            $pq = Format-PctPair $a $b
            $hlText += "PP·PE 가격은 $($pp.longLabel) 동안 각각 $($pq[0])%, $($pq[1])% $tail."
        }
        elseif ([math]::Abs($a) -lt 0.5 -and [math]::Abs($b) -lt 0.5) { $hlText += "PP·PE 가격은 3개월 동안 큰 변화가 없습니다." }
        elseif (($a -ge 0) -eq ($b -ge 0)) {
            # 둘 다 평소의 2.5배를 넘을 때만 '급등·급락'(작은 쪽 배수로 고른다).
            $rMin = if ($null -ne $pp.ratioL -and $null -ne $pe.ratioL) { [math]::Min([double]$pp.ratioL, [double]$pe.ratioL) } else { $null }
            $pq = Format-PctPair $a $b
            $hlText += "PP·PE 가격은 3개월 동안 각각 $($pq[0])%, $($pq[1])% $(Get-MoveVerb $a $rMin $false)."
            foreach ($pair in @(@{ r = $pp; n = "PP 가격" }, @{ r = $pe; n = "PE 가격" })) {
                $x = $pair.r
                if ($x.since -and (([double]$x.longPct -ge 0 -and $x.since.dir -eq "high") -or ([double]$x.longPct -lt 0 -and $x.since.dir -eq "low"))) {
                    $hlText += "$($pair.n)$(Get-Josa $pair.n '은' '는') $($x.since.text)."
                }
            }
        }
        else { $pq = Format-PctPair $a $b; $hlText += "PP 가격은 3개월 동안 $($pq[0])% $(if ($a -ge 0) { '올랐고' } else { '내렸고' }), PE 가격은 $($pq[1])% $(if ($b -ge 0) { '올랐습니다' } else { '내렸습니다' })." }
    }
    if ($sf -and $sf.base) {
        # 두 문장('…은 동결이 예상됩니다. 다만 … 인상이 예상됩니다')을 한 문장으로. 같은 해면 뒤 연도는 뺀다.
        $v1 = [string]$sf.base.verdict; $a1 = [string]$sf.window.applyLabel
        if ($sf.scenario -and $sf.scenario.trigger -and $sf.scenario.dDay -le 60) {
            $u = [DateTime]$sf.scenario.until
            $a2 = [string]$sf.scenario.trigger.applyLabel; $v2 = [string]$sf.scenario.trigger.verdict
            if ($a1.Length -gt 6 -and $a2.Length -gt 6 -and $a1.Substring(0, 5) -eq $a2.Substring(0, 5)) { $a2 = $a2.Substring(6) }
            # ${a1}분 처럼 중괄호로 감싼다. "$a1분" 은 PowerShell 이 '분'까지 변수 이름으로 읽어 빈칸이 됐다(2026-11-12).
            $p1 = if ($a1) { "${a1}분" } else { "다음 조정" }
            $p2 = if ($a2) { "${a2}분은" } else { "그다음 조정은" }
            if ($v2 -eq $v1) { $hlText += "내륙운송료는 $p1 $v1$(Get-Josa $v1 '이' '가') 예상되며, 유류세 인하가 $($u.Month)/$($u.Day)에 끝나도 $p2 $v2$(Get-Josa $v2 '으로' '로') 보입니다$($sf.refTag)." }
            else { $hlText += "내륙운송료는 $p1 $v1, $p2 유류세 인하가 $($u.Month)/$($u.Day)에 끝나면 $v2$(Get-Josa $v2 '이' '가') 예상됩니다$($sf.scenario.trigger.refTag)." }
        } else {
            $p1 = if ($a1) { "${a1}분" } else { "다음 조정" }
            $hlText += "내륙운송료는 $p1 $v1$(Get-Josa $v1 '이' '가') 예상됩니다$($sf.refTag)."
        }
    }
    # 환율과 유가는 각자 판정과 같은 기간으로 쓴다('참고로 …', '같은 기간 …'은 뺐다).
    if ($fx) { $hlText += (Get-TrendSentence $fx "원/달러 환율은") }
    if ($br) { $hlText += (Get-TrendSentence $br "국제유가(브렌트)는") }
    # 같은 기간 말을 한 번만(2026-12-14 표현 점검, 국내 시황 기사 참고). 결론이 '…은 3개월 동안 37% 올랐습니다. PP 가격은 3개월 동안 …
    # 원/달러 환율은 3개월 동안 … 국제유가(브렌트)는 3개월 동안 …'처럼 네 번 되풀이했다. 그 기간 문장이 셋 이상이면 기간을 맨 앞에 한 번 쓰고,
    # 같은 쪽으로 움직인 지표는 '부산→동남아 해상운임은 37%, PP 가격은 3.5% 올랐고'처럼 묶고, 다음 문장에만 '같은 기간'을 붙인다.
    # 기간이 다른 문장(최근 1개월, 연속 기록, 내륙운송료 예상)은 그 뒤에 둔다.
    function Join-PeriodText {
        param([string[]]$sents, [string]$period = "3개월 동안")
        $sents = @($sents | Where-Object { $_ })
        $inP = @($sents | Where-Object { $_.Contains(" $period ") })
        if ($inP.Count -lt 3) { return $sents }
        $rest = @($sents | Where-Object { -not $_.Contains(" $period ") })
        $merged = New-Object System.Collections.ArrayList
        foreach ($s in @($inP | ForEach-Object { $_.Replace(" $period ", " ") })) {
            if ($merged.Count) {
                $mp = [regex]::Match([string]$merged[$merged.Count - 1], '^(.+?[은는] [\d.,]+%) (올랐|내렸)습니다\.$')
                $ms = [regex]::Match($s, '^(.+?[은는] [\d.,]+%) (올랐|내렸)(.*)$')
                if ($mp.Success -and $ms.Success -and $mp.Groups[2].Value -eq $ms.Groups[2].Value) {
                    $merged[$merged.Count - 1] = "$($mp.Groups[1].Value), $($ms.Groups[1].Value) $($ms.Groups[2].Value)$($ms.Groups[3].Value)"
                    continue
                }
            }
            [void]$merged.Add($s)
        }
        $merged[0] = "$period $($merged[0])"
        if ($merged.Count -ge 2) { $merged[1] = "같은 기간 $($merged[1])" }
        @($merged) + $rest
    }
    # 이어지는 두 문장의 주어가 같으면 뒤 문장의 주어를 뺀다('상하이발 운임(SCFI)은 … 올랐습니다. 상하이발 운임(SCFI)이 3주째 …' → '… 3주째 …').
    function Remove-RepeatSubject {
        param([string[]]$sents)
        $out = @(); $prevSubj = ""
        foreach ($s in @($sents | Where-Object { $_ })) {
            $m = [regex]::Match([string]$s, '^(.+?)(은|는|이|가) ')
            $subj = if ($m.Success) { $m.Groups[1].Value } else { "" }
            if ($subj -and $subj -eq $prevSubj) { $out += $s.Substring($m.Length) } else { $out += $s }
            $prevSubj = $subj
        }
        $out
    }
    # 결론 문단이 이미 말한 지표(메일의 주목할 점에서 같은 문장을 되풀이하지 않는 데 쓴다)
    $hlIds = @(@($fr, $pp, $pe, $fx, $br) | Where-Object { $_ } | ForEach-Object { [string]$_.id })
    $opsSummary | Add-Member -NotePropertyName headlineIds -NotePropertyValue $hlIds -Force
    $opsSummary | Add-Member -NotePropertyName headline -NotePropertyValue ([PSCustomObject]@{ tone = $hlTone; title = $hlTitle; text = ((Join-PeriodText @($hlText)) -join " ") }) -Force

    # 브리핑(요약판 [자세히], 주간 보고): 분야별 두세 문장.
    $brief = New-Object System.Collections.ArrayList
    function Add-Brief { param([string]$label, [string]$text) if ($text) { [void]$brief.Add([PSCustomObject]@{ label = $label; text = $text }) } }
    # 값 표시(Format-PriceValue 는 스크립트 뒤쪽에 있어 여기서 부를 수 없다). 1,000 이상은 정수, 그 아래는 소수 둘째 자리까지.
    $fmtV = {
        param($r)
        $d = [double]$r.value
        $txt = if ([math]::Abs($d) -ge 1000) { $d.ToString("N0") } else { (("{0:N2}" -f $d) -replace '0+$', '') -replace '\.$', '' }
        "$($r.currency)$txt"
    }
    $posTxt = { param($r)
        if ($r.since) { " 지금 값은 $($r.since.text)." }
        elseif ($r.band -eq "최고" -or $r.band -eq "최저" -or $r.band -eq "상단" -or $r.band -eq "하단") { " 지금 값은 $($r.position)입니다." } else { "" } }
    $ratioTxt = { param($r) $x = Get-RatioSentence $r "long"; if ($x) { " $x" } else { "" } }
    $t1 = @()
    if ($fr) {
        # 값과 변화를 한 문장으로(2026-12-14 표현 점검: '…$1,639입니다. 이 운임은 3개월 동안 37% 올랐습니다.'처럼 끊겼음). 단위는 '40피트'.
        $frName = if ([string]$fr.id -eq "kcci-sea") { "부산→동남아 운임은 40피트 컨테이너 1개에" } else { "$($fr.short)$(Get-Josa $fr.short '은' '는')" }
        $frVal = & $fmtV $fr
        $frMv = Get-MoveSentence $fr "이 운임은" $false
        if ($frMv -match '^이 운임은 (.+)$') { $t1 += "$frName $frVal$(Get-JosaRo $frVal) $($matches[1])$(& $ratioTxt $fr)$(& $posTxt $fr)" }
        else { $t1 += "$frName ${frVal}입니다."; $t1 += $frMv + (& $ratioTxt $fr) + (& $posTxt $fr) }
    }
    $sc = $rowOf["scfi"]
    if ($sc -and $null -ne $sc.longPct -and [string]$fr.id -ne "scfi") { $t1 += (Get-MoveSentence $sc "상하이발 운임(SCFI)은") }
    # 주간 운임지수의 연속 기록(두 줄까지). 예) "부산발 운임 종합(KCCI)이 3주째 큰 변화가 없습니다."
    $streakTxt = @(foreach ($id in @("kcci-sea", "kcci", "scfi", "drybulk")) {
        $x = $rowOf[$id]
        if ($x -and $x.streak -and $x.streak.text -and ($x.streak.count -ge 3 -or $x.streak.count -eq 1)) { Get-StreakSentence $x $x.short }
    })
    $t1 += @($streakTxt | Select-Object -First 2)
    Add-Brief "해상운임" ((Remove-RepeatSubject @($t1 | Where-Object { $_ })) -join " ")
    if ($sf -and $sf.base) {
        $t2 = @()
        if ($sf.applied -and $sf.applied.since) {
            $since = [DateTime]$sf.applied.since
            $appliedRow = @($sf.history | Where-Object { [string]$_.effective -eq [string]$sf.applied.since })[0]
            if ($appliedRow -and ($nowKst.Date - $since).Days -le 31) { $t2 += "$($since.Month)/$($since.Day)부터 $($appliedRow.verdict)된 운임이 적용되고 있습니다." }
        }
        if ($sf.pending -and $sf.pending.effective) {
            $pe2 = [DateTime]$sf.pending.effective
            if ($pe2 -ge $nowKst.Date) { $t2 += "$($pe2.Month)/$($pe2.Day)부터 $($sf.pending.verdict)된 운임이 적용됩니다." }
        }
        $gap = [math]::Round([math]::Abs([double]$sf.base.diff))
        $t2 += "다음 조정($($sf.window.applyLabel)분)은 $($sf.base.verdict)$(Get-Josa $sf.base.verdict '이' '가') 예상됩니다$($sf.refTag)."
        $t2 += "산정 기간 경유 평균이 기준보다 약 ${gap}원 $(if ([double]$sf.base.diff -ge 0) { '높아' } else { '낮아' }) 조정 기준(±$($sf.threshold)원) $(if ([math]::Abs([double]$sf.base.diff) -ge [double]$sf.threshold) { '밖에' } else { '안에' }) 있습니다."
        if ($null -ne $sf.base.downAt) { $t2 += "남은 기간 경유 평균이 $(Format-Won $sf.base.downAt)원 이하로 내려가야 인하 기준에 닿습니다." }
        if (-not $sf.window.inNotice) { $t2 += "지금 고시에는 이 기간의 유가연동 조항이 없어 같은 규칙을 적용한 참고 판정이며, 2027년 2월 이후 운임은 새 고시로 정합니다." }
        if ($sf.scenario -and $sf.scenario.trigger) {
            $u = [DateTime]$sf.scenario.until
            $t2 += "유류세 인하가 $($u.Month)/$($u.Day)에 끝나면 $($sf.scenario.trigger.applyLabel)분은 $($sf.scenario.trigger.verdict)$(Get-Josa $sf.scenario.trigger.verdict '이' '가') 예상됩니다$($sf.scenario.trigger.refTag)."
        }
        Add-Brief "내륙운송료" ($t2 -join " ")
    }
    $t3 = @()
    $samePos = $pp -and $pe -and -not $pp.since -and -not $pe.since -and (& $posTxt $pp) -and ([string]$pp.position -eq [string]$pe.position)
    foreach ($pair in @(@{ r = $pp; n = "PP" }, @{ r = $pe; n = "PE" })) {
        $r = $pair.r
        if (-not $r) { continue }
        $won = if ($r.krw) { "톤당 약 $([math]::Round([double]$r.krw / 10000).ToString('N0'))만 원($(& $fmtV $r))" } else { (& $fmtV $r) }
        $mv = if ($null -ne $r.longPct) { Get-PctMove $r 'long' $false } else { "" }
        # '…183만 원(¥9,251)입니다. 3개월 동안 3.5% 올랐습니다.' → '…183만 원(¥9,251)으로 3개월 동안 3.5% 올랐습니다.'(2026-12-14)
        $t3 += if ($mv) { "$($pair.n) 가격은 $won$(Get-JosaRo $won) $mv$(& $ratioTxt $r)$(if ($samePos) { '' } else { & $posTxt $r })" }
            else { "$($pair.n) 가격은 ${won}입니다.$(if ($samePos) { '' } else { & $posTxt $r })" }
    }
    if ($samePos) { $t3 += "두 가격 모두 $($pp.position)입니다." }
    # 국내 수지 물가지수(한국은행, 월간)의 전월 대비: 국내에 얼마나 반영됐는지. 같은 달에 같은 쪽으로 움직였으면 한 문장으로 묶는다.
    $ppiRows = @(foreach ($pair in @(@{ id = "ppi-pp-resin"; n = "국내 PP 수지"; k = "PP" }, @{ id = "ppi-pe-resin"; n = "국내 PE 수지"; k = "PE" })) {
        $c = @($priceCards | Where-Object { [string]$_.id -eq $pair.id })[0]
        if (-not $c -or @($c.points).Count -lt 2) { continue }
        $cp = @($c.points)
        $m = [double]$cp[-1].value / [double]$cp[-2].value * 100 - 100
        $mon = if ([string]$cp[-1].label -match '^\d{4}-(\d{2})$') { "$([int]$matches[1])월" } else { [string]$cp[-1].label }
        [PSCustomObject]@{ n = $pair.n; k = $pair.k; m = $m; mon = $mon }
    })
    $ppiWord = { param($m) if ($m -gt 0) { '올랐습니다' } else { '내렸습니다' } }
    if ($ppiRows.Count -eq 2 -and $ppiRows[0].mon -eq $ppiRows[1].mon -and [math]::Abs($ppiRows[0].m) -ge 0.05 -and [math]::Abs($ppiRows[1].m) -ge 0.05 -and ([math]::Sign($ppiRows[0].m) -eq [math]::Sign($ppiRows[1].m))) {
        $t3 += "국내 PP·PE 수지 물가지수는 $($ppiRows[0].mon)에 전월보다 각각 $([math]::Abs($ppiRows[0].m).ToString('0.0'))%, $([math]::Abs($ppiRows[1].m).ToString('0.0'))% $(& $ppiWord $ppiRows[0].m)."
    } else {
        foreach ($x in $ppiRows) {
            $t3 += if ([math]::Abs($x.m) -lt 0.05) { "$($x.n) 물가지수는 $($x.mon)에 전월과 같습니다." }
                else { "$($x.n) 물가지수는 $($x.mon)에 전월보다 $([math]::Abs($x.m).ToString('0.0'))% $(& $ppiWord $x.m)." }
        }
    }
    Add-Brief "부자재" ($t3 -join " ")
    $t4 = @()
    # '1,319원입니다. 3개월 동안 …' → '1,319원으로 3개월 동안 …'(2026-12-14)
    if ($fx) { $fxV = "$([math]::Round([double]$fx.value).ToString('N0'))원"; $t4 += if ($null -ne $fx.longPct) { "원/달러 환율은 $fxV$(Get-JosaRo $fxV) $(Get-PctMove $fx 'long' $true)" } else { "원/달러 환율은 ${fxV}입니다." } }
    if ($br) { $brV = "배럴당 $(& $fmtV $br)"; $t4 += if ($null -ne $br.longPct) { "국제유가(브렌트)는 $brV$(Get-JosaRo $brV) $(Get-PctMove $br 'long' $true)" } else { "국제유가(브렌트)는 ${brV}입니다." } }
    $dsl = $rowOf["D047"]
    if ($dsl -and $null -ne $dsl.value) { $t4 += "국내 경유는 리터당 $([math]::Round([double]$dsl.value).ToString('N0'))원입니다." }
    Add-Brief "환율·유가" ($t4 -join " ")
    # 일정: 매주 반복되는 지수 발표는 빼고 한 달 안 정책 일정만.
    $soon = @($schedule | Where-Object { $_.kind -ne "발표" -and $_.dDay -ge 0 -and $_.dDay -le 31 } | Sort-Object date | Select-Object -First 3)
    $schT = @()
    if ($soon.Count) {
        $schT += "$((@($soon | ForEach-Object { $d = [DateTime]$_.date; "$($d.Month)/$($d.Day)($($dowKo[[int]$d.DayOfWeek])) $($_.title)" })) -join ', ')입니다."
    }
    if ($typhoon -and @($typhoon.active).Count -gt 0) {
        $tn = (@($typhoon.active | ForEach-Object { $_.name }) -join ", ")
        $schT += "입고 항로에 태풍 $tn$(Get-Josa $tn '이' '가') 있습니다."
    }
    Add-Brief "일정" ($schT -join " ")
    $opsSummary | Add-Member -NotePropertyName brief -NotePropertyValue @($brief) -Force
}

$scheduleJson = ConvertTo-Json -InputObject @($schedule) -Depth 3 -Compress
if (-not $scheduleJson -or $scheduleJson -eq "null") { $scheduleJson = "[]" }

$scfiSort = Get-CardSort "scfi"
$laneSort = Get-CardSort "ccfi-lanes"
$sfSort = Get-CardSort "safe-freight"
if ($safeFreight -and $config.cardAbout.'safe-freight') {
    $safeFreight | Add-Member -NotePropertyName about -NotePropertyValue $config.cardAbout.'safe-freight' -Force
}
if ($scfi -and $config.cardAbout.scfi) {
    $scfi | Add-Member -NotePropertyName about -NotePropertyValue $config.cardAbout.scfi -Force
}
# The lane card is one card built from several series, so its text is keyed by the card rather
# than by any single lane id.
$laneAbout = $config.cardAbout.'ccfi-lanes'

# Attach "왜 움직였나" headlines to each price card - shown in the detail popup, so a move on
# the chart can be read against what was reported around it rather than left unexplained.
Write-Host "Fetching price driver news..."
# 이 아래에서 부를 뉴스 검색 전부 - 가격 카드, SCFI, 수급 뉴스 - 를 먼저 동시에 받아 둔다.
$newsQueries = @(
    foreach ($c in $priceCards) { if ($c.newsQuery) { $c.newsQuery } else { $config.priceNewsQueries.($c.id) } }
    if ($scfi) { $config.priceNewsQueries.scfi }
    if ($safeFreight) { $config.priceNewsQueries.'safe-freight' }
    foreach ($mat in $config.materials) { $mat.NewsQueries }
)
Invoke-Prefetch -urls @($newsQueries | Where-Object { $_ } | ForEach-Object { Get-NewsUri -query $_ })

foreach ($c in $priceCards) {
    $q = $c.newsQuery
    if (-not $q) { $q = $config.priceNewsQueries.($c.id) }
    if (-not $q) { continue }
    Write-Host "  - $($c.displayName)"
    $driverNews = @(Get-NewsHeadlines -query $q -max 5)
    $c | Add-Member -NotePropertyName news -NotePropertyValue $driverNews -Force
    if (-not $script:newsFromPrefetch) { Start-Sleep -Milliseconds 300 }
}
if ($scfi) {
    $q = $config.priceNewsQueries.scfi
    if ($q) {
        Write-Host "  - $($scfi.displayName)"
        $scfi | Add-Member -NotePropertyName news -NotePropertyValue @(Get-NewsHeadlines -query $q -max 5) -Force
    }
}
if ($safeFreight) {
    $q = $config.priceNewsQueries.'safe-freight'
    if ($q) {
        Write-Host "  - $($safeFreight.displayName)"
        $safeFreight | Add-Member -NotePropertyName news -NotePropertyValue @(Get-NewsHeadlines -query $q -max 5) -Force
    }
}


# 왜 움직였나. Perplexity·구글 금융의 시장 요약처럼 지금 주목할 점의 가격·흐름 줄 아래에 그 지표 카드의 최근 7일 안
# 기사 제목을 하나 붙인다(주간 지표가 많아 7일로 본다). 이미 받은 카드 뉴스를 쓰므로 AI 를 부르지 않는다.
# 한 지표에는 맨 위 줄에만 붙이고, 같은 기사가 두 줄에 붙지 않게 한다.
if ($opsSummary) {
    $hlNewsCut = $nowKst.Date.AddDays(-7).ToString("yyyy-MM-dd")
    $hlSeenId = @{}
    $hlSeenLink = @{}
    foreach ($h in @($opsSummary.highlights)) {
        if (-not $h.id -or $hlSeenId.ContainsKey([string]$h.id)) { continue }
        $hlSeenId[[string]$h.id] = $true
        $src = if ($h.id -eq "scfi") { $scfi } elseif ($h.id -eq "safe-freight") { $safeFreight } else { @($priceCards | Where-Object { [string]$_.id -eq [string]$h.id })[0] }
        if (-not $src -or -not $src.news) { continue }
        # 해상운임 44% 상승 줄에 'KCCI 2주 연속 보합세', PE 하락 줄에 '中企 수출 역대 최대…' 기사가 붙었다(2026-11-11).
        # 제목에 그 지표의 검색어(가격·시세 같은 흔한 말 제외)가 하나는 있어야 하고, 줄의 방향과 반대 말이 있으면 거른다.
        $q = if ($src.newsQuery) { [string]$src.newsQuery } else { [string]$config.priceNewsQueries.([string]$h.id) }
        $kw = @($q -split '\s+' | Where-Object { $_ -and $_.Length -ge 2 -and @("가격", "시세", "동향", "전망", "뉴스", "국제", "국내") -notcontains $_ })
        # 줄이 말하는 방향과 같은 말(오름: 상승·급등…, 내림: 하락·급락…)이 제목에 있어야 '왜 움직였나'가 된다.
        # 시장 조사 보고서 홍보('…시장 2035년 전망: … - 뉴스 및 통계')는 방향과 상관없이 거른다.
        $opp = if ($h.dir -gt 0) { '하락|급락|약세|내림|떨어|보합|주춤|둔화' } elseif ($h.dir -lt 0) { '상승|급등|강세|오름|올라|보합|반등|치솟' } else { '' }
        $same = if ($h.dir -gt 0) { '상승|급등|강세|오름|오른|올라|최고|치솟|인상|뛰' } elseif ($h.dir -lt 0) { '하락|급락|약세|내림|내린|내려|떨어|최저|인하|하향' } else { '' }
        $nw = @($src.news | Where-Object {
            $_ -and $_.title -and [string]$_.date -ge $hlNewsCut -and -not $hlSeenLink.ContainsKey([string]$_.link) -and
            (-not $opp -or [string]$_.title -notmatch $opp) -and (-not $same -or [string]$_.title -match $same) -and
            ([string]$_.title -notmatch '\d{4}년 전망|시장 규모|뉴스 및 통계|CAGR|연평균 성장') -and
            ($kw.Count -eq 0 -or (Test-TitleHasAny ([string]$_.title) $kw)) })[0]
        if (-not $nw) { continue }
        $hlSeenLink[[string]$nw.link] = $true
        $h | Add-Member -NotePropertyName news -NotePropertyValue ([PSCustomObject]@{ title = [string]$nw.title; link = [string]$nw.link; source = [string]$nw.source; date = [string]$nw.date }) -Force
    }
}

Write-Host "Fetching material news..."
$materials = @(foreach ($mat in $config.materials) {
    Write-Host "  - $($mat.DisplayName)"
    Get-MaterialSnapshot $mat
})

if ($weather.Count -eq 0 -and -not $holiday -and -not $typhoon -and $materials.Count -eq 0) {
    throw "모든 데이터 소스 fetch가 실패했습니다 - 이전 대시보드를 유지하기 위해 중단합니다."
}

# Every JSON below lands inside a <script> block, where the HTML parser ends the block at the
# first "</script>" even inside a JS string. Windows PowerShell escapes < on its own; pwsh on the
# runner does not, so a headline carrying that text would blank the whole page. "<\/" is the same
# string to JSON and never closes a tag.
function ConvertTo-JsonOrNull {
    param($InputObject, $Depth = 6)
    if ($null -eq $InputObject) { return "null" }
    $json = ConvertTo-Json -InputObject $InputObject -Depth $Depth
    if ($null -eq $json -or $json -eq "") { return "null" }
    return $json.Replace("</", "<\/")
}

$weatherJson = ConvertTo-JsonOrNull -InputObject @($weather) -Depth 6
$holidayJson = ConvertTo-JsonOrNull -InputObject $holiday -Depth 4
$foreignHolidaysJson = ConvertTo-JsonOrNull -InputObject @($foreignHolidays) -Depth 3
$typhoonJson = ConvertTo-JsonOrNull -InputObject $typhoon -Depth 4

# Seasonality is a 47-year statistic, not a daily reading, so it ships as a file rather than
# a fetch - IBTrACS is a 109MB CSV and re-deriving the same table every morning would be a
# lot of bandwidth to arrive at yesterday's answer. Regenerate it when a season's worth of
# new storms is worth folding in; the numbers move slowly.
$climatologyJson = "null"
$climPath = Join-Path $root "typhoon-climatology.json"
if (Test-Path $climPath) {
    $climatologyJson = (Get-Content -Path $climPath -Raw -Encoding UTF8).Trim()
} else {
    Write-Warning "typhoon-climatology.json 없음 - 계절성 표시를 건너뜁니다."
}
$pricesJson = ConvertTo-JsonOrNull -InputObject @($priceCards) -Depth 6
$scfiJson = ConvertTo-JsonOrNull -InputObject $scfi -Depth 4
$sseLanesJson = ConvertTo-JsonOrNull -InputObject @($sseLanes) -Depth 4
$laneAboutJson = ConvertTo-JsonOrNull -InputObject $laneAbout -Depth 2
$sortsJson = ConvertTo-Json -InputObject ([PSCustomObject]@{ scfi = $scfiSort; lanes = $laneSort; safeFreight = $sfSort; fuel = (Get-CardSort "D047"); kcl = (Get-CardSort "kcl"); kcciLanes = (Get-CardSort "kcci-lanes"); chokepoints = (Get-CardSort "chokepoints") }) -Depth 2 -Compress
Write-Host "Fetching 주요 해협 통항(IMF PortWatch)..."
$chokepoints = @(if ($config.chokepoints) { Get-Chokepoints $config.chokepoints })
$chokeJson = if ($chokepoints.Count) { ConvertTo-Json -InputObject @($chokepoints) -Depth 5 -Compress } else { "[]" }
$cardGroupsJson = ConvertTo-Json -InputObject @(@($cardGroups | ForEach-Object { [PSCustomObject]@{ title = [string]$_.title } })) -Depth 3 -Compress
if (-not $cardGroupsJson -or $cardGroupsJson -eq "null") { $cardGroupsJson = "[]" }
$safeFreightJson = ConvertTo-JsonOrNull -InputObject $safeFreight -Depth 8
$hasFuelKey = if ($env:OPINET_API_KEY) { "true" } else { "false" }
# A failed KCl fetch used to just not append a card, so the page came back one card shorter
# with nothing saying so - indistinguishable from "we never tracked potash". Say it instead.
$hasKcl = if ($kcl) { "true" } else { "false" }
# 구글 뉴스가 막혀 뉴스가 한 건도 없는 날. 뉴스 때문에 가격·날씨·태풍까지 그날 갱신을 멈출 이유는
# 없으므로 뉴스 칸에 안내만 띄우고 배포한다. 막힌 기록 없이 0건이면(읽어 오는 부분 고장) 아래 점검이 막는다.
$newsOutage = (@($materials | ForEach-Object { $_.news } | Where-Object { $_ }).Count -eq 0) -and ($script:newsThrottleFails -gt 0)
if ($newsOutage) {
    Write-Warning "구글 뉴스 응답 없음 - 오늘은 뉴스 없이 배포합니다."
    if ($env:CI) { Write-Host "::warning::구글 뉴스가 응답하지 않아 오늘은 뉴스 없이 배포합니다" }
}
$materialsJson = ConvertTo-JsonOrNull -InputObject @($materials) -Depth 6
$opsSummaryJson = ConvertTo-JsonOrNull -InputObject $opsSummary -Depth 6
$fxCalcJson = ConvertTo-JsonOrNull -InputObject $fxCalc -Depth 5
$fetchedAt = $nowKst.ToString("yyyy-MM-ddTHH:mm:ss") + "+09:00"

$template = Get-Content -Path (Join-Path $root "template.html") -Raw -Encoding UTF8
$output = $template.Replace("__WEATHER_JSON__", $weatherJson).Replace("__HOLIDAY_JSON__", $holidayJson).Replace("__FOREIGN_HOLIDAYS_JSON__", $foreignHolidaysJson).Replace("__TYPHOON_JSON__", $typhoonJson).Replace("__CLIMATOLOGY_JSON__", $climatologyJson).Replace("__PRICES_JSON__", $pricesJson).Replace("__SCFI_JSON__", $scfiJson).Replace("__SSE_LANES_JSON__", $sseLanesJson).Replace("__LANE_ABOUT_JSON__", $laneAboutJson).Replace("__CARD_SORTS_JSON__", $sortsJson).Replace("__CARD_GROUPS_JSON__", $cardGroupsJson).Replace("__SCHEDULE_JSON__", $scheduleJson).Replace("__CHART_EVENTS_JSON__", $chartEventsJson).Replace("__NEXT_RELEASE_JSON__", $nextReleaseJson).Replace("__SAFE_FREIGHT_JSON__", $safeFreightJson).Replace("__HAS_FUEL_KEY__", $hasFuelKey).Replace("__HAS_KCL__", $hasKcl).Replace("__MATERIALS_JSON__", $materialsJson).Replace("__OPS_SUMMARY_JSON__", $opsSummaryJson).Replace("__FX_CALC_JSON__", $fxCalcJson).Replace("__NEWS_OUTAGE__", $(if ($newsOutage) { "true" } else { "false" })).Replace("__CHOKEPOINTS_JSON__", $chokeJson).Replace("__FETCHED_AT__", $fetchedAt)

$outPath = Join-Path $root "dashboard.html"
Set-Content -Path $outPath -Value $output -Encoding UTF8

Write-Host "Dashboard updated: $outPath"
if (-not $env:CI) {
    Start-Process $outPath
}

