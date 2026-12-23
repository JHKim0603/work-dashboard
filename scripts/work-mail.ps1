# work-mail.ps1 - Update-WorkDashboard.ps1 이 점(.)으로 불러 쓰는 메일 부분(2026-12-04, 점검 뒤 4번 구조 정리로 본 파일에서 나눔).
# 혼자 실행하지 않는다. 변수와 함수는 본 파일과 같은 범위에 있고, 파일 경로는 본 파일의 $root 를 쓴다.

# --- Email summary -----------------------------------------------------------------
# Surfaced rather than silent: if this drops to zero for a long stretch the filter has
# probably stopped matching what the farms now publish, and that is worth noticing.
if ($spamBlocked -gt 0) { Write-Host "스팸 헤드라인 ${spamBlocked}건 차단됨" }

Write-Host "Building email summary..."

$dayNames = @("일", "월", "화", "수", "목", "금", "토")
$emailDateStr = "{0}년 {1}월 {2}일 ({3})" -f $nowKst.Year, $nowKst.Month, $nowKst.Day, $dayNames[[int]$nowKst.DayOfWeek]

# Headlines, outlets and links come from whoever Google News indexed: an & or < in one is markup
# once it is pasted into the mail, and a quote in a link ends the href early.
function Get-HtmlText {
    param($text)
    [System.Net.WebUtility]::HtmlEncode([string]$text)
}

function Get-AdvisoryHtml {
    param($advisories)
    if (-not $advisories -or $advisories.Count -eq 0) { return "" }
    ($advisories | ForEach-Object {
        $color = if ($_.tone -eq "danger") { "#b3221f" } else { "#a15c00" }
        "<span style='display:inline-block;margin-right:8px;color:$color;font-weight:700;'>⚠ $($_.text)</span>"
    }) -join ""
}

$weatherRowsHtml = foreach ($w in $weather) {
    $curAdvisoryHtml = Get-AdvisoryHtml $w.advisories
    # The forecast used to be seven 11px grey sentences that ran together; as aligned columns
    # the same data can be read down a single axis instead of parsed line by line.
    # 메일은 3일까지(7일 표가 메일 길이만 늘렸다). 7일 예보는 대시보드에 있다.
    $dayRows = foreach ($d in @($w.days | Select-Object -First 3)) {
        $dAdvisoryHtml = Get-AdvisoryHtml $d.advisories
        $dateStr = Format-DateOnly $d.date
        [DateTime]$parsedDay = Get-Date
        $dow = if ([DateTime]::TryParse($dateStr, [ref]$parsedDay)) { $dayNames[[int]$parsedDay.DayOfWeek] } else { "" }
        # 날짜는 '12/14(월)' 꼴(공통 규칙 4, 2026-12-14 표현 점검: 전에는 '12-14 (월)'). Format-MailMd 는 이 아래에 있어 여기서 만든다.
        $md = if ($dow) { "$($parsedDay.Month)/$($parsedDay.Day)($dow)" } elseif ($dateStr.Length -ge 10) { $dateStr.Substring(5) } else { $dateStr }
        $isWeekend = $dow -eq "토" -or $dow -eq "일"
        $dayColor = if ($isWeekend) { "#b3221f" } else { "#3d3b37" }
        # Only call out rain worth planning around - colouring every row defeats the purpose.
        $rainColor = if ([int]$d.chanceOfRain -ge 60) { "#2a78d6" } else { "#898781" }
        $rainWeight = if ([int]$d.chanceOfRain -ge 60) { "700" } else { "400" }
        @"
<tr>
  <td style="padding:4px 8px 4px 0;white-space:nowrap;color:$dayColor;font-weight:600;">$md</td>
  <td style="padding:4px 8px 4px 0;color:#52514e;">$($d.desc)</td>
  <td style="padding:4px 8px 4px 0;white-space:nowrap;color:#0b0b0b;font-weight:600;">$($d.minC)° / $($d.maxC)°</td>
  <td style="padding:4px 8px 4px 0;white-space:nowrap;color:$rainColor;font-weight:$rainWeight;">☂ $($d.chanceOfRain)%</td>
  <td style="padding:4px 0;">$dAdvisoryHtml</td>
</tr>
"@
    }
    @"
<tr>
  <td style="padding:14px 16px;border-bottom:1px solid #e1e0d9;">
    <div style="font-weight:700;font-size:13.5px;color:#0b0b0b;">$($w.displayName)</div>
    <div style="margin-top:5px;">
      <span style="font-size:20px;font-weight:700;color:#0b0b0b;">$($w.tempC)°C</span>
      <span style="font-size:12px;color:#52514e;">$($w.desc), 체감 $($w.feelsLikeC)°, 습도 $($w.humidity)%</span>
    </div>
    <div style="margin-top:3px;">$curAdvisoryHtml</div>
    <table style="width:100%;border-collapse:collapse;font-size:12px;margin-top:8px;">$($dayRows -join "")</table>
    $(if ($w.seaNote) { "<div style='margin-top:6px;font-size:12.5px;color:#52514e;line-height:1.5;'>🌊 $($w.seaNote)</div>" })
  </td>
</tr>
"@
}

# Vietnam/China blocks starting within 30 days (or under way). Further out they are planning
# material, which the page lists; the mail is for what touches this month's shipments.
$foreignSoon = @($foreignHolidays | Where-Object { $_.dDay -le 30 })

$policySoon = @($schedule | Where-Object { $_.kind -ne "발표" -and $_.dDay -le 14 })
# --- 메일 모양 하나로(2026-11-13) ---------------------------------------------------------------
# 상자는 모두 흰 바탕, 회색 테두리, 둥근 모서리. 상태를 알릴 때만 왼쪽 굵은 선에 색을 쓴다(빨강 경보, 주황 주의, 초록 이상 없음).
# 구역 제목은 상자 밖 같은 자리에 같은 글씨로 두고, 이름과 순서는 대시보드 화면의 구역(핵심 지표, 날씨·일정·태풍, 수급 뉴스)과 같다.
# 예전에는 연휴 파랑, 태풍 빨강·초록, 눈여겨볼 기사 분홍 바탕에 구역 제목이 상자 안팎으로 섞여 있었다.
$mailCard = "background:#ffffff;border:1px solid #e1e0d9;border-radius:8px;padding:13px 15px;"
$mailSub = "font-size:13.5px;font-weight:700;color:#0b0b0b;"
# '2026-12-25' → '12/25(금)'. 메일 날짜를 화면과 같은 꼴로.
function Format-MailMd {
    param([string]$d)
    $dt = [DateTime]::MinValue
    if (-not [DateTime]::TryParseExact($d.Substring(0, [math]::Min(10, $d.Length)), "yyyy-MM-dd", [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::None, [ref]$dt)) { return $d }
    "$($dt.Month)/$($dt.Day)($(@('일', '월', '화', '수', '목', '금', '토')[[int]$dt.DayOfWeek]))"
}
function Format-MailRange {
    param([string]$a, [string]$b)
    if (-not $b -or $a -eq $b) { return (Format-MailMd $a) }
    "$(Format-MailMd $a)~$(Format-MailMd $b)"
}

$holidayHtml = ""
if ($holiday -or $foreignSoon.Count -gt 0 -or $policySoon.Count -gt 0) {
    $krHtml = ""
    if ($holiday) {
        $names = ($holiday.holidayNames | Select-Object -Unique) -join ", "
        $dDayText = if ($holiday.dDay -eq 0) { "오늘부터" } else { "D-$($holiday.dDay)" }
        $krHtml = @"
  <div style="$mailSub">가장 빠른 연휴: $(Format-MailRange $holiday.startDate $holiday.endDate), $($holiday.days)일($dDayText)</div>
  <div style="font-size:12px;color:#52514e;margin-top:4px;">$names</div>
"@
    }
    $fRows = foreach ($f in $foreignSoon) {
        $dText = if ($f.dDay -le 0) { "진행 중" } else { "D-$($f.dDay)" }
        $fLen = if ([int]$f.days -gt 1) { "$($f.days)일, " } else { "" }
        # '1/1(금)(D-18)'처럼 괄호를 붙여 쓰지 않고 쉼표로 잇는다(공통 규칙 3, 2026-12-14 표현 점검).
        "<div style='font-size:12.5px;color:#3d3b37;margin-top:4px;'><b>$($f.country) $($f.name)</b> $(Format-MailRange $f.startDate $f.endDate), $fLen$dText <span style='color:#898781;'>$($f.impact)</span></div>"
    }
    $fHtml = if ($fRows) { "<div style='margin-top:10px;padding-top:9px;border-top:1px solid #e1e0d9;font-size:12px;font-weight:700;color:#6e6c66;'>베트남·중국 휴무(30일 안)</div>$($fRows -join '')" } else { "" }
    $pRows = foreach ($e in $policySoon) {
        $ed = [DateTime]$e.date
        "<div style='font-size:12.5px;color:#3d3b37;margin-top:4px;'><b>$(Format-MailMd $ed.ToString('yyyy-MM-dd'))</b> $($e.title) (D-$($e.dDay))</div>"
    }
    if ($pRows) { $fHtml += "<div style='margin-top:10px;padding-top:9px;border-top:1px solid #e1e0d9;font-size:12px;font-weight:700;color:#6e6c66;'>다가오는 일정(14일 안)</div>$($pRows -join '')" }
    $holidayHtml = @"
<div style="margin:0 0 10px;$mailCard">
$krHtml
  $fHtml
</div>
"@
}

function Format-TyphoonSeverity {
    # GDACS answers in English prose ("Tropical Storm (maximum wind speed of 213 km/h)"), which
    # in a Korean digest was both the longest line in the alert and the least scannable.
    param($text)
    if (-not $text) { return "" }
    $wind = if ($text -match '(\d+(?:\.\d+)?)\s*km/h') { "최대풍속 $($matches[1])km/h" } else { "" }
    $kind = switch -Regex ($text) {
        'Severe Tropical'           { "강한 열대폭풍"; break }
        'Tropical Depression'       { "열대저압부"; break }
        'Tropical Storm'            { "열대폭풍"; break }
        'Typhoon|Hurricane|Cyclone' { "태풍"; break }
        default                     { "" }
    }
    $parts = @(@($kind, $wind) | Where-Object { $_ })
    if ($parts.Count -eq 0) { return $text }
    $parts -join ", "
}

function Format-AlertLevel {
    param($level)
    switch ([string]$level) { "Red" { "빨강(높음)" } "Orange" { "주황(중간)" } "Green" { "초록(낮음)" } default { [string]$level } }
}

function Get-TyphoonBadge {
    param($impact)
    $bg = if ($impact -eq "direct") { "#b3221f" } else { "#c2410c" }
    $label = if ($impact -eq "direct") { "직접" } else { "항로" }
    "<span style='background:$bg;color:#ffffff;font-size:12px;font-weight:700;padding:2px 7px;'>$label</span>"
}

function Get-TyphoonWhere {
    # A route-impact storm is flagged for where it passed relative to the transshipment ports
    # Vietnamese cargo moves through, so printing its Vietnam distance instead - 1,223km for
    # SAUDEL-26 - made the alert read as "why am I being told this?". Report the distance that
    # actually triggered the flag.
    param($t)
    if ($t.impact -eq "direct") { return "$($t.nearestHub) $($t.distanceKm)km" }
    $parts = @()
    if ($t.crossesScs) { $parts += "남중국해 항로 통과" }
    if ($t.nearestPort) { $parts += "$($t.nearestPort) $($t.portDistanceKm)km" }
    if ($parts.Count -eq 0) { return "$($t.nearestHub) $($t.distanceKm)km" }
    $parts -join ", "
}

$typhoonHtml = ""
if ($typhoon) {
    # The old history list was six near-identical grey sentences that outweighed the one line
    # that mattered. As a table the columns line up, so it scans as reference material.
    # 최근 3건만 싣는다. 여섯 줄을 다 실으면 오늘 알아야 할 줄보다 지난 기록이 더 길었다.
    $pastRows = foreach ($t in @($typhoon.past | Select-Object -First 3)) {
        @"
<tr>
  <td style="padding:3px 8px 3px 0;white-space:nowrap;">$(Get-TyphoonBadge $t.impact)</td>
  <td style="padding:3px 8px 3px 0;font-weight:600;color:#3d3b37;white-space:nowrap;">$($t.name)</td>
  <td style="padding:3px 8px 3px 0;color:#0b0b0b;font-weight:600;white-space:nowrap;">$($t.daysAgo)일 전</td>
  <td style="padding:3px 0;color:#6e6c66;">$(Format-MailMd (Format-DateOnly $t.toDate)) 소멸, $(Get-TyphoonWhere $t)</td>
</tr>
"@
    }
    $pastBlockHtml = if ($pastRows) {
        @"
<div style="margin-top:12px;padding-top:10px;border-top:1px solid #e1e0d9;font-size:12px;color:#898781;">최근 발생 이력</div>
  <table style="width:100%;border-collapse:collapse;font-size:12px;margin-top:4px;">$($pastRows -join "")</table>
"@
    } else { "" }

    # 직접/항로 is the whole point of this watch, but the email never said what they meant -
    # the page carries that explanation and the mail was read on its own.
    $legendHtml = "<div style='margin-top:10px;font-size:12px;color:#898781;line-height:1.6;'><b>직접</b>: 베트남 상륙 또는 하노이, 호치민 500km 이내입니다. <b>항로</b>: 남중국해 항로 통과 또는 환적항(홍콩·선전, 가오슝, 상하이·닝보) 400km 이내입니다. 베트남에 상륙하지 않은 태풍도 선적을 늦출 수 있습니다.</div>"

    if ($typhoon.active.Count -gt 0) {
        $anyDirect = @($typhoon.active | Where-Object { $_.impact -eq "direct" }).Count -gt 0
        $headline = if ($anyDirect) { "베트남 태풍 직접 영향권, 부자재 입고 지연 주의" } else { "항로상 태풍 활동 중, 베트남 부자재 입고 지연 가능" }
        $activeRows = foreach ($t in $typhoon.active) {
            $reportLink = if ($t.reportUrl) { " <a href='$($t.reportUrl)' style='color:#2a78d6;text-decoration:none;font-size:12px;'>GDACS 리포트 →</a>" } else { "" }
            # The mail is where this warning gets acted on, and the page's tooltip cannot be
            # reached from here - so a verdict built from one point has to say so in the mail too.
            $trackWarn = if ($t.trackOk -eq $false) { " <span style='font-size:12px;font-weight:700;color:#8a5a00;background:#fdf3dd;padding:1px 5px;'>경로 미확인</span>" } else { "" }
            @"
<div style="margin-top:9px;padding:9px 11px;background:#ffffff;border:1px solid #f3caca;">
      <div>$(Get-TyphoonBadge $t.impact) <b style="font-size:14px;color:#0b0b0b;">$($t.name)</b> <span style="font-size:12px;color:#898781;">GDACS 경보 $(Format-AlertLevel $t.alertLevel)</span></div>
      <div style="font-size:12.5px;color:#0b0b0b;font-weight:600;margin-top:4px;">$(Get-TyphoonWhere $t)$trackWarn</div>
      <div style="font-size:12px;color:#6e6c66;margin-top:2px;">$(Format-TyphoonSeverity $t.severityText)$reportLink</div>
    </div>
"@
        }
        $typhoonHtml = @"
<div style="margin:0 0 10px;$mailCard border-left:4px solid #b3221f;">
  <div style="$mailSub color:#b3221f;">⚠ $headline</div>
  $($activeRows -join "")
  $legendHtml
  $pastBlockHtml
</div>
"@
    } elseif ($pastRows) {
        $typhoonHtml = @"
<div style="margin:0 0 10px;$mailCard border-left:4px solid #0a6b0a;">
  <div style="$mailSub color:#0a6b0a;">✓ 베트남 인근 활성 태풍 없음, 입고 일정 영향 없음</div>
  $legendHtml
  $pastBlockHtml
</div>
"@
    } else {
        $typhoonHtml = @"
<div style="margin:0 0 10px;$mailCard border-left:4px solid #0a6b0a;">
  <div style="$mailSub color:#0a6b0a;">✓ 베트남 인근 태풍 활동 없음, 부자재 입고 일정 영향 없음</div>
</div>
"@
    }
    # GDACS 가 응답하지 않아 마지막으로 받은 정보를 쓴 날(2026-12-04)
    if ($typhoon.stale) { $typhoonHtml = "<div style='font-size:12px;color:#a15c00;margin:0 0 4px;'>GDACS가 이번 갱신에 응답하지 않아 $($typhoon.stale)에 받은 태풍 정보입니다.</div>" + $typhoonHtml }
} else {
    # GDACS 가 끝내 응답하지 않은 날. 전에는 $typhoonHtml 이 빈 채로 남아 메일에서 이 블록이
    # 통째로 사라졌다 - 페이지는 "가져오지 못했습니다"라고 말하는데 메일은 침묵했고, 태풍이
    # 없는 날의 메일과 구분되지 않았다. 이 섹션이 있는 이유가 입고 지연을 미리 잡는 것이니
    # "확인 못 함"은 "없음"과 반드시 달라 보여야 한다.
    $typhoonHtml = @"
<div style="margin:0 0 10px;$mailCard border-left:4px solid #a15c00;">
  <div style="$mailSub color:#a15c00;">⚠ 오늘은 태풍 정보를 받지 못했습니다. 태풍이 없다는 뜻은 아닙니다.</div>
  <div style="font-size:12px;color:#52514e;margin-top:5px;">GDACS 사이트가 응답하지 않았습니다. 다음 실행 때 자동으로 다시 조회합니다. 급한 경우 <a href="https://www.gdacs.org/" style="color:#2a78d6;">GDACS</a>에서 직접 확인하시기 바랍니다.</div>
</div>
"@
}

function Format-PriceValue {
    param($v)
    if ($null -eq $v) { return "" }
    $d = [double]$v
    $r = if ([math]::Abs($d) -ge 1000) { [math]::Round($d, 1) } else { [math]::Round($d, 2) }
    ((("{0:N2}" -f $r) -replace '0+$', '') -replace '\.$', '')
}

# 범위의 두 값을 같은 소수 자릿수로('$10.31~$15.2' → '$10.31~$15.20', 공통 규칙 4)
function Format-PricePair {
    param($a, $b)
    $x = Format-PriceValue $a; $y = Format-PriceValue $b
    $dx = 0; if ($x -match '\.(\d+)$') { $dx = $Matches[1].Length }
    $dy = 0; if ($y -match '\.(\d+)$') { $dy = $Matches[1].Length }
    $d = [math]::Max($dx, $dy)
    $pad = { param($s) $n = 0; if ($s -match '\.(\d+)$') { $n = $Matches[1].Length }; if ($d -eq 0 -or $n -eq $d) { $s } elseif ($n -eq 0) { "$s." + ('0' * $d) } else { $s + ('0' * ($d - $n)) } }
    @((& $pad $x), (& $pad $y))
}

function Get-BarChartHtml {
    # Replaces a Unicode-block sparkline ("▁▂▃▄"). That had only 8 height levels to spread two
    # years of weekly closes across, and mail clients font-substituted the glyphs onto
    # inconsistent baselines, so every series arrived looking like the same flat smear.
    # Bars drawn as <td bgcolor> in a nested table are the one chart form Outlook's Word
    # renderer draws like every other client, and the spacer row above each bar means the
    # height never depends on valign being honoured.
    # 16 bars, not 24: each bar is a nested table costing ~250 bytes, and at 24 the nine charts
    # alone were 45KB of an 85KB mail - 83% of the 102KB Gmail clips at, so one more card would
    # have truncated the news off the bottom. Two years across 16 buckets is coarser per bar but
    # the shape survives, and the dashboard still carries the full-resolution chart.
    # 막대 12개(2026-10-28, 16개에서 줄임). KCCI 카드 두 장이 더해져 메일이 Gmail 잘림 기준(102KB)에
    # 가까워졌다. 막대 하나가 약 250B 라 카드 17장에서 13KB 남짓 줄고, 2년 계열이면 막대 하나가 두 달이다.
    param($values, $accent = "#2a78d6", $maxBars = 12, $height = 44)

    $vals = @($values | Where-Object { $null -ne $_ } | ForEach-Object { [double]$_ })
    if ($vals.Count -lt 2) { return "" }

    # Average into buckets rather than sampling every Nth point - sampling drops the spikes
    # that fall between two indices, which is the movement most worth seeing.
    if ($vals.Count -gt $maxBars) {
        $src = $vals
        $bucket = $src.Count / $maxBars
        $vals = @(for ($i = 0; $i -lt $maxBars; $i++) {
            $from = [int][math]::Floor($i * $bucket)
            $to = [int][math]::Floor(($i + 1) * $bucket) - 1
            if ($to -lt $from) { $to = $from }
            if ($to -gt $src.Count - 1) { $to = $src.Count - 1 }
            ($src[$from..$to] | Measure-Object -Average).Average
        })
    }

    $min = ($vals | Measure-Object -Minimum).Minimum
    $max = ($vals | Measure-Object -Maximum).Maximum
    $range = $max - $min
    $last = $vals.Count - 1
    # Pump prices start life as 7 accumulated days; without widening, those draw a chart barely
    # a thumbnail across while a 24-bucket series fills the column.
    $barW = [math]::Max(4, [math]::Min(14, [int](340 / $vals.Count) - 2))

    $cells = for ($i = 0; $i -lt $vals.Count; $i++) {
        # Floor the height at 3px: a zero-height bar collapses and reads as missing data
        # rather than as the low point of the series.
        $h = if ($range -eq 0) { [int]($height / 2) } else { 3 + [int][math]::Round((($vals[$i] - $min) / $range) * ($height - 3)) }
        $pad = $height - $h
        $fill = if ($i -eq $last) { $accent } else { "#c3d5ea" }
        # Trimmed, not restructured. Outlook has been confirmed to render this shape, so the
        # nesting and the spacer row stay exactly as they are; what goes is repetition the
        # renderer never needed. The outer <td> holds no text node - only the inner table - so
        # its font-size/line-height reset was guarding nothing, and border-collapse is already
        # implied by cellspacing='0'. About 90 bytes a bar, and there are ~170 of them.
        # 두 번째 정리(2026-09): 막대 사이 간격을 막대마다의 padding:0 1px 대신 바깥 표의
        # cellspacing 으로 한 번만 적고, 숫자·색 속성의 따옴표를 뺐다(HTML 에서 공백 없는 값은
        # 따옴표가 필요 없다). 막대당 36바이트, 메일 전체로 약 6KB. style 값은 ; 가 있어 그대로 둔다.
        $spacer = if ($pad -gt 0) { "<tr><td height=$pad style='font-size:0;line-height:0'>&nbsp;</td></tr>" } else { "" }
        "<td><table cellpadding=0 cellspacing=0 border=0>$spacer<tr><td height=$h width=$barW bgcolor=$fill style='font-size:0;line-height:0'>&nbsp;</td></tr></table></td>"
    }
    "<table cellpadding=0 cellspacing=2 border=0><tr>$($cells -join '')</tr></table>"
}

function Get-PriceChangeHtml {
    # Returns both the rendered badge and the colour, because the chart's latest bar is tinted
    # to match the move - one place decides whether today counts as up, down, or flat.
    param($latestValue, $priorValue)
    if ($null -eq $priorValue) { return [PSCustomObject]@{ html = ""; accent = "#2a78d6" } }
    $diff = $latestValue - $priorValue
    $pct = if ($priorValue -ne 0) { ($diff / $priorValue) * 100 } else { 0 }
    # Pump prices move by fractions of a won, which the old "{0:N1}%" printed as "-0.0%" -
    # that reads as a broken template rather than as "barely moved".
    if ([math]::Abs($pct) -lt 0.05) {
        return [PSCustomObject]@{ html = "<span style='color:#6e6c66;font-weight:600;'>보합</span>"; accent = "#8f9aa6" }
    }
    $up = $diff -ge 0
    # Up is red: every series here is an input cost, so rising is the bad direction.
    $accent = if ($up) { "#b3221f" } else { "#0a6b0a" }
    $arrow = if ($up) { "▲" } else { "▼" }
    # 화면 카드와 같은 꼴: '▲ 27 (−3.3%)'. 변화율은 부호와 자릿수 규칙(10% 이상 정수), 차이는 지금 값보다 자세하게 적지 않는다
    # (전기요금 181.9원에 '▲ 13.73'이 붙었다, 2026-11-28).
    $pctStr = Format-SignedPct $pct
    $latestDg = 0; if ((Format-PriceValue $latestValue) -match '\.(\d+)$') { $latestDg = $Matches[1].Length }
    $diffStr = Format-PriceValue ([math]::Round([math]::Abs($diff), $latestDg))
    if ([math]::Round([math]::Abs($diff), $latestDg) -eq 0) { $diffStr = Format-PriceValue ([math]::Abs($diff)) }
    [PSCustomObject]@{
        html   = "<span style='color:$accent;font-weight:700;'>$arrow $diffStr ($pctStr)</span>"
        accent = $accent
    }
}

function Get-PriceChartHtml {
    param($points, $accent, $currency)
    $pts = @($points)
    if ($pts.Count -lt 3) { return "" }
    $vals = @($pts | ForEach-Object { $_.value })
    $lo = Format-PriceValue (($vals | Measure-Object -Minimum).Minimum)
    $hi = Format-PriceValue (($vals | Measure-Object -Maximum).Maximum)
    $bars = Get-BarChartHtml -values $vals -accent $accent
    if (-not $bars) { return "" }
    # Bars are scaled to the series min/max, which makes a 0.5% drift fill the full height.
    # Printing the band beside the chart is what stops the shape overstating the move.
    @"
<div style="margin-top:9px;">$bars</div>
    <div style="font-size:12px;color:#898781;margin-top:4px;">차트 범위 $currency$lo~$currency$hi ($($pts[0].label)~$($pts[-1].label), $($pts.Count)건)</div>
"@
}

# Rows carry their sort key so the mail can interleave the freight blocks, which are built
# separately below, at the position config.cardOrder gives them. Concatenating the three groups
# instead is what left the mail showing 운임 first while the page had already moved it into the
# logistics group - the same two-lists-drift the page-side sort was meant to end.
# 메일에서 그래프 없이 한 줄로만 싣는 카드(config.mailCompactCards). 월 1회 갱신 보조 카드로 메일 용량을 아낀다.
$mailCompact = @($config.mailCompactCards | ForEach-Object { [string]$_ })
$priceRowsHtml = foreach ($c in $priceCards) {
    $pts = @($c.points)
    if ($pts.Count -eq 0) { continue }
    $latest = $pts[-1]
    $prior = if ($pts.Count -gt 1) { $pts[-2] } else { $null }
    $change = Get-PriceChangeHtml -latestValue $latest.value -priorValue $(if ($prior) { $prior.value } else { $null })
    $chartPts = @($pts)
    $lastLd = ConvertTo-LabelDate $pts[-1].label
    if ($lastLd) { $chartPts = @($pts | Where-Object { $ld = ConvertTo-LabelDate $_.label; -not $ld -or $ld -ge $lastLd.AddDays(-731) }) }
    $chartHtml = if ($mailCompact -contains [string]$c.id) { "" } else { Get-PriceChartHtml -points $chartPts -accent $change.accent -currency $c.currency }
    # Reference price line (mail only - see $cardTargets). Above the reference is the costly side,
    # so it takes the same red the up-is-bad badges use.
    $targetHtml = ""
    $tg = $cardTargets[[string]$c.id]
    if ($tg) {
        $ref = [double]$tg.ref
        $dev = (([double]$latest.value - $ref) / $ref) * 100
        $tLabel = if ($tg.label) { Get-HtmlText $tg.label } else { "기준가" }
        $tColor = if ($dev -ge 0) { "#b3221f" } else { "#0a6b0a" }
        $targetHtml = "<div style='font-size:12px;margin-top:4px;color:#52514e;'>$tLabel $($c.currency)$(Format-PriceValue $ref) 대비 <b style='color:$tColor;'>$(Format-SignedPct $dev)</b></div>"
    }
    if ($mailCompact -contains [string]$c.id) {
        # 한 줄 카드: 이름, 값, 단위, 등락, 기준일과 출처만(그래프·기준가 없음). 일반 카드의 절반 이하 용량이다.
        [PSCustomObject]@{ sort = $c.sort; html = "<tr><td style='padding:8px 16px;border-bottom:1px solid #e1e0d9;font-size:12.5px;color:#0b0b0b;'><b>$($c.displayName)</b> $($c.currency)$(Format-PriceValue $latest.value) <font color=#898781>$($c.unit)</font> $($change.html) <font style='font-size:12px' color=#898781>$($latest.label), $($c.source)</font></td></tr>" }
        continue
    }
    [PSCustomObject]@{ sort = $c.sort; html = @"
<tr>
  <td style="padding:14px 16px;border-bottom:1px solid #e1e0d9;">
    <div style="font-weight:700;font-size:13.5px;color:#0b0b0b;">$($c.displayName)</div>
    <div style="margin-top:5px;">
      <span style="font-size:20px;font-weight:700;color:#0b0b0b;">$($c.currency)$(Format-PriceValue $latest.value)</span>
      <span style="font-size:12px;color:#898781;">$($c.unit)</span>
      <span style="font-size:13px;margin-left:5px;">$($change.html)</span>
      <span style="font-size:12px;color:#898781;">$($latest.label) 기준$(if ($c.krwPerUnit) { ", 톤당 약 $([math]::Round([double]$c.krwPerUnit / 10000).ToString('N0'))만 원" })</span>
    </div>
    $targetHtml
    $chartHtml
    <div style="font-size:12px;color:#898781;margin-top:7px;">출처: $($c.source)</div>
  </td>
</tr>
"@ }
}

$scfiHtml = ""
if ($scfi) {
    $scfiChange = Get-PriceChangeHtml -latestValue $scfi.current -priorValue $scfi.previous
    # SCFI only started accumulating when this repo did, so for the first few weeks there is
    # nothing to draw - the note below already explains why the chart is missing.
    $scfiChartHtml = Get-PriceChartHtml -points $scfi.points -accent $scfiChange.accent -currency ""
    $scfiHtml = @"
<tr>
  <td style="padding:14px 16px;border-bottom:1px solid #e1e0d9;">
    <div style="font-weight:700;font-size:13.5px;color:#0b0b0b;">$($scfi.displayName)</div>
    <div style="margin-top:5px;">
      <span style="font-size:20px;font-weight:700;color:#0b0b0b;">$(Format-PriceValue $scfi.current)</span>
      <span style="font-size:13px;margin-left:5px;">$($scfiChange.html)</span>
      <span style="font-size:12px;color:#898781;">$($scfi.currentDate) 기준(전주 $(Format-PriceValue $scfi.previous))</span>
    </div>
    $scfiChartHtml
    <div style="font-size:12px;color:#898781;margin-top:7px;">출처: $($scfi.source)(주간 발표)</div>
  </td>
</tr>
"@
}

$laneHtml = ""
if ($sseLanes.Count -gt 0) {
    # One row per lane in a single card, so the mail shows which lane moved rather than five
    # separate blocks the reader has to line up themselves.
    $laneRows = foreach ($l in $sseLanes) {
        $flat = [math]::Abs($l.changePct) -lt 0.05
        $up = $l.change -ge 0
        $color = if ($flat) { "#6e6c66" } elseif ($up) { "#b3221f" } else { "#0a6b0a" }
        $chg = if ($flat) { "보합" } else {
            $arrow = if ($up) { "▲" } else { "▼" }
            "$arrow $(Format-PriceValue ([math]::Abs($l.change))) ($(Format-SignedPct $l.changePct))"
        }
        @"
<tr>
  <td style="padding:5px 8px 5px 0;font-size:12.5px;font-weight:600;color:#0b0b0b;">$($l.displayName)</td>
  <td style="padding:5px 8px 5px 0;font-size:13px;font-weight:700;color:#0b0b0b;text-align:right;white-space:nowrap;">$(Format-PriceValue $l.current)</td>
  <td style="padding:5px 0;font-size:12px;font-weight:700;color:$color;text-align:right;white-space:nowrap;">$chg</td>
</tr>
"@
    }
    $laneHtml = @"
<tr>
  <td style="padding:14px 16px;border-bottom:1px solid #e1e0d9;">
    <div style="font-weight:700;font-size:13.5px;color:#0b0b0b;">CCFI 항로별 운임지수</div>
    <div style="font-size:12px;color:#898781;margin-top:2px;">$($sseLanes[0].currentDate) 기준(전주 대비)</div>
    <table style="width:100%;border-collapse:collapse;margin-top:7px;">$($laneRows -join "")</table>
    <div style="font-size:12px;color:#898781;margin-top:7px;">출처: Shanghai Shipping Exchange(주간 발표)</div>
  </td>
</tr>
"@
}

# 안전운임 유가연동 전망. 페이지 카드와 같은 내용을 메일 표 한 칸에 줄여 담는다.
$sfHtml = ""
if ($safeFreight) {
    $sf = $safeFreight
    $vColor = @{ "인상" = "#b3221f"; "인하" = "#0a6b0a"; "동결" = "#6e6c66" }
    function Get-SignedWon { param($v) $d = [double]$v; $s = if ($d -gt 0) { "+" } elseif ($d -lt 0) { "−" } else { "" }; "$s$(Format-Won ([math]::Abs($d)))" }
    $estTag = if ($sf.baseProvisional) { ", 잠정" } else { "" }
    $baseLine = "<b style='color:$($vColor[$sf.base.verdict]);'>$($sf.window.applyLabel) 적용분 $($sf.base.verdict) 예상$($sf.refTag)</b><br>산정 기간 $($sf.window.label) 평균 $(Format-Won $sf.base.avg)원, 기준 $(Format-Won $sf.baseFuel)원($($sf.baseWindow)$estTag) 대비 $(Get-SignedWon $sf.base.diff)원(조정 기준 ±$(Format-Won $sf.threshold)원)"
    # 인하가 되려면 남은 날 경유가가 얼마여야 하는지(가장 많이 묻는 질문이라 메일에도 숫자로 적는다).
    if ($null -ne $sf.base.downAt) {
        $baseLine += "<br>남은 $($sf.window.projectedDays)일 경유 평균이 <b style='color:#0a6b0a;'>$(Format-Won $sf.base.downAt)원 이하</b>이면 인하, $(Format-Won $sf.base.upAt)원 이상이면 인상입니다(최근 $(Format-Won $sf.latest.value)원)."
    }
    if (-not $sf.window.inNotice -and $sf.window.noticeNote) {
        $baseLine += "<br><span style='font-size:11.5px;color:#6e6c66;'>$($sf.window.noticeNote)</span>"
    }
    if ($sf.pending -and $sf.applied) {
        $pd = [DateTime]$sf.pending.effective
        $baseLine = "$($pd.Month)/$($pd.Day)부터 $(Format-Won $sf.pending.fuel)원 기준 $($sf.pending.verdict) 운임 적용 예정(현재 $(Format-Won $sf.applied.fuel)원 기준)<br>" + $baseLine
    }
    $scLine = ""
    $impactRows = @()
    $impactTitle = ""
    if ($sf.base.verdict -ne "동결") {
        $impactRows = @($sf.base.impact)
        $impactTitle = "$($sf.window.applyLabel) 적용 예상 운임(20FT 왕복)$($sf.refTag)"
    } elseif (-not $sf.window.inNotice -and @($sf.base.fuelOnlyImpact).Count) {
        # 새 연간 고시가 이 기간 평균을 그대로 기준 유가로 쓰면 바뀌는 연료 몫(±기준 없음, 다른 원가 재산정은 별도).
        $impactRows = @($sf.base.fuelOnlyImpact)
        $impactTitle = "새 고시가 $($sf.window.label) 평균을 기준 유가로 쓸 때 연료 몫(20FT 왕복, 참고)"
    }
    if ($sf.scenario) {
        $s = $sf.scenario
        $scLine = "$($s.label)(D-$($s.dDay), 경유 +$(Format-Won $s.won)원 가정): "
        if ($s.trigger) {
            $scLine += "산정 $($s.trigger.window) 평균이 기준 대비 $(Get-SignedWon $s.trigger.diff)원이 되어 <b style='color:$($vColor[$s.trigger.verdict]);'>$($s.trigger.applyLabel) 적용분 $($s.trigger.verdict) 예상$($s.trigger.refTag)</b>"
            if ($impactRows.Count -eq 0) {
                $impactRows = @($s.trigger.impact)
                $impactTitle = "유류세 인하 종료 시 $($s.trigger.applyLabel) 적용 예상 운임(20FT 왕복)$($s.trigger.refTag)"
            }
        } else {
            $scLine += "산정 $($s.current.window) $(Get-SignedWon $s.current.diff)원, $($s.next.window) $(Get-SignedWon $s.next.diff)원으로 조정 기준 미만"
        }
    }
    $impactHtml = ""
    if ($impactRows.Count -gt 0) {
        $rows = foreach ($r in $impactRows) {
            $c = if ($r.change -gt 0) { "#b3221f" } elseif ($r.change -lt 0) { "#0a6b0a" } else { "#6e6c66" }
            "<tr><td style='padding:3px 8px 3px 0;font-size:12.5px;font-weight:600;color:#0b0b0b;'>$($r.name) $(Format-Won $r.km)km</td><td style='padding:3px 8px 3px 0;font-size:12.5px;text-align:right;white-space:nowrap;color:#52514e;'>$(Format-Won $r.rate) → $(Format-Won $r.newRate)원</td><td style='padding:3px 0;font-size:12px;font-weight:700;text-align:right;white-space:nowrap;color:$c;'>$(Get-SignedWon $r.change)원 ($(Get-SignedWon ([math]::Round($r.changePct, 1)))%)</td></tr>"
        }
        $impactHtml = "<div style='font-size:12px;color:#898781;margin-top:8px;'>$impactTitle</div><table style='width:100%;border-collapse:collapse;margin-top:3px;'>$($rows -join '')</table>"
    }
    $scHtml = if ($scLine) { "<div style='font-size:12px;color:#52514e;margin-top:5px;'>$scLine</div>" } else { "" }
    $sfHtml = @"
<tr>
  <td style="padding:14px 16px;border-bottom:1px solid #e1e0d9;">
    <div style="font-weight:700;font-size:13.5px;color:#0b0b0b;">$($sf.displayName)</div>
    <div style="font-size:12.5px;color:#0b0b0b;margin-top:5px;">$baseLine</div>
    $scHtml
    $impactHtml
    <div style="font-size:12px;color:#898781;margin-top:7px;">기준 운임: $($sf.rateBasis). 운임 변동은 $($sf.fuelRef.label)에서 노선별로 실제 바뀐 금액을 유가 변동 비율대로 늘리거나 줄인 값입니다. 판정은 고시 규칙 그대로이며 위원회가 다르게 정할 수 있습니다(26년 1~3월은 규칙상 인상이었으나 동결).</div>
  </td>
</tr>
"@
}

# One ordered list, same keys the page sorts by, so the mail and the dashboard cannot disagree
# about what comes first.
$priceSectionRows = @()
$priceSectionRows += @($priceRowsHtml)
if ($scfiHtml) { $priceSectionRows += [PSCustomObject]@{ sort = $scfiSort; html = $scfiHtml } }
if ($laneHtml) { $priceSectionRows += [PSCustomObject]@{ sort = $laneSort; html = $laneHtml } }
if ($sfHtml) { $priceSectionRows += [PSCustomObject]@{ sort = $sfSort; html = $sfHtml } }

# Collection failures go near the top of the mail, above the news. Someone maintaining this
# needs to know a source went quiet on the day it happens - finding out weeks later, from a
# chart with a hole in it, is how a broken feed becomes permanent.
# 날씨를 받지 못한 지역. 예전에는 그 지역 날씨가 말없이 빠져 날씨가 없는 날인지 수집이 실패한 날인지 알 수 없었다(2026-11-17).
$weatherFailHtml = if ($weatherFailed.Count) {
    "<div style='margin:0 0 10px;$mailCard border-left:4px solid #a15c00;font-size:12.5px;color:#0b0b0b;'>⚠ $(($weatherFailed | ForEach-Object { [System.Net.WebUtility]::HtmlEncode($_) }) -join ', ') 날씨를 받지 못했습니다. 다음 실행 때 다시 받습니다.</div>"
} else { "" }
$failureHtml = ""
if ($missingCards.Count -gt 0) {
    $rows = foreach ($m in $missingCards) {
        $last = if ($null -ne $m.lastValue) {
            "<span style='color:#6e6c66;'>마지막 수집값 $($m.lastValue)$(if ($m.lastLabel) { " ($($m.lastLabel) 기준)" })</span>"
        } else { "<span style='color:#6e6c66;'>이전 수집값 없음</span>" }
        "<div style='margin-top:6px;font-size:12.5px;color:#0b0b0b;'>· <b>$($m.displayName)</b>: $last</div>"
    }
    $failureHtml = @"
<div style="margin:10px 0 0;$mailCard border-left:4px solid #a15c00;">
  <div style="$mailSub color:#a15c00;">⚠ 오늘 수집하지 못한 항목 $($missingCards.Count)건</div>
  $($rows -join "")
  <div style="font-size:12px;color:#898781;margin-top:9px;">자료 제공 사이트가 응답하지 않았거나 형식이 바뀌었을 수 있습니다. 다음 실행 때 자동으로 다시 조회합니다. 같은 상태가 계속되면 점검이 필요합니다.</div>
</div>
"@
}

# Flagged headlines lifted to the top of the mail. The mail is what most people actually read,
# and the 수급 뉴스 section sits below weather and a dozen price cards - a headline worth acting
# on should not depend on scrolling that far. Nothing is duplicated away: these still appear in
# their own card below.
# 메일의 지금 주목할 점. 관련 기사는 2줄까지만 붙인다(긴 뉴스 주소가 줄마다 수백 바이트라 90KB 경고선에 가깝다).
# 결론 문단이 이미 말한 지표(해상운임, PP·PE, 환율, 유가)와 내륙운송료 줄은 같은 문장을 되풀이하지 않고 관련 기사만 남긴다
# (2026-11-12 점검: 결론과 주목할 점 다섯 줄이 같은 내용이었다).
$mailHlNews = 0
$mailHlLines = New-Object System.Collections.ArrayList
$mailNewsLines = New-Object System.Collections.ArrayList
if ($opsSummary) {
    $covered = @($opsSummary.headlineIds)
    foreach ($h in @($opsSummary.highlights)) {
        $isCovered = ($h.id -and $covered -contains [string]$h.id) -or ([string]$h.tag -eq "내륙운송료")
        $newsHtml = ""
        if ($h.news -and $mailHlNews -lt 3) {
            $mailHlNews++
            $nd = [string]$h.news.date
            $ndTxt = if ($nd -match '^\d{4}-(\d{2})-(\d{2})$') { "$([int]$matches[1])/$([int]$matches[2])" } else { "" }
            $nMeta = (@([string]$h.news.source, $ndTxt) | Where-Object { $_ }) -join ", "
            $newsHtml = "<a href='$([System.Net.WebUtility]::HtmlEncode([string]$h.news.link))' style='color:#52514e;'>$([System.Net.WebUtility]::HtmlEncode([string]$h.news.title))</a> <span style='color:#898781;'>($([System.Net.WebUtility]::HtmlEncode($nMeta)))</span>"
        }
        if ($isCovered) {
            if ($newsHtml) { [void]$mailNewsLines.Add("· <font color=#6e6c66>[$($h.tag)]</font> $newsHtml") }
        } else {
            $line = "· <font color=#6e6c66>[$($h.tag)]</font> $($h.text)"
            if ($newsHtml) { $line += "<br>&nbsp;&nbsp;&nbsp;<span style='font-size:12.5px;color:#6e6c66;'>관련 기사: $newsHtml</span>" }
            [void]$mailHlLines.Add($line)
        }
    }
}
$highlights = @($materials | ForEach-Object { $_.news } | Where-Object { $_ -and $_.flag } |
    Sort-Object score -Descending | Select-Object -First 3)

$highlightHtml = ""
if ($highlights.Count -gt 0) {
    $rows = foreach ($h in $highlights) {
        $chip = if ($h.reason) {
            "<span style='display:inline-block;font-size:12px;font-weight:700;background:#2b2a27;color:#ffffff;padding:1px 7px;border-radius:4px;margin-right:6px;'>$($h.reason)</span>"
        } else { "" }
        # 기사 날짜도 '12/10(목)' 꼴(공통 규칙 4, 2026-12-14 표현 점검: 전에는 2026-12-10).
        $meta = Get-HtmlText ((@($h.source, $(if ($h.date) { Format-MailMd ([string]$h.date) })) | Where-Object { $_ }) -join ", ")
        "<div style='margin-top:8px;'>$chip<a href='$(Get-HtmlText $h.link)' style='font-size:13px;font-weight:700;color:#0b0b0b;text-decoration:none;'>$(Get-HtmlText $h.title)</a><div style='font-size:12px;color:#898781;margin-top:2px;'>$meta</div></div>"
    }
    $highlightHtml = @"
<div style="margin:0 0 10px;$mailCard">
  <div style="$mailSub">오늘 눈여겨볼 기사 $($highlights.Count)건</div>
  $($rows -join "")
  <div style="font-size:12px;color:#898781;margin-top:9px;">중요도는 기사 제목의 단어로 자동 분류한 결과입니다. 참고용으로 보시기 바랍니다.</div>
</div>
"@
}

$materialsHtml = foreach ($m in $materials) {
    $newsLines = foreach ($n in ($m.news | Select-Object -First 3)) {
        # Outlet and date were already fetched but thrown away here, leaving three unattributed
        # blue lines - knowing who ran it and when is most of what makes a headline worth trusting.
        $meta = Get-HtmlText ((@($n.source, $(if ($n.date) { Format-MailMd ([string]$n.date) })) | Where-Object { $_ }) -join ", ")
        $nTitle = Get-HtmlText $n.title
        $nLink = Get-HtmlText $n.link
        $metaHtml = if ($meta) { "<div style='font-size:12px;color:#898781;margin-top:1px;'>$meta</div>" } else { "" }
        # Same left rule and reason chip the page uses, so a headline flagged there is
        # recognisable here. Inline styles only - mail clients drop stylesheets.
        if ($n.flag) {
            $chip = if ($n.reason) {
                "<span style='display:inline-block;font-size:12px;font-weight:700;background:#2b2a27;color:#ffffff;padding:1px 7px;border-radius:4px;'>$($n.reason)</span><br>"
            } else { "" }
            @"
<div style="margin-top:9px;border-left:3px solid #52514e;padding-left:9px;">
      $chip<a href="$nLink" style="font-size:12.5px;color:#0b0b0b;font-weight:700;text-decoration:none;line-height:1.45;">$nTitle</a>
      $metaHtml
    </div>
"@
        } else {
            @"
<div style="margin-top:7px;">
      <a href="$nLink" style="font-size:12.5px;color:#2a78d6;text-decoration:none;line-height:1.45;">$nTitle</a>
      $metaHtml
    </div>
"@
        }
    }
    @"
<tr>
  <td style="padding:14px 16px;border-bottom:1px solid #e1e0d9;">
    <div style="font-weight:700;font-size:13.5px;color:#0b0b0b;">$($m.displayName)</div>
    $($newsLines -join "")
  </td>
</tr>
"@
}

# 물류 운영 핵심 지표 요약. 메일 맨 위쪽에 둔다 - 가격 카드 열 개를 내려 읽지 않아도 오늘 흐름이 보이게.
# 메일 용량(Gmail 102KB)을 생각해 스타일은 표에 한 번 걸고 칸마다 정렬만 준다.
$opsHtml = ""
if ($opsSummary -and @($opsSummary.rows).Count -gt 0) {
    $toneColor = @{ up = "#b3221f"; down = "#0a6b0a"; mixed = "#a15c00"; flat = "#6e6c66" }
    function Get-PctText {
        param($v)
        # 빼기는 화면과 같은 −, 10% 이상은 정수, 0.0%는 보합(2026-11-28, 예전에는 -3.9% 하이픈).
        if ($null -ne $v -and [math]::Abs([double]$v) -lt 0.05) { return "보합" }
        Format-SignedPct $v
    }
    # 평소 변동폭보다 크게 움직인 칸만 배경을 칠한다(오르면 빨강, 내리면 초록, 2배 이상이면 진하게).
    function Get-PctCell {
        param($v, $thr)
        $bg = ""
        if ($null -ne $v -and $thr) {
            $lv = [math]::Abs([double]$v) / [double]$thr
            if ($lv -ge 2) { $bg = if ([double]$v -gt 0) { " bgcolor=#f6caca" } else { " bgcolor=#c9e8c9" } }
            elseif ($lv -ge 1) { $bg = if ([double]$v -gt 0) { " bgcolor=#fbe6e6" } else { " bgcolor=#e6f4e6" } }
        }
        "<td align=right nowrap$bg>$(Get-PctText $v)</td>"
    }
    $opsRowMap = [ordered]@{}
    foreach ($r in $opsSummary.rows) {
        # 내륙운송료는 위 타일이 보여 주므로 표에서 뺀다(변화율 칸이 모두 비어 표에서 어색했다).
        if ($r.id -eq "safe-freight") { continue }
        $val = if ($null -ne $r.value) { "$($r.currency)$(Format-PriceValue $r.value)" } else { "" }
        $tc = $toneColor[[string]$r.tone]
        if (-not $tc) { $tc = "#6e6c66" }
        # 위치 문구(context)는 눈여겨볼 때만 채워진다. 비어 있으면 position 으로 채우지 않는다('최근 77일 중 중간보다 낮음'이 되살아났다).
        $sub = if ($r.note) { $r.note } elseif ($r.context) { $r.context } else { "" }
        # 칸마다 style 을 반복하면 행 하나가 700B 가까이 된다. 여백은 표의 cellpadding, 줄바꿈 막기는
        # nowrap 속성으로 넘겨 행당 크기를 절반 아래로 줄였다(메일이 Gmail 잘림 기준 102KB 에 가깝다).
        # 작은 글씨는 12px(화면 규칙과 같게). font size=1 은 메일 프로그램에서 10px 안팎이라 읽기 어려웠다.
        $subHtml = if ($sub) { "<br><span style='font-size:12px;color:#898781;'>$(Get-HtmlText $sub)</span>" } else { "" }
        # 범위 폭이 지금 값의 30%를 넘으면 숫자 대신 '예측 어려움'(화면의 FC_WIDE_PCT 와 같은 기준).
        $fcWide = $r.fc -and $null -ne $r.value -and [double]$r.value -ne 0 -and (([double]$r.fc.high - [double]$r.fc.low) / [math]::Abs([double]$r.value) * 100 -gt 30)
        $fcHtml = if ($fcWide) { "<br><span style='font-size:12px;color:#898781;'>예측 어려움</span>" }
            elseif ($r.fc) { "<br><span style='font-size:12px;color:#52514e;'>$($r.currency)$((Format-PricePair $r.fc.low $r.fc.high) -join '~')</span>" } else { "" }
        $chgMark = if ($r.changed) { " <span style='font-size:12px;color:#2a78d6;'>(지난주에는 $($r.prevTrend))</span>" } else { "" }
        $opsRowMap[[string]$r.id] = "<tr><td><b>$($r.name)</b> <b><span style='font-size:12px;color:$tc;'>$($r.trend)</span></b>$chgMark$subHtml</td><td align=right nowrap>$val</td>$(Get-PctCell $r.shortPct $r.thrS)$(Get-PctCell $r.longPct $r.thrL)$(Get-PctCell $r.yoyPct $r.thrY)<td align=right nowrap>$($fcHtml -replace '^<br>', '')</td></tr>"
    }
    $placed = @{}
    $opsRowHtml = @(foreach ($cat in @($opsSummary.categories)) {
        $catRows = @(foreach ($i in $cat.items) { if ($opsRowMap.Contains($i)) { $placed[$i] = $true; $opsRowMap[$i] } })
        if ($catRows.Count) { "<tr><td colspan=6 style='padding-top:9px;font-size:12px;color:#898781;'><b>$($cat.title)</b></td></tr>"; $catRows }
    })
    $opsRowHtml += @(foreach ($k in $opsRowMap.Keys) { if (-not $placed.ContainsKey($k)) { $opsRowMap[$k] } })
    # 타일이 5개까지는 한 줄, 6개부터는 세 개씩 두 줄(메일 폭 600px 에 여섯 칸은 글자가 꺾인다).
    $tilePerRow = if (@($opsSummary.tiles).Count -le 5) { [math]::Max(1, @($opsSummary.tiles).Count) } else { 3 }
    $tileW = [math]::Floor(100 / $tilePerRow)
    $tileCells = @(foreach ($t in @($opsSummary.tiles)) {
        $c = $toneColor[[string]$t.tone]; if (-not $c) { $c = "#6e6c66" }
        $arrow = switch ($t.tone) { "up" { "▲ " } "down" { "▼ " } default { "" } }
        $body = if ($t.lead) {
            $chg = if ($t.change -and $null -ne $t.change.pct) { "<br>$($t.change.label) $(Get-PctText $t.change.pct)" } else { "" }
            # 위안 선물(PP·PE)은 원화 톤당 값으로 보인다(화면 타일과 같게).
            $leadVal = if ($t.lead.krw) { "톤당 약 $([math]::Round([double]$t.lead.krw / 10000).ToString('N0'))만 원" } else { "$($t.lead.currency)$(Format-PriceValue $t.lead.value)" }
            "$($t.lead.name)<br><b>$leadVal</b>$chg"
        } else { [string](@($t.lines) | Select-Object -First 1) }
        "<td valign=top width=$tileW% style='border-left:3px solid $c;background:#fafaf8;'><font style='font-size:12px' color=#6e6c66>$($t.title)</font><br><b><font color=$c>$arrow$($t.word)</font></b><br><font style='font-size:12px' color=#3d3b37>$body</font></td>"
    })
    $tileRowsHtml = @(for ($ti = 0; $ti -lt $tileCells.Count; $ti += $tilePerRow) { "<tr>$(($tileCells[$ti..([math]::Min($tileCells.Count, $ti + $tilePerRow) - 1)]) -join '')</tr>" }) -join ""
    $tileHtml = if ($tileCells.Count) { "<table width=100% cellpadding=6 cellspacing=4 style='margin:0 -4px 6px;font-size:13px;'>$tileRowsHtml</table>" } else { "" }
    $briefRows = @(@($opsSummary.brief) | Where-Object { $_ } | ForEach-Object {
        "<tr><td valign=top nowrap style='padding:3px 10px 3px 0;font-size:12px;font-weight:700;color:#2a78d6;'>$([System.Net.WebUtility]::HtmlEncode([string]$_.label))</td><td style='padding:3px 0;font-size:12.5px;color:#0b0b0b;line-height:1.6;'>$([System.Net.WebUtility]::HtmlEncode([string]$_.text))</td></tr>"
    })
    # 맨 위 한 줄 결론(굵은 제목 + 두세 문장). 브리핑 표는 결론과 겹쳐 메일에서는 뺀다.
    $hl = $opsSummary.headline
    $hlColor = if ($hl) { $toneColor[[string]$hl.tone] } else { $null }
    if (-not $hlColor) { $hlColor = "#52514e" }
    $headlineMailHtml = if ($hl) { "<div style='margin:0 0 10px;padding:10px 12px;background:#f4f6f9;border-left:4px solid $hlColor;border-radius:6px;'><div style='font-size:14px;font-weight:700;color:#0b0b0b;'>$(Get-HtmlText $hl.title)</div><div style='font-size:12.5px;color:#3d3b37;line-height:1.6;margin-top:3px;'>$(Get-HtmlText $hl.text)</div></div>" } else { "" }
    $briefMailHtml = if ($briefRows.Count) { "<div style='margin:0 0 10px;padding:10px 12px;background:#eef4fc;border-radius:6px;'><div style='font-size:12px;font-weight:700;color:#0b0b0b;margin-bottom:4px;'>오늘의 브리핑</div><table cellpadding=0 cellspacing=0 style='border-collapse:collapse;'>$($briefRows -join '')</table></div>" } else { "" }
    $opsHtml = @"
$(Get-MailLabel "핵심 지표")
<div style="margin:0;$mailCard">
  $headlineMailHtml
  <!--MAIL_CHARTS-->
  <!--FALLBACK_START-->$tileHtml<!--FALLBACK_END-->
  $(if ($mailHlLines.Count) { "<div style='$mailSub'>지금 주목할 점</div><div style='font-size:12.5px;color:#0b0b0b;margin:4px 0 10px;line-height:1.6;'>$($mailHlLines -join '<br>')</div>" })
  $(if ($mailNewsLines.Count) { "<div style='$mailSub'>움직임 관련 기사</div><div style='font-size:12.5px;color:#0b0b0b;margin:4px 0 10px;line-height:1.6;'>$($mailNewsLines -join '<br>')</div>" })
  <table width="100%" cellpadding=4 cellspacing=0 style="margin-top:6px;font-size:12.5px;color:#0b0b0b;">
    <tr style="font-size:12px;color:#898781;"><td>지표</td><td align=right>현재</td><td align=right>1개월</td><td align=right>3개월</td><td align=right>1년</td><td align=right>1개월 뒤 예상</td></tr>
    $($opsRowHtml -join "")
  </table>
  <div style="font-size:12px;color:#898781;margin-top:8px;">1개월, 3개월, 1년 칸은 지금 값과 그만큼 전 값의 차이입니다. 빨강은 비용 상승, 초록은 비용 하락이며, 배경색은 평소보다 크게 움직인 칸입니다.</div>
</div>
"@
}

# 구글 뉴스 장애로 뉴스가 없는 날은 수급 뉴스 칸에 그 사실을 적는다(빈 카드만 늘어서 있으면 고장처럼 보인다).
if ($newsOutage) {
    $materialsHtml = @("<tr><td style=`"padding:14px 16px;font-size:12.5px;color:#52514e;`">구글 뉴스가 응답하지 않아 오늘은 뉴스를 싣지 못했습니다. 다음 실행에서 자동으로 다시 가져옵니다.</td></tr>")
}

function Get-EmailSection {
    # The digest used to be one undivided table running weather straight into prices and then
    # into news, so nothing signalled where one kind of information stopped.
    # 제목을 비우면 상자만 낸다(같은 구역 안에 이어 붙일 때). 상자 모양은 위 $mailCard 와 같다.
    param($title, $rowsHtml)
    if (-not $rowsHtml -or $rowsHtml.Trim() -eq "") { return "" }
    @"
$(if ($title) { Get-MailLabel $title })
<div style="margin:0 0 10px;background:#ffffff;border:1px solid #e1e0d9;border-radius:8px;overflow:hidden;">
  <table style="width:100%;border-collapse:collapse;">
    $rowsHtml
  </table>
</div>
"@
}

# 페이지와 같은 구역(운임·물류비 / 환율·국제유가 / 원재료·전력)으로 나눠 싣는다. 정렬 키의 백의 자리가 구역 번호다.
$priceSectionHtml = (@($priceSectionRows | Sort-Object sort | Group-Object { [math]::Floor([double]$_.sort / 100) } | ForEach-Object {
    $gi = [int]$_.Name
    $gt = if ($gi -lt $cardGroups.Count) { [string]$cardGroups[$gi].title } elseif ($cardGroups.Count) { "기타 지표" } else { "원자재·물류 가격" }
    Get-EmailSection $gt (@($_.Group | ForEach-Object { $_.html }) -join "`n")
}) -join "`n")

$dashboardUrl = "https://jhkim0603.github.io/work-dashboard/"
$updateUrl = "https://github.com/JHKim0603/work-dashboard/actions/workflows/update-dashboard.yml"

# --- 주간 보고(월요일 메일) -----------------------------------------------------------------
# 페이지 [주간 보고 복사](template.html 의 weeklyReportText)와 같은 글을 만든다. 월요일 메일 맨 위에 붙여, 버튼을 누르지 않아도
# 메일에서 그대로 복사해 보고에 쓸 수 있게 한다. 두 곳의 규칙을 바꿀 때는 함께 바꾼다.
# 보고서 글의 증감. 화면과 같은 빼기 기호(−), 10% 이상은 정수, 0.0%는 보합(2026-11-28, 예전에는 하이픈 -3.9%).
function Format-ReportPct { param($v) if ($null -ne $v -and [math]::Abs([double]$v) -lt 0.05) { return "보합" }; Format-SignedPct $v }
function Get-PrevChangePct {
    # 마지막 값보다 6일 이상(월간 25일 이상) 앞선 가장 최근 값과 비교한다. 너무 오래된 값(주간 15일, 월간 45일 넘게)은 쓰지 않는다.
    param($pts, [bool]$monthly)
    $pts = @($pts); if ($pts.Count -lt 2) { return $null }
    $toD = { param($l) $s = [string]$l; if ($s -match '^\d{4}-\d{2}$') { $s += "-01" }; [DateTime]$d = Get-Date; if ([DateTime]::TryParse($s, [ref]$d)) { $d } else { $null } }
    $lastD = & $toD $pts[-1].label; if (-not $lastD) { return $null }
    $minGap = if ($monthly) { 25 } else { 6 }; $maxGap = if ($monthly) { 45 } else { 15 }
    for ($i = $pts.Count - 2; $i -ge 0; $i--) {
        $di = & $toD $pts[$i].label; if (-not $di) { continue }
        $gap = ($lastD - $di).TotalDays
        if ($gap -lt $minGap) { continue }
        if ($gap -gt $maxGap -or -not $pts[$i].value) { return $null }
        return ([double]$pts[-1].value / [double]$pts[$i].value - 1) * 100
    }
    $null
}
function Get-WeeklyReportText {
    if (-not $opsSummary) { return "" }
    $dows = "일월화수목금토"
    $lines = New-Object System.Collections.ArrayList
    [void]$lines.Add("[물류팀 운영 참고지표 주간 요약] $($nowKst.Month)/$($nowKst.Day)($($dows[[int]$nowKst.DayOfWeek])) 기준")
    [void]$lines.Add("")
    if ($opsSummary.headline) { [void]$lines.AddRange(@("■ 요약", "$($opsSummary.headline.title).", [string]$opsSummary.headline.text, "")) }
    $rowsById = @{}; foreach ($r in @($opsSummary.rows)) { $rowsById[[string]$r.id] = $r }
    $tileByKey = @{}; foreach ($t in @($opsSummary.tiles)) { $tileByKey[[string]$t.key] = $t }
    $seriesOf = {
        param($id)
        if ($id -eq "scfi") { if ($scfi) { return @($scfi.points) } else { return @() } }
        $lane = @($sseLanes | Where-Object { $_.id -eq $id })[0]
        if ($lane) { return @($lane.points) }
        $c = @($priceCards | Where-Object { [string]$_.id -eq $id })[0]
        if ($c) { @($c.points) } else { @() }
    }
    [void]$lines.Add("■ 분야별 (흐름은 1·3개월 기준, 괄호 안은 전주 대비)")
    foreach ($cat in @($opsSummary.categories)) {
        $items = @($cat.items)
        if ($items -contains "safe-freight") {
            $sf = $safeFreight
            if (-not $sf -or -not $sf.base) { continue }
            $parts = @()
            if ($sf.pending -and $sf.pending.effective -and $sf.applied) { $pe = [DateTime]$sf.pending.effective; $parts += "$($pe.Month)/$($pe.Day)부터 $($sf.pending.verdict)된 운임 적용" }
            $df = [double]$sf.base.diff; $ds = if ($df -gt 0) { "+" } elseif ($df -lt 0) { "−" } else { "" }
            $parts += "다음 조정($($sf.window.applyLabel)) $($sf.base.verdict) 예상$($sf.refTag), 기준 대비 $ds$([math]::Abs($df).ToString('#,0.#'))원"
            if ($null -ne $sf.base.downAt) { $parts += "남은 기간 평균 $(Format-Won $sf.base.downAt)원 이하이면 인하" }
            if ($sf.scenario -and $sf.scenario.trigger) { $parts += "유류세 인하 종료 시 $($sf.scenario.trigger.applyLabel) $($sf.scenario.trigger.verdict) 예상$($sf.scenario.trigger.refTag)" }
            [void]$lines.Add("- $($cat.title): $($parts -join ', ')")
            continue
        }
        $rows = @($items | ForEach-Object { $rowsById[[string]$_] } | Where-Object { $_ -and $null -ne $_.value })
        if (-not $rows.Count) { continue }
        $leadId = [string]@($config.opsSummary.categories | Where-Object { $_.key -eq $cat.key })[0].lead
        $rows = @($rows | Sort-Object { if ([string]$_.id -eq $leadId) { 0 } else { 1 } })
        $parts = foreach ($r in $rows) {
            $pts = @(& $seriesOf ([string]$r.id))
            $monthly = $pts.Count -gt 0 -and ([string]$pts[-1].label).Length -eq 7
            $ch = Get-PrevChangePct $pts $monthly
            $notes = @()
            if ($null -ne $ch) { $notes += "$(if ($monthly) { '전월' } else { '전주' }) $(Format-ReportPct $ch)" }
            if ($r.since) { $notes += [string]$r.since.short }
            elseif ($r.rangeName -eq "1년" -and ($r.band -eq "최고" -or $r.band -eq "최저")) { $notes += "1년 중 $($r.band)" }
            if ($r.streak -and $r.streak.short) { $notes += [string]$r.streak.short }
            if ($r.changed -and $r.prevTrend) { $notes += "흐름이 지난주 $($r.prevTrend)에서 $($r.trend)$(Get-JosaRo ([string]$r.trend)) 바뀜" }
            $n = $notes -join ", "
            $num = [double]$r.value
            $raw = "$($r.currency)$($num.ToString('#,0.##'))"
            $u = [string]$r.unit
            $unitTxt = if (-not $u -or $u -eq "pt" -or $u -eq "USD") { "" } elseif ($r.currency -and $u -match '^(위안|USD|달러)/') { $u -replace '^[^/]+', '' } else { $u }
            $val = if ($r.krw) { "톤당 약 $([math]::Round([double]$r.krw / 10000).ToString('#,0'))만 원($raw$(if ($n) { ', ' + $n }))" }
                   elseif ($u -eq "원/USD") { "$([math]::Round($num).ToString('#,0'))원$(if ($n) { " ($n)" })" }
                   else { "$raw$unitTxt$(if ($n) { " ($n)" })" }
            "$(if ($r.short) { $r.short } else { $r.name }) $val"
        }
        $t = $tileByKey[[string]$cat.key]
        [void]$lines.Add("- $($cat.title)$(if ($t) { ' ' + $t.word }): $(@($parts) -join ', ')")
    }
    $sched = @($schedule | Where-Object { $_.kind -ne "발표" -and $_.dDay -ge 0 -and $_.dDay -le 31 })
    if ($sched.Count) {
        [void]$lines.AddRange(@("", "■ 다가오는 일정"))
        foreach ($x in $sched) {
            $dt = [DateTime]$x.date
            $extra = if ($x.note -and $x.kind -eq "정책" -and $x.note -match '예상') { "($($x.note))" } else { "" }
            [void]$lines.Add("- $($dt.Month)/$($dt.Day)($($dows[[int]$dt.DayOfWeek])) $($x.title)$extra")
        }
    }
    [void]$lines.AddRange(@("", "상승과 하락은 1개월과 3개월 변화를 지표마다 평소 움직임과 비교해 자동으로 정합니다. 대시보드: $($opsSummary.dashboardUrl)"))
    $lines -join "`n"
}
$weeklyHtml = ""
# 글은 매번 만들어 실행 기록에 남기고(문구 점검용), 메일에는 월요일에만 붙인다.
$weeklyText = Get-WeeklyReportText
if ($weeklyText) { Write-Host "주간 보고 글 ($($weeklyText.Length)자):"; $weeklyText -split "`n" | ForEach-Object { Write-Host "  | $_" } }
if ($nowKst.DayOfWeek -eq [DayOfWeek]::Monday -or $env:FORCE_WEEKLY_REPORT -eq "1") {
    if ($weeklyText) {
        $wEnc = [System.Net.WebUtility]::HtmlEncode($weeklyText) -replace "`n", "<br>"
        $weeklyHtml = @"
$(Get-MailLabel "주간 보고")
<div style="margin:0;$mailCard">
  <div style="font-size:12px;color:#6e6c66;margin-bottom:6px;">월요일 메일에만 싣습니다. 그대로 복사해 보고에 쓸 수 있습니다.</div>
  <div style="font-size:12.5px;line-height:1.65;color:#0b0b0b;">$wEnc</div>
</div>
"@
        Write-Host "  주간 보고 글을 메일에 붙임 ($($weeklyText.Length)자)"
    }
}

# The color-scheme meta pair says this mail is designed for light and only light. Without it,
# Gmail's and Apple Mail's dark modes decide for themselves which colours to invert, and they
# invert backgrounds more eagerly than text - which is how a card ends up dark grey with the
# near-black heading still sitting on it. Declaring one scheme opts the message out of that
# guesswork. Kept as a PowerShell comment rather than an HTML one: every byte inside the
# heredoc is mailed, and this mail is at 78% of the size Gmail clips at.
# 메일 그림: <!--MAIL_CHARTS--> 자리에 워크플로의 mail_charts.py 가 결론 바로 아래 그림 두 장(핵심 지표 6개월 흐름,
# 내륙운송료)을 끼운다(첨부 그림을 cid 로 부름). 그림을 못 만들면 주석 그대로 남아 글로만 나간다.
# 가격 카드 목록($priceSectionHtml)은 그림과 요약표가 대신해 메일에서 뺐다(2026-11-12 사용자 결정, 메일에서 가장 긴 부분).
# 순서와 구역 이름은 화면과 같다(2026-11-13): [핵심 지표] → 수집 실패 → [주간 보고] → [날씨·일정·태풍] 날씨, 일정, 태풍 → [수급 뉴스] 눈여겨볼 기사, 분야별 기사.
# 예전에는 44일 뒤 연휴 상자가 결론보다 먼저 나와 휴대폰 첫 화면이 연휴 안내였다.
# 타일 줄은 <!--FALLBACK_START-->…<!--FALLBACK_END--> 로 감싸 그림이 들어가면 mail_charts.py 가 지운다(숫자가 그림·표와 세 번 겹쳤다).
# <!--HEALTH--> 자리에는 워크플로의 tools/health_check.py 가 세 대시보드 자동 실행에 이상이 있는 날만 '자동 실행 점검' 상자를 끼운다(2026-12-23).
$emailHtml = @"
<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="utf-8">
<meta name="color-scheme" content="light">
<meta name="supported-color-schemes" content="light">
</head>
<body style="margin:0;padding:0;background:#f9f9f7;font-family:'Malgun Gothic',sans-serif;">
<div style="max-width:600px;margin:0 auto;padding:24px 16px;">
  <h2 style="margin:0 0 4px;color:#0b0b0b;">물류팀 운영 참고지표 Dashboard</h2>
  <div style="font-size:12px;color:#898781;margin-bottom:14px;">$emailDateStr 기준</div>
  <div style="margin-bottom:16px;">
    <a href="$dashboardUrl" style="display:inline-block;background:#2a78d6;color:#ffffff;font-size:13px;font-weight:bold;text-decoration:none;padding:10px 18px;border-radius:6px;">📋 대시보드 열기 →</a>
    <a href="$updateUrl" style="display:inline-block;margin-left:8px;background:#ffffff;color:#2a78d6;border:1px solid #cfe0f5;font-size:13px;font-weight:bold;text-decoration:none;padding:9px 16px;border-radius:6px;">🔄 지금 업데이트</a>
  </div>
  <!--HEALTH-->
  $opsHtml
  $failureHtml
  $weeklyHtml
  $(Get-MailLabel "날씨·일정·태풍")
  $(Get-EmailSection "" ($weatherRowsHtml -join "`n"))
  $weatherFailHtml
  $holidayHtml
  $typhoonHtml
  $(if ($highlightHtml -or @($materialsHtml).Count) { Get-MailLabel "수급 뉴스" })
  $highlightHtml
  $(Get-EmailSection "" ($materialsHtml -join "`n"))
  <div style="margin-top:16px;font-size:12px;color:#898781;line-height:1.6;">
    출처: 날씨 Open-Meteo, 공휴일 Nager.Date, 해외 휴무 Google 캘린더, 태풍 GDACS, 환율과 국제유가 Yahoo Finance, 국내 유가 오피넷, 운임지수 상하이해운거래소·한국해양진흥공사, 합성수지 선물 대련·정저우 상품거래소, 물가지수 한국은행, 수출입 통계 관세청, 해상 예보 Open-Meteo, 해협 통항 IMF PortWatch, KCl World Bank, 뉴스 Google 뉴스. 업무 참고용 요약입니다.<br>
    자세한 내용은 <a href="$dashboardUrl" style="color:#2a78d6;">대시보드</a>에서 볼 수 있습니다.
  </div>
</div>
</body></html>
"@

# 제목 특이사항. 본문은 이미 태풍·특보·연휴·가격을 각 블록에서 보여주지만 그건 메일을 열어야
# 보인다. 매일 같은 제목이 오면 오늘이 열어볼 날인지를 받은편지함에서 구분할 수 없고, 그래서
# 정작 태풍이 뜬 날의 메일도 여느 날과 똑같이 지나치게 된다.
#
# 우선순위는 "얼마나 시급히 일정을 바꿔야 하는가" 순이다. 태풍은 이미 떠 있는 배와 입고일에
# 걸리니 가장 위, 기상특보는 당일 작업에 걸리니 그 다음, 연휴는 미리 알수록 좋지만 D-7 안쪽이
# 아니면 매일 띄울 이유가 없고, 가격은 급변했을 때만 올린다.
$wdHighlights = New-Object System.Collections.ArrayList

if ($typhoon -and $typhoon.active.Count -gt 0) {
    $anyDirect = @($typhoon.active | Where-Object { $_.impact -eq "direct" }).Count -gt 0
    $names = (@($typhoon.active | ForEach-Object { $_.name }) -join ", ")
    $kind = if ($anyDirect) { "직접 영향" } else { "항로 영향" }
    [void]$wdHighlights.Add([PSCustomObject]@{ text = "태풍 $names $kind"; priority = 100 })
}

foreach ($w in $weather) {
    # 오늘 특보만 제목에 올린다. 예보 특보까지 넣으면 한여름엔 거의 매일 붙어서 신호가 죽는다.
    foreach ($a in @($w.advisories)) {
        if (-not $a) { continue }
        $short = ($a.text -split '\(')[0]
        $pri = if ($a.tone -eq "danger") { 95 } else { 90 }
        [void]$wdHighlights.Add([PSCustomObject]@{ text = "$($w.displayName) $short"; priority = $pri })
    }
}

if ($holiday -and $holiday.dDay -le 7) {
    $names = ($holiday.holidayNames | Select-Object -Unique) -join "/"
    $dText = if ($holiday.dDay -eq 0) { "오늘부터" } else { "D-$($holiday.dDay)" }
    [void]$wdHighlights.Add([PSCustomObject]@{ text = "$names 연휴 $dText"; priority = 70 })
}

# A Vietnam/China block of three days or more, from ten days out. Shorter ones (a single 문화의 날)
# rarely move a shipment; a week-long 국경절 or 뗏 does, and ten days is when it can still be
# worked around.
foreach ($f in @($foreignHolidays | Where-Object { $_.days -ge 3 -and $_.dDay -le 10 })) {
    $dText = if ($f.dDay -le 0) { "진행 중" } else { "D-$($f.dDay)" }
    [void]$wdHighlights.Add([PSCustomObject]@{ text = "$($f.country) $($f.name) $dText"; priority = 68 })
}

# 가격은 주간·월간 시계열이라 주식처럼 흔들리지 않는다. 5%면 이 계열들에서는 충분히 드문 폭이다.
#
# 다만 폭보다 먼저 따지는 건 "이번에 새로 들어온 값인가"다. 계열마다 갱신 주기가 일간부터
# 연간까지 제각각이라, 폭만 보면 갱신이 느린 계열이 제 주기 내내 제목을 차지한다. 시점 라벨이
# 지난 실행과 같다면 값도 그대로이므로 오늘의 소식이 아니다.
# 기준은 카드마다 config.cardAlertPct 로 바꿀 수 있고, 없으면 5% 다.
# 제목 알림에 쓸 지표 짧은 이름(요약표의 short). 없으면 카드 이름을 쓴다.
$subjShort = @{}
if ($opsSummary) { foreach ($r0 in @($opsSummary.rows)) { if ($r0.short) { $subjShort[[string]$r0.id] = [string]$r0.short } } }
foreach ($c in $priceCards) {
    $pts = @($c.points)
    if ($pts.Count -lt 2) { continue }
    $prevLabel = Get-BaselineLabel $c.id
    # 기록이 없으면(첫 실행) 새 값인지 알 수 없으므로 올리지 않는다 - 모르는 쪽을 조용히 둔다.
    if (-not $prevLabel -or $prevLabel -eq [string]$pts[-1].label) { continue }
    $lv = $pts[-1].value; $pv = $pts[-2].value
    if (-not $pv) { continue }
    $pctChg = (($lv - $pv) / $pv) * 100
    # 제목 알림의 지표 이름은 요약표와 같은 짧은 이름, 음수는 화면과 같은 '−'(2026-11-13 메일 형식 통일).
    $nmS = if ($subjShort.ContainsKey([string]$c.id)) { $subjShort[[string]$c.id] } else { [string]$c.displayName }
    if ([math]::Abs($pctChg) -ge (Get-ChangeAlertPct $c.id)) {
        [void]$wdHighlights.Add([PSCustomObject]@{ text = "$nmS $(Format-SignedPct $pctChg)"; priority = [math]::Abs($pctChg) })
    }
    # 기준가(계약·예산 단가)에서 alertPct 이상 벗어난 새 값. 같은 '새 값' 게이트를 거치므로
    # 기준을 넘은 채 머무는 동안 매일 제목을 차지하지는 않는다 - 새 시점이 들어올 때마다 한 번.
    $tg = $cardTargets[[string]$c.id]
    if ($tg) {
        $dev = (([double]$lv - [double]$tg.ref) / [double]$tg.ref) * 100
        $limit = if ($null -ne $tg.alertPct) { [double]$tg.alertPct } else { 5 }
        if ([math]::Abs($dev) -ge $limit) {
            $tLabel = if ($tg.label) { $tg.label } else { "기준가" }
            [void]$wdHighlights.Add([PSCustomObject]@{ text = "$nmS $tLabel 대비 $(Format-SignedPct $dev)"; priority = 85 })
        }
    }
}
# 안전운임: 다음 조정 판정이 지난 메일과 달라진 날(동결 → 인상 등)에만 제목에 올린다. 판정은
# 분기 내내 같은 값이라 '새 값' 게이트 없이 올리면 석 달 동안 매일 제목을 차지한다. 기록이 없는
# 첫 메일은 다른 카드처럼 올리지 않는다. 유류세 인하 종료는 연휴처럼 D-7 안쪽에서만 올린다.
$sfState = $null
if ($safeFreight) {
    $sfState = "$($safeFreight.window.key):$($safeFreight.base.verdict)"
    if ($mailedLabels.ContainsKey("safe-freight") -and $mailedLabels["safe-freight"] -ne $sfState -and $safeFreight.base.verdict -ne "동결") {
        $ef = [DateTime]$safeFreight.window.effective
        [void]$wdHighlights.Add([PSCustomObject]@{ text = "안전운임 $($safeFreight.base.verdict) 예상($($ef.Month)~$($ef.AddMonths(2).Month)월 적용$(if ($safeFreight.refTag) { ', 참고' }))"; priority = 80 })
    }
    $s = $safeFreight.scenario
    if ($s -and $s.dDay -ge 0 -and $s.dDay -le 7) {
        [void]$wdHighlights.Add([PSCustomObject]@{ text = "유류세 인하 종료 D-$($s.dDay)(안전운임 영향)"; priority = 66 })
    }
}

# 흐름 전환(Mintec 의 추세 전환 알림 방식). 지난 메일에 실린 방향과 비교해, 상승 또는 하락으로 새로 바뀐 날에만 올린다.
# 기록이 없는 첫 메일은 올리지 않는다. 1주 전 판정과 비교하는 페이지 표시와 달리 메일은 '지난 메일'이 기준이라 한 번만 뜬다.
if ($opsSummary) {
    foreach ($r in @($opsSummary.rows)) {
        if (-not $r.tone -or $r.id -eq "safe-freight" -or $r.trend -eq "수집 실패" -or $r.trend -eq "기록 부족") { continue }
        $tk = "trend-$($r.id)"
        if ($mailedLabels.ContainsKey($tk) -and $mailedLabels[$tk] -ne [string]$r.tone -and ($r.tone -eq "up" -or $r.tone -eq "down")) {
            $dirWord = if ($r.tone -eq "up") { "상승" } else { "하락" }
            [void]$wdHighlights.Add([PSCustomObject]@{ text = "$($r.short) $dirWord 전환"; priority = 78 })
        }
    }
}

$scfiPrevLabel = Get-BaselineLabel "scfi"
if ($scfi -and $scfi.changePct -and $scfiPrevLabel -and $scfiPrevLabel -ne [string]$scfi.currentDate `
    -and [math]::Abs($scfi.changePct) -ge (Get-ChangeAlertPct "scfi")) {
    $nmS = if ($subjShort.ContainsKey("scfi")) { $subjShort["scfi"] } else { "SCFI" }
    [void]$wdHighlights.Add([PSCustomObject]@{ text = "$nmS $(Format-SignedPct $scfi.changePct)"; priority = [math]::Abs($scfi.changePct) })
}

$wdTop = @($wdHighlights | Sort-Object priority -Descending | Select-Object -First 3 -ExpandProperty text)
$wdSubjectSuffix = if ($wdTop.Count -gt 0) { " · ⚠ " + ($wdTop -join ", ") } else { "" }

# 태그 사이 줄바꿈+들여쓰기는 공백 한 칸과 같게 렌더링되므로 한 칸으로 줄인다. 없애지는 않는다 -
# <span>$386.9</span> <span>/mt</span> 처럼 인라인 요소 사이의 줄바꿈은 눈에 보이는 띄어쓰기다.
$emailHtml = [regex]::Replace($emailHtml, '>[ \t]*\r?\n\s*<', '> <')

$utf8NoBom = New-Object System.Text.UTF8Encoding $false
[System.IO.File]::WriteAllText((Join-Path $root "email-summary.html"), $emailHtml, $utf8NoBom)
[System.IO.File]::WriteAllText((Join-Path $root "email-subject.txt"), "물류팀 운영 참고지표 Dashboard - $emailDateStr$wdSubjectSuffix", $utf8NoBom)
$emailKb = [math]::Round($utf8NoBom.GetByteCount($emailHtml) / 1KB, 1)
Write-Host "Email summary written: email-summary.html ($emailKb KB)"
# Gmail 은 본문이 102KB 를 넘으면 뒷부분을 '[메시지 잘림]'으로 접는다 - 이 메일에서는 맨 아래 수급
# 뉴스가 사라진다. 카드나 섹션이 늘 때마다 조금씩 차오르므로, 넘기 전에 실행 화면에 드러나게 한다.
# 배포는 막지 않는다: 잘릴 위험이 있다는 것이지 틀린 페이지가 아니다.
if ($emailKb -gt 90) {
    Write-Warning "메일 본문 $emailKb KB - Gmail 잘림 기준(102KB)에 가깝습니다. 차트 막대 수나 섹션을 줄이세요."
    if ($env:CI) { Write-Host "::warning::메일 본문 $emailKb KB - Gmail 잘림 기준 102KB 의 $([math]::Round($emailKb / 102 * 100))%" }
}

# 이 메일이 실제로 나가면 워크플로가 이 파일을 mailed-labels.json 으로 승격한다. 오늘 못 가져온
# 카드는 지난 메일의 라벨을 그대로 물려준다 — 빼 버리면 다음 메일이 그 카드를 직전 실행 기준으로
# 판정하게 되어, 바로 그 카드에서 위의 누락이 다시 생긴다.
$nextMailed = @{}
foreach ($k in $mailedLabels.Keys) { $nextMailed[$k] = $mailedLabels[$k] }
foreach ($c in $priceCards) {
    $pts = @($c.points)
    if ($pts.Count -gt 0) { $nextMailed[[string]$c.id] = [string]$pts[-1].label }
}
if ($scfi -and $scfi.currentDate) { $nextMailed["scfi"] = [string]$scfi.currentDate }
if ($sfState) { $nextMailed["safe-freight"] = $sfState }
if ($opsSummary) {
    foreach ($r in @($opsSummary.rows)) {
        if ($r.tone -and $r.id -ne "safe-freight" -and $r.trend -ne "수집 실패" -and $r.trend -ne "기록 부족") { $nextMailed["trend-$($r.id)"] = [string]$r.tone }
    }
}
$nextMailedOrdered = [ordered]@{}
foreach ($k in ($nextMailed.Keys | Sort-Object)) { $nextMailedOrdered[$k] = $nextMailed[$k] }
[System.IO.File]::WriteAllText((Join-Path $root "mailed-labels.next.json"), (ConvertTo-Json -InputObject $nextMailedOrdered), $utf8NoBom)

