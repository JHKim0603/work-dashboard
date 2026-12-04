# dashboard-common.ps1 - stockdashboard 와 work-dashboard 가 함께 쓰는 함수(2026-12-04, 점검 뒤 4번 구조 정리).
# 두 저장소에 글자 하나까지 같은 파일로 두고, 각 워크플로가 다른 저장소의 이 파일과 비교해 다르면 경고한다(news-filter.ps1 과 같은 방식).
# 고치면 두 저장소를 같이 고친다. 함수는 부른 스크립트의 변수($headers, $script:prefetched)를 부를 때 읽는다.
# Get-JosaRo 는 두 저장소의 판이 달랐다. 괄호 앞 말과 숫자·영문 끝을 가리는 주식 판으로 맞췄다(업무 판은 한글 끝만 봐서 '30로'가 될 수 있었음).

function Invoke-Prefetch {
    param([string[]]$urls, [int]$concurrency = 3, [int]$timeoutSec = 25, [int]$pauseMs = 300)
    $urls = @($urls | Where-Object { $_ } | Select-Object -Unique)
    if ($urls.Count -eq 0) { return }
    $handler = New-Object System.Net.Http.HttpClientHandler
    $handler.AutomaticDecompression = [System.Net.DecompressionMethods]::GZip -bor [System.Net.DecompressionMethods]::Deflate
    $client = New-Object System.Net.Http.HttpClient($handler)
    $client.Timeout = [TimeSpan]::FromSeconds($timeoutSec)
    [void]$client.DefaultRequestHeaders.TryAddWithoutValidation("User-Agent", $headers["User-Agent"])
    $got = 0
    try {
        for ($i = 0; $i -lt $urls.Count; $i += $concurrency) {
            $batch = @($urls[$i..([Math]::Min($i + $concurrency, $urls.Count) - 1)])
            $tasks = @(foreach ($u in $batch) { $client.GetAsync($u) })
            # 하나라도 실패하면 WaitAll 이 던진다. 개별 상태를 아래에서 보므로 여기서는 삼킨다.
            try { [System.Threading.Tasks.Task]::WaitAll([System.Threading.Tasks.Task[]]$tasks) } catch { }
            for ($j = 0; $j -lt $batch.Count; $j++) {
                $t = $tasks[$j]
                if ($t.Status -ne [System.Threading.Tasks.TaskStatus]::RanToCompletion) { continue }
                if (-not $t.Result.IsSuccessStatusCode) { continue }
                $script:prefetched[$batch[$j]] = $t.Result.Content.ReadAsStringAsync().Result
                $got++
            }
            if ($i + $concurrency -lt $urls.Count) { Start-Sleep -Milliseconds $pauseMs }
        }
    } finally {
        $client.Dispose()
    }
    Write-Host "  동시 조회 $got/$($urls.Count)건 (나머지는 순차 조회로 재시도)"
}

function Get-Prefetched {
    param([string]$url)
    if (-not $script:prefetched.ContainsKey($url)) { return $null }
    $content = $script:prefetched[$url]
    $script:prefetched.Remove($url)
    $content
}

function Test-TitleHasAny {
    param([string]$title, [string[]]$words)
    foreach ($w in $words) { if ($title.IndexOf($w, [StringComparison]::OrdinalIgnoreCase) -ge 0) { return $true } }
    $false
}

function Get-MailLabel { param([string]$t) "<div style='margin:22px 0 7px;font-size:12px;font-weight:700;color:#6e6c66;letter-spacing:0.6px;'>$t</div>" }

function Get-JosaRo {
    param([string]$word)
    $w = ($word -replace '(\s*[\(\[][^\(\)\[\]]*[\)\]])+\s*$', '') -replace '\s+$', ''
    if (-not $w) { return "로" }
    $ch = $w[$w.Length - 1]
    $code = [int]$ch
    if ($code -ge 0xAC00 -and $code -le 0xD7A3) { $f = ($code - 0xAC00) % 28; if ($f -eq 0 -or $f -eq 8) { return "로" } else { return "으로" } }
    if ("036".Contains([string]$ch)) { return "으로" }
    if ("LMNlmn".Contains([string]$ch)) { return "으로" }
    "로"
}
