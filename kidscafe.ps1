# 서울형 키즈카페 빈자리 현황판 생성기
# 사용법: '현황판 열기.bat' 더블클릭 (또는 powershell -ExecutionPolicy Bypass -File kidscafe.ps1)
#   -RefreshFacilities : 시설 목록/좌표를 강제로 다시 받기
#   -NoOpen            : 다 만든 뒤 브라우저로 열지 않기
#   -OutDir 폴더       : 휴대폰용(index.html)과 PC용(pc.html) 페이지를 이 폴더에도 저장 (GitHub Pages 용)
param([switch]$RefreshFacilities, [switch]$NoOpen, [string]$OutDir)

$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

$Root = Split-Path -Parent $MyInvocation.MyCommand.Path
$Base = 'https://umppa.seoul.go.kr/icare'
$Utf8 = New-Object System.Text.UTF8Encoding($false)

$cfg = Get-Content (Join-Path $Root 'config.json') -Raw -Encoding UTF8 | ConvertFrom-Json

# 한국 시간 기준 (GitHub 서버는 UTC 라서 직접 변환)
function Get-KstNow {
  foreach ($tzId in @('Asia/Seoul', 'Korea Standard Time')) {
    try { return [TimeZoneInfo]::ConvertTimeFromUtc([DateTime]::UtcNow, [TimeZoneInfo]::FindSystemTimeZoneById($tzId)) } catch {}
  }
  return [DateTime]::UtcNow.AddHours(9)
}
$Delay = 150
if ($cfg.requestDelayMs) { $Delay = [int]$cfg.requestDelayMs }

$Session = New-Object Microsoft.PowerShell.Commands.WebRequestSession

# ---------------------------------------------------------------- 공휴일
# 대체공휴일 포함. 새 공휴일(선거일 등)은 config.json 의 extraHolidays 에 "YYYY-MM-DD" 로 추가.
$Holidays = @{
  '2026-01-01'='신정'; '2026-02-16'='설날'; '2026-02-17'='설날'; '2026-02-18'='설날'
  '2026-03-01'='삼일절'; '2026-03-02'='대체공휴일'; '2026-05-05'='어린이날'
  '2026-05-24'='부처님오신날'; '2026-05-25'='대체공휴일'; '2026-06-03'='지방선거'
  '2026-06-06'='현충일'; '2026-08-15'='광복절'; '2026-08-17'='대체공휴일'
  '2026-09-24'='추석'; '2026-09-25'='추석'; '2026-09-26'='추석'; '2026-09-28'='대체공휴일'
  '2026-10-03'='개천절'; '2026-10-05'='대체공휴일'; '2026-10-09'='한글날'; '2026-12-25'='성탄절'
  '2027-01-01'='신정'; '2027-02-06'='설날'; '2027-02-07'='설날'; '2027-02-08'='설날'
  '2027-02-09'='대체공휴일'; '2027-03-01'='삼일절'; '2027-05-05'='어린이날'
  '2027-05-13'='부처님오신날'; '2027-06-06'='현충일'; '2027-08-15'='광복절'
  '2027-08-16'='대체공휴일'; '2027-09-14'='추석'; '2027-09-15'='추석'; '2027-09-16'='추석'
  '2027-10-03'='개천절'; '2027-10-04'='대체공휴일'; '2027-10-09'='한글날'
  '2027-10-11'='대체공휴일'; '2027-12-25'='성탄절'; '2027-12-27'='대체공휴일'
}
foreach ($h in @($cfg.extraHolidays)) { if ($h) { $Holidays[[string]$h] = '쉬는 날' } }

# ---------------------------------------------------------------- HTTP
function Get-Html([string]$Url) {
  for ($i = 1; $i -le 3; $i++) {
    try {
      Start-Sleep -Milliseconds $Delay
      return (Invoke-WebRequest -Uri $Url -UseBasicParsing -WebSession $Session -TimeoutSec 30).Content
    } catch {
      if ($i -eq 3) { throw }
      Start-Sleep -Seconds (2 * $i)
    }
  }
}

function Get-SlotJson([string]$Id, [string]$Date, [int]$Dow) {
  for ($i = 1; $i -le 3; $i++) {
    try {
      Start-Sleep -Milliseconds $Delay
      $r = Invoke-WebRequest -Uri "$Base/user/kidsCafeResve/ND_selectResveTmeList.do" -Method POST `
        -Body @{ q_fcltyId = $Id; q_resveDe = $Date; q_dayNo = $Dow } -UseBasicParsing -WebSession $Session -TimeoutSec 30
      return ($r.Content | ConvertFrom-Json)
    } catch {
      if ($i -eq 3) { throw }
      Start-Sleep -Seconds (2 * $i)
    }
  }
}

function Clean-Text([string]$s) { (($s -replace '<[^>]+>', ' ') -replace '&nbsp;', ' ' -replace '\s+', ' ').Trim() }

# ---------------------------------------------------------------- 시설 목록 (캐시)
function Update-Facilities {
  Write-Host '시설 목록을 받는 중...'
  $list = New-Object System.Collections.ArrayList
  $seen = @{}
  # q_rowPerPage=5 를 꼭 같이 보내야 2페이지 이후가 나옵니다(사이트 특성).
  for ($p = 1; $p -le 80; $p++) {
    $html = Get-Html "$Base/user/kidsCafe/BD_selectKidsCafeList.do?q_hiddenVal=1&q_fcltyStle=2001&q_rowPerPage=5&q_currPage=$p"
    $blocks = [regex]::Matches($html, '(?s)<div class="kidscafe_wrap">(.*?)<!-- kidscafe_wrap end -->')
    $new = 0
    foreach ($b in $blocks) {
      $t = $b.Groups[1].Value
      $id = [regex]::Match($t, 'q_fcltyId=([A-Za-z0-9]+)').Groups[1].Value
      if (-not $id -or $seen.ContainsKey($id)) { continue }
      $seen[$id] = 1; $new++
      $yr = [regex]::Match($t, '(\d{4})년생\s*~\s*(\d{4})년생')
      $addr = Clean-Text ([regex]::Match($t, '(?s)주&nbsp;.*?<dd class="age">(.*?)</dd>').Groups[1].Value)
      [void]$list.Add([pscustomobject]@{
        id      = $id
        name    = Clean-Text ([regex]::Match($t, '(?s)<h3>(.*?)</h3>').Groups[1].Value)
        gu      = [regex]::Match($addr, '(\S+구)').Groups[1].Value
        addr    = $addr
        ageText = Clean-Text ([regex]::Match($t, '(?s)이용연령</dt>\s*<dd[^>]*>(.*?)</dd>').Groups[1].Value)
        yrYoung = $(if ($yr.Success) { [int]$yr.Groups[1].Value } else { $null })
        yrOld   = $(if ($yr.Success) { [int]$yr.Groups[2].Value } else { $null })
        resv    = [bool]($t -match 'BD_selectKidsCafeResveCal')
        lat     = $null
        lng     = $null
      })
    }
    if ($new -eq 0) { break }
    if ($p % 5 -eq 0) { Write-Host ("  {0}페이지까지 {1}곳" -f $p, $list.Count) }
  }
  Write-Host ("시설 {0}곳의 위치를 확인하는 중... (처음 한 번만 오래 걸려요)" -f $list.Count)
  foreach ($f in $list) {
    if (-not $f.resv) { continue }
    try {
      $h = Get-Html "$Base/user/kidsCafe/BD_selectKidsCafeDirections.do?q_fcltyId=$($f.id)"
      $m = [regex]::Match($h, 'setPoint\("([\d\.]+)"\s*,\s*"([\d\.]+)"')
      if ($m.Success) { $f.lat = [double]$m.Groups[1].Value; $f.lng = [double]$m.Groups[2].Value }
    } catch { Write-Host "  위치 확인 실패: $($f.name)" }
  }
  $cache = [pscustomobject]@{ updatedAt = (Get-Date).ToString('yyyy-MM-dd HH:mm'); facilities = $list }
  [IO.File]::WriteAllText((Join-Path $Root 'facilities.json'), ($cache | ConvertTo-Json -Depth 5), $Utf8)
  return $cache
}

$cachePath = Join-Path $Root 'facilities.json'
$cache = $null
if ((Test-Path $cachePath) -and -not $RefreshFacilities) {
  $cache = [IO.File]::ReadAllText($cachePath, $Utf8) | ConvertFrom-Json
  $age = (Get-Date) - [datetime]::ParseExact($cache.updatedAt, 'yyyy-MM-dd HH:mm', $null)
  $maxDays = 7
  if ($cfg.facilityCacheDays) { $maxDays = [int]$cfg.facilityCacheDays }
  if ($age.TotalDays -gt $maxDays) { $cache = $null }
}
if (-not $cache) { $cache = Update-Facilities }
$facilities = @($cache.facilities)

# ---------------------------------------------------------------- 대상 시설 고르기
function Test-NameMatch($f, $patterns) {
  foreach ($p in @($patterns)) {
    if ($p -and (($f.name -like "*$p*") -or ($f.id -eq $p))) { return $true }
  }
  return $false
}

function Get-DistanceKm($lat1, $lng1, $lat2, $lng2) {
  $r = 6371.0
  $dLat = ($lat2 - $lat1) * [Math]::PI / 180
  $dLng = ($lng2 - $lng1) * [Math]::PI / 180
  $a = [Math]::Sin($dLat / 2) * [Math]::Sin($dLat / 2) +
       [Math]::Cos($lat1 * [Math]::PI / 180) * [Math]::Cos($lat2 * [Math]::PI / 180) *
       [Math]::Sin($dLng / 2) * [Math]::Sin($dLng / 2)
  return $r * 2 * [Math]::Atan2([Math]::Sqrt($a), [Math]::Sqrt(1 - $a))
}

$oLat = $cfg.originLat; $oLng = $cfg.originLng
$originLabel = '직접 입력한 위치'
if ($cfg.originName) { $originLabel = [string]$cfg.originName }
if (-not $oLat -or -not $oLng) {
  $o = $facilities | Where-Object { $_.name -like "*$($cfg.originFacility)*" -and $_.lat } | Select-Object -First 1
  if (-not $o) { throw "기준 위치 시설 '$($cfg.originFacility)'을 찾지 못했어요. config.json 의 originFacility 또는 originLat/originLng 를 확인하세요." }
  $oLat = $o.lat; $oLng = $o.lng; $originLabel = $o.name
}

$birthYears = @($cfg.childBirthYears | ForEach-Object { [int]$_ })
$targets = New-Object System.Collections.ArrayList
foreach ($f in $facilities) {
  if (-not $f.resv -or -not $f.lat) { continue }
  if (Test-NameMatch $f $cfg.exclude) { continue }
  $fav = Test-NameMatch $f $cfg.favorites
  $dist = Get-DistanceKm $oLat $oLng $f.lat $f.lng
  $ageOk = $true
  if ($f.yrYoung -and $f.yrOld) {
    foreach ($y in $birthYears) { if ($y -gt $f.yrYoung -or $y -lt $f.yrOld) { $ageOk = $false } }
  }
  if ($fav -or ($ageOk -and $dist -lt [double]$cfg.radiusKm)) {
    $short = ($f.name -replace '^서울형\s*키즈카페\s*', '' -replace '\s*\(.*$', '').Trim()
    [void]$targets.Add([pscustomobject]@{ f = $f; fav = $fav; dist = $dist; ageOk = $ageOk; short = $short })
  }
}
$targets = @($targets | Sort-Object @{ Expression = { -not $_.fav } }, dist)
Write-Host ("대상 시설 {0}곳 (기준: {1}, 반경 {2}km)" -f $targets.Count, $originLabel, $cfg.radiusKm)

# ---------------------------------------------------------------- 날짜별 빈자리 수집
$now = Get-KstNow
$todayStr = $now.ToString('yyyy-MM-dd')
$months = @($now, $now.AddMonths(1))
$includeGroup = [bool]$cfg.includeGroupSlots
$out = New-Object System.Collections.ArrayList
$maxOpen = $todayStr
$n = 0

foreach ($t in $targets) {
  $n++
  $f = $t.f
  Write-Host ("[{0}/{1}] {2}" -f $n, $targets.Count, $t.short)
  $days = @{}
  $lastOpen = ''
  foreach ($mDate in $months) {
    $y = $mDate.Year; $m = $mDate.Month
    try {
      $html = Get-Html ("$Base/user/kidsCafeResve/BD_selectKidsCafeResveCal.do?q_fcltyId={0}&q_year={1}&q_month={2:D2}" -f $f.id, $y, $m)
    } catch { Write-Host "  달력을 못 받았어요: $_"; continue }
    $tds = [regex]::Matches($html, '(?s)<td dataDow="(\d)"[^>]*title="(\d+)일 (예약가능|예약불가)"[^>]*>(.*?)</td>')
    foreach ($td in $tds) {
      $dow = [int]$td.Groups[1].Value
      $ds = '{0}-{1:D2}-{2:D2}' -f $y, $m, [int]$td.Groups[2].Value
      if ($ds -lt $todayStr) { continue }
      $txt = Clean-Text ($td.Groups[4].Value -replace '(?s)<span>\d+</span>', '')
      if ($td.Groups[3].Value -eq '예약가능') {
        try { $j = Get-SlotJson $f.id $ds $dow } catch { $days[$ds] = @{ s = 'err' }; continue }
        $slots = New-Object System.Collections.ArrayList
        foreach ($s in @($j.value.tmeData)) {
          if (-not $s -or $s.restdeCtgCd) { continue }
          if (-not $includeGroup -and ($s.tmeSeCode -eq '1002' -or $s.tmeSeNm -like '*단체*')) { continue }
          $left = [int]$s.resvePsncpa - [int]$s.resveNmpr
          if ($left -lt 0) { $left = 0 }
          [void]$slots.Add(@{ n = [int]$s.tmeSn; t = [string]$s.tmeSeNm; b = [string]$s.useBeginTime; e = [string]$s.useEndTime; l = $left; c = [int]$s.resvePsncpa })
        }
        $days[$ds] = @{ s = 'open'; slots = $slots }
        if ($ds -gt $lastOpen) { $lastOpen = $ds }
      } elseif ($txt -and $txt -notmatch '\d+회') {
        $days[$ds] = @{ s = 'closed'; r = $txt }
      } else {
        $days[$ds] = @{ s = 'pending' }
      }
    }
  }
  # 예약불가 + 빈칸: 마지막 예약가능일 이후면 '오픈 전', 그 전이면 '예약불가'
  foreach ($k in @($days.Keys)) {
    if ($days[$k].s -eq 'pending') {
      if ($lastOpen -and $k -lt $lastOpen) { $days[$k] = @{ s = 'none' } } else { $days[$k] = @{ s = 'notopen' } }
    }
  }
  if ($lastOpen -gt $maxOpen) { $maxOpen = $lastOpen }
  [void]$out.Add(@{
    id = $f.id; name = $f.name; short = $t.short; gu = $f.gu; addr = $f.addr; ageText = $f.ageText
    dist = [Math]::Round($t.dist, 1); fav = $t.fav; ageOk = $t.ageOk; days = $days
  })
}

# ---------------------------------------------------------------- HTML 만들기
$dates = New-Object System.Collections.ArrayList
$d = $now.Date
$end = [datetime]::ParseExact($maxOpen, 'yyyy-MM-dd', $null)
if ($end -lt $now.Date.AddDays(6)) { $end = $now.Date.AddDays(6) }
while ($d -le $end) { [void]$dates.Add($d.ToString('yyyy-MM-dd')); $d = $d.AddDays(1) }

$hol = @{}
foreach ($k in $Holidays.Keys) { if ($k -ge $todayStr) { $hol[$k] = $Holidays[$k] } }

$data = @{
  generatedAt = $now.ToString('yyyy-MM-dd HH:mm')
  today = $todayStr
  nowHm = $now.ToString('HHmm')
  origin = $originLabel
  radiusKm = $cfg.radiusKm
  birthYears = $birthYears
  weekdayMinStart = [string]$cfg.weekdayMinStart
  holidays = $hol
  dates = $dates
  facilities = $out
  base = $Base
}
$json = ($data | ConvertTo-Json -Depth 8 -Compress).Replace('</', '<\/')
$tpl = [IO.File]::ReadAllText((Join-Path $Root 'board-template.html'), $Utf8)
$html = $tpl.Replace('/*__DATA__*/null', $json)
$outPath = Join-Path $Root 'board.html'
[IO.File]::WriteAllText($outPath, $html, $Utf8)
$mTpl = [IO.File]::ReadAllText((Join-Path $Root 'mobile-template.html'), $Utf8)
$mPath = Join-Path $Root 'mobile.html'
[IO.File]::WriteAllText($mPath, $mTpl.Replace('/*__DATA__*/null', $json), $Utf8)
Write-Host "완료: $outPath"

if ($OutDir) {
  if (-not (Test-Path $OutDir)) { New-Item -ItemType Directory -Force $OutDir | Out-Null }
  Copy-Item $mPath (Join-Path $OutDir 'index.html') -Force
  Copy-Item $outPath (Join-Path $OutDir 'pc.html') -Force
  Write-Host "웹페이지 저장: $OutDir"
}

# ---------------------------------------------------------------- 휴대폰용 PDF -> 구글 드라이브
if ($cfg.driveFolder) {
  try {
    $edge = @("${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe",
              "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe") | Where-Object { Test-Path $_ } | Select-Object -First 1
    if (-not $edge) { throw 'Microsoft Edge 를 찾지 못했어요.' }
    $pdfTmp = Join-Path $Root 'mobile.pdf'
    if (Test-Path $pdfTmp) { Remove-Item $pdfTmp -Force }
    $url = 'file:///' + ($mPath -replace '\\', '/')
    $edgeArgs = @('--headless=new', '--disable-gpu', '--no-pdf-header-footer', "--user-data-dir=`"$env:TEMP\kidscafe-edge`"",
                  "--print-to-pdf=`"$pdfTmp`"", "`"$url`"")
    Start-Process -FilePath $edge -ArgumentList $edgeArgs -Wait -WindowStyle Hidden
    if (-not (Test-Path $pdfTmp)) { throw 'PDF 를 만들지 못했어요.' }
    $dest = [string]$cfg.driveFolder
    if (-not (Test-Path $dest)) { throw "폴더가 없어요: $dest (구글 드라이브 동기화가 켜져 있는지 확인하세요)" }
    Copy-Item $pdfTmp (Join-Path $dest '키즈카페 빈자리.pdf') -Force
    Copy-Item $outPath (Join-Path $dest '키즈카페 현황판 (PC용).html') -Force
    Write-Host "구글 드라이브에 저장: $dest"
  } catch {
    Write-Host "구글 드라이브 저장 실패: $_"
  }
}

if (-not $NoOpen) { Start-Process $outPath }
