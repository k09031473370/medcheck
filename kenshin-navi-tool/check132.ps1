<#
  1 年分の受診者数を、院内と巡回に分けて、カレンダーの形で出す (check132.ps1)
  check132.bat をダブルクリックすると実行され、結果 r_check132.txt (メモ帳) と r_check132.html (ブラウザのカレンダー) が開きます。
  ほかの年を見るとき: check132.bat 2025
  DBは読むだけ (SELECT のみ)。氏名は出さない (日ごとの人数だけ)。

  数え方:
    受診者 = 取消でない予約のうち、受付番号が付いている人 (受付をした人)。
    予約だけ = 取消でない予約のうち、受付番号が付いていない人 (これからの日の予約。過ぎた日なら、受付をしていない予約)。
    予約 1 件を 1 人と数える (同じ人が年に 2 回受けたら 2 人)。
  院内と巡回の分け方:
    健診ナビの予約の画面は、コースの登録 (T_COURSE1) の「健診種別」で院内と巡回を分けている。
    この道具も健診種別で分ける。どの種別が巡回かは、受付番号から自動で決める:
      院内の受付番号は 4 月に 1 から始まる続き番号 / 巡回の受付番号は毎日 1 から。
      → 番号がはっきり分かれる日 (院内の番号が 500 をこえたあと) の人を見て、
        その種別の人が「1 から始まる番号」ばかりなら巡回の種別、「続き番号」ばかりなら院内の種別。
    種別を手で決めるとき: check132.bat 2026 -JunkaiSyubetu "12,13" -InnaiSyubetu "1,2"
  見るもの:
    0. 健診種別ごとの、院内・巡回の決め方
    1. 月ごとの人数 (院内・巡回)
    2. 月ごとのカレンダー (日ごとの 院内+巡回)
    3. 曜日ごとの人数 (院内)
    4. 巡回の日の一覧
    5. 受付番号のない予約が残っている日
#>
[CmdletBinding()]
param(
    [int]$Year = 2026,
    [string]$JunkaiSyubetu = '',
    [string]$InnaiSyubetu = '',
    [string]$ConnFile = '\\KNSV\KenshinNavi\SQLSV\SQLServerConnect.txt',
    [string]$ConnectionString
)
$ErrorActionPreference = 'Stop'
$Here = $PSScriptRoot
if (-not $Here) { $Here = Split-Path -Parent $MyInvocation.MyCommand.Path }
$out = Join-Path $Here 'r_check132.txt'
$outHtml = Join-Path $Here 'r_check132.html'
$lines = New-Object System.Collections.Generic.List[string]
function W([string]$s) { $lines.Add($s) }
function Save-Out { [System.IO.File]::WriteAllLines($out, $lines, (New-Object System.Text.UTF8Encoding($true))); Start-Process notepad.exe $out }
trap {
    W ''; W (" エラー: {0}`n   {1} 行目: {2}" -f $_.Exception.Message, $_.InvocationInfo.ScriptLineNumber, ([string]$_.InvocationInfo.Line).Trim())
    Save-Out; break
}
$Core = Join-Path $Here 'form_import.ps1'
if (-not (Test-Path $Core)) { throw "form_import.ps1 が同じフォルダにありません: $Here" }
$src = Get-Content $Core -Raw
function Get-Part([string]$a, [string]$b) { $i = $src.IndexOf($a); $j = $src.IndexOf($b, $i); if ($i -lt 0 -or $j -lt 0) { throw "form_import.ps1 の構成が変わっています ($a)" }; return $src.Substring($i, $j - $i) }
Invoke-Expression (Get-Part 'function Normalize-Text' 'function Read-TextShared')
Invoke-Expression (Get-Part 'function Get-LocalConnFile' 'function Resolve-PkSeq')
function Num($v) { return ('{0:N0}' -f [int]$v) }
function DowOf([int]$yy, [int]$mm, [int]$dd) { return [int](New-Object System.DateTime($yy, $mm, $dd)).DayOfWeek }
function DKey([int]$yy, [int]$mm, [int]$dd) { return ('{0:D4}/{1:D2}/{2:D2}' -f $yy, $mm, $dd) }
function Inc($tbl, $k, [int]$n) { if (-not $tbl.ContainsKey($k)) { $tbl[$k] = 0 }; $tbl[$k] += $n }
function Val($tbl, $k) { if ($tbl.ContainsKey($k)) { return [int]$tbl[$k] } else { return 0 } }
if ($Year -lt 2000 -or $Year -gt 2100) { throw "年は 2026 の形で: $Year" }
$WD = @('日', '月', '火', '水', '木', '金', '土')
$today = (Get-Date).Date
$todayKey = DKey $today.Year $today.Month $today.Day
$forceJ = @($JunkaiSyubetu -split '[,、 ]+' | Where-Object { $_ -ne '' })
$forceI = @($InnaiSyubetu -split '[,、 ]+' | Where-Object { $_ -ne '' })

W ("=== {0} 年の受診者数 (院内・巡回のカレンダー)  {1} ===" -f $Year, (Get-Date -Format 'yyyy/MM/dd HH:mm'))
W '  ★氏名は出していません。DBは読むだけ。'
W '  受診者 = 取消でない予約のうち、受付番号が付いている人。予約 1 件を 1 人と数えます。'
W '  院内・巡回は、コースの登録の健診種別で分けています (健診ナビの予約の画面と同じ考え方)。'

$conn = Open-Db
try {
    # 院内の続き番号を追うため、前の年の 4 月から読む
    $rows = @((Invoke-DbQuery $conn @"
SELECT s.D_KENSIN AS DK,
       CASE WHEN ISNULL(s.UKE_NO_KENSA, 0) >= 1 THEN s.UKE_NO_KENSA ELSE 0 END AS UK,
       LTRIM(RTRIM(ISNULL(CONVERT(varchar(20), c.SB), ''))) AS SB,
       UPPER(LTRIM(RTRIM(ISNULL(s.COURSE_CD, '')))) AS CCD,
       COUNT(*) AS N
FROM T_KENSIN s
     LEFT JOIN (SELECT DANTAI_CD1, COURSE_CD, MAX(KENSIN_SYUBETU) AS SB FROM T_COURSE1 GROUP BY DANTAI_CD1, COURSE_CD) c
            ON c.DANTAI_CD1 = s.DANTAI_CD1 AND c.COURSE_CD = s.COURSE_CD
WHERE s.F_TORIKESI = 0 AND s.D_KENSIN BETWEEN @f AND @t
GROUP BY s.D_KENSIN, CASE WHEN ISNULL(s.UKE_NO_KENSA, 0) >= 1 THEN s.UKE_NO_KENSA ELSE 0 END, c.SB, s.COURSE_CD
ORDER BY s.D_KENSIN
"@ @{ f = (DKey ($Year - 1) 4 1); t = (DKey $Year 12 31) }).Rows)
}
finally { $conn.Close() }

# ---- 読んだ行を、日ごとにまとめる ----
$recs = New-Object System.Collections.Generic.List[object]
$byDay = @{}; $skipped = 0
foreach ($r in $rows) {
    $raw = $r.DK
    if ($raw -is [datetime]) { $dt = [datetime]$raw }
    else {
        $dt = [datetime]::MinValue
        if (-not [datetime]::TryParse(([string]$raw).Trim(), [ref]$dt)) { $skipped += [int]$r.N; continue }
    }
    $key = DKey $dt.Year $dt.Month $dt.Day
    $uk = [int]$r.UK
    $recs.Add([pscustomobject]@{ Key = $key; InYear = ($dt.Year -eq $Year); UK = $uk; SB = [string]$r.SB; CCD = [string]$r.CCD; N = [int]$r.N })
    if ($uk -ge 1) {
        if (-not $byDay.ContainsKey($key)) { $byDay[$key] = @{} }
        Inc $byDay[$key] $uk ([int]$r.N)
    }
}

# ---- 受付番号から、その日の番号ごとに 院内 / 巡回 を見分ける (種別を決めるための材料) ----
#   heur[日][番号] = 'I' (院内) / 'J' (巡回) / 'X' (どちらとも言えない)。clearDay[日] = 番号がはっきり分かれる日
$heur = @{}; $clearDay = @{}
$prevMax = 0; $curFy = -1
foreach ($key in ($byDay.Keys | Sort-Object)) {
    $p = $key.Split('/'); $ky = [int]$p[0]; $km = [int]$p[1]
    $fy = $(if ($km -ge 4) { $ky } else { $ky - 1 })
    if ($fy -ne $curFy) { $prevMax = 0; $curFy = $fy }
    $h = $byDay[$key]
    $nums = @($h.Keys | Sort-Object)
    $lowNums = @($nums | Where-Object { $_ -le $prevMax })
    $highNums = @($nums | Where-Object { $_ -gt $prevMax })
    $lowIsJun = ($lowNums.Count -gt 0 -and [int]$lowNums[0] -le 5)
    $runEnd = 0
    if ($nums.Count -gt 0 -and [int]$nums[0] -le 5) {
        $runEnd = [int]$nums[0]
        foreach ($n in $nums) { if (([int]$n - $runEnd) -le 5) { $runEnd = [int]$n } else { break } }
    }
    $crossing = ($lowIsJun -and $runEnd -gt $prevMax)
    $res = @{}
    foreach ($n in $lowNums) { $res[$n] = $(if ($lowIsJun) { 'J' } else { 'X' }) }
    $newMax = $prevMax
    foreach ($n in $highNums) {
        if ($crossing -and [int]$n -le $runEnd) { $res[$n] = 'X' }
        elseif ($prevMax -eq 0) { $res[$n] = 'X'; if ([int]$n -gt $newMax) { $newMax = [int]$n } }
        else { $res[$n] = 'I'; if ([int]$n -gt $newMax) { $newMax = [int]$n } }
    }
    $heur[$key] = $res
    $clearDay[$key] = ($prevMax -ge 500 -and -not $crossing)
    $prevMax = $newMax
}

# ---- 種別ごとに、院内か巡回かを決める ----
$voteI = @{}; $voteJ = @{}; $sbTot = @{}; $sbCourse = @{}
foreach ($x in $recs) {
    if ($x.InYear) {
        Inc $sbTot $x.SB $x.N
        if (-not $sbCourse.ContainsKey($x.SB)) { $sbCourse[$x.SB] = @{} }
        Inc $sbCourse[$x.SB] $x.CCD $x.N
    }
    if ($x.UK -lt 1 -or -not $clearDay[$x.Key]) { continue }
    $v = $heur[$x.Key][$x.UK]
    if ($v -eq 'I') { Inc $voteI $x.SB $x.N } elseif ($v -eq 'J') { Inc $voteJ $x.SB $x.N }
}
$sbClass = @{}; $sbWhy = @{}
foreach ($sb in @(@($sbTot.Keys) + @($voteI.Keys) + @($voteJ.Keys) | Sort-Object -Unique)) {
    $vi = Val $voteI $sb; $vj = Val $voteJ $sb
    if ($sb -eq '') { continue }
    if ($forceJ -contains $sb) { $sbClass[$sb] = 'J'; $sbWhy[$sb] = '手で指定' }
    elseif ($forceI -contains $sb) { $sbClass[$sb] = 'I'; $sbWhy[$sb] = '手で指定' }
    elseif (($vi + $vj) -eq 0) { $sbWhy[$sb] = '材料なし → 受付番号で 1 人ずつ分ける' }
    elseif ($vj -gt $vi) { $sbClass[$sb] = 'J'; $sbWhy[$sb] = $(if ($vi * 5 -gt $vj) { '★まざっている (多いほうにした)' } else { '受付番号から' }) }
    else { $sbClass[$sb] = 'I'; $sbWhy[$sb] = $(if ($vj * 5 -gt $vi) { '★まざっている (多いほうにした)' } else { '受付番号から' }) }
}

# ---- 日ごとの数 ----
$cntI = @{}; $cntJ = @{}; $resI = @{}; $resJ = @{}; $byNumber = 0
foreach ($x in $recs) {
    if (-not $x.InYear) { continue }
    $cls = ''
    if ($sbClass.ContainsKey($x.SB)) { $cls = $sbClass[$x.SB] }
    else {
        $cls = 'I'
        if ($x.UK -ge 1 -and $heur[$x.Key][$x.UK] -eq 'J') { $cls = 'J' }
        $byNumber += $x.N
    }
    if ($x.UK -ge 1) { if ($cls -eq 'J') { Inc $cntJ $x.Key $x.N } else { Inc $cntI $x.Key $x.N } }
    else { if ($cls -eq 'J') { Inc $resJ $x.Key $x.N } else { Inc $resI $x.Key $x.N } }
}
$yearI = 0; $yearJ = 0; $yearY = 0; $daysI = 0; $daysJ = 0; $maxI = 0
foreach ($k in $cntI.Keys) { $yearI += $cntI[$k]; if ($cntI[$k] -gt 0) { $daysI++ }; if ($cntI[$k] -gt $maxI) { $maxI = $cntI[$k] } }
foreach ($k in $cntJ.Keys) { $yearJ += $cntJ[$k]; if ($cntJ[$k] -gt 0) { $daysJ++ } }
foreach ($k in $resI.Keys) { $yearY += $resI[$k] }
foreach ($k in $resJ.Keys) { $yearY += $resJ[$k] }
if ($skipped -gt 0) { W ("  ※受診日が読めなかった予約: {0} 件 (数に入れていません)" -f $skipped) }
W ("  {0} 年の合計: 院内 {1} 人 ({2} 日) / 巡回 {3} 人 ({4} 日) / 合わせて {5} 人" -f $Year, (Num $yearI), $daysI, (Num $yearJ), $daysJ, (Num ($yearI + $yearJ)))

# ---- 0. 種別 ----
W ''
W '--- 0. 健診種別ごとの、院内・巡回の決め方 ---'
W '  材料 = 番号がはっきり分かれる日の人数 (続き番号の人 / 1 から始まる番号の人)。前の年の 4 月からの分も入れています。'
foreach ($sb in ($sbTot.Keys | Sort-Object { if ($_ -match '^\d+$') { [int]$_ } else { 99999 } }, { $_ })) {
    $top = @($sbCourse[$sb].GetEnumerator() | Sort-Object -Property Value -Descending | Select-Object -First 5 | ForEach-Object { '{0} {1}' -f $(if ($_.Key -eq '') { '(コースなし)' } else { $_.Key }), $_.Value })
    $name = $(if ($sb -eq '') { '(コースの登録なし)' } else { '種別 ' + $sb })
    $cl = $(if ($sbClass.ContainsKey($sb)) { if ($sbClass[$sb] -eq 'J') { '巡回' } else { '院内' } } else { '番号で' })
    $why = $(if ($sb -eq '') { '受付番号で 1 人ずつ分ける' } else { $sbWhy[$sb] })
    W ("  {0,-12} → {1}   {2} 年 {3,6} 件 / 材料: 続き番号 {4,6} 人・1 から {5,5} 人 / {6}" -f $name, $cl, $Year, (Num $sbTot[$sb]), (Num (Val $voteI $sb)), (Num (Val $voteJ $sb)), $why)
    W ("                 多いコース: {0}" -f ($top -join ' / '))
}
if ($byNumber -gt 0) { W ("  ※種別で決められず、受付番号で分けた予約: {0} 件" -f (Num $byNumber)) }

# ---- 1. 月ごと ----
W ''
W '--- 1. 月ごとの人数 ---'
W '    月      院内    (日数)  1 日の平均      巡回    (日数)     合わせて    予約だけ (院内 / 巡回)'
$monI = @{}; $monJ = @{}
for ($m = 1; $m -le 12; $m++) {
    $dim = [datetime]::DaysInMonth($Year, $m)
    $mi = 0; $mj = 0; $myI = 0; $myJ = 0; $mdI = 0; $mdJ = 0
    for ($d = 1; $d -le $dim; $d++) {
        $k = DKey $Year $m $d
        $vi = Val $cntI $k; $vj = Val $cntJ $k
        $mi += $vi; $mj += $vj; $myI += (Val $resI $k); $myJ += (Val $resJ $k)
        if ($vi -gt 0) { $mdI++ }; if ($vj -gt 0) { $mdJ++ }
    }
    $monI[$m] = $mi; $monJ[$m] = $mj
    $avg = $(if ($mdI -gt 0) { '{0:N1}' -f ($mi / $mdI) } else { '-' })
    W ("  {0,3} 月  {1,7} 人 ({2,2} 日)  {3,7} 人   {4,7} 人 ({5,2} 日)   {6,7} 人   {7,5} 件 / {8,5} 件" -f $m, (Num $mi), $mdI, $avg, (Num $mj), $mdJ, (Num ($mi + $mj)), (Num $myI), (Num $myJ))
}
W ("  合計    {0,7} 人 ({1,3} 日) {2,7} 人   {3,7} 人 ({4,3} 日)  {5,7} 人   合わせて {6} 件" -f (Num $yearI), $daysI, $(if ($daysI -gt 0) { '{0:N1}' -f ($yearI / $daysI) } else { '-' }), (Num $yearJ), $daysJ, (Num ($yearI + $yearJ)), (Num $yearY))

# ---- 2. カレンダー ----
W ''
W '--- 2. 月ごとのカレンダー (日:院内+巡回。「.」は 0 人。+ のあとが巡回) ---'
W '  ※メモ帳の文字によっては、たてがそろいません。見やすいのは、いっしょに開く r_check132.html です。'
for ($m = 1; $m -le 12; $m++) {
    $dim = [datetime]::DaysInMonth($Year, $m)
    $first = (DowOf $Year $m 1)
    W ''
    W ("  [{0} 年 {1} 月]  院内 {2} 人 / 巡回 {3} 人" -f $Year, $m, (Num $monI[$m]), (Num $monJ[$m]))
    W '      日          月          火          水          木          金          土'
    $row = '    ' + ('            ' * $first)
    for ($d = 1; $d -le $dim; $d++) {
        $k = DKey $Year $m $d
        $vi = Val $cntI $k; $vj = Val $cntJ $k
        $row += ('{0,2}:{1,3}{2,-4}  ' -f $d, $(if ($vi -gt 0) { [string]$vi } elseif ($vj -gt 0) { '0' } else { '.' }), $(if ($vj -gt 0) { '+' + [string]$vj } else { '' }))
        if ((($first + $d) % 7) -eq 0) { W $row.TrimEnd(); $row = '    ' }
    }
    if ($row.Trim() -ne '') { W $row.TrimEnd() }
}

# ---- 3. 曜日ごと ----
W ''
W '--- 3. 曜日ごとの人数 (院内だけ。院内の受診者のいた日で平均) ---'
$wdSum = @(0, 0, 0, 0, 0, 0, 0); $wdDays = @(0, 0, 0, 0, 0, 0, 0)
foreach ($k in $cntI.Keys) {
    if ($cntI[$k] -le 0) { continue }
    $p = $k.Split('/')
    $w = (DowOf ([int]$p[0]) ([int]$p[1]) ([int]$p[2]))
    $wdSum[$w] += $cntI[$k]; $wdDays[$w]++
}
for ($w = 0; $w -lt 7; $w++) {
    W ("  {0}曜  {1,7} 人 / {2,3} 日 / 1 日の平均 {3} 人" -f $WD[$w], (Num $wdSum[$w]), $wdDays[$w], $(if ($wdDays[$w] -gt 0) { '{0:N1}' -f ($wdSum[$w] / $wdDays[$w]) } else { '-' }))
}

# ---- 4. 巡回の日 ----
W ''
W ("--- 4. 巡回の日の一覧 ({0} 日、{1} 人) ---" -f $daysJ, (Num $yearJ))
foreach ($k in ($cntJ.Keys | Sort-Object)) {
    if ($cntJ[$k] -le 0) { continue }
    $p = $k.Split('/')
    W ("      {0} ({1})  巡回 {2,4} 人   (同じ日の院内 {3,4} 人)" -f $k, $WD[(DowOf ([int]$p[0]) ([int]$p[1]) ([int]$p[2]))], $cntJ[$k], (Val $cntI $k))
}

# ---- 5. 受付番号のない予約 ----
W ''
W '--- 5. 受付番号のない予約が残っている日 (院内+巡回) ---'
$pastY = @(); $futY = @()
foreach ($k in (@(@($resI.Keys) + @($resJ.Keys)) | Sort-Object -Unique)) {
    $t = ('{0} {1}+{2} 件' -f $k.Substring(5), (Val $resI $k), (Val $resJ $k))
    if ($k -lt $todayKey) { $pastY += $t } else { $futY += $t }
}
W ("  きょう ({0}) より前の日: {1} 日" -f $todayKey, $pastY.Count)
for ($i = 0; $i -lt $pastY.Count; $i += 6) { W ('      ' + (($pastY[$i..([math]::Min($i + 5, $pastY.Count - 1))]) -join ' / ')) }
W ("  きょうからあとの日: {0} 日" -f $futY.Count)
for ($i = 0; $i -lt $futY.Count; $i += 6) { W ('      ' + (($futY[$i..([math]::Min($i + 5, $futY.Count - 1))]) -join ' / ')) }

W ''
W '=== 読み方 ==='
W '  受診者は、受付番号が付いている人です。受付をしないで結果だけ入れた人がいると、数に入りません。'
W '  0 で、種別ごとの「院内 / 巡回」が合っているかを見てください。★まざっている、と出た種別は要注意です。'
W '  健診ナビの予約の画面 (院内・巡回の「予」) と比べるときは、受診者 + 予約だけ の数で比べます。'
W '  種別を手で決めるとき: check132.bat 2026 -JunkaiSyubetu "巡回の種別,…" -InnaiSyubetu "院内の種別,…"'
W '  5 の「前の日」は、取消にしていないのに受付番号がない予約です (来なかった人、または受付をしていない人)。'
W '  ★氏名は出していません。このまま貼って大丈夫です。'

# ---- HTML のカレンダー ----
$sb2 = New-Object System.Text.StringBuilder
[void]$sb2.AppendLine('<!DOCTYPE html>')
[void]$sb2.AppendLine('<html lang="ja"><head><meta charset="utf-8">')
[void]$sb2.AppendLine(('<title>{0} 年 受診者数カレンダー</title>' -f $Year))
[void]$sb2.AppendLine(@'
<style>
body { font-family: "Yu Gothic UI", "Meiryo", sans-serif; margin: 16px; color: #222; background: #fff; }
h1 { font-size: 20px; margin: 0 0 4px; }
.note { font-size: 12px; color: #555; margin: 0 0 14px; line-height: 1.6; }
.grid { display: flex; flex-wrap: wrap; gap: 14px; }
.mon { border: 1px solid #ccc; border-radius: 6px; padding: 8px; }
.mon h2 { font-size: 15px; margin: 0 0 6px; }
.mon h2 span { font-weight: normal; font-size: 12px; color: #555; margin-left: 8px; }
table { border-collapse: collapse; }
th { font-size: 12px; font-weight: normal; padding: 2px 0; width: 52px; }
td { width: 52px; height: 58px; border: 1px solid #ddd; vertical-align: top; padding: 2px 3px; }
td.e { border: none; }
.d { font-size: 11px; color: #555; }
.n { font-size: 16px; font-weight: bold; text-align: right; }
.j { font-size: 11px; font-weight: bold; text-align: right; color: #fff; background: #e65100; border-radius: 3px; padding: 0 3px; margin-top: 1px; }
.y { font-size: 10px; color: #666; text-align: right; }
.sun { color: #c62828; } .sat { color: #1565c0; }
td.dark .d, td.dark .n, td.dark .y { color: #fff; }
td.today { outline: 2px solid #1565c0; outline-offset: -2px; }
table.sum td, table.sum th { width: auto; height: auto; padding: 3px 10px; font-size: 13px; text-align: right; border: 1px solid #ddd; }
table.sum th { background: #f3f3f3; }
@media print { .mon { break-inside: avoid; } }
</style></head><body>
'@)
[void]$sb2.AppendLine(('<h1>{0} 年 受診者数カレンダー (院内・巡回)</h1>' -f $Year))
[void]$sb2.AppendLine(('<p class="note">院内 {0} 人 ({1} 日) / 巡回 {2} 人 ({3} 日) / 合わせて {4} 人。作成 {5}。<br>大きい数字 = 院内の受診者。だいだい色の「巡」= 巡回の受診者。「予」= 受付番号のない予約 (院内+巡回)。みどりが濃いほど院内の人数が多い日です。氏名は入っていません。</p>' -f (Num $yearI), $daysI, (Num $yearJ), $daysJ, (Num ($yearI + $yearJ)), (Get-Date -Format 'yyyy/MM/dd HH:mm')))
[void]$sb2.AppendLine('<div class="grid">')
for ($m = 1; $m -le 12; $m++) {
    $dim = [datetime]::DaysInMonth($Year, $m)
    $first = (DowOf $Year $m 1)
    [void]$sb2.AppendLine(('<div class="mon"><h2>{0} 月<span>院内 {1} 人 / 巡回 {2} 人</span></h2><table><tr><th class="sun">日</th><th>月</th><th>火</th><th>水</th><th>木</th><th>金</th><th class="sat">土</th></tr>' -f $m, (Num $monI[$m]), (Num $monJ[$m])))
    $tr = '<tr>' + ('<td class="e"></td>' * $first)
    for ($d = 1; $d -le $dim; $d++) {
        $k = DKey $Year $m $d
        $vi = Val $cntI $k; $vj = Val $cntJ $k; $ry = (Val $resI $k) + (Val $resJ $k)
        $col = ($first + $d - 1) % 7
        $tdc = @(); $style = ''
        if ($vi -gt 0 -and $maxI -gt 0) {
            $al = [math]::Round(0.10 + 0.75 * $vi / $maxI, 2)
            $style = (' style="background:rgba(27,94,32,{0})"' -f $al.ToString([System.Globalization.CultureInfo]::InvariantCulture))
            if ($al -ge 0.55) { $tdc += 'dark' }
        }
        if ($k -eq $todayKey) { $tdc += 'today' }
        $dcls = $(if ($col -eq 0) { 'd sun' } elseif ($col -eq 6) { 'd sat' } else { 'd' })
        $cell = ('<div class="{0}">{1}</div>' -f $dcls, $d)
        if ($vi -gt 0) { $cell += ('<div class="n">{0}</div>' -f $vi) }
        if ($vj -gt 0) { $cell += ('<div class="j">巡 {0}</div>' -f $vj) }
        if ($ry -gt 0) { $cell += ('<div class="y">予 {0}</div>' -f $ry) }
        $tr += ('<td{0}{1}>{2}</td>' -f $(if ($tdc.Count -gt 0) { ' class="' + ($tdc -join ' ') + '"' } else { '' }), $style, $cell)
        if ($col -eq 6) { [void]$sb2.AppendLine($tr + '</tr>'); $tr = '<tr>' }
    }
    if ($tr -ne '<tr>') { [void]$sb2.AppendLine($tr + '</tr>') }
    [void]$sb2.AppendLine('</table></div>')
}
[void]$sb2.AppendLine('</div>')
[void]$sb2.AppendLine('<h2 style="font-size:15px;margin:18px 0 6px">月ごとの人数</h2><table class="sum"><tr><th>月</th><th>院内</th><th>巡回</th><th>合わせて</th></tr>')
for ($m = 1; $m -le 12; $m++) { [void]$sb2.AppendLine(('<tr><td>{0} 月</td><td>{1} 人</td><td>{2} 人</td><td>{3} 人</td></tr>' -f $m, (Num $monI[$m]), (Num $monJ[$m]), (Num ($monI[$m] + $monJ[$m])))) }
[void]$sb2.AppendLine(('<tr><th>合計</th><th>{0} 人</th><th>{1} 人</th><th>{2} 人</th></tr></table>' -f (Num $yearI), (Num $yearJ), (Num ($yearI + $yearJ))))
[void]$sb2.AppendLine('</body></html>')
[System.IO.File]::WriteAllText($outHtml, $sb2.ToString(), (New-Object System.Text.UTF8Encoding($true)))
W ''
W ("  カレンダー (ブラウザで開く): {0}" -f $outHtml)
Save-Out
Start-Process $outHtml
