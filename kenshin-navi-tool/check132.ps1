<#
  1 年分の受診者数を、カレンダーの形で出す (check132.ps1)
  check132.bat をダブルクリックすると実行され、結果 r_check132.txt (メモ帳) と r_check132.html (ブラウザのカレンダー) が開きます。
  ほかの年を見るとき: check132.bat 2025
  DBは読むだけ (SELECT のみ)。氏名は出さない (日ごとの人数だけ)。

  数え方:
    受診者 = 取消でない予約のうち、受付番号が付いている人 (受付をした人)。
    予約だけ = 取消でない予約のうち、受付番号が付いていない人 (これからの日の予約。過ぎた日なら、受付をしていない予約)。
    予約 1 件を 1 人と数える (同じ人が年に 2 回受けたら 2 人)。
  見るもの:
    1. 月ごとの人数
    2. 月ごとのカレンダー (日ごとの受診者数)
    3. 曜日ごとの人数
    4. 受付番号のない予約が残っている日
#>
[CmdletBinding()]
param(
    [int]$Year = 2026,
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
if ($Year -lt 2000 -or $Year -gt 2100) { throw "年は 2026 の形で: $Year" }
$WD = @('日', '月', '火', '水', '木', '金', '土')
$today = (Get-Date).Date
$todayKey = DKey $today.Year $today.Month $today.Day

W ("=== {0} 年の受診者数 (カレンダー)  {1} ===" -f $Year, (Get-Date -Format 'yyyy/MM/dd HH:mm'))
W '  ★氏名は出していません。DBは読むだけ。'
W '  受診者 = 取消でない予約のうち、受付番号が付いている人。予約 1 件を 1 人と数えます。'

$conn = Open-Db
try {
    $rows = @((Invoke-DbQuery $conn @"
SELECT s.D_KENSIN AS DK,
       SUM(CASE WHEN ISNULL(s.UKE_NO_KENSA, 0) >= 1 THEN 1 ELSE 0 END) AS NU,
       SUM(CASE WHEN ISNULL(s.UKE_NO_KENSA, 0) >= 1 THEN 0 ELSE 1 END) AS NY
FROM T_KENSIN s
WHERE s.F_TORIKESI = 0 AND s.D_KENSIN BETWEEN @f AND @t
GROUP BY s.D_KENSIN
ORDER BY s.D_KENSIN
"@ @{ f = (DKey $Year 1 1); t = (DKey $Year 12 31) }).Rows)
}
finally { $conn.Close() }

# 日ごとの数 (キー = yyyy/MM/dd)
$cntU = @{}; $cntY = @{}; $skipped = 0
foreach ($r in $rows) {
    $raw = $r.DK
    if ($raw -is [datetime]) { $dt = [datetime]$raw }
    else {
        $dt = [datetime]::MinValue
        if (-not [datetime]::TryParse(([string]$raw).Trim(), [ref]$dt)) { $skipped += ([int]$r.NU + [int]$r.NY); continue }
    }
    if ($dt.Year -ne $Year) { $skipped += ([int]$r.NU + [int]$r.NY); continue }
    $key = DKey $dt.Year $dt.Month $dt.Day
    if (-not $cntU.ContainsKey($key)) { $cntU[$key] = 0; $cntY[$key] = 0 }
    $cntU[$key] += [int]$r.NU; $cntY[$key] += [int]$r.NY
}
function GetU([string]$k) { if ($cntU.ContainsKey($k)) { return [int]$cntU[$k] } else { return 0 } }
function GetY([string]$k) { if ($cntY.ContainsKey($k)) { return [int]$cntY[$k] } else { return 0 } }

$yearU = 0; $yearY = 0; $yearDays = 0; $maxU = 0
foreach ($k in $cntU.Keys) { $yearU += $cntU[$k]; $yearY += $cntY[$k]; if ($cntU[$k] -gt 0) { $yearDays++ }; if ($cntU[$k] -gt $maxU) { $maxU = $cntU[$k] } }
if ($skipped -gt 0) { W ("  ※受診日が読めなかった予約: {0} 件 (数に入れていません)" -f $skipped) }

# ---- 1. 月ごと ----
W ''
W '--- 1. 月ごとの人数 ---'
W '    月    受診者    受診者のいた日   1 日の平均   いちばん多い日          予約だけ (受付番号なし)'
$monU = @{}
for ($m = 1; $m -le 12; $m++) {
    $dim = [datetime]::DaysInMonth($Year, $m)
    $mu = 0; $my = 0; $md = 0; $bestN = 0; $bestD = 0
    for ($d = 1; $d -le $dim; $d++) {
        $k = DKey $Year $m $d
        $u = GetU $k; $mu += $u; $my += (GetY $k)
        if ($u -gt 0) { $md++ }
        if ($u -gt $bestN) { $bestN = $u; $bestD = $d }
    }
    $monU[$m] = $mu
    $avg = $(if ($md -gt 0) { '{0:N1}' -f ($mu / $md) } else { '-' })
    $best = $(if ($bestN -gt 0) { '{0}/{1} ({2}) {3} 人' -f $m, $bestD, $WD[(DowOf $Year $m $bestD)], $bestN } else { '-' })
    W ("  {0,3} 月  {1,7} 人   {2,6} 日      {3,8} 人   {4,-22} {5,6} 件" -f $m, (Num $mu), $md, $avg, $best, (Num $my))
}
W ("  合計    {0,7} 人   {1,6} 日      {2,8} 人                          {3,6} 件" -f (Num $yearU), $yearDays, $(if ($yearDays -gt 0) { '{0:N1}' -f ($yearU / $yearDays) } else { '-' }), (Num $yearY))

# ---- 2. カレンダー ----
W ''
W '--- 2. 月ごとのカレンダー (日:受診者数。「.」は 0 人) ---'
W '  ※メモ帳の文字によっては、たてがそろいません。見やすいのは、いっしょに開く r_check132.html です。'
for ($m = 1; $m -le 12; $m++) {
    $dim = [datetime]::DaysInMonth($Year, $m)
    $first = (DowOf $Year $m 1)
    W ''
    W ("  [{0} 年 {1} 月]  受診者 {2} 人" -f $Year, $m, (Num $monU[$m]))
    W '      日      月      火      水      木      金      土'
    $row = '    ' + ('        ' * $first)
    for ($d = 1; $d -le $dim; $d++) {
        $u = GetU (DKey $Year $m $d)
        $row += ('{0,2}:{1,3}  ' -f $d, $(if ($u -gt 0) { [string]$u } else { '.' }))
        if ((($first + $d) % 7) -eq 0) { W $row.TrimEnd(); $row = '    ' }
    }
    if ($row.Trim() -ne '') { W $row.TrimEnd() }
}

# ---- 3. 曜日ごと ----
W ''
W '--- 3. 曜日ごとの人数 (受診者のいた日だけで平均) ---'
$wdSum = @(0, 0, 0, 0, 0, 0, 0); $wdDays = @(0, 0, 0, 0, 0, 0, 0)
foreach ($k in $cntU.Keys) {
    if ($cntU[$k] -le 0) { continue }
    $p = $k.Split('/')
    $w = (DowOf ([int]$p[0]) ([int]$p[1]) ([int]$p[2]))
    $wdSum[$w] += $cntU[$k]; $wdDays[$w]++
}
for ($w = 0; $w -lt 7; $w++) {
    W ("  {0}曜  {1,7} 人 / {2,3} 日 / 1 日の平均 {3} 人" -f $WD[$w], (Num $wdSum[$w]), $wdDays[$w], $(if ($wdDays[$w] -gt 0) { '{0:N1}' -f ($wdSum[$w] / $wdDays[$w]) } else { '-' }))
}

# ---- 4. 受付番号のない予約 ----
W ''
W '--- 4. 受付番号のない予約が残っている日 ---'
$pastY = @(); $futY = @()
foreach ($k in ($cntY.Keys | Sort-Object)) {
    if ($cntY[$k] -le 0) { continue }
    if ($k -lt $todayKey) { $pastY += ('{0} {1} 件' -f $k.Substring(5), $cntY[$k]) } else { $futY += ('{0} {1} 件' -f $k.Substring(5), $cntY[$k]) }
}
W ("  きょう ({0}) より前の日: {1} 日" -f $todayKey, $pastY.Count)
for ($i = 0; $i -lt $pastY.Count; $i += 8) { W ('      ' + (($pastY[$i..([math]::Min($i + 7, $pastY.Count - 1))]) -join ' / ')) }
W ("  きょうからあとの日: {0} 日" -f $futY.Count)
for ($i = 0; $i -lt $futY.Count; $i += 8) { W ('      ' + (($futY[$i..([math]::Min($i + 7, $futY.Count - 1))]) -join ' / ')) }

W ''
W '=== 読み方 ==='
W '  受診者は、受付番号が付いている人です。受付をしないで結果だけ入れた人がいると、数に入りません。'
W '  4 の「前の日」は、取消にしていないのに受付番号がない予約です (来なかった人、または受付をしていない人)。'
W '  4 の「あとの日」は、これから受ける人の予約です。'
W '  ★氏名は出していません。このまま貼って大丈夫です。'

# ---- HTML のカレンダー ----
$sb = New-Object System.Text.StringBuilder
[void]$sb.AppendLine('<!DOCTYPE html>')
[void]$sb.AppendLine('<html lang="ja"><head><meta charset="utf-8">')
[void]$sb.AppendLine(('<title>{0} 年 受診者数カレンダー</title>' -f $Year))
[void]$sb.AppendLine(@'
<style>
body { font-family: "Yu Gothic UI", "Meiryo", sans-serif; margin: 16px; color: #222; background: #fff; }
h1 { font-size: 20px; margin: 0 0 4px; }
.note { font-size: 12px; color: #555; margin: 0 0 14px; }
.grid { display: flex; flex-wrap: wrap; gap: 14px; }
.mon { border: 1px solid #ccc; border-radius: 6px; padding: 8px; }
.mon h2 { font-size: 15px; margin: 0 0 6px; }
.mon h2 span { font-weight: normal; font-size: 12px; color: #555; margin-left: 8px; }
table { border-collapse: collapse; }
th { font-size: 12px; font-weight: normal; padding: 2px 0; width: 46px; }
td { width: 46px; height: 44px; border: 1px solid #ddd; vertical-align: top; padding: 2px 3px; }
td.e { border: none; }
.d { font-size: 11px; color: #555; }
.n { font-size: 16px; font-weight: bold; text-align: right; }
.y { font-size: 10px; color: #666; text-align: right; }
.sun { color: #c62828; } .sat { color: #1565c0; }
td.dark .d, td.dark .n, td.dark .y { color: #fff; }
td.today { outline: 2px solid #e65100; outline-offset: -2px; }
table.sum td, table.sum th { width: auto; height: auto; padding: 3px 10px; font-size: 13px; text-align: right; border: 1px solid #ddd; }
table.sum th { background: #f3f3f3; }
@media print { .mon { break-inside: avoid; } }
</style></head><body>
'@)
[void]$sb.AppendLine(('<h1>{0} 年 受診者数カレンダー</h1>' -f $Year))
[void]$sb.AppendLine(('<p class="note">受診者 {0} 人 (受診者のいた日 {1} 日)。作成 {2}。大きい数字 = 受診者 (受付番号が付いている人)。「予」= 受付番号のない予約。色が濃いほど人数が多い日です。氏名は入っていません。</p>' -f (Num $yearU), $yearDays, (Get-Date -Format 'yyyy/MM/dd HH:mm')))
[void]$sb.AppendLine('<div class="grid">')
for ($m = 1; $m -le 12; $m++) {
    $dim = [datetime]::DaysInMonth($Year, $m)
    $first = (DowOf $Year $m 1)
    [void]$sb.AppendLine(('<div class="mon"><h2>{0} 月<span>受診者 {1} 人</span></h2><table><tr><th class="sun">日</th><th>月</th><th>火</th><th>水</th><th>木</th><th>金</th><th class="sat">土</th></tr>' -f $m, (Num $monU[$m])))
    $tr = '<tr>' + ('<td class="e"></td>' * $first)
    for ($d = 1; $d -le $dim; $d++) {
        $k = DKey $Year $m $d
        $u = GetU $k; $y = GetY $k
        $col = ($first + $d - 1) % 7
        $cls = @(); $style = ''
        if ($u -gt 0 -and $maxU -gt 0) {
            $al = [math]::Round(0.10 + 0.75 * $u / $maxU, 2)
            $style = (' style="background:rgba(27,94,32,{0})"' -f $al.ToString([System.Globalization.CultureInfo]::InvariantCulture))
            if ($al -ge 0.55) { $cls += 'dark' }
        }
        if ($k -eq $todayKey) { $cls += 'today' }
        $dcls = $(if ($col -eq 0) { 'd sun' } elseif ($col -eq 6) { 'd sat' } else { 'd' })
        $cell = ('<div class="{0}">{1}</div>' -f $dcls, $d)
        if ($u -gt 0) { $cell += ('<div class="n">{0}</div>' -f $u) }
        if ($y -gt 0) { $cell += ('<div class="y">予 {0}</div>' -f $y) }
        $tr += ('<td{0}{1}>{2}</td>' -f $(if ($cls.Count -gt 0) { ' class="' + ($cls -join ' ') + '"' } else { '' }), $style, $cell)
        if ($col -eq 6) { [void]$sb.AppendLine($tr + '</tr>'); $tr = '<tr>' }
    }
    if ($tr -ne '<tr>') { [void]$sb.AppendLine($tr + '</tr>') }
    [void]$sb.AppendLine('</table></div>')
}
[void]$sb.AppendLine('</div>')
[void]$sb.AppendLine('<h2 style="font-size:15px;margin:18px 0 6px">月ごとの人数</h2><table class="sum"><tr><th>月</th><th>受診者</th></tr>')
for ($m = 1; $m -le 12; $m++) { [void]$sb.AppendLine(('<tr><td>{0} 月</td><td>{1} 人</td></tr>' -f $m, (Num $monU[$m]))) }
[void]$sb.AppendLine(('<tr><th>合計</th><th>{0} 人</th></tr></table>' -f (Num $yearU)))
[void]$sb.AppendLine('</body></html>')
[System.IO.File]::WriteAllText($outHtml, $sb.ToString(), (New-Object System.Text.UTF8Encoding($true)))
W ''
W ("  カレンダー (ブラウザで開く): {0}" -f $outHtml)
Save-Out
Start-Process $outHtml
