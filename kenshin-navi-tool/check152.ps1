<#
  手直しが済んだあとの結果を見て、「同じ検査・同じ判定なのに、付いているコメントが人によって違う」ところを数える (check152.ps1)
  コメントをそろえる決まりを作るための下調べ。文ごとに「どの検査のどの判定で付くか」をデータから当て、そのとおりでない人の数を出す。
  check152.bat をダブルクリックすると実行され、結果 r_check152.txt がメモ帳で開きます。
  DBは読むだけ (SELECT のみ)。氏名・受付番号は出さない。少人数にしか出ない文は対象にしない。
#>
[CmdletBinding()]
param(
    [string]$From = '2026/04/01',
    [string]$To = '',
    [int]$MinText = 20,
    [int]$MinPair = 20,
    [int]$Top = 45,
    [string]$ConnFile = '\\KNSV\KenshinNavi\SQLSV\SQLServerConnect.txt',
    [string]$ConnectionString
)
$ErrorActionPreference = 'Stop'
$Here = $PSScriptRoot
if (-not $Here) { $Here = Split-Path -Parent $MyInvocation.MyCommand.Path }
$out = Join-Path $Here 'r_check152.txt'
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
function N0($v) { if ($null -eq $v -or $v -is [DBNull]) { return [decimal]0 } else { return [decimal]$v } }
function T0($v) { if ($null -eq $v -or $v -is [DBNull]) { return '' } else { return ([string]$v).Trim() } }
function Yen($v) { return ('{0:N0}' -f [decimal]$v) }
if ($To -eq '') { $To = (Get-Date -Format 'yyyy/MM/dd') }
if ($From -notmatch '^\d{4}/\d{2}/\d{2}$' -or $To -notmatch '^\d{4}/\d{2}/\d{2}$') { throw "日付は 2026/04/01 の形で: $From $To" }
function Nz([string]$s) { return ($s -replace '[\s\u3000]+', '') }
function Cut([string]$s, [int]$n) { $x = ($s -replace '[\r\n]+', ' ').Trim(); if ($x.Length -gt $n) { return $x.Substring(0, $n) + '…' } else { return $x } }
function Pct($a, $b) { if ([decimal]$b -eq 0) { return '-' } else { return ('{0:N0}%' -f (100 * [decimal]$a / [decimal]$b)) } }
W ("=== 同じ検査・同じ判定で、コメントがそろっているか  {0} 〜 {1}  ({2}) ===" -f $From, $To, (Get-Date -Format 'yyyy/MM/dd HH:mm'))
W '  ★氏名・受付番号は出していません。DBは読むだけ。手直しが済んだ今の結果を見ています。'
$conn = Open-Db
try {
    $base = "FROM T_KENSIN s JOIN T_KENSA k ON k.PK_SEQ = s.PK_SEQ WHERE s.F_TORIKESI = 0 AND s.D_KENSIN >= @f AND s.D_KENSIN <= @t AND "
    $crows = @((Invoke-DbQuery $conn ("SELECT s.PK_SEQ AS PK, LTRIM(RTRIM(k.KOMOKU_CD)) AS CD, ISNULL(k.KEKKA,'') AS KV, LTRIM(RTRIM(ISNULL(k.HANTEI_KIGO,''))) AS HK " + $base + "LTRIM(RTRIM(k.KOMOKU_CD)) LIKE '110[0-2][0-9]'") @{ f = $From; t = $To }).Rows)
    $jrows = @((Invoke-DbQuery $conn ("SELECT s.PK_SEQ AS PK, UPPER(LTRIM(RTRIM(k.KOMOKU_CD))) AS CD, UPPER(LTRIM(RTRIM(k.HANTEI_KIGO))) AS HK " + $base + "LTRIM(RTRIM(ISNULL(k.HANTEI_KIGO,''))) NOT IN ('','A') AND LTRIM(RTRIM(k.KOMOKU_CD)) NOT LIKE '110[0-2][0-9]'") @{ f = $From; t = $To }).Rows)
    $nrows = @((Invoke-DbQuery $conn "SELECT UPPER(LTRIM(RTRIM(KOMOKU_CD))) AS CD, LTRIM(RTRIM(ISNULL(MEISYO1,''))) AS NM FROM T_KOMOKU").Rows)
}
finally { $conn.Close() }
$itemName = @{}; foreach ($r in $nrows) { $itemName[(T0 $r.CD)] = (T0 $r.NM) }

# 人ごとの コメント と 判定
$pText = @{}; $textShow = @{}; $textCnt = @{}; $judgedPk = @{}
foreach ($r in $crows) {
    $pk = [string]$r.PK; $cd = (T0 $r.CD); $v = (T0 $r.KV)
    if ($cd -eq '11000') { if ((T0 $r.HK) -ne '' -or $v -ne '') { $judgedPk[$pk] = 1 }; continue }
    if ($v -eq '' -or $v -eq '#') { continue }
    $key = Nz $v; if ($key -eq '') { continue }
    if (-not $pText.ContainsKey($pk)) { $pText[$pk] = @{} }
    if (-not $pText[$pk].ContainsKey($key)) { $pText[$pk][$key] = 1; if (-not $textCnt.ContainsKey($key)) { $textCnt[$key] = 0; $textShow[$key] = $v }; $textCnt[$key]++ }
}
$pPair = @{}; $pairCnt = @{}
foreach ($r in $jrows) {
    $pk = [string]$r.PK; if (-not $judgedPk.ContainsKey($pk)) { continue }
    $pr = (T0 $r.CD) + '|' + (T0 $r.HK)
    if (-not $pPair.ContainsKey($pk)) { $pPair[$pk] = @{} }
    if (-not $pPair[$pk].ContainsKey($pr)) { $pPair[$pk][$pr] = 1; if (-not $pairCnt.ContainsKey($pr)) { $pairCnt[$pr] = 0 }; $pairCnt[$pr]++ }
}
$bigText = @{}; foreach ($key in $textCnt.Keys) { if ([int]$textCnt[$key] -ge $MinText) { $bigText[$key] = 1 } }

# 文 と (検査, 判定) が一緒に出た人数
$co = @{}
foreach ($pk in $pText.Keys) {
    if (-not $pPair.ContainsKey($pk)) { continue }
    foreach ($key in $pText[$pk].Keys) {
        if (-not $bigText.ContainsKey($key)) { continue }
        if (-not $co.ContainsKey($key)) { $co[$key] = @{} }
        $d = $co[$key]
        foreach ($pr in $pPair[$pk].Keys) { if ($d.ContainsKey($pr)) { $d[$pr]++ } else { $d[$pr] = 1 } }
    }
}
# 文ごとに、いちばん合う (検査, 判定) を当てる
$best = @{}; $itemTexts = @{}
foreach ($key in $co.Keys) {
    $bp = ''; $bs = [double]0; $bn = 0
    foreach ($pr in $co[$key].Keys) {
        $n = [double]$co[$key][$pr]; $sc = ($n * $n) / ([double]$pairCnt[$pr] * [double]$textCnt[$key])
        if ($sc -gt $bs) { $bs = $sc; $bp = $pr; $bn = [int]$n }
    }
    if ($bp -eq '') { continue }
    $best[$key] = @{ Pair = $bp; Both = $bn; Score = $bs }
    $ic = ($bp -split '\|')[0]
    if (-not $itemTexts.ContainsKey($ic)) { $itemTexts[$ic] = @{} }
    $itemTexts[$ic][$key] = 1
}

W ''
W ("--- 1. よく出る文 ({0} 人以上) と、その文が付くきっかけ (データから当てたもの) ---" -f $MinText)
W '    見方: 「きっかけの人のうち文あり」が低い = 同じ判定なのに文が付いていない人が多い。'
W '          「文の人のうちきっかけあり」が低い = その判定でない人にも文が付いている (きっかけが別にある)。'
$tl = @($best.Keys | ForEach-Object { New-Object PSObject -Property @{ K = $_; N = [int]$textCnt[$_] } } | Sort-Object -Property @{ Expression = 'N'; Descending = $true }, K)
foreach ($x in $tl) {
    $b = $best[$x.K]; $pp = ($b.Pair -split '\|'); $nm = $itemName[$pp[0]]
    W ("  {0,5:N0} 人  {1}" -f $x.N, (Cut $textShow[$x.K] 70))
    W ("           きっかけ: {0} {1} が {2}  ({3:N0} 人)   きっかけの人のうち文あり {4} / 文の人のうちきっかけあり {5}" -f $pp[0], $nm, $pp[1], $pairCnt[$b.Pair], (Pct $b.Both $pairCnt[$b.Pair]), (Pct $b.Both $x.N))
}
if ($tl.Count -eq 0) { W '    ありません' }

W ''
W ("--- 2. 同じ検査・同じ判定の人に、どの文が付いているか (ばらつきの大きい順。上から {0} 個) ---" -f $Top)
W '    その検査に結びついた文だけを見ています。「文なし」= その検査の文が 1 つも付いていない人。'
$res = @()
foreach ($pr in $pairCnt.Keys) {
    if ([int]$pairCnt[$pr] -lt $MinPair) { continue }
    $ic = ($pr -split '\|')[0]
    if (-not $itemTexts.ContainsKey($ic)) { continue }
    $combo = @{}
    foreach ($pk in $pPair.Keys) {
        if (-not $pPair[$pk].ContainsKey($pr)) { continue }
        $got = @()
        if ($pText.ContainsKey($pk)) { foreach ($key in $itemTexts[$ic].Keys) { if ($pText[$pk].ContainsKey($key)) { $got += $key } } }
        $ck = (@($got | Sort-Object) -join "`t")
        if ($combo.ContainsKey($ck)) { $combo[$ck]++ } else { $combo[$ck] = 1 }
    }
    $mx = 0; foreach ($ck in $combo.Keys) { if ([int]$combo[$ck] -gt $mx) { $mx = [int]$combo[$ck] } }
    $res += New-Object PSObject -Property @{ Pair = $pr; N = [int]$pairCnt[$pr]; Max = $mx; Off = ([int]$pairCnt[$pr] - $mx); Combo = $combo }
}
$res = @($res | Sort-Object -Property @{ Expression = 'Off'; Descending = $true }, Pair)
$ri = 0; $sumOff = 0
foreach ($x in $res) { $sumOff += $x.Off }
foreach ($x in $res) {
    if ($ri -ge $Top) { break }; $ri++
    $pp = ($x.Pair -split '\|')
    W ''
    W ("  ■ {0} {1} が {2}   {3:N0} 人   いちばん多い形 {4:N0} 人 ({5}) / それ以外 {6:N0} 人" -f $pp[0], $itemName[$pp[0]], $pp[1], $x.N, $x.Max, (Pct $x.Max $x.N), $x.Off)
    $cl = @($x.Combo.Keys | ForEach-Object { New-Object PSObject -Property @{ C = $_; N = [int]$x.Combo[$_] } } | Sort-Object -Property @{ Expression = 'N'; Descending = $true }, C)
    $ci = 0; $restN = 0; $restK = 0
    foreach ($c in $cl) {
        if ($ci -ge 6 -or $c.N -lt 3) { $restN += $c.N; $restK++; continue }; $ci++
        if ($c.C -eq '') { W ("      {0,5:N0} 人  (文なし)" -f $c.N); continue }
        $parts = @($c.C -split "`t"); $first = $true
        foreach ($p in $parts) { if ($first) { W ("      {0,5:N0} 人  {1}" -f $c.N, (Cut $textShow[$p] 64)); $first = $false } else { W ("              ＋ {0}" -f (Cut $textShow[$p] 64)) } }
    }
    if ($restK -gt 0) { W ("      {0,5:N0} 人  ほかの形 {1} 種類" -f $restN, $restK) }
}
if ($res.Count -eq 0) { W '    ありません' }
W ''
W ("--- 3. まとめ ---")
W ("    見た組み合わせ (検査と判定)  {0:N0} 個 / いちばん多い形でない人 のべ {1:N0} 人" -f $res.Count, $sumOff)
W ''
W '  ★氏名・受付番号は出していません。このまま貼って大丈夫です。'
Save-Out
