<#
  医師指示事項 (コメント) のうち、自動判定が出した定型の文と、人が手で入れた文がどれだけあるかを数える (check151.ps1)
  「総合判定を押したら誰がやっても同じ結果票」にするための下調べ。手で入れている文の多い順が分かる。
  check151.bat をダブルクリックすると実行され、結果 r_check151.txt がメモ帳で開きます。
  DBは読むだけ (SELECT のみ)。氏名・受付番号は出さない。1〜2 人にしか出ない文は中身を出さない (数だけ)。
#>
[CmdletBinding()]
param(
    [string]$From = '2026/04/01',
    [string]$To = '',
    [int]$MinCount = 3,
    [int]$Top = 60,
    [string]$ConnFile = '\\KNSV\KenshinNavi\SQLSV\SQLServerConnect.txt',
    [string]$ConnectionString
)
$ErrorActionPreference = 'Stop'
$Here = $PSScriptRoot
if (-not $Here) { $Here = Split-Path -Parent $MyInvocation.MyCommand.Path }
$out = Join-Path $Here 'r_check151.txt'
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
function Cut([string]$s, [int]$n) { $t = ($s -replace '[\r\n]+', ' ').Trim(); if ($t.Length -gt $n) { return $t.Substring(0, $n) + '…' } else { return $t } }
function Pct($a, $b) { if ([decimal]$b -eq 0) { return '-' } else { return ('{0:N0}%' -f (100 * [decimal]$a / [decimal]$b)) } }
W ("=== コメント (医師指示事項) の 定型 と 手入力 の数  {0} 〜 {1}  ({2}) ===" -f $From, $To, (Get-Date -Format 'yyyy/MM/dd HH:mm'))
W '  ★氏名・受付番号は出していません。DBは読むだけ。'
$conn = Open-Db
try {
    $mst = @((Invoke-DbQuery $conn "SELECT LTRIM(RTRIM(ISNULL(SYOKEN_CD,''))) AS SC, ISNULL(SYOKEN,'') AS SY FROM T_SYOKEN2 WHERE ISNULL(SYOKEN,'') <> ''").Rows)
    $sql = "SELECT s.PK_SEQ AS PK, LTRIM(RTRIM(ISNULL(s.KENSIN_SYUBETU,''))) AS SB, LTRIM(RTRIM(k.KOMOKU_CD)) AS CD, ISNULL(k.KEKKA,'') AS KV, LTRIM(RTRIM(ISNULL(k.KEKKA_CD,''))) AS KC, LTRIM(RTRIM(ISNULL(k.HANTEI_KIGO,''))) AS HK FROM T_KENSIN s JOIN T_KENSA k ON k.PK_SEQ = s.PK_SEQ WHERE s.F_TORIKESI = 0 AND s.D_KENSIN >= @f AND s.D_KENSIN <= @t AND LTRIM(RTRIM(k.KOMOKU_CD)) LIKE '110[0-2][0-9]'"
    $rows = @((Invoke-DbQuery $conn $sql @{ f = $From; t = $To }).Rows)
}
finally { $conn.Close() }

$master = @{}
foreach ($m in $mst) { $key = Nz (T0 $m.SY); if ($key -ne '' -and -not $master.ContainsKey($key)) { $master[$key] = (T0 $m.SC) } }

$people = @{}; $judged = @{}; $handPeople = @{}; $perPerson = @{}
$tpl = @{}; $hand = @{}; $handText = @{}; $tplText = @{}; $slotCnt = @{}
$nAll = 0; $nTpl = 0; $nHand = 0; $nHandWithCode = 0
foreach ($r in $rows) {
    $pk = [string]$r.PK; $cd = (T0 $r.CD); $v = (T0 $r.KV)
    $people[$pk] = 1
    if ($cd -eq '11000') { if ((T0 $r.HK) -ne '' -or $v -ne '') { $judged[$pk] = 1 }; continue }
    if ($v -eq '' -or $v -eq '#') { continue }
    $key = Nz $v
    if ($key -eq '') { continue }
    $nAll++
    if (-not $slotCnt.ContainsKey($cd)) { $slotCnt[$cd] = 0 }; $slotCnt[$cd]++
    if (-not $perPerson.ContainsKey($pk)) { $perPerson[$pk] = 0 }; $perPerson[$pk]++
    if ($master.ContainsKey($key)) {
        $nTpl++
        if (-not $tpl.ContainsKey($key)) { $tpl[$key] = @{}; $tplText[$key] = $v }
        $tpl[$key][$pk] = 1
    }
    else {
        $nHand++; $handPeople[$pk] = 1
        if ((T0 $r.KC) -ne '') { $nHandWithCode++ }
        if (-not $hand.ContainsKey($key)) { $hand[$key] = @{}; $handText[$key] = $v }
        $hand[$key][$pk] = 1
    }
}
$nJudged = $judged.Count; $nWith = $perPerson.Count

W ''
W '--- 1. 全体の数 ---'
W ("    この期間の受診者 (コメントの枠がある人)      {0,7:N0} 人" -f $people.Count)
W ("    総合判定が付いている人                        {0,7:N0} 人" -f $nJudged)
W ("    コメントが 1 つ以上入っている人               {0,7:N0} 人" -f $nWith)
W ("    うち、定型にない文が 1 つでもある人           {0,7:N0} 人  ({1})" -f $handPeople.Count, (Pct $handPeople.Count $nWith))
W ''
W ("    コメントの数 (全部)                           {0,7:N0} 個" -f $nAll)
W ("    所見マスタの文とぴったり同じ (定型)           {0,7:N0} 個  ({1})" -f $nTpl, (Pct $nTpl $nAll))
W ("    所見マスタにない文 (手入力か、手直し)         {0,7:N0} 個  ({1})" -f $nHand, (Pct $nHand $nAll))
W ("      うち、定型の番号が残っている (定型を手直し) {0,7:N0} 個" -f $nHandWithCode)
W ("    所見マスタの文の種類                          {0,7:N0} 種類" -f $master.Count)

W ''
W '--- 2. 1 人あたりのコメントの数 ---'
$dist = @{}
foreach ($pk in $perPerson.Keys) { $c = [int]$perPerson[$pk]; if ($c -ge 8) { $c = 8 }; if (-not $dist.ContainsKey($c)) { $dist[$c] = 0 }; $dist[$c]++ }
foreach ($c in ($dist.Keys | Sort-Object)) { $lb = $(if ($c -ge 8) { '8 個以上' } else { "$c 個" }); W ("    {0,-8} {1,6:N0} 人" -f $lb, $dist[$c]) }

W ''
W '--- 3. 枠ごとの数 (11001 が 1 行目) ---'
foreach ($cd in ($slotCnt.Keys | Sort-Object)) { W ("    {0}  {1,6:N0} 個" -f $cd, $slotCnt[$cd]) }

W ''
W ("--- 4. 所見マスタにない文、人数の多い順 ({0} 人以上に出た文だけ。上から {1} 個) ---" -f $MinCount, $Top)
$handList = @($hand.Keys | ForEach-Object { New-Object PSObject -Property @{ K = $_; N = [int]$hand[$_].Count } } | Sort-Object -Property @{ Expression = 'N'; Descending = $true }, K)
$shown = 0; $few = 0; $fewCnt = 0
foreach ($h in $handList) {
    if ($h.N -lt $MinCount) { $few++; $fewCnt += $h.N; continue }
    if ($shown -ge $Top) { continue }
    W ("    {0,5:N0} 人  {1}" -f $h.N, (Cut $handText[$h.K] 90)); $shown++
}
$many = @($handList | Where-Object { $_.N -ge $MinCount }).Count
if ($many -gt $shown) { W ("    … ほかに {0} 種類 ({1} 人以上)" -f ($many - $shown), $MinCount) }
if ($many -eq 0) { W '    ありません' }
W ("    ★{0} 人未満にしか出ない文: {1:N0} 種類・のべ {2:N0} 個 (個人の事情が入りうるので中身は出しません)" -f $MinCount, $few, $fewCnt)

W ''
W '--- 5. 所見マスタにない文を、先頭の【 】で分けた数 ---'
$grp = @{}
foreach ($h in $handList) {
    $t = (Cut $handText[$h.K] 200); $g = '(【 】なし)'
    if ($t -match '^\s*【([^】]{1,20})】') { $g = '【' + $Matches[1] + '】' }
    if (-not $grp.ContainsKey($g)) { $grp[$g] = @{ Kinds = 0; Cnt = 0 } }
    $grp[$g].Kinds++; $grp[$g].Cnt += $h.N
}
$grpList = @($grp.Keys | ForEach-Object { New-Object PSObject -Property @{ G = $_; Kinds = [int]$grp[$_].Kinds; Cnt = [int]$grp[$_].Cnt } } | Sort-Object -Property @{ Expression = 'Cnt'; Descending = $true }, G)
$gi = 0; $gRest = 0
foreach ($g in $grpList) { if ($g.Cnt -lt $MinCount -or $gi -ge 40) { $gRest++; continue }; W ("    {0,5:N0} 個  文の種類 {1,4:N0}  {2}" -f $g.Cnt, $g.Kinds, $g.G); $gi++ }
if ($gRest -gt 0) { W ("    … ほかに {0} 種類の見出し (少ないので出しません)" -f $gRest) }

W ''
W '--- 6. 定型の文、人数の多い順 (上から 40 個) ---'
$tplList = @($tpl.Keys | ForEach-Object { New-Object PSObject -Property @{ K = $_; N = [int]$tpl[$_].Count } } | Sort-Object -Property @{ Expression = 'N'; Descending = $true }, K)
$ti = 0
foreach ($t in $tplList) { if ($ti -ge 40) { break }; W ("    {0,5:N0} 人  [{1}] {2}" -f $t.N, $master[$t.K], (Cut $tplText[$t.K] 80)); $ti++ }
if ($tplList.Count -gt 40) { W ("    … ほかに {0} 種類" -f ($tplList.Count - 40)) }
W ''
W '  ★氏名・受付番号は出していません。4 に人の名前や病院の名前が見えたら、その行を消してから貼ってください。'
Save-Out
