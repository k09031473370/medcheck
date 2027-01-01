<#
  コメントの文の系統 (【 】で始まる文 / 「○○検査 …」の文 / 見出しのない文) が、月やコースで分かれているかを数える (check153.ps1)
  ばらつきの原因が「人」なのか「コースの設定」なのかを見分けるため。
  check153.bat をダブルクリックすると実行され、結果 r_check153.txt がメモ帳で開きます。
  DBは読むだけ (SELECT のみ)。氏名・受付番号は出さない。
#>
[CmdletBinding()]
param(
    [string]$From = '2026/04/01',
    [string]$To = '',
    [int]$TopCourse = 50,
    [string]$ConnFile = '\\KNSV\KenshinNavi\SQLSV\SQLServerConnect.txt',
    [string]$ConnectionString
)
$ErrorActionPreference = 'Stop'
$Here = $PSScriptRoot
if (-not $Here) { $Here = Split-Path -Parent $MyInvocation.MyCommand.Path }
$out = Join-Path $Here 'r_check153.txt'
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
W ("=== コメントの文の系統は、月やコースで分かれているか  {0} 〜 {1}  ({2}) ===" -f $From, $To, (Get-Date -Format 'yyyy/MM/dd HH:mm'))
W '  ★氏名・受付番号は出していません。DBは読むだけ。'
W '  系統の分け方:  ア =【 】で始まる文   イ =「○○検査 …年１回の健診を／判定「E」項目については／６ヶ月後…」の文   ウ = そのほかの文'
W '                 (「今回の健康診断の結果…」「今回の検査範囲では…」の 2 つの総評は数えない)'
$conn = Open-Db
try {
    $rows = @((Invoke-DbQuery $conn "SELECT s.PK_SEQ AS PK, s.D_KENSIN AS DK, UPPER(LTRIM(RTRIM(ISNULL(s.COURSE_CD,'')))) AS CC, LTRIM(RTRIM(k.KOMOKU_CD)) AS CD, ISNULL(k.KEKKA,'') AS KV FROM T_KENSIN s JOIN T_KENSA k ON k.PK_SEQ = s.PK_SEQ WHERE s.F_TORIKESI = 0 AND s.D_KENSIN >= @f AND s.D_KENSIN <= @t AND LTRIM(RTRIM(k.KOMOKU_CD)) LIKE '110[0-2][0-9]' AND LTRIM(RTRIM(k.KOMOKU_CD)) <> '11000'" @{ f = $From; t = $To }).Rows)
}
finally { $conn.Close() }
$per = @{}
foreach ($r in $rows) {
    $pk = [string]$r.PK
    if (-not $per.ContainsKey($pk)) {
        $dk = $r.DK; $ym = ''
        if ($dk -is [DateTime]) { $ym = $dk.ToString('yyyy/MM') } else { $ds = (T0 $dk); if ($ds.Length -ge 7) { $ym = $ds.Substring(0, 7) } }
        $per[$pk] = @{ YM = $ym; CC = (T0 $r.CC); A = 0; B = 0; C = 0 }
    }
    $v = (T0 $r.KV); if ($v -eq '' -or $v -eq '#') { continue }
    if ($v -match '^今回の') { continue }
    if ($v -match '^\s*【') { $per[$pk].A++ }
    elseif ($v -match '^\S{2,12}検査[\s\u3000]' -and $v -match '年１回の健診|項目については|６ヶ月後|内科を受診してください|専門外来|食生活をしましょう|耳鼻咽喉科') { $per[$pk].B++ }
    else { $per[$pk].C++ }
}
function Kind($p) {
    $k = ''
    if ($p.A -gt 0) { $k += 'ア' }; if ($p.B -gt 0) { $k += 'イ' }; if ($p.C -gt 0) { $k += 'ウ' }
    if ($k -eq '') { $k = 'なし' }
    return $k
}
$kinds = @('ア', 'イ', 'ウ', 'アイ', 'アウ', 'イウ', 'アイウ', 'なし')
function Tab([string]$title, [string]$field, [int]$limit) {
    W ''; W $title
    $t = @{}; $tot = @{}
    foreach ($pk in $per.Keys) {
        $p = $per[$pk]; $g = [string]$p[$field]; if ($g -eq '') { $g = '(空)' }; $k = Kind $p
        if (-not $t.ContainsKey($g)) { $t[$g] = @{}; $tot[$g] = 0 }
        if ($t[$g].ContainsKey($k)) { $t[$g][$k]++ } else { $t[$g][$k] = 1 }
        $tot[$g]++
    }
    $hd = ('    {0,-12}{1,7}' -f '', '人数'); foreach ($k in $kinds) { $hd += ('{0,7}' -f $k) }; W $hd
    if ($limit -gt 0) { $gs = @($tot.Keys | Sort-Object -Property @{ Expression = { [int]$tot[$_] }; Descending = $true }, @{ Expression = { $_ } }) } else { $gs = @($tot.Keys | Sort-Object) }
    $gi = 0; $restG = 0; $restN = 0
    foreach ($g in $gs) {
        if ($limit -gt 0 -and $gi -ge $limit) { $restG++; $restN += [int]$tot[$g]; continue }; $gi++
        $line = ('    {0,-12}{1,7:N0}' -f $g, $tot[$g])
        foreach ($k in $kinds) { $n = 0; if ($t[$g].ContainsKey($k)) { $n = [int]$t[$g][$k] }; $line += ('{0,8}' -f $(if ($n -eq 0) { '.' } else { ('{0:N0}' -f $n) })) }
        W $line
    }
    if ($restG -gt 0) { W ("    … ほかに {0} コース・{1:N0} 人" -f $restG, $restN) }
}
Tab '--- 1. 月ごと (1 人を 1 回ずつ。その人のコメントがどの系統でできているか) ---' 'YM' 0
Tab ("--- 2. コースごと (人数の多い順。上から {0} 個) ---" -f $TopCourse) 'CC' $TopCourse
W ''
W '  見方: あるコースが「ア」だけ、別のコースが「イ」だけ、ときれいに分かれていれば、原因はコースの設定です。'
W '        同じコースの中で ア と イ が混ざっていれば、人の手か、途中で設定が変わったかです。'
W ''
W '  ★氏名・受付番号は出していません。このまま貼って大丈夫です。'
Save-Out
