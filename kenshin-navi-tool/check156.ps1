<#
  判定の記号「M」(結果票の説明にない記号) が、どの検査に・どのコースで・いつ付いているかを数える (check156.ps1)
  check156.bat をダブルクリックすると実行され、結果 r_check156.txt がメモ帳で開きます。
  DBは読むだけ (SELECT のみ)。氏名・受付番号は出さない。
#>
[CmdletBinding()]
param(
    [string]$From = '2026/04/01',
    [string]$To = '',
    [string]$Sym = 'M',
    [string]$ConnFile = '\\KNSV\KenshinNavi\SQLSV\SQLServerConnect.txt',
    [string]$ConnectionString
)
$ErrorActionPreference = 'Stop'
$Here = $PSScriptRoot
if (-not $Here) { $Here = Split-Path -Parent $MyInvocation.MyCommand.Path }
$out = Join-Path $Here 'r_check156.txt'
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
if ($Sym -notmatch '^[A-Za-z0-9]{1,4}$') { throw "記号は英数字で: $Sym" }
function Cut([string]$s, [int]$n) { $x = ($s -replace '\s+', ' ').Trim(); if ($x.Length -gt $n) { return $x.Substring(0, $n) + '…' } else { return $x } }
W ("=== 判定の記号「{0}」はどこに付いているか  {1} 〜 {2}  ({3}) ===" -f $Sym, $From, $To, (Get-Date -Format 'yyyy/MM/dd HH:mm'))
W '  ★氏名・受付番号は出していません。DBは読むだけ。'
$e3 = ''; $e4 = ''; $e5 = ''; $r3 = @(); $r4 = @(); $r5 = @()
$conn = Open-Db
try {
    $rows = @((Invoke-DbQuery $conn "SELECT s.PK_SEQ AS PK, s.D_KENSIN AS DK, UPPER(LTRIM(RTRIM(ISNULL(s.COURSE_CD,'')))) AS CC, UPPER(LTRIM(RTRIM(k.KOMOKU_CD))) AS CD, LTRIM(RTRIM(ISNULL(m.MEISYO1,''))) AS NM, LTRIM(RTRIM(ISNULL(k.KEKKA,''))) AS KV, LTRIM(RTRIM(ISNULL(k.HL,''))) AS HL FROM T_KENSIN s JOIN T_KENSA k ON k.PK_SEQ = s.PK_SEQ LEFT JOIN T_KOMOKU m ON LTRIM(RTRIM(m.KOMOKU_CD)) = LTRIM(RTRIM(k.KOMOKU_CD)) WHERE s.F_TORIKESI = 0 AND s.D_KENSIN >= @f AND s.D_KENSIN <= @t AND UPPER(LTRIM(RTRIM(ISNULL(k.HANTEI_KIGO,'')))) = @s" @{ f = $From; t = $To; s = $Sym.ToUpper() }).Rows)
    try { $r3 = @((Invoke-DbQuery $conn "SELECT LTRIM(RTRIM(SYOKEN_CD)) AS SC, LTRIM(RTRIM(ISNULL(KEKKA_CD,''))) AS KC, ISNULL(SYOKEN,'') AS SY FROM T_SYOKEN2 WHERE UPPER(LTRIM(RTRIM(ISNULL(HANTEI_KIGO,'')))) = @s ORDER BY 1, 2" @{ s = $Sym.ToUpper() }).Rows) } catch { $e3 = $_.Exception.Message }
    try {
        $cols = @((Invoke-DbQuery $conn "SELECT TABLE_NAME AS TN, COLUMN_NAME AS CN FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME IN ('T_KIJUN1','T_KIJUN2') AND COLUMN_NAME LIKE '%HANTEI%' AND DATA_TYPE LIKE '%char%' ORDER BY 1, ORDINAL_POSITION").Rows)
        foreach ($c in $cols) {
            $tn = (T0 $c.TN); $cn = (T0 $c.CN)
            if ($tn -notmatch '^[A-Za-z0-9_]+$' -or $cn -notmatch '^[A-Za-z0-9_]+$') { continue }
            $n = [int](Invoke-DbQuery $conn ("SELECT COUNT(*) AS N FROM [$tn] WHERE UPPER(LTRIM(RTRIM(ISNULL([$cn],'')))) = @s") @{ s = $Sym.ToUpper() }).Rows[0].N
            $r4 += New-Object PSObject -Property @{ T = $tn; C = $cn; N = $n }
        }
    } catch { $e4 = $_.Exception.Message }
    try { $r5 = @((Invoke-DbQuery $conn "SELECT UPPER(LTRIM(RTRIM(ISNULL(HANTEI_KIGO,'')))) AS HK, COUNT(*) AS N FROM T_SYOKEN2 GROUP BY UPPER(LTRIM(RTRIM(ISNULL(HANTEI_KIGO,'')))) ORDER BY 1").Rows) } catch { $e5 = $_.Exception.Message }
}
finally { $conn.Close() }
function Grp([string]$title, [scriptblock]$keyOf, [int]$limit, [bool]$byName) {
    W ''; W $title
    $g = @{}; $gp = @{}
    foreach ($r in $rows) { $k = (& $keyOf $r); if (-not $g.ContainsKey($k)) { $g[$k] = 0; $gp[$k] = @{} }; $g[$k]++; $gp[$k][[string]$r.PK] = 1 }
    if ($byName) { $ks = @($g.Keys | Sort-Object) } else { $ks = @($g.Keys | Sort-Object -Property @{ Expression = { [int]$g[$_] }; Descending = $true }, @{ Expression = { $_ } }) }
    $gi = 0
    foreach ($k in $ks) { if ($gi -ge $limit) { W ('    … ほかに {0} 種類' -f ($ks.Count - $gi)); break }; $gi++; W ('    {0,5:N0} 件 {1,5:N0} 人  {2}' -f $g[$k], $gp[$k].Count, $k) }
    if ($ks.Count -eq 0) { W '    ありません' }
}
$pkAll = @{}; foreach ($r in $rows) { $pkAll[[string]$r.PK] = 1 }
W ''
W ("--- 0. 全体: 「{0}」の判定 {1:N0} 件 / {2:N0} 人 ---" -f $Sym, $rows.Count, $pkAll.Count)
Grp '--- 1. どの検査に付いているか ---' { param($r) ((T0 $r.CD) + ' ' + (T0 $r.NM)) } 40 $false
Grp '--- 2. どのコースで ---' { param($r) (T0 $r.CC) } 40 $false
Grp '--- 3. いつ (月ごと) ---' { param($r) $dk = $r.DK; if ($dk -is [DateTime]) { $dk.ToString('yyyy/MM') } else { $ds = (T0 $dk); if ($ds.Length -ge 7) { $ds.Substring(0, 7) } else { $ds } } } 40 $true
Grp '--- 4. そのときの結果の値 (検査ごと。値は 24 文字まで) ---' { param($r) $v = (T0 $r.KV); if ($v -match '^-?[0-9.]+$') { $v = '(数値)' }; ((T0 $r.CD) + ' ' + (T0 $r.NM) + ' = ' + (Cut $v 24) + $(if ((T0 $r.HL) -ne '') { ' [' + (T0 $r.HL) + ']' } else { '' })) } 60 $false
W ''
W ("--- 5. 所見の一覧 (T_SYOKEN2) で、判定が「{0}」になっている選択肢 ---" -f $Sym)
if ($e3 -ne '') { W ('    読めませんでした: ' + $e3) } elseif ($r3.Count -eq 0) { W '    ありません' }
else { $i3 = 0; foreach ($r in $r3) { if ($i3 -ge 80) { W ('    … ほかに {0} 個' -f ($r3.Count - $i3)); break }; $i3++; W ('    {0,-10} {1,-6} {2}' -f (T0 $r.SC), (T0 $r.KC), (Cut (T0 $r.SY) 70)) } }
W ''
W ("--- 6. 判定基準 (T_KIJUN1 / T_KIJUN2) で、「{0}」を使っている行の数 ---" -f $Sym)
if ($e4 -ne '') { W ('    読めませんでした: ' + $e4) } elseif ($r4.Count -eq 0) { W '    判定の列が見つかりません' }
else { foreach ($x in $r4) { W ('    {0}.{1,-20} {2,6:N0} 行' -f $x.T, $x.C, $x.N) } }
W ''
W '--- 7. 参考: 所見の一覧 (T_SYOKEN2) で使われている判定の記号と、選択肢の数 ---'
if ($e5 -ne '') { W ('    読めませんでした: ' + $e5) } else { foreach ($r in $r5) { $h = (T0 $r.HK); if ($h -eq '') { $h = '(空)' }; W ('    {0,-6} {1,6:N0} 個' -f $h, $r.N) } }
W ''
W '  ★氏名・受付番号は出していません。4 に人の名前が見えたら、その行を消してから貼ってください。'
Save-Out
