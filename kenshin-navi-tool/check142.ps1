<#
  ある日に受けた人の 尿比重 の 値・HL・判定 と 腎機能のくくり判定 を、受付番号ごとに並べる (check142.ps1)
  check142.bat をダブルクリックすると実行され、結果 r_check142.txt がメモ帳で開きます。
  DBは読むだけ (SELECT のみ)。氏名は出さない (受付番号で見分ける)。
#>
[CmdletBinding()]
param(
    [string]$Day = '2026/12/16',
    [string]$Word = '比重',
    [string]$Kukuri = '600220,610070',
    [string]$ConnFile = '\\KNSV\KenshinNavi\SQLSV\SQLServerConnect.txt',
    [string]$ConnectionString
)
$ErrorActionPreference = 'Stop'
$Here = $PSScriptRoot
if (-not $Here) { $Here = Split-Path -Parent $MyInvocation.MyCommand.Path }
$out = Join-Path $Here 'r_check142.txt'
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
if ($Day -notmatch '^\d{4}/\d{2}/\d{2}$') { throw "日付は 2026/12/16 の形 (月日は 2 けた) で: $Day" }
$kkList = @($Kukuri -split ',' | ForEach-Object { ($_.Trim().ToUpper() -replace '[^A-Z0-9]', '') } | Where-Object { $_ -ne '' })
W ("=== {0} に受けた人の「{1}」と腎機能のくくり  {2} ===" -f $Day, $Word, (Get-Date -Format 'yyyy/MM/dd HH:mm'))
W '  ★氏名は出していません (受付番号で見分けてください)。DBは読むだけ。'
$conn = Open-Db
try {
    $rows = @((Invoke-DbQuery $conn "SELECT s.PK_SEQ, s.UKE_NO_KENSA AS UKE, LTRIM(RTRIM(ISNULL(s.COURSE_CD,''))) AS CC, UPPER(LTRIM(RTRIM(k.KOMOKU_CD))) AS KC, LTRIM(RTRIM(ISNULL(m.MEISYO1,''))) AS NM, LTRIM(RTRIM(ISNULL(k.KEKKA,''))) AS KV, LTRIM(RTRIM(ISNULL(k.HL,''))) AS HL, LTRIM(RTRIM(ISNULL(k.HANTEI_KIGO,''))) AS HK FROM T_KENSIN s JOIN T_KENSA k ON k.PK_SEQ = s.PK_SEQ JOIN T_KOMOKU m ON LTRIM(RTRIM(m.KOMOKU_CD)) = LTRIM(RTRIM(k.KOMOKU_CD)) WHERE s.F_TORIKESI = 0 AND s.D_KENSIN = @d AND m.MEISYO1 LIKE @w AND LTRIM(RTRIM(ISNULL(k.KEKKA,''))) <> '' ORDER BY s.UKE_NO_KENSA, k.KOMOKU_CD" @{ d = $Day; w = ('%' + $Word + '%') }).Rows)
    $kl = "'" + ($kkList -join "','") + "'"
    $kuk = @((Invoke-DbQuery $conn "SELECT s.PK_SEQ, UPPER(LTRIM(RTRIM(k.KOMOKU_CD))) AS KC, LTRIM(RTRIM(ISNULL(k.HANTEI_KIGO,''))) AS HK FROM T_KENSIN s JOIN T_KENSA k ON k.PK_SEQ = s.PK_SEQ WHERE s.F_TORIKESI = 0 AND s.D_KENSIN = @d AND UPPER(LTRIM(RTRIM(k.KOMOKU_CD))) IN ($kl)" @{ d = $Day }).Rows)
}
finally { $conn.Close() }
$KH = @{}
foreach ($r in $kuk) { $KH[((T0 $r.PK_SEQ) + '|' + (T0 $r.KC))] = (T0 $r.HK) }
W ''
W ("--- 「{0}」に値がある人 {1} 行 (くくり: {2}) ---" -f $Word, $rows.Count, ($kkList -join ' / '))
W '    受付番号  コース      記号        値         HL    判定     くくりの判定            項目名'
$odd = 0
foreach ($r in $rows) {
    $ks = @(); foreach ($kc in $kkList) { $key = (T0 $r.PK_SEQ) + '|' + $kc; $ks += $(if ($KH.ContainsKey($key)) { $(if ($KH[$key] -eq '') { '(空)' } else { $KH[$key] }) } else { '枠なし' }) }
    $mark = ''
    if ((T0 $r.HL) -ne '' -and (T0 $r.HK) -eq 'A') { $mark = '  ★HL があるのに判定 A'; $odd++ }
    W ("    {0,8}  {1,-10} {2,-10} {3,-10} {4,-5} {5,-7}  {6,-22} {7}{8}" -f (T0 $r.UKE), (T0 $r.CC), (T0 $r.KC), (T0 $r.KV), $(if ((T0 $r.HL) -eq '') { '-' } else { T0 $r.HL }), $(if ((T0 $r.HK) -eq '') { '(なし)' } else { T0 $r.HK }), ($ks -join ' / '), (T0 $r.NM), $mark)
}
if ($rows.Count -eq 0) { W '  該当なし (この日に、この項目に値がある人はいません)。' }
W ''
W ("  HL があるのに項目の判定が A の行: {0}" -f $odd)
W '  ★氏名は出していません。このまま貼って大丈夫です。'
Save-Out
