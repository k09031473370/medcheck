<#
  自動判定が、健保ごとの判定 (【協会判定】○○指導区分 など) を別に出しているかを調べる (check158.ps1)
  名前に「判定」「指導区分」が付く項目を全部並べ、コースの種類ごとに何人に入っているか、
  ふつうの【判定】と【協会判定】で記号がどう違うかを数える。
  check158.bat をダブルクリックすると実行され、結果 r_check158.txt がメモ帳で開きます。
  DBは読むだけ (SELECT のみ)。氏名・受付番号は出さない。
#>
[CmdletBinding()]
param(
    [string]$From = '2026/04/01',
    [string]$To = '',
    [string]$Kyokai = 'A,AA,KY101,KY102,KY301,SHKY101,SHKY201,SHKY301,YSB',
    [string]$Keys = '血圧,脂質,肝機能,糖,血液一般,尿,心電図,胸部,胃,便潜血,眼底,身体計測,視力,聴力,尿酸,腎',
    [string]$ConnFile = '\\KNSV\KenshinNavi\SQLSV\SQLServerConnect.txt',
    [string]$ConnectionString
)
$ErrorActionPreference = 'Stop'
$Here = $PSScriptRoot
if (-not $Here) { $Here = Split-Path -Parent $MyInvocation.MyCommand.Path }
$out = Join-Path $Here 'r_check158.txt'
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
$kySet = @{}; foreach ($x in ($Kyokai -split ',')) { $y = $x.Trim().ToUpper(); if ($y -ne '') { $kySet[$y] = 1 } }
function Grp([string]$cc) { if ($kySet.ContainsKey($cc)) { return '協会' } elseif ($cc -match '^(SHT|T)') { return '東振協' } else { return 'ほか' } }
W ("=== 健保ごとの判定は、別に出ているか  {0} 〜 {1}  ({2}) ===" -f $From, $To, (Get-Date -Format 'yyyy/MM/dd HH:mm'))
W '  ★氏名・受付番号は出していません。DBは読むだけ。'
W ('  コースの分け方: 協会 = ' + $Kyokai + ' / 東振協 = T または SHT で始まるコース (記号からの推測) / ほか')
$conn = Open-Db
try {
    $items = @((Invoke-DbQuery $conn "SELECT UPPER(LTRIM(RTRIM(KOMOKU_CD))) AS CD, LTRIM(RTRIM(ISNULL(MEISYO1,''))) AS NM FROM T_KOMOKU WHERE MEISYO1 LIKE '%判定%' OR MEISYO1 LIKE '%指導区分%' ORDER BY 1").Rows)
    $rows = @((Invoke-DbQuery $conn "SELECT s.PK_SEQ AS PK, UPPER(LTRIM(RTRIM(ISNULL(s.COURSE_CD,'')))) AS CC, UPPER(LTRIM(RTRIM(k.KOMOKU_CD))) AS CD, UPPER(LTRIM(RTRIM(ISNULL(k.HANTEI_KIGO,'')))) AS HK, LTRIM(RTRIM(ISNULL(k.KEKKA,''))) AS KV FROM T_KENSIN s JOIN T_KENSA k ON k.PK_SEQ = s.PK_SEQ JOIN T_KOMOKU m ON LTRIM(RTRIM(m.KOMOKU_CD)) = LTRIM(RTRIM(k.KOMOKU_CD)) WHERE s.F_TORIKESI = 0 AND s.D_KENSIN >= @f AND s.D_KENSIN <= @t AND (m.MEISYO1 LIKE '%判定%' OR m.MEISYO1 LIKE '%指導区分%') AND LTRIM(RTRIM(k.KOMOKU_CD)) NOT LIKE '110[0-2][0-9]'" @{ f = $From; t = $To }).Rows)
    $tot = @((Invoke-DbQuery $conn "SELECT UPPER(LTRIM(RTRIM(ISNULL(s.COURSE_CD,'')))) AS CC, COUNT(*) AS N FROM T_KENSIN s WHERE s.F_TORIKESI = 0 AND s.D_KENSIN >= @f AND s.D_KENSIN <= @t GROUP BY UPPER(LTRIM(RTRIM(ISNULL(s.COURSE_CD,''))))" @{ f = $From; t = $To }).Rows)
}
finally { $conn.Close() }
$name = @{}; foreach ($r in $items) { $name[(T0 $r.CD)] = (T0 $r.NM) }
$gTot = @{ '協会' = 0; '東振協' = 0; 'ほか' = 0 }
foreach ($r in $tot) { $gTot[(Grp (T0 $r.CC))] += [int]$r.N }
# 項目ごと: 枠がある人 / 判定が入っている人 (コースの種類ごと)
$st = @{}; $val = @{}
foreach ($r in $rows) {
    $cd = (T0 $r.CD); $g = (Grp (T0 $r.CC)); $hk = (T0 $r.HK)
    if (-not $st.ContainsKey($cd)) { $st[$cd] = @{ '協会w' = 0; '協会h' = 0; '東振協w' = 0; '東振協h' = 0; 'ほかw' = 0; 'ほかh' = 0; Sym = @{} } }
    $st[$cd][($g + 'w')]++
    if ($hk -ne '') {
        $st[$cd][($g + 'h')]++
        if ($st[$cd].Sym.ContainsKey($hk)) { $st[$cd].Sym[$hk]++ } else { $st[$cd].Sym[$hk] = 1 }
        if (-not $val.ContainsKey($cd)) { $val[$cd] = @{} }
        $val[$cd][[string]$r.PK] = $hk
    }
}
W ''
W ("--- 0. この期間の受診者: 協会 {0:N0} 人 / 東振協 {1:N0} 人 / ほか {2:N0} 人 ---" -f $gTot['協会'], $gTot['東振協'], $gTot['ほか'])
W ''
W '--- 1. 名前に「判定」「指導区分」が付く項目 (枠がある人 → うち判定が入っている人) ---'
W '    記号       協会 枠→判定     東振協 枠→判定    ほか 枠→判定     入っている記号             項目名'
$unused = 0
foreach ($r in $items) {
    $cd = (T0 $r.CD)
    if (-not $st.ContainsKey($cd)) { $unused++; continue }
    $s1 = $st[$cd]
    $sy = @($s1.Sym.Keys | Sort-Object | ForEach-Object { ('{0}:{1}' -f $_, $s1.Sym[$_]) }) -join ' '
    if ($sy.Length -gt 44) { $sy = $sy.Substring(0, 44) + '…' }
    W ('    {0,-9} {1,6:N0}→{2,-6:N0}  {3,6:N0}→{4,-6:N0}  {5,6:N0}→{6,-6:N0}  {7,-46} {8}' -f $cd, $s1['協会w'], $s1['協会h'], $s1['東振協w'], $s1['東振協h'], $s1['ほかw'], $s1['ほかh'], $sy, $name[$cd])
}
W ('    (この期間に 1 度も枠が使われていない項目: {0} 個)' -f $unused)

W ''
W '--- 2. 名前に「東振協」が付く項目 ---'
$th = @($items | Where-Object { (T0 $_.NM) -match '東振協' })
if ($th.Count -eq 0) { W '    ありません' } else { foreach ($r in $th) { W ('    {0,-10} {1}' -f (T0 $r.CD), (T0 $r.NM)) } }

W ''
W '--- 3. ふつうの【判定】と【協会判定】を、同じ人で比べる (左 = 【判定】 / 右 = 【協会判定】。多い順に 8 個まで) ---'
$keyList = @($Keys -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' })
foreach ($kw in $keyList) {
    $a1 = @($items | Where-Object { (T0 $_.NM) -match '^【判定】' -and (T0 $_.NM).Contains($kw) -and $val.ContainsKey((T0 $_.CD)) })
    $b1 = @($items | Where-Object { (T0 $_.NM) -match '協会判定' -and (T0 $_.NM).Contains($kw) -and $val.ContainsKey((T0 $_.CD)) })
    if ($a1.Count -eq 0 -or $b1.Count -eq 0) { continue }
    foreach ($ia in $a1) { foreach ($ib in $b1) {
        $ca = (T0 $ia.CD); $cb = (T0 $ib.CD); $cx = @{}; $both = 0; $same = 0
        foreach ($pk in $val[$ca].Keys) {
            if (-not $val[$cb].ContainsKey($pk)) { continue }
            $both++; $p = ($val[$ca][$pk] + ' / ' + $val[$cb][$pk]); if ($val[$ca][$pk] -eq $val[$cb][$pk]) { $same++ }
            if ($cx.ContainsKey($p)) { $cx[$p]++ } else { $cx[$p] = 1 }
        }
        if ($both -lt 10) { continue }
        W ''
        W ('  ■ {0} {1}  と  {2} {3}' -f $ca, $name[$ca], $cb, $name[$cb])
        W ('      両方ある人 {0:N0} 人 / 記号が同じ {1:N0} 人 / 違う {2:N0} 人' -f $both, $same, ($both - $same))
        $ci = 0
        foreach ($p in ($cx.Keys | Sort-Object -Property @{ Expression = { [int]$cx[$_] }; Descending = $true }, @{ Expression = { $_ } })) { if ($ci -ge 8) { break }; $ci++; W ('      {0,6:N0} 人  {1}' -f $cx[$p], $p) }
    } }
}
W ''
W '  ★氏名・受付番号は出していません。このまま貼って大丈夫です。'
Save-Out
