<#
  文の中の「判定「E」項目」「判定「Ｆ」項目」が、その人に実際に付いている判定の記号と合っているかを数える (check154.ps1)
  東振協の院内コース (SHTA2 など) とほかのコースで、DB に入っている判定の記号の内訳も比べる。
  check154.bat をダブルクリックすると実行され、結果 r_check154.txt がメモ帳で開きます。
  DBは読むだけ (SELECT のみ)。氏名・受付番号は出さない。
#>
[CmdletBinding()]
param(
    [string]$From = '2026/04/01',
    [string]$To = '',
    [string]$Courses = 'SHTA2,SHTB,SHTD1,TKA2,TKB,TA2,TB,SA,SHSA,A',
    [string]$ConnFile = '\\KNSV\KenshinNavi\SQLSV\SQLServerConnect.txt',
    [string]$ConnectionString
)
$ErrorActionPreference = 'Stop'
$Here = $PSScriptRoot
if (-not $Here) { $Here = Split-Path -Parent $MyInvocation.MyCommand.Path }
$out = Join-Path $Here 'r_check154.txt'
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
$cl = @($Courses -split ',' | ForEach-Object { $_.Trim().ToUpper() } | Where-Object { $_ -match '^[A-Z0-9_\-]+$' })
$clLit = "'" + ($cl -join "','") + "'"
W ("=== 文の中の判定の記号と、実際の判定の記号は合っているか  {0} 〜 {1}  ({2}) ===" -f $From, $To, (Get-Date -Format 'yyyy/MM/dd HH:mm'))
W '  ★氏名・受付番号は出していません。DBは読むだけ。'
$hdump = $null; $hErr = ''; $tdump = $null; $tErr = ''
$conn = Open-Db
try {
    $w = "FROM T_KENSIN s JOIN T_KENSA k ON k.PK_SEQ = s.PK_SEQ WHERE s.F_TORIKESI = 0 AND s.D_KENSIN >= @f AND s.D_KENSIN <= @t AND UPPER(LTRIM(RTRIM(ISNULL(s.COURSE_CD,'')))) IN ($clLit) AND "
    $jr = @((Invoke-DbQuery $conn ("SELECT UPPER(LTRIM(RTRIM(s.COURSE_CD))) AS CC, s.PK_SEQ AS PK, UPPER(LTRIM(RTRIM(k.HANTEI_KIGO))) AS HK, COUNT(*) AS N " + $w + "LTRIM(RTRIM(ISNULL(k.HANTEI_KIGO,''))) <> '' AND LTRIM(RTRIM(k.KOMOKU_CD)) NOT LIKE '110[0-2][0-9]' GROUP BY UPPER(LTRIM(RTRIM(s.COURSE_CD))), s.PK_SEQ, UPPER(LTRIM(RTRIM(k.HANTEI_KIGO)))") @{ f = $From; t = $To }).Rows)
    $cr = @((Invoke-DbQuery $conn ("SELECT UPPER(LTRIM(RTRIM(s.COURSE_CD))) AS CC, s.PK_SEQ AS PK, ISNULL(k.KEKKA,'') AS KV " + $w + "LTRIM(RTRIM(k.KOMOKU_CD)) LIKE '110[0-2][0-9]' AND k.KEKKA LIKE '%判定「%'") @{ f = $From; t = $To }).Rows)
    try { $hdump = Invoke-DbQuery $conn 'SELECT * FROM T_HANTEIS ORDER BY 1' } catch { $hErr = $_.Exception.Message }
    try { $tdump = Invoke-DbQuery $conn ("SELECT UPPER(LTRIM(RTRIM(COURSE_CD))) AS CC, LTRIM(RTRIM(ISNULL(TYOHYO,''))) AS TY, COUNT(*) AS N FROM T_COURSE1 WHERE UPPER(LTRIM(RTRIM(COURSE_CD))) IN ($clLit) GROUP BY UPPER(LTRIM(RTRIM(COURSE_CD))), LTRIM(RTRIM(ISNULL(TYOHYO,''))) ORDER BY 1, 2") } catch { $tErr = $_.Exception.Message }
}
finally { $conn.Close() }

# 人ごとの記号
$sym = @{}; $byC = @{}; $cPeople = @{}; $allSym = @{}
foreach ($r in $jr) {
    $pk = [string]$r.PK; $cc = (T0 $r.CC); $hk = (T0 $r.HK)
    if (-not $sym.ContainsKey($pk)) { $sym[$pk] = @{} }
    $sym[$pk][$hk] = 1
    if (-not $byC.ContainsKey($cc)) { $byC[$cc] = @{}; $cPeople[$cc] = @{} }
    $cPeople[$cc][$pk] = 1
    if (-not $byC[$cc].ContainsKey($hk)) { $byC[$cc][$hk] = @{} }
    $byC[$cc][$hk][$pk] = 1
    $allSym[$hk] = 1
}
$syms = @($allSym.Keys | Sort-Object)
W ''
W '--- 1. コースごと: その記号の判定が 1 つでも付いている人の数 (DB に入っている記号) ---'
$hd = ('    {0,-10}{1,7}' -f '', '人数'); foreach ($s1 in $syms) { $hd += ('{0,7}' -f $s1) }; W $hd
foreach ($cc in $cl) {
    if (-not $byC.ContainsKey($cc)) { W ('    {0,-10}  該当なし' -f $cc); continue }
    $line = ('    {0,-10}{1,7:N0}' -f $cc, $cPeople[$cc].Count)
    foreach ($s1 in $syms) { $n = 0; if ($byC[$cc].ContainsKey($s1)) { $n = $byC[$cc][$s1].Count }; $line += ('{0,7}' -f $(if ($n -eq 0) { '.' } else { ('{0:N0}' -f $n) })) }
    W $line
}

W ''
W '--- 2. 文に「判定「○」項目」と書いてある人に、その記号の判定が実際に付いているか ---'
$ment = @{}
foreach ($r in $cr) {
    $pk = [string]$r.PK; $cc = (T0 $r.CC); $v = (T0 $r.KV)
    foreach ($m in [regex]::Matches($v, '判定「\s*([A-Za-zＡ-Ｚａ-ｚ])\s*」')) {
        $ch = $m.Groups[1].Value.Normalize([Text.NormalizationForm]::FormKC).ToUpper()
        $key = $cc + '|' + $ch
        if (-not $ment.ContainsKey($key)) { $ment[$key] = @{} }
        $ment[$key][$pk] = 1
    }
}
W '    コース      文の記号    人数   その記号あり   その記号なし   (なしの人に付いている、A・B 以外の記号)'
foreach ($key in ($ment.Keys | Sort-Object)) {
    $pp = ($key -split '\|'); $has = 0; $no = 0; $other = @{}
    foreach ($pk in $ment[$key].Keys) {
        if ($sym.ContainsKey($pk) -and $sym[$pk].ContainsKey($pp[1])) { $has++ }
        else { $no++; if ($sym.ContainsKey($pk)) { foreach ($s1 in $sym[$pk].Keys) { if ($s1 -ne 'A' -and $s1 -ne 'B') { if ($other.ContainsKey($s1)) { $other[$s1]++ } else { $other[$s1] = 1 } } } } }
    }
    $ot = @($other.Keys | Sort-Object | ForEach-Object { ('{0}:{1}' -f $_, $other[$_]) }) -join ' '
    W ('    {0,-10}  「{1}」   {2,7:N0}   {3,10:N0}   {4,10:N0}   {5}' -f $pp[0], $pp[1], $ment[$key].Count, $has, $no, $ot)
}
if ($ment.Count -eq 0) { W '    該当の文がありません' }

W ''
W '--- 3. コースの結果票の帳票の番号 (T_COURSE1。事業所ごとの登録の数) ---'
if ($tErr -ne '') { W ('    読めませんでした: ' + $tErr) }
elseif ($tdump) { foreach ($r in $tdump.Rows) { W ('    {0,-10} 帳票 {1,-8} {2,5:N0} 事業所' -f (T0 $r.CC), (T0 $r.TY), $r.N) } }

W ''
W '--- 4. 判定の記号のマスタ (T_HANTEIS) ---'
if ($hErr -ne '') { W ('    読めませんでした: ' + $hErr) }
elseif ($hdump) {
    $cols = @($hdump.Columns | ForEach-Object { $_.ColumnName })
    W ('    ' + ($cols -join ' | '))
    $hi = 0
    foreach ($r in $hdump.Rows) { if ($hi -ge 60) { W '    …'; break }; $hi++; W ('    ' + (@($cols | ForEach-Object { T0 $r[$_] }) -join ' | ')) }
}
W ''
W '  ★分かるのは DB に入っている記号までです。帳票が印刷のときに記号を読み替えているかは、結果票の現物で確かめます。'
W '  ★氏名・受付番号は出していません。このまま貼って大丈夫です。'
Save-Out
