<#
  東振協のコース (T / SHT で始まる) だけを見て、コメントの入れ方が月を追ってそろってきたかを数える (check159.ps1)
  (1) 月ごと・院内/巡回ごとの文の系統  (2) 同じ検査・同じ判定の人に付いている文を、期間の前と後で比べる
  check159.bat をダブルクリックすると実行され、結果 r_check159.txt がメモ帳で開きます。
  DBは読むだけ (SELECT のみ)。氏名・受付番号は出さない。
#>
[CmdletBinding()]
param(
    [string]$From = '2026/04/01',
    [string]$To = '',
    [string]$Split = '2026/10',
    [string]$Triggers = '600150:D:血圧,600150:F:血圧,600150:G:血圧,600150:J:血圧,600320:D:脂質,600320:F:脂質,600320:J:脂質,600340:D:糖,600340:F:糖,600340:J:糖,600331:D:肝機能,600331:F:肝機能,600020:C:身体計測,600040:C:視力,600040:F:視力,600220:D:腎|尿,600220:F:腎|尿,600310:D:血球|ヘモグロビン|白血球|血小板|貧血,600310:F:血球|ヘモグロビン|白血球|血小板|貧血,600130:D:心電図,600090:D:胸部,600200:F:便潜血,600460:D:尿酸',
    [string]$ConnFile = '\\KNSV\KenshinNavi\SQLSV\SQLServerConnect.txt',
    [string]$ConnectionString
)
$ErrorActionPreference = 'Stop'
$Here = $PSScriptRoot
if (-not $Here) { $Here = Split-Path -Parent $MyInvocation.MyCommand.Path }
$out = Join-Path $Here 'r_check159.txt'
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
function Cut([string]$s, [int]$n) { $x = ($s -replace '\s+', ' ').Trim(); if ($x.Length -gt $n) { return $x.Substring(0, $n) + '…' } else { return $x } }
function Pct($a, $b) { if ([decimal]$b -eq 0) { return '-' } else { return ('{0:N0}%' -f (100 * [decimal]$a / [decimal]$b)) } }
W ("=== 東振協のコースで、コメントの入れ方はそろってきたか  {0} 〜 {1}  ({2}) ===" -f $From, $To, (Get-Date -Format 'yyyy/MM/dd HH:mm'))
W '  ★氏名・受付番号は出していません。DBは読むだけ。'
W '  東振協 = コースの記号が T または SHT で始まるもの (SHT = 院内 / T = 巡回。記号からの推測)'
W '  系統: ア =【 】で始まる文 (健診ナビの自動の文)   イ = 東振協のコード表の文 (「○○検査 …」)   ウ = そのほか'
$trg = @()
foreach ($x in ($Triggers -split ',')) { $p = $x.Trim() -split ':'; if ($p.Count -eq 3) { $trg += New-Object PSObject -Property @{ CD = $p[0].ToUpper(); HK = $p[1].ToUpper(); RX = $p[2] } } }
$cdLit = "'" + (@($trg | ForEach-Object { $_.CD } | Select-Object -Unique) -join "','") + "'"
$conn = Open-Db
try {
    $w = "FROM T_KENSIN s JOIN T_KENSA k ON k.PK_SEQ = s.PK_SEQ WHERE s.F_TORIKESI = 0 AND s.D_KENSIN >= @f AND s.D_KENSIN <= @t AND (UPPER(LTRIM(RTRIM(s.COURSE_CD))) LIKE 'T%' OR UPPER(LTRIM(RTRIM(s.COURSE_CD))) LIKE 'SHT%') AND "
    $crows = @((Invoke-DbQuery $conn ("SELECT s.PK_SEQ AS PK, CONVERT(varchar(7), s.D_KENSIN, 111) AS YM, UPPER(LTRIM(RTRIM(s.COURSE_CD))) AS CC, LTRIM(RTRIM(k.KOMOKU_CD)) AS CD, ISNULL(k.KEKKA,'') AS KV " + $w + "LTRIM(RTRIM(k.KOMOKU_CD)) LIKE '110[0-2][0-9]' AND LTRIM(RTRIM(k.KOMOKU_CD)) <> '11000'") @{ f = $From; t = $To }).Rows)
    $jrows = @((Invoke-DbQuery $conn ("SELECT s.PK_SEQ AS PK, UPPER(LTRIM(RTRIM(k.KOMOKU_CD))) AS CD, UPPER(LTRIM(RTRIM(ISNULL(k.HANTEI_KIGO,'')))) AS HK " + $w + "UPPER(LTRIM(RTRIM(k.KOMOKU_CD))) IN ($cdLit) AND LTRIM(RTRIM(ISNULL(k.HANTEI_KIGO,''))) <> ''") @{ f = $From; t = $To }).Rows)
    $nrows = @((Invoke-DbQuery $conn ("SELECT UPPER(LTRIM(RTRIM(KOMOKU_CD))) AS CD, LTRIM(RTRIM(ISNULL(MEISYO1,''))) AS NM FROM T_KOMOKU WHERE UPPER(LTRIM(RTRIM(KOMOKU_CD))) IN ($cdLit)")).Rows)
}
finally { $conn.Close() }
$iname = @{}; foreach ($r in $nrows) { $iname[(T0 $r.CD)] = (T0 $r.NM) }
$per = @{}; $show = @{}
foreach ($r in $crows) {
    $pk = [string]$r.PK
    if (-not $per.ContainsKey($pk)) { $cc = (T0 $r.CC); $per[$pk] = @{ YM = (T0 $r.YM); G = $(if ($cc -like 'SHT*') { '院内' } else { '巡回' }); A = 0; B = 0; C = 0; T = @{} } }
    $v = (T0 $r.KV); if ($v -eq '' -or $v -eq '#') { continue }
    if ($v -match '^今回の') { continue }
    $key = Nz $v; $per[$pk].T[$key] = 1; $show[$key] = $v
    if ($v -match '^\s*【') { $per[$pk].A++ }
    elseif ($v -match '^\S{2,12}検査[\s\u3000]') { $per[$pk].B++ }
    else { $per[$pk].C++ }
}
function Kind($p) { $k = ''; if ($p.A -gt 0) { $k += 'ア' }; if ($p.B -gt 0) { $k += 'イ' }; if ($p.C -gt 0) { $k += 'ウ' }; if ($k -eq '') { $k = 'なし' }; return $k }
$kinds = @('ア', 'イ', 'ウ', 'アイ', 'アウ', 'イウ', 'アイウ', 'なし')
foreach ($grp in @('院内', '巡回')) {
    W ''; W ("--- 1. 月ごと: 東振協・{0} (1 人を 1 回ずつ) ---" -f $grp)
    $t = @{}; $tot = @{}
    foreach ($pk in $per.Keys) { $p = $per[$pk]; if ($p.G -ne $grp) { continue }; $ym = $p.YM; $k = Kind $p; if (-not $t.ContainsKey($ym)) { $t[$ym] = @{}; $tot[$ym] = 0 }; if ($t[$ym].ContainsKey($k)) { $t[$ym][$k]++ } else { $t[$ym][$k] = 1 }; $tot[$ym]++ }
    $hd = ('    {0,-10}{1,7}' -f '', '人数'); foreach ($k in $kinds) { $hd += ('{0,7}' -f $k) }; W ($hd + '   ア を含む人の割合')
    foreach ($ym in ($tot.Keys | Sort-Object)) {
        $line = ('    {0,-10}{1,7:N0}' -f $ym, $tot[$ym]); $na = 0
        foreach ($k in $kinds) { $n = 0; if ($t[$ym].ContainsKey($k)) { $n = [int]$t[$ym][$k] }; if ($k -like '*ア*') { $na += $n }; $line += ('{0,8}' -f $(if ($n -eq 0) { '.' } else { ('{0:N0}' -f $n) })) }
        W ($line + '   ' + (Pct $na $tot[$ym]))
    }
    if ($tot.Count -eq 0) { W '    該当なし' }
}
# 人ごとの判定
$jd = @{}
foreach ($r in $jrows) { $pk = [string]$r.PK; if (-not $jd.ContainsKey($pk)) { $jd[$pk] = @{} }; $jd[$pk][(T0 $r.CD)] = (T0 $r.HK) }
W ''
W ("--- 2. 同じ検査・同じ判定の人に付いている文 (東振協・院内だけ)。前 = {0} より前 / 後 = {0} から ---" -f $Split)
W '    その検査の名前を含む文だけを見ています。'
foreach ($x in $trg) {
    $cnt = @{ '前' = @{}; '後' = @{} }; $num = @{ '前' = 0; '後' = 0 }
    foreach ($pk in $jd.Keys) {
        if (-not $jd[$pk].ContainsKey($x.CD) -or $jd[$pk][$x.CD] -ne $x.HK) { continue }
        if (-not $per.ContainsKey($pk)) { continue }
        $p = $per[$pk]; if ($p.G -ne '院内') { continue }
        $ph = $(if ($p.YM -lt $Split) { '前' } else { '後' })
        $got = @(); foreach ($key in $p.T.Keys) { if ($show[$key] -match $x.RX) { $got += $key } }
        $ck = (@($got | Sort-Object) -join "`t")
        if ($cnt[$ph].ContainsKey($ck)) { $cnt[$ph][$ck]++ } else { $cnt[$ph][$ck] = 1 }
        $num[$ph]++
    }
    if (($num['前'] + $num['後']) -lt 10) { continue }
    W ''
    W ("  ■ {0} {1} が {2}" -f $x.CD, $iname[$x.CD], $x.HK)
    foreach ($ph in @('前', '後')) {
        $mx = 0; foreach ($ck in $cnt[$ph].Keys) { if ([int]$cnt[$ph][$ck] -gt $mx) { $mx = [int]$cnt[$ph][$ck] } }
        W ("    [{0}] {1:N0} 人  形の種類 {2}  いちばん多い形 {3:N0} 人 ({4})" -f $ph, $num[$ph], $cnt[$ph].Count, $mx, (Pct $mx $num[$ph]))
        $ci = 0; $restN = 0; $restK = 0
        foreach ($ck in ($cnt[$ph].Keys | Sort-Object -Property @{ Expression = { [int]$cnt[$ph][$_] }; Descending = $true }, @{ Expression = { $_ } })) {
            $n = [int]$cnt[$ph][$ck]
            if ($ci -ge 5 -or $n -lt 3) { $restN += $n; $restK++; continue }; $ci++
            if ($ck -eq '') { W ("        {0,5:N0} 人  (文なし)" -f $n); continue }
            $first = $true
            foreach ($q in @($ck -split "`t")) { if ($first) { W ("        {0,5:N0} 人  {1}" -f $n, (Cut $show[$q] 60)); $first = $false } else { W ("                ＋ {0}" -f (Cut $show[$q] 60)) } }
        }
        if ($restK -gt 0) { W ("        {0,5:N0} 人  ほかの形 {1} 種類" -f $restN, $restK) }
    }
}
W ''
W '  ★氏名・受付番号は出していません。このまま貼って大丈夫です。'
Save-Out
