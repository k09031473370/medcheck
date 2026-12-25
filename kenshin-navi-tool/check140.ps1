<#
  肺機能の判定基準が、健診ナビにどう設定されているかを調べる (check140.ps1)
  check140.bat をダブルクリックすると実行され、結果 r_check140.txt がメモ帳で開きます。
  DBは読むだけ (SELECT のみ)。マスタにも書かない。氏名は出さない。人ごとの値も出さない (人数と、値の幅だけ)。

  見るもの:
    0. 肺機能の項目 (項目マスタ。記号 067149〜067156 と、名前に 肺機能・肺活量・1秒・努力・呼吸機能 を含むもの)
    1. 数値の判定基準 (T_KIJUN1): 基準セット・性別・年齢・範囲・判定・HL・表示
    2. 文字の判定基準 (T_KIJUN2)
    3. 基準セットを使っているコースの数
    4. 実際に付いている判定 (-From からの受診分): 項目ごとの 判定 × 人数 と、その判定が付いた値のいちばん小さい値〜大きい値
       くくり判定 (名前に 肺機能・呼吸機能 を含む 600… の項目) も、同じ表に並ぶ
  ★これは下調べ。何も書き換えない。
#>
[CmdletBinding()]
param(
    [string]$From = '2026/04/01',
    [string]$To = '',
    [string]$Codes = '067149,067150,067151,067152,067153,067154,067155,067156',
    [string]$Words = '肺機能,肺活量,1秒,１秒,一秒,努力,呼吸機能',
    [string]$ConnFile = '\\KNSV\KenshinNavi\SQLSV\SQLServerConnect.txt',
    [string]$ConnectionString
)
$ErrorActionPreference = 'Stop'
$Here = $PSScriptRoot
if (-not $Here) { $Here = Split-Path -Parent $MyInvocation.MyCommand.Path }
$out = Join-Path $Here 'r_check140.txt'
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
foreach ($d in @($From, $To)) { if ($d -notmatch '^\d{4}/\d{2}/\d{2}$') { throw "日付は 2026/04/01 の形 (月日は 2 けた) で: $d" } }
$codeList = @($Codes -split ',' | ForEach-Object { $_.Trim().ToUpper() } | Where-Object { $_ -match '^[A-Z0-9_\-]+$' })
$wordList = @($Words -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' })
function Col($r, [string]$name) { if ($r.Table.Columns.Contains($name)) { return (T0 $r[$name]) } else { return '' } }
function SexOf([string]$v) { switch ($v) { '' { return '共通' } '0' { return '共通' } '1' { return '男' } '2' { return '女' } default { return $v } } }
function NumOf([string]$v) { $x = [double]0; if ([double]::TryParse($v, [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$x)) { return $x } else { return $null } }

W ("=== 肺機能の判定基準 (健診ナビの設定) の調べ  {0} ===" -f (Get-Date -Format 'yyyy/MM/dd HH:mm'))
W '  ★氏名も、人ごとの値も出していません。DBは読むだけ (マスタにも書きません)。'

$conn = Open-Db
try {
    $prm = @{}; $cond = @()
    for ($i = 0; $i -lt $wordList.Count; $i++) { $prm[('w' + $i)] = ('%' + $wordList[$i] + '%'); $cond += ('MEISYO1 LIKE @w' + $i) }
    $inCodes = "'" + ($codeList -join "','") + "'"
    $itemRows = @((Invoke-DbQuery $conn ("SELECT * FROM T_KOMOKU WHERE UPPER(LTRIM(RTRIM(KOMOKU_CD))) IN ($inCodes) OR " + ($cond -join ' OR ') + " ORDER BY KOMOKU_CD") $prm).Rows)
    $ITEM = [ordered]@{}; $UNIT = @{}
    foreach ($r in $itemRows) { $kc = (Col $r 'KOMOKU_CD').ToUpper(); if ($kc -match '^[A-Z0-9_\-]+$' -and -not $ITEM.Contains($kc)) { $ITEM[$kc] = (Col $r 'MEISYO1'); $UNIT[$kc] = (Col $r 'TANI') } }
    if ($ITEM.Count -eq 0) { W ''; W '  ★肺機能らしい項目が項目マスタに見つかりませんでした。'; Save-Out; return }
    $lit = "'" + (@($ITEM.Keys) -join "','") + "'"
    $k1 = @((Invoke-DbQuery $conn "SELECT * FROM T_KIJUN1 WHERE UPPER(LTRIM(RTRIM(KOMOKU_CD))) IN ($lit)").Rows)
    $k2 = @((Invoke-DbQuery $conn "SELECT * FROM T_KIJUN2 WHERE UPPER(LTRIM(RTRIM(KOMOKU_CD))) IN ($lit)").Rows)
    $sets = @((Invoke-DbQuery $conn "SELECT LTRIM(RTRIM(CONVERT(varchar(20), KIJUN_CD))) AS K, COUNT(*) AS N FROM T_COURSE1 GROUP BY LTRIM(RTRIM(CONVERT(varchar(20), KIJUN_CD))) ORDER BY 2 DESC").Rows)
    $vals = @((Invoke-DbQuery $conn "SELECT UPPER(LTRIM(RTRIM(k.KOMOKU_CD))) AS KC, LTRIM(RTRIM(ISNULL(k.KEKKA,''))) AS KV, LTRIM(RTRIM(ISNULL(k.HANTEI_KIGO,''))) AS HK, COUNT(*) AS N FROM T_KENSIN s JOIN T_KENSA k ON k.PK_SEQ = s.PK_SEQ WHERE s.F_TORIKESI = 0 AND s.D_KENSIN BETWEEN @f AND @t AND UPPER(LTRIM(RTRIM(k.KOMOKU_CD))) IN ($lit) GROUP BY UPPER(LTRIM(RTRIM(k.KOMOKU_CD))), LTRIM(RTRIM(ISNULL(k.KEKKA,''))), LTRIM(RTRIM(ISNULL(k.HANTEI_KIGO,'')))" @{ f = $From; t = $To }).Rows)
}
finally { $conn.Close() }

W ''
W ("--- 0. 肺機能の項目 ({0} 個) ---" -f $ITEM.Count)
W '    記号        単位     数値の基準の行  文字の基準の行   名前'
foreach ($kc in $ITEM.Keys) {
    W ("    {0,-10} {1,-8} {2,6} 行       {3,6} 行       {4}" -f $kc, $UNIT[$kc], @($k1 | Where-Object { (Col $_ 'KOMOKU_CD').ToUpper() -eq $kc }).Count, @($k2 | Where-Object { (Col $_ 'KOMOKU_CD').ToUpper() -eq $kc }).Count, $ITEM[$kc])
}

W ''
W ("--- 1. 数値の判定基準 (T_KIJUN1) {0} 行 ---" -f $k1.Count)
if ($k1.Count -eq 0) { W '  ★肺機能の項目には、数値の判定基準が 1 行も登録されていません (自動判定では判定が付かない)。' }
else {
    $known1 = @('KIJUN_CD', 'KOMOKU_CD', 'SEIBETU', 'NENREI_F', 'NENREI_T', 'SAISYO', 'SAIDAI', 'HANTEI_KIGO', 'HL', 'HYOJI_YO', 'RENBAN')
    $other1 = @($k1[0].Table.Columns | ForEach-Object { $_.ColumnName } | Where-Object { $known1 -notcontains $_ })
    W '    セット 記号        性別  年齢          範囲 (以上 〜 以下)      判定   HL   表示            連番   名前'
    foreach ($r in ($k1 | Sort-Object { Col $_ 'KIJUN_CD' }, { Col $_ 'KOMOKU_CD' }, { Col $_ 'SEIBETU' }, { [int]('0' + ((Col $_ 'RENBAN') -replace '\D', '')) })) {
        $kc = (Col $r 'KOMOKU_CD').ToUpper()
        W ("    {0,-6} {1,-10} {2,-4} {3,3}〜{4,-3}  {5,10} 〜 {6,-10}  {7,-5} {8,-4} {9,-14} {10,4}   {11}" -f (Col $r 'KIJUN_CD'), $kc, (SexOf (Col $r 'SEIBETU')), (Col $r 'NENREI_F'), (Col $r 'NENREI_T'), (Col $r 'SAISYO'), (Col $r 'SAIDAI'), (Col $r 'HANTEI_KIGO'), (Col $r 'HL'), (Col $r 'HYOJI_YO'), (Col $r 'RENBAN'), $ITEM[$kc])
    }
    if ($other1.Count -gt 0) {
        W ("  この表のほかの欄: {0}" -f ($other1 -join ', '))
        foreach ($c in $other1) { $dv = @($k1 | ForEach-Object { Col $_ $c } | Where-Object { $_ -ne '' } | Sort-Object -Unique | Select-Object -First 8); if ($dv.Count -gt 0) { W ("      {0}: {1}" -f $c, ($dv -join ' / ')) } }
    }
}

W ''
W ("--- 2. 文字の判定基準 (T_KIJUN2) {0} 行 ---" -f $k2.Count)
foreach ($r in ($k2 | Sort-Object { Col $_ 'KIJUN_CD' }, { Col $_ 'KOMOKU_CD' }, { [int]('0' + ((Col $_ 'RENBAN') -replace '\D', '')) })) {
    $kc = (Col $r 'KOMOKU_CD').ToUpper()
    W ("    セット {0,-4} {1,-10} 文字「{2}」 → 判定 {3,-4}  連番 {4}   {5}" -f (Col $r 'KIJUN_CD'), $kc, (Col $r 'TEISEI'), (Col $r 'HANTEI_KIGO'), (Col $r 'RENBAN'), $ITEM[$kc])
}
if ($k2.Count -eq 0) { W '  なし' }

W ''
W '--- 3. 基準セットを使っているコースの数 (T_COURSE1 の KIJUN_CD) ---'
foreach ($r in $sets) { W ("      セット {0,-4} {1,5} コース" -f (T0 $r.K), [int](N0 $r.N)) }

W ''
W ("--- 4. 実際に付いている判定 ({0}〜{1} の受診分) ---" -f $From, $To)
W '  判定ごとの人数と、その判定が付いた値のいちばん小さい値〜大きい値。設定どおりに判定が付いているかの手がかりです。'
foreach ($kc in $ITEM.Keys) {
    $mine = @($vals | Where-Object { (T0 $_.KC) -eq $kc })
    $frame = 0; $filled = 0; foreach ($v in $mine) { $frame += [int](N0 $v.N); if ((T0 $v.KV) -ne '') { $filled += [int](N0 $v.N) } }
    W ("  {0} {1}: 枠 {2} 人 / 値あり {3} 人" -f $kc, $ITEM[$kc], $frame, $filled)
    if ($filled -eq 0) { continue }
    foreach ($g in ($mine | Where-Object { (T0 $_.KV) -ne '' } | Group-Object { T0 $_.HK } | Sort-Object Name)) {
        $n = 0; $lo = $null; $hi = $null; $txt = @{}
        foreach ($v in $g.Group) {
            $n += [int](N0 $v.N); $x = NumOf (T0 $v.KV)
            if ($null -eq $x) { $txt[(T0 $v.KV)] = 1 } else { if ($null -eq $lo -or $x -lt $lo) { $lo = $x }; if ($null -eq $hi -or $x -gt $hi) { $hi = $x } }
        }
        $rng = $(if ($null -ne $lo) { ('値 {0} 〜 {1}' -f $lo, $hi) } else { '' })
        $tx = $(if ($txt.Count -gt 0) { ('文字 ' + ((@($txt.Keys | Sort-Object | Select-Object -First 6)) -join ' / ')) } else { '' })
        W ("      判定 {0,-6} {1,5} 人   {2}  {3}" -f $(if ($g.Name -eq '') { '(なし)' } else { $g.Name }), $n, $rng, $tx)
    }
}

W ''
W '=== 読み方 ==='
W '  1 が健診ナビに登録されている判定基準です。範囲に入った値に、その行の判定が付きます。'
W '  1 が 0 行の項目は、自動判定では判定が付きません (4 で「判定 (なし)」になる)。'
W '  4 の値の幅が 1 の範囲と合っていれば、設定どおりに動いています。'
W '  ★氏名も、人ごとの値も出していません。このまま貼って大丈夫です。'
Save-Out
