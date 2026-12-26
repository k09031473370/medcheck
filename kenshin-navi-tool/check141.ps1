<#
  尿比重の判定基準と、腎機能のくくり判定との関係を調べる (check141.ps1)
  check141.bat をダブルクリックすると実行され、結果 r_check141.txt がメモ帳で開きます。
  DBは読むだけ (SELECT のみ)。マスタにも書かない。氏名は出さない。人ごとの値も出さない。

  見るもの:
    0. 尿比重と腎機能の項目 (項目マスタ)
    1. 数値の判定基準 (T_KIJUN1)。HANTEI_CD (どのくくりに効くか) も出す
    2. 文字の判定基準 (T_KIJUN2)
    4. 実際に付いている判定・HL (-From からの受診分)
    5. 腎機能のくくり (-Kukuri) に効く項目の一覧 (基準の HANTEI_CD が くくり記号で始まる項目)
    6. 尿比重の HL・判定 × 腎機能のくくり判定 の人数
#>
[CmdletBinding()]
param(
    [string]$From = '2026/04/01',
    [string]$To = '',
    [string]$Codes = '600220',
    [string]$Words = '比重,腎機能',
    [string]$Kukuri = '600220',
    [string]$MainWord = '比重',
    [string]$ConnFile = '\\KNSV\KenshinNavi\SQLSV\SQLServerConnect.txt',
    [string]$ConnectionString
)
$ErrorActionPreference = 'Stop'
$Here = $PSScriptRoot
if (-not $Here) { $Here = Split-Path -Parent $MyInvocation.MyCommand.Path }
$out = Join-Path $Here 'r_check141.txt'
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

W ("=== 尿比重の判定基準と腎機能のくくり (健診ナビの設定) の調べ  {0} ===" -f (Get-Date -Format 'yyyy/MM/dd HH:mm'))
W '  ★氏名も、人ごとの値も出していません。DBは読むだけ (マスタにも書きません)。'

$conn = Open-Db
try {
    $prm = @{}; $cond = @()
    for ($i = 0; $i -lt $wordList.Count; $i++) { $prm[('w' + $i)] = ('%' + $wordList[$i] + '%'); $cond += ('MEISYO1 LIKE @w' + $i) }
    $inCodes = "'" + ($codeList -join "','") + "'"
    $itemRows = @((Invoke-DbQuery $conn ("SELECT * FROM T_KOMOKU WHERE UPPER(LTRIM(RTRIM(KOMOKU_CD))) IN ($inCodes) OR " + ($cond -join ' OR ') + " ORDER BY KOMOKU_CD") $prm).Rows)
    $ITEM = [ordered]@{}; $UNIT = @{}
    foreach ($r in $itemRows) { $kc = (Col $r 'KOMOKU_CD').ToUpper(); if ($kc -match '^[A-Z0-9_\-]+$' -and -not $ITEM.Contains($kc)) { $ITEM[$kc] = (Col $r 'MEISYO1'); $UNIT[$kc] = (Col $r 'TANI') } }
    if ($ITEM.Count -eq 0) { W ''; W '  ★尿比重・腎機能らしい項目が項目マスタに見つかりませんでした。'; Save-Out; return }
    $lit = "'" + (@($ITEM.Keys) -join "','") + "'"
    $k1 = @((Invoke-DbQuery $conn "SELECT * FROM T_KIJUN1 WHERE UPPER(LTRIM(RTRIM(KOMOKU_CD))) IN ($lit)").Rows)
    $k2 = @((Invoke-DbQuery $conn "SELECT * FROM T_KIJUN2 WHERE UPPER(LTRIM(RTRIM(KOMOKU_CD))) IN ($lit)").Rows)
    $sets = @((Invoke-DbQuery $conn "SELECT LTRIM(RTRIM(CONVERT(varchar(20), KIJUN_CD))) AS K, COUNT(*) AS N FROM T_COURSE1 GROUP BY LTRIM(RTRIM(CONVERT(varchar(20), KIJUN_CD))) ORDER BY 2 DESC").Rows)
    $vals = @((Invoke-DbQuery $conn "SELECT UPPER(LTRIM(RTRIM(k.KOMOKU_CD))) AS KC, LTRIM(RTRIM(ISNULL(k.KEKKA,''))) AS KV, LTRIM(RTRIM(ISNULL(k.HANTEI_KIGO,''))) AS HK, COUNT(*) AS N FROM T_KENSIN s JOIN T_KENSA k ON k.PK_SEQ = s.PK_SEQ WHERE s.F_TORIKESI = 0 AND s.D_KENSIN BETWEEN @f AND @t AND UPPER(LTRIM(RTRIM(k.KOMOKU_CD))) IN ($lit) GROUP BY UPPER(LTRIM(RTRIM(k.KOMOKU_CD))), LTRIM(RTRIM(ISNULL(k.KEKKA,''))), LTRIM(RTRIM(ISNULL(k.HANTEI_KIGO,'')))" @{ f = $From; t = $To }).Rows)
    $kk = ($Kukuri.Trim().ToUpper() -replace '[^A-Z0-9]', '')
    $feed = @((Invoke-DbQuery $conn "SELECT UPPER(LTRIM(RTRIM(j.KOMOKU_CD))) AS KC, MAX(LTRIM(RTRIM(ISNULL(m.MEISYO1,'')))) AS NM, COUNT(*) AS N, MIN(LTRIM(RTRIM(ISNULL(j.HANTEI_CD,'')))) AS H1, MAX(LTRIM(RTRIM(ISNULL(j.HANTEI_CD,'')))) AS H2 FROM T_KIJUN1 j LEFT JOIN T_KOMOKU m ON LTRIM(RTRIM(m.KOMOKU_CD)) = LTRIM(RTRIM(j.KOMOKU_CD)) WHERE LTRIM(RTRIM(CONVERT(varchar(20), j.KIJUN_CD))) = '1' AND LTRIM(RTRIM(ISNULL(j.HANTEI_CD,''))) LIKE @p GROUP BY UPPER(LTRIM(RTRIM(j.KOMOKU_CD))) ORDER BY 1" @{ p = ($kk + '%') }).Rows)
    $feed2 = @()
    try { $feed2 = @((Invoke-DbQuery $conn "SELECT UPPER(LTRIM(RTRIM(j.KOMOKU_CD))) AS KC, MAX(LTRIM(RTRIM(ISNULL(m.MEISYO1,'')))) AS NM, COUNT(*) AS N FROM T_KIJUN2 j LEFT JOIN T_KOMOKU m ON LTRIM(RTRIM(m.KOMOKU_CD)) = LTRIM(RTRIM(j.KOMOKU_CD)) WHERE LTRIM(RTRIM(CONVERT(varchar(20), j.KIJUN_CD))) = '1' AND LTRIM(RTRIM(ISNULL(j.HANTEI_CD,''))) LIKE @p GROUP BY UPPER(LTRIM(RTRIM(j.KOMOKU_CD))) ORDER BY 1" @{ p = ($kk + '%') }).Rows) } catch { $feed2 = @() }
    $mainCodes = @($ITEM.Keys | Where-Object { $ITEM[$_] -like ('*' + $MainWord + '*') })
    $cross = @()
    if ($mainCodes.Count -gt 0) {
        $ml = "'" + ($mainCodes -join "','") + "'"
        $cross = @((Invoke-DbQuery $conn "SELECT UPPER(LTRIM(RTRIM(k.KOMOKU_CD))) AS KC, LTRIM(RTRIM(ISNULL(k.HL,''))) AS HL, LTRIM(RTRIM(ISNULL(k.HANTEI_KIGO,''))) AS HK, ISNULL((SELECT MAX(LTRIM(RTRIM(ISNULL(q.HANTEI_KIGO,'')))) FROM T_KENSA q WHERE q.PK_SEQ = s.PK_SEQ AND UPPER(LTRIM(RTRIM(q.KOMOKU_CD))) = @kk), N'(枠なし)') AS KH, COUNT(*) AS N, MIN(LTRIM(RTRIM(ISNULL(k.KEKKA,'')))) AS V1, MAX(LTRIM(RTRIM(ISNULL(k.KEKKA,'')))) AS V2 FROM T_KENSIN s JOIN T_KENSA k ON k.PK_SEQ = s.PK_SEQ WHERE s.F_TORIKESI = 0 AND s.D_KENSIN BETWEEN @f AND @t AND UPPER(LTRIM(RTRIM(k.KOMOKU_CD))) IN ($ml) AND LTRIM(RTRIM(ISNULL(k.KEKKA,''))) <> '' GROUP BY UPPER(LTRIM(RTRIM(k.KOMOKU_CD))), LTRIM(RTRIM(ISNULL(k.HL,''))), LTRIM(RTRIM(ISNULL(k.HANTEI_KIGO,''))), ISNULL((SELECT MAX(LTRIM(RTRIM(ISNULL(q.HANTEI_KIGO,'')))) FROM T_KENSA q WHERE q.PK_SEQ = s.PK_SEQ AND UPPER(LTRIM(RTRIM(q.KOMOKU_CD))) = @kk), N'(枠なし)') ORDER BY 1, 2, 3, 4" @{ f = $From; t = $To; kk = $kk }).Rows)
    }
}
finally { $conn.Close() }

W ''
W ("--- 0. 尿比重・腎機能の項目 ({0} 個) ---" -f $ITEM.Count)
W '    記号        単位     数値の基準の行  文字の基準の行   名前'
foreach ($kc in $ITEM.Keys) {
    W ("    {0,-10} {1,-8} {2,6} 行       {3,6} 行       {4}" -f $kc, $UNIT[$kc], @($k1 | Where-Object { (Col $_ 'KOMOKU_CD').ToUpper() -eq $kc }).Count, @($k2 | Where-Object { (Col $_ 'KOMOKU_CD').ToUpper() -eq $kc }).Count, $ITEM[$kc])
}

W ''
W ("--- 1. 数値の判定基準 (T_KIJUN1) {0} 行 ---" -f $k1.Count)
if ($k1.Count -eq 0) { W '  ★これらの項目には、数値の判定基準が 1 行も登録されていません (自動判定では判定が付かない)。' }
else {
    $known1 = @('KIJUN_CD', 'KOMOKU_CD', 'SEIBETU', 'NENREI_F', 'NENREI_T', 'SAISYO', 'SAIDAI', 'HANTEI_KIGO', 'HL', 'HYOJI_YO', 'RENBAN')
    $other1 = @($k1[0].Table.Columns | ForEach-Object { $_.ColumnName } | Where-Object { $known1 -notcontains $_ })
    W '    セット 記号        性別  年齢          範囲 (以上 〜 以下)      判定   HL   表示            連番   くくり先       名前'
    foreach ($r in ($k1 | Sort-Object { Col $_ 'KIJUN_CD' }, { Col $_ 'KOMOKU_CD' }, { Col $_ 'SEIBETU' }, { [int]('0' + ((Col $_ 'RENBAN') -replace '\D', '')) })) {
        $kc = (Col $r 'KOMOKU_CD').ToUpper()
        W ("    {0,-6} {1,-10} {2,-4} {3,3}〜{4,-3}  {5,10} 〜 {6,-10}  {7,-5} {8,-4} {9,-14} {10,4}   {11,-12}   {12}" -f (Col $r 'KIJUN_CD'), $kc, (SexOf (Col $r 'SEIBETU')), (Col $r 'NENREI_F'), (Col $r 'NENREI_T'), (Col $r 'SAISYO'), (Col $r 'SAIDAI'), (Col $r 'HANTEI_KIGO'), (Col $r 'HL'), (Col $r 'HYOJI_YO'), (Col $r 'RENBAN'), (Col $r 'HANTEI_CD'), $ITEM[$kc])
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
W ("--- 5. くくり {0} に効く項目 (基準セット 1 で、基準の くくり先 が {0} で始まる項目) ---" -f $kk)
foreach ($r in $feed) { W ("      数値 {0,-10} {1,3} 行  くくり先 {2} 〜 {3}   {4}" -f (T0 $r.KC), [int](N0 $r.N), (T0 $r.H1), (T0 $r.H2), (T0 $r.NM)) }
foreach ($r in $feed2) { W ("      文字 {0,-10} {1,3} 行   {2}" -f (T0 $r.KC), [int](N0 $r.N), (T0 $r.NM)) }
if ($feed.Count + $feed2.Count -eq 0) { W '  ★見つかりません (くくり先の持ち方が違うのかもしれません)。' }
elseif (@($feed | Where-Object { $mainCodes -contains (T0 $_.KC) }).Count -eq 0) { W ("  ★「{0}」の項目は、この くくり に効く項目の中にありません。" -f $MainWord) }

W ''
W ("--- 6. 「{0}」の HL・判定 × くくり {1} の判定 ({2}〜{3}。値のある人) ---" -f $MainWord, $kk, $From, $To)
W '    記号        HL    項目の判定   くくりの判定    人数    値の幅 (文字として小さい〜大きい)'
foreach ($r in $cross) {
    W ("    {0,-10} {1,-5} {2,-10}  {3,-12} {4,6}    {5} 〜 {6}" -f (T0 $r.KC), $(if ((T0 $r.HL) -eq '') { '-' } else { T0 $r.HL }), $(if ((T0 $r.HK) -eq '') { '(なし)' } else { T0 $r.HK }), $(if ((T0 $r.KH) -eq '') { '(空)' } else { T0 $r.KH }), [int](N0 $r.N), (T0 $r.V1), (T0 $r.V2))
}
if ($cross.Count -eq 0) { W '  該当なし' }

W ''
W '=== 読み方 ==='
W '  1 が健診ナビに登録されている判定基準です。範囲に入った値に、その行の判定が付きます。'
W '  1 が 0 行の項目は、自動判定では判定が付きません (4 で「判定 (なし)」になる)。'
W '  4 の値の幅が 1 の範囲と合っていれば、設定どおりに動いています。'
W '  ★氏名も、人ごとの値も出していません。このまま貼って大丈夫です。'
Save-Out
