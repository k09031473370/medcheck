<#
  新島健診で、同じコース記号なのに名前が 2 種類あるコース (A・C・D など) の、料金と検査項目が同じかを比べる (check125.ps1)
  check125.bat をダブルクリックすると実行され、結果 r_check125.txt がメモ帳で開きます。
  DBは読むだけ (SELECT のみ)。氏名は出さない (コース名・事業所名・金額・件数だけ)。

  受診者 = 期間 (既定 2026/11/22〜24) の予約のうち、取消でなく、受付番号が 1〜999 の人 (check124 と同じ)。
  比べるもの:
    1. コース記号 × コース名ごとの人数と、事業所
    2. 一人ひとりの料金 (T_RYOUKIN)。金額の欄の名前が分からないので、数字の欄を全部見て、コース名ごとに金額の種類を出す
       REN = 99 は合計の行 (オプションを足した人は高くなる)。REN = 1 はコースそのものの行のはず
    3. 事業所ごとのコースの設定 (T_COURSE1) の数字の欄
    4. 予約に付いている検査項目 (T_KENSA の枠) のうち、同じコース記号の中で、名前によって付き方が違うもの
#>
[CmdletBinding()]
param(
    [string]$From = '2026/11/22',
    [string]$To = '2026/11/24',
    [int]$MaxUke = 999,
    [string]$ConnFile = '\\KNSV\KenshinNavi\SQLSV\SQLServerConnect.txt',
    [string]$ConnectionString
)
$ErrorActionPreference = 'Stop'
$out = Join-Path $PSScriptRoot 'r_check125.txt'
$lines = New-Object System.Collections.Generic.List[string]
function W([string]$s) { $lines.Add($s) }
function Save-Out { [System.IO.File]::WriteAllLines($out, $lines, (New-Object System.Text.UTF8Encoding($true))); Start-Process notepad.exe $out }
trap {
    W ''; W (" エラー: {0}`n   {1} 行目: {2}" -f $_.Exception.Message, $_.InvocationInfo.ScriptLineNumber, ([string]$_.InvocationInfo.Line).Trim())
    Save-Out; break
}
$Core = Join-Path $PSScriptRoot 'form_import.ps1'
if (-not (Test-Path $Core)) { throw "form_import.ps1 が同じフォルダにありません: $PSScriptRoot" }
$src = Get-Content $Core -Raw
function Get-Part([string]$a, [string]$b) { $i = $src.IndexOf($a); $j = $src.IndexOf($b, $i); if ($i -lt 0 -or $j -lt 0) { throw "form_import.ps1 の構成が変わっています ($a)" }; return $src.Substring($i, $j - $i) }
Invoke-Expression (Get-Part 'function Normalize-Text' 'function Read-TextShared')
Invoke-Expression (Get-Part 'function Get-LocalConnFile' 'function Resolve-PkSeq')
foreach ($d in @($From, $To)) { if ($d -notmatch '^\d{4}/\d{2}/\d{2}$') { throw "日付は 2026/11/22 の形 (月日は 2 けた) で: $d" } }

function V([string]$expr) { return "LTRIM(RTRIM(ISNULL(CONVERT(varchar(60), $expr), '')))" }
function Num($v) { if ($null -eq $v -or $v -is [DBNull]) { return '(空)' }; $x = [decimal]$v; if ($x -eq [math]::Floor($x)) { return ('{0:N0}' -f $x) } else { return [string]$x } }
$WHO = "s.F_TORIKESI = 0 AND s.D_KENSIN BETWEEN @f AND @t AND ISNULL(s.UKE_NO_KENSA, 0) BETWEEN 1 AND $MaxUke"
$P = @{ f = $From; t = $To }
$FROMC = "FROM T_KENSIN s LEFT JOIN T_COURSE1 c ON c.COURSE_CD = s.COURSE_CD AND c.DANTAI_CD1 = s.DANTAI_CD1 LEFT JOIN M_DANTAI d ON d.DANTAI_CD1 = s.DANTAI_CD1"
$GK = "{0} + N' | ' + {1}" -f (V 's.COURSE_CD'), (V 'c.MEISYO')   # コース記号 | コース名

W ("=== 同じコース記号で名前が違うコースの、料金と検査項目の比べ ({0}〜{1})  {2} ===" -f $From, $To, (Get-Date -Format 'yyyy/MM/dd HH:mm'))
W '  ★氏名は出していません。DBは読むだけ。'

$conn = Open-Db
try {
    # ---- 1. コース記号 × コース名 ----
    W ''
    W '--- 1. コース記号 × コース名ごとの人数と事業所 ---'
    $groups = @((Invoke-DbQuery $conn "SELECT $GK AS G, $(V 's.COURSE_CD') AS CCD, COUNT(*) AS N, COUNT(DISTINCT s.DANTAI_CD1) AS ND $FROMC WHERE $WHO GROUP BY $(V 's.COURSE_CD'), $(V 'c.MEISYO') ORDER BY 2, 1" $P).Rows)
    $multi = @($groups | Group-Object CCD | Where-Object { $_.Count -gt 1 } | ForEach-Object { $_.Name })
    foreach ($g in $groups) {
        $mark = $(if ($multi -contains [string]$g.CCD) { '★' } else { '  ' })
        W ("  {0}{1,-46} {2,4} 人  事業所 {3} か所" -f $mark, [string]$g.G, [int]$g.N, [int]$g.ND)
        if ($multi -contains [string]$g.CCD) {
            foreach ($r in (Invoke-DbQuery $conn "SELECT $(V 'd.MEISYO1') AS DN, COUNT(*) AS N $FROMC WHERE $WHO AND $GK = @g GROUP BY $(V 'd.MEISYO1') ORDER BY 2 DESC, 1" (@{ f = $From; t = $To; g = [string]$g.G })).Rows) {
                W ("        {0,4} 人  {1}" -f [int]$r.N, [string]$r.DN)
            }
        }
    }
    W '  ★ = 同じコース記号で名前が 2 種類以上あるもの。2〜4 はこの ★ のコースだけを比べます。'
    if ($multi.Count -eq 0) { W '  名前が 2 種類あるコースはありません。'; Save-Out; return }
    $ccdLit = "'" + (($multi | ForEach-Object { $_ -replace "'", "''" }) -join "','") + "'"
    $WHOM = "$WHO AND $(V 's.COURSE_CD') IN ($ccdLit)"

    # ---- 2. 一人ひとりの料金 (T_RYOUKIN) ----
    W ''
    W '--- 2. ★一人ひとりの料金 (T_RYOUKIN)。コース名ごとに、金額の種類と人数 ---'
    $rcols = @((Invoke-DbQuery $conn "SELECT COLUMN_NAME AS C, DATA_TYPE AS D FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'T_RYOUKIN' ORDER BY ORDINAL_POSITION").Rows)
    W ('  T_RYOUKIN の欄: ' + (($rcols | ForEach-Object { '{0}({1})' -f $_.C, $_.D }) -join ', '))
    $numCols = @($rcols | Where-Object { [string]$_.D -match 'numeric|decimal|int|money|float|real' -and [string]$_.C -notin @('PK_SEQ', 'REN') } | ForEach-Object { [string]$_.C })
    foreach ($ren in @(1, 99)) {
        W ''
        W ("  [REN = {0}{1}]" -f $ren, $(if ($ren -eq 99) { ' 合計の行' } else { ' コースの行のはず' }))
        foreach ($col in $numCols) {
            $rows = @((Invoke-DbQuery $conn ("SELECT $GK AS G, r.[{0}] AS VAL, COUNT(*) AS N $FROMC JOIN T_RYOUKIN r ON r.PK_SEQ = s.PK_SEQ AND r.REN = {1} WHERE $WHOM GROUP BY $GK, r.[{0}] ORDER BY 1, 2" -f $col, $ren) $P).Rows)
            # 全員 0 か空の欄は出さない
            if (@($rows | Where-Object { -not ($_.VAL -is [DBNull]) -and [decimal]$_.VAL -ne 0 }).Count -eq 0) { continue }
            W ("    {0}:" -f $col)
            foreach ($gg in ($rows | Group-Object G)) {
                W ("      {0,-46} {1}" -f $gg.Name, (($gg.Group | ForEach-Object { '{0} 円 × {1} 人' -f (Num $_.VAL), [int]$_.N }) -join ' / '))
            }
        }
    }

    # ---- 3. 事業所ごとのコースの設定 (T_COURSE1) ----
    W ''
    W '--- 3. 事業所ごとのコースの設定 (T_COURSE1) の数字の欄。コース名ごとに、値の種類 ---'
    $ccols = @((Invoke-DbQuery $conn "SELECT COLUMN_NAME AS C, DATA_TYPE AS D FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'T_COURSE1' ORDER BY ORDINAL_POSITION").Rows)
    $cnum = @($ccols | Where-Object { [string]$_.D -match 'numeric|decimal|int|money|float|real' } | ForEach-Object { [string]$_.C })
    $anyDiff = $false
    foreach ($col in $cnum) {
        $rows = @((Invoke-DbQuery $conn ("SELECT $GK AS G, $(V 's.COURSE_CD') AS CCD, c.[{0}] AS VAL, COUNT(DISTINCT s.DANTAI_CD1) AS ND $FROMC WHERE $WHOM GROUP BY $GK, $(V 's.COURSE_CD'), c.[{0}] ORDER BY 1, 3" -f $col) $P).Rows)
        if (@($rows | Where-Object { -not ($_.VAL -is [DBNull]) -and [decimal]$_.VAL -ne 0 }).Count -eq 0) { continue }
        # 同じコース記号の中で値が違うか
        $diff = @($rows | Group-Object CCD | Where-Object { @($_.Group | ForEach-Object { Num $_.VAL } | Sort-Object -Unique).Count -gt 1 })
        $tag = $(if ($diff.Count -gt 0) { '★違いあり' } else { '同じ' })
        if ($diff.Count -gt 0) { $anyDiff = $true }
        W ("    {0} ({1}):" -f $col, $tag)
        foreach ($gg in ($rows | Group-Object G)) {
            W ("      {0,-46} {1}" -f $gg.Name, (($gg.Group | ForEach-Object { '{0} (事業所 {1})' -f (Num $_.VAL), [int]$_.ND }) -join ' / '))
        }
    }
    if (-not $anyDiff) { W '  → 数字の欄は、同じコース記号の中で全部同じでした。' }

    # ---- 4. 検査項目の枠 ----
    W ''
    W '--- 4. 検査項目 (予約の枠) のうち、同じコース記号の中で、名前によって付き方が違うもの ---'
    W '  (人数の割合が 10 ポイント以上違う項目だけ。オプションで足した人がいると少し違うのは普通)'
    $kRows = @((Invoke-DbQuery $conn "SELECT $GK AS G, $(V 's.COURSE_CD') AS CCD, LTRIM(RTRIM(k.KOMOKU_CD)) AS KC, COUNT(DISTINCT s.PK_SEQ) AS N $FROMC JOIN T_KENSA k ON k.PK_SEQ = s.PK_SEQ WHERE $WHOM GROUP BY $GK, $(V 's.COURSE_CD'), LTRIM(RTRIM(k.KOMOKU_CD))" $P).Rows)
    $gN = @{}; foreach ($g in $groups) { $gN[[string]$g.G] = [int]$g.N }
    $kname = @{}
    foreach ($r in (Invoke-DbQuery $conn "SELECT LTRIM(RTRIM(KOMOKU_CD)) AS KC, MAX($(V 'MEISYO1')) AS NM FROM T_KOMOKU GROUP BY LTRIM(RTRIM(KOMOKU_CD))").Rows) { $kname[[string]$r.KC] = [string]$r.NM }
    $found = 0
    foreach ($ccd in $multi) {
        $names = @($groups | Where-Object { [string]$_.CCD -eq $ccd } | ForEach-Object { [string]$_.G })
        $items = @($kRows | Where-Object { [string]$_.CCD -eq $ccd } | ForEach-Object { [string]$_.KC } | Sort-Object -Unique)
        $lineCount = 0
        foreach ($kc in $items) {
            $pct = @{}
            foreach ($nm in $names) {
                $hit = @($kRows | Where-Object { [string]$_.G -eq $nm -and [string]$_.KC -eq $kc })
                $n = $(if ($hit.Count -gt 0) { [int]$hit[0].N } else { 0 })
                $pct[$nm] = [math]::Round(100.0 * $n / [math]::Max(1, $gN[$nm]))
            }
            $vals = @($pct.Values)
            if ((($vals | Measure-Object -Maximum).Maximum - ($vals | Measure-Object -Minimum).Minimum) -lt 10) { continue }
            if ($lineCount -eq 0) { W ("  [コース {0}]" -f $ccd) }
            $lineCount++; $found++
            W ("    {0,-10} {1,-24} {2}" -f $kc, $(if ($kname.ContainsKey($kc)) { $kname[$kc] } else { '' }), (($names | ForEach-Object { '{0}: {1}%' -f ($_ -replace '^[^|]*\|\s*', ''), $pct[$_] }) -join ' / '))
        }
    }
    if ($found -eq 0) { W '  → 違いのある検査項目はありませんでした (同じコース記号なら、名前が違っても付いている検査は同じ)。' }
}
finally { $conn.Close() }

W ''
W '=== 読み方 ==='
W '  2 の REN = 1 が、コースそのものの料金のはずです。名前が違っても同じ金額なら、料金は同じです。'
W '  REN = 99 (合計) は、オプションを足した人の分だけ高くなるので、金額が何種類かあるのは普通です。'
W '  3 で ★違いあり の欄があれば、事業所ごとの設定が違います。4 は付いている検査の違いです。'
W '  ★氏名は出していません。このまま貼って大丈夫です。'
Save-Out
