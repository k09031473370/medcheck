<#
  新島健診の受診者のうち、協会けんぽの加入者の人数とコースを数える (check124.ps1)
  check124.bat をダブルクリックすると実行され、結果 r_check124.txt がメモ帳で開きます。
  DBは読むだけ (SELECT のみ)。氏名は出さない (コース名・保険者番号・保険者名・件数だけ)。

  受診者 = 期間 (既定 2026/11/22〜24) の予約のうち、取消でなく、受付番号が 1〜999 の人 (新島雑費_人数.bat と同じ数え方)。
  協会けんぽの加入者 = 保険者番号が「01」で始まる 8 けたの人 (全国健康保険協会。東京支部は 01130012)。
  保険者番号がどの欄に入っているかは、健診ナビの画面からは分からないので、候補の欄を全部見て、
  「01」で始まる 8 けたがいちばん多い欄を使う (1 で候補ごとの件数を出す)。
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
$out = Join-Path $PSScriptRoot 'r_check124.txt'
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

W ("=== 新島健診の受診者のうち、協会けんぽの加入者 ({0}〜{1})  {2} ===" -f $From, $To, (Get-Date -Format 'yyyy/MM/dd HH:mm'))
W '  ★氏名は出していません。DBは読むだけ。'
W ("  受診者 = 取消でなく、受付番号が 1〜{0} の人 (院内で受けた人・受付番号なしは数えない)" -f $MaxUke)

$WHO = "s.F_TORIKESI = 0 AND s.D_KENSIN BETWEEN @f AND @t AND ISNULL(s.UKE_NO_KENSA, 0) BETWEEN 1 AND $MaxUke"
$P = @{ f = $From; t = $To }
function V([string]$expr) { return "LTRIM(RTRIM(ISNULL(CONVERT(varchar(40), $expr), '')))" }

$conn = Open-Db
try {
    $nAll = [int](Invoke-DbQuery $conn "SELECT COUNT(*) AS N FROM T_KENSIN s WHERE $WHO" $P).Rows[0].N
    W ("  受診者: {0} 人" -f $nAll)

    # ---- 1. 保険者番号の入っていそうな欄をさがす ----
    W ''
    W '--- 1. 保険者番号が入っていそうな欄 (受診者のうち、入っている人数 / そのうち「01」で始まる 8 けたの人数) ---'
    $cand = @((Invoke-DbQuery $conn @"
SELECT c.TABLE_NAME AS T, c.COLUMN_NAME AS C FROM INFORMATION_SCHEMA.COLUMNS c
WHERE c.TABLE_NAME IN ('T_KENSIN','T_KOJIN1','T_KOJIN2')
  AND (c.COLUMN_NAME LIKE '%HOKENSYA%' OR c.COLUMN_NAME LIKE '%HOKENJA%' OR c.COLUMN_NAME LIKE '%KENPO%NO%' OR c.COLUMN_NAME LIKE '%HOKEN%NO%')
  AND c.DATA_TYPE IN ('varchar','nvarchar','char','nchar','numeric','int','bigint','decimal')
ORDER BY c.TABLE_NAME, c.ORDINAL_POSITION
"@).Rows)
    $alias = @{ 'T_KENSIN' = 's'; 'T_KOJIN1' = 'k1'; 'T_KOJIN2' = 'k2' }
    $FROMJ = "FROM T_KENSIN s LEFT JOIN T_KOJIN1 k1 ON k1.KOJIN_ID = s.KOJIN_ID LEFT JOIN T_KOJIN2 k2 ON k2.KOJIN_ID = s.KOJIN_ID"
    $best = $null; $bestN = -1
    foreach ($c in $cand) {
        $ex = $alias[[string]$c.T] + '.[' + [string]$c.C + ']'
        $r = (Invoke-DbQuery $conn ("SELECT SUM(CASE WHEN {0} <> '' THEN 1 ELSE 0 END) AS FILLED, SUM(CASE WHEN {0} LIKE '01[0-9][0-9][0-9][0-9][0-9][0-9]' THEN 1 ELSE 0 END) AS KYOKAI {1} WHERE {2}" -f (V $ex), $FROMJ, $WHO) $P).Rows[0]
        $filled = $(if ($r.FILLED -is [DBNull]) { 0 } else { [int]$r.FILLED }); $ky = $(if ($r.KYOKAI -is [DBNull]) { 0 } else { [int]$r.KYOKAI })
        W ("  {0,-9} {1,-20} 入っている {2,4} 人 / 01 で始まる 8 けた {3,4} 人" -f $c.T, $c.C, $filled, $ky)
        if ($ky -gt $bestN) { $bestN = $ky; $best = @{ T = [string]$c.T; C = [string]$c.C; Ex = $ex } }
    }
    if ($null -eq $best -or $bestN -le 0) {
        W ''; W '  ★保険者番号が入っている欄が見つかりませんでした。この結果を貼ってください (欄の名前から、さがし直します)。'
        Save-Out; return
    }
    W ("  → {0}.{1} を保険者番号として使います。" -f $best.T, $best.C)
    $HNO = V $best.Ex
    $KYO = "$HNO LIKE '01[0-9][0-9][0-9][0-9][0-9][0-9]'"

    # ---- 保険者名 (M_KENPO にあれば) ----
    $names = @{}
    try {
        $mcols = @((Invoke-DbQuery $conn "SELECT COLUMN_NAME AS C, DATA_TYPE AS D FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'M_KENPO' ORDER BY ORDINAL_POSITION").Rows)
        $nameCol = @($mcols | Where-Object { [string]$_.C -like 'MEISYO*' -or [string]$_.C -like '*NAME*' } | Select-Object -First 1)
        if ($nameCol.Count -gt 0) {
            $nos = @((Invoke-DbQuery $conn "SELECT DISTINCT $HNO AS NO $FROMJ WHERE $WHO AND $HNO <> ''" $P).Rows | ForEach-Object { [string]$_.NO })
            $bestKey = $null; $bestHit = 0
            foreach ($mc in ($mcols | Where-Object { [string]$_.D -match 'char|numeric|int' })) {
                $lit = "'" + (($nos | ForEach-Object { $_ -replace "'", "''" }) -join "','") + "'"
                $hit = [int](Invoke-DbQuery $conn ("SELECT COUNT(DISTINCT {0}) AS N FROM M_KENPO WHERE {0} IN ({1})" -f (V ('[' + [string]$mc.C + ']')), $lit)).Rows[0].N
                if ($hit -gt $bestHit) { $bestHit = $hit; $bestKey = [string]$mc.C }
            }
            if ($bestKey) {
                foreach ($r in (Invoke-DbQuery $conn ("SELECT DISTINCT {0} AS NO, {1} AS NM FROM M_KENPO" -f (V ('[' + $bestKey + ']')), (V ('[' + [string]$nameCol[0].C + ']')))).Rows) {
                    if (-not $names.ContainsKey([string]$r.NO)) { $names[[string]$r.NO] = [string]$r.NM }
                }
            }
        }
    } catch { W ("  (保険者名は引けませんでした: {0})" -f $_.Exception.Message) }

    # ---- 2. 協会けんぽの加入者の人数 (受診日ごと) ----
    W ''
    W '--- 2. ★協会けんぽの加入者 (保険者番号が 01 で始まる 8 けた) の人数 ---'
    W '  受診日       受診者  協会けんぽ  それ以外  保険者番号なし'
    $tk = 0; $tOther = 0; $te = 0; $ta = 0
    foreach ($r in (Invoke-DbQuery $conn ("SELECT s.D_KENSIN AS D, COUNT(*) AS N, SUM(CASE WHEN {0} THEN 1 ELSE 0 END) AS KY, SUM(CASE WHEN {1} = '' THEN 1 ELSE 0 END) AS EM {2} WHERE {3} GROUP BY s.D_KENSIN ORDER BY s.D_KENSIN" -f $KYO, $HNO, $FROMJ, $WHO) $P).Rows) {
        $n = [int]$r.N; $ky = [int]$r.KY; $em = [int]$r.EM; $ot = $n - $ky - $em
        W ("  {0}  {1,6}  {2,10}  {3,8}  {4,14}" -f ([string]$r.D).Trim(), $n, $ky, $ot, $em)
        $ta += $n; $tk += $ky; $tOther += $ot; $te += $em
    }
    W ("  合計        {0,6}  {1,10}  {2,8}  {3,14}" -f $ta, $tk, $tOther, $te)

    # ---- 3. 協会けんぽの加入者のコース ----
    W ''
    W ("--- 3. ★協会けんぽの加入者 {0} 人のコース ---" -f $tk)
    W '  コースCD  人数  コース名'
    foreach ($r in (Invoke-DbQuery $conn ("SELECT {0} AS CCD, {1} AS CNM, COUNT(*) AS N {2} LEFT JOIN T_COURSE1 c ON c.COURSE_CD = s.COURSE_CD AND c.DANTAI_CD1 = s.DANTAI_CD1 WHERE {3} AND {4} GROUP BY {0}, {1} ORDER BY {0}, {1}" -f (V 's.COURSE_CD'), (V 'c.MEISYO'), $FROMJ, $WHO, $KYO) $P).Rows) {
        W ("  {0,-8}  {1,4}  {2}" -f [string]$r.CCD, [int]$r.N, [string]$r.CNM)
    }

    # ---- 4. 比べる: 全員のコース × 保険者 ----
    W ''
    W '--- 4. 比べる: 受診者全員のコースごとに、協会けんぽの加入者が何人か ---'
    W '  コースCD  受診者  うち協会けんぽ  コース名'
    foreach ($r in (Invoke-DbQuery $conn ("SELECT {0} AS CCD, {1} AS CNM, COUNT(*) AS N, SUM(CASE WHEN {2} THEN 1 ELSE 0 END) AS KY {3} LEFT JOIN T_COURSE1 c ON c.COURSE_CD = s.COURSE_CD AND c.DANTAI_CD1 = s.DANTAI_CD1 WHERE {4} GROUP BY {0}, {1} ORDER BY {0}, {1}" -f (V 's.COURSE_CD'), (V 'c.MEISYO'), $KYO, $FROMJ, $WHO) $P).Rows) {
        W ("  {0,-8}  {1,6}  {2,14}  {3}" -f [string]$r.CCD, [int]$r.N, [int]$r.KY, [string]$r.CNM)
    }

    # ---- 5. 保険者番号ごと ----
    W ''
    W '--- 5. 保険者番号ごとの人数 (多い順) ---'
    W '  保険者番号  人数  保険者名'
    foreach ($r in (Invoke-DbQuery $conn ("SELECT {0} AS NO, COUNT(*) AS N {1} WHERE {2} GROUP BY {0} ORDER BY 2 DESC, 1" -f $HNO, $FROMJ, $WHO) $P).Rows) {
        $no = [string]$r.NO
        W ("  {0,-10}  {1,4}  {2}" -f $(if ($no -eq '') { '(なし)' } else { $no }), [int]$r.N, $(if ($names.ContainsKey($no)) { $names[$no] } else { '' }))
    }
}
finally { $conn.Close() }

W ''
W '=== 読み方 ==='
W '  2・3 が答えです。協会けんぽの加入者には、本人 (被保険者) と家族 (被扶養者) の両方が入ります。'
W '  4 で、定期健康診断 (B) など協会けんぽ以外のコースで受けた加入者も分かります (雑費の請求先とは別の数え方です)。'
W '  ★氏名は出していません。このまま貼って大丈夫です。'
Save-Out
