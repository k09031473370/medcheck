<#
  新島の受診者について、判定 (自動判定・くくり判定・総合判定) まで済んでいるかを調べる (check133.ps1)
  check133.bat をダブルクリックすると実行され、結果 r_check133.txt がメモ帳で開きます。
  DBは読むだけ (SELECT のみ)。氏名は出さない (受診日・受付番号・事業所名・コースだけ)。
  判定の中身 (A〜J) は、人ごとには出さない。人数の合計だけ出す。

  見るもの:
    1. 自動判定を実行したか (T_KENSIN の D_JIDOHANTEI)
    2. 総合判定: 自動の総合 (項目 10000) と、総合判定(編集) (項目 11000。結果票に出るほう) が入っているか
    3. くくり判定 (項目 600…) が入っているか
    4. コースごとの人数
    5. 総合判定(編集) が入っていない人の一覧
    6. 予約 (T_KENSIN) にある、判定・確定・印刷らしい欄の入り方 (結果票を確定したかの手がかり)
  ★これは下調べ。何も書き換えない。
#>
[CmdletBinding()]
param(
    [string]$From = '2026/11/22',
    [string]$To = '2026/11/24',
    [int]$MaxUke = 999,
    [int]$MaxList = 80,
    [string]$ConnFile = '\\KNSV\KenshinNavi\SQLSV\SQLServerConnect.txt',
    [string]$ConnectionString
)
$ErrorActionPreference = 'Stop'
$Here = $PSScriptRoot
if (-not $Here) { $Here = Split-Path -Parent $MyInvocation.MyCommand.Path }
$out = Join-Path $Here 'r_check133.txt'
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
function N0($v) { if ($null -eq $v -or $v -is [DBNull]) { return 0 } else { return [int]$v } }
function T0($v) { if ($null -eq $v -or $v -is [DBNull]) { return '' } else { return ([string]$v).Trim() } }
foreach ($d in @($From, $To)) { if ($d -notmatch '^\d{4}/\d{2}/\d{2}$') { throw "日付は 2026/11/22 の形 (月日は 2 けた) で: $d" } }
$CD = "LTRIM(RTRIM(k.KOMOKU_CD))"
$HK = "LTRIM(RTRIM(ISNULL(k.HANTEI_KIGO,'')))"
$WHO = "s.F_TORIKESI = 0 AND s.D_KENSIN BETWEEN @f AND @t AND ISNULL(s.UKE_NO_KENSA, 0) BETWEEN 1 AND $MaxUke"

W ("=== 新島の判定が済んでいるかの調べ ({0}〜{1})  {2} ===" -f $From, $To, (Get-Date -Format 'yyyy/MM/dd HH:mm'))
W '  ★氏名は出していません。DBは読むだけ。判定の中身は、人ごとには出していません。'

$conn = Open-Db
try {
    $rows = @((Invoke-DbQuery $conn @"
SELECT s.PK_SEQ AS PK, s.D_KENSIN AS DK, s.UKE_NO_KENSA AS UK,
       UPPER(LTRIM(RTRIM(ISNULL(s.COURSE_CD,'')))) AS CCD, LTRIM(RTRIM(ISNULL(d.MEISYO1,''))) AS DNM,
       MAX(CASE WHEN s.D_JIDOHANTEI IS NULL OR LTRIM(RTRIM(CONVERT(varchar(30), s.D_JIDOHANTEI, 120))) = '' THEN 0 ELSE 1 END) AS JH,
       MAX(LEFT(LTRIM(RTRIM(ISNULL(CONVERT(varchar(30), s.D_JIDOHANTEI, 120), ''))), 10)) AS JD,
       SUM(CASE WHEN $CD = '10000' THEN 1 ELSE 0 END) AS AF,
       SUM(CASE WHEN $CD = '10000' AND $HK <> '' THEN 1 ELSE 0 END) AS AV,
       SUM(CASE WHEN $CD = '11000' THEN 1 ELSE 0 END) AS EF,
       SUM(CASE WHEN $CD = '11000' AND $HK <> '' THEN 1 ELSE 0 END) AS EV,
       MAX(CASE WHEN $CD = '11000' THEN UPPER($HK) ELSE '' END) AS EH,
       SUM(CASE WHEN $CD LIKE '600%' THEN 1 ELSE 0 END) AS KF,
       SUM(CASE WHEN $CD LIKE '600%' AND $HK <> '' THEN 1 ELSE 0 END) AS KV,
       COUNT(k.PK_SEQ) AS ALLF,
       SUM(CASE WHEN k.PK_SEQ IS NOT NULL AND LTRIM(RTRIM(ISNULL(k.KEKKA,''))) <> '' THEN 1 ELSE 0 END) AS ALLV
FROM T_KENSIN s
     LEFT JOIN M_DANTAI d ON d.DANTAI_CD1 = s.DANTAI_CD1
     LEFT JOIN T_KENSA k ON k.PK_SEQ = s.PK_SEQ
WHERE $WHO
GROUP BY s.PK_SEQ, s.D_KENSIN, s.UKE_NO_KENSA, s.COURSE_CD, d.MEISYO1
ORDER BY s.D_KENSIN, s.UKE_NO_KENSA
"@ @{ f = $From; t = $To }).Rows)

    $people = @()
    foreach ($r in $rows) {
        $ef = N0 $r.EF; $ev = N0 $r.EV; $af = N0 $r.AF; $av = N0 $r.AV; $kf = N0 $r.KF; $kv = N0 $r.KV
        $people += [pscustomobject]@{
            DK = (T0 $r.DK); UK = (N0 $r.UK); CCD = (T0 $r.CCD); DNM = (T0 $r.DNM)
            JH = (N0 $r.JH); JD = (T0 $r.JD)
            Auto = $(if ($av -gt 0) { '入り' } elseif ($af -gt 0) { '空' } else { '行なし' })
            Edit = $(if ($ev -gt 0) { '入り' } elseif ($ef -gt 0) { '空' } else { '行なし' })
            EH = (T0 $r.EH)
            Kuk = $(if ($kf -eq 0) { '行なし' } elseif ($kv -eq 0) { '空' } elseif ($kv -lt $kf) { '一部' } else { '入り' })
            KF = $kf; KV = $kv; ALLF = (N0 $r.ALLF); ALLV = (N0 $r.ALLV)
        }
    }
    $dates = @($people | ForEach-Object { $_.DK } | Sort-Object -Unique)
    W ("  調べた人: {0} 人" -f $people.Count)
    function Cnt($list, [string]$prop, [string]$val) { return @($list | Where-Object { $_.$prop -eq $val }).Count }

    # ---- 1. 自動判定 ----
    W ''
    W '--- 1. 自動判定を実行したか ---'
    foreach ($d in $dates) {
        $mine = @($people | Where-Object { $_.DK -eq $d })
        $done = @($mine | Where-Object { $_.JH -eq 1 })
        $jds = @($done | ForEach-Object { $_.JD } | Where-Object { $_ -ne '' } | Sort-Object -Unique)
        W ("  [{0}] {1,3} 人  実行した {2,3} 人 / まだ {3,3} 人   実行した日: {4}" -f $d, $mine.Count, $done.Count, ($mine.Count - $done.Count), $(if ($jds.Count -gt 0) { ($jds | Select-Object -First 6) -join '・' } else { '-' }))
    }
    W ("  合計: 実行した {0} 人 / まだ {1} 人" -f (Cnt $people 'JH' 1), (Cnt $people 'JH' 0))

    # ---- 2. 総合判定 ----
    W ''
    W '--- 2. 総合判定が入っているか ---'
    W '  総合判定(編集) = 結果票に出るほう (項目 11000) / 自動の総合 = 自動判定が付けたもの (項目 10000)'
    foreach ($d in $dates) {
        $mine = @($people | Where-Object { $_.DK -eq $d })
        W ("  [{0}] {1,3} 人" -f $d, $mine.Count)
        W ("      総合判定(編集): 入り {0,3} 人 / 空 {1,3} 人 / 行なし {2,3} 人" -f (Cnt $mine 'Edit' '入り'), (Cnt $mine 'Edit' '空'), (Cnt $mine 'Edit' '行なし'))
        W ("      自動の総合    : 入り {0,3} 人 / 空 {1,3} 人 / 行なし {2,3} 人" -f (Cnt $mine 'Auto' '入り'), (Cnt $mine 'Auto' '空'), (Cnt $mine 'Auto' '行なし'))
    }
    W ("  合計  総合判定(編集): 入り {0} 人 / 空 {1} 人 / 行なし {2} 人" -f (Cnt $people 'Edit' '入り'), (Cnt $people 'Edit' '空'), (Cnt $people 'Edit' '行なし'))
    W ("        自動の総合    : 入り {0} 人 / 空 {1} 人 / 行なし {2} 人" -f (Cnt $people 'Auto' '入り'), (Cnt $people 'Auto' '空'), (Cnt $people 'Auto' '行なし'))
    $dist = @($people | Where-Object { $_.Edit -eq '入り' } | Group-Object EH | Sort-Object Name | ForEach-Object { '{0} {1} 人' -f $_.Name, $_.Count })
    W ("  総合判定(編集) の文字ごとの人数: {0}" -f $(if ($dist.Count -gt 0) { $dist -join ' / ' } else { '-' }))

    # ---- 3. くくり判定 ----
    W ''
    W '--- 3. くくり判定 (項目 600…) が入っているか ---'
    W '  入り = くくりの行がぜんぶ判定あり / 一部 = 判定のない行がある (受けていない検査のくくりは、空のままのことがあります)'
    foreach ($d in $dates) {
        $mine = @($people | Where-Object { $_.DK -eq $d })
        W ("  [{0}] 入り {1,3} 人 / 一部 {2,3} 人 / 空 {3,3} 人 / 行なし {4,3} 人" -f $d, (Cnt $mine 'Kuk' '入り'), (Cnt $mine 'Kuk' '一部'), (Cnt $mine 'Kuk' '空'), (Cnt $mine 'Kuk' '行なし'))
    }

    # ---- 3-2. くくり判定が空の行 ----
    $kbad = @($people | Where-Object { $_.Kuk -eq '一部' -or $_.Kuk -eq '空' })
    W ("  くくり判定に空の行がある人: {0} 人" -f $kbad.Count)
    if ($kbad.Count -gt 0) {
        $kr = @((Invoke-DbQuery $conn @"
SELECT s.D_KENSIN AS DK, s.UKE_NO_KENSA AS UK, UPPER(LTRIM(RTRIM(ISNULL(s.COURSE_CD,'')))) AS CCD, LTRIM(RTRIM(ISNULL(d.MEISYO1,''))) AS DNM,
       $CD AS KCD, LTRIM(RTRIM(ISNULL(m.MEISYO1,''))) AS KNM,
       CASE WHEN LTRIM(RTRIM(ISNULL(k.KEKKA,''))) = '' THEN 0 ELSE 1 END AS HASV
FROM T_KENSIN s
     LEFT JOIN M_DANTAI d ON d.DANTAI_CD1 = s.DANTAI_CD1
     JOIN T_KENSA k ON k.PK_SEQ = s.PK_SEQ AND $CD LIKE '600%' AND $HK = ''
     LEFT JOIN (SELECT LTRIM(RTRIM(KOMOKU_CD)) AS KOMOKU_CD, MAX(MEISYO1) AS MEISYO1 FROM T_KOMOKU GROUP BY LTRIM(RTRIM(KOMOKU_CD))) m ON m.KOMOKU_CD = $CD
WHERE $WHO
ORDER BY s.D_KENSIN, s.UKE_NO_KENSA, k.KOMOKU_CD
"@ @{ f = $From; t = $To }).Rows)
        foreach ($x in $kr) {
            W ("      {0} 受付 {1,3}  {2,-4} 空のくくり: {3} {4}  (結果の欄 {5})  {6}" -f (T0 $x.DK), (N0 $x.UK), (T0 $x.CCD), (T0 $x.KCD), (T0 $x.KNM), $(if ((N0 $x.HASV) -eq 1) { '入り' } else { '空' }), (T0 $x.DNM))
        }
    }

    # ---- 4. コースごと ----
    W ''
    W '--- 4. コースごとの人数 ---'
    W '    コース   人数   自動判定 済   総合判定(編集) 入り   空 / 行なし'
    foreach ($g in ($people | Group-Object CCD | Sort-Object Name)) {
        $mine = @($g.Group)
        W ("    {0,-6} {1,4} 人   {2,4} 人        {3,4} 人          {4,3} 人 / {5,3} 人" -f $g.Name, $mine.Count, (Cnt $mine 'JH' 1), (Cnt $mine 'Edit' '入り'), (Cnt $mine 'Edit' '空'), (Cnt $mine 'Edit' '行なし'))
    }

    # ---- 5. 入っていない人 ----
    W ''
    W '--- 5. 総合判定(編集) が入っていない人 (氏名なし) ---'
    $bad = @($people | Where-Object { $_.Edit -ne '入り' })
    W ("  {0} 人" -f $bad.Count)
    foreach ($p in ($bad | Select-Object -First $MaxList)) {
        W ("      {0} 受付 {1,3}  {2,-4} 総合判定(編集) {3} / 自動の総合 {4} / 自動判定 {5} / くくり {6} ({7}/{8}) / 結果の入った項目 {9}/{10}  {11}" -f $p.DK, $p.UK, $p.CCD, $p.Edit, $p.Auto, $(if ($p.JH -eq 1) { '済' } else { 'まだ' }), $p.Kuk, $p.KV, $p.KF, $p.ALLV, $p.ALLF, $p.DNM)
    }
    if ($bad.Count -gt $MaxList) { W ("      … ほか {0} 人 (多いので出していません)" -f ($bad.Count - $MaxList)) }
    $badJ = @($people | Where-Object { $_.Edit -eq '入り' -and $_.JH -eq 0 })
    if ($badJ.Count -gt 0) { W ("  ※総合判定(編集) は入っているが、自動判定の実行日がない人: {0} 人" -f $badJ.Count) }

    # ---- 6. 予約にある、判定・確定・印刷らしい欄 ----
    W ''
    W '--- 6. 予約 (T_KENSIN) にある、判定・確定・印刷らしい欄の入り方 ---'
    $cols = @((Invoke-DbQuery $conn "SELECT COLUMN_NAME AS C, DATA_TYPE AS T FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'T_KENSIN' AND (COLUMN_NAME LIKE '%KAKUTEI%' OR COLUMN_NAME LIKE '%HANTEI%' OR COLUMN_NAME LIKE '%INSATU%' OR COLUMN_NAME LIKE '%INSATSU%' OR COLUMN_NAME LIKE '%PRINT%' OR COLUMN_NAME LIKE '%HAKKOU%' OR COLUMN_NAME LIKE '%HOUKOKU%' OR COLUMN_NAME LIKE '%KEKKAHYO%' OR COLUMN_NAME LIKE '%SOUFU%' OR COLUMN_NAME LIKE '%HASSOU%') ORDER BY ORDINAL_POSITION").Rows)
    if ($cols.Count -eq 0) { W '  それらしい名前の欄はありませんでした。' }
    foreach ($c in $cols) {
        $cn = [string]$c.C
        if ($cn -notmatch '^[A-Za-z0-9_]+$') { continue }
        $one = @((Invoke-DbQuery $conn ("SELECT SUM(CASE WHEN s.[{0}] IS NULL OR LTRIM(RTRIM(CONVERT(varchar(40), s.[{0}], 120))) IN ('', '0') THEN 0 ELSE 1 END) AS NV, COUNT(*) AS NA, MIN(LTRIM(RTRIM(CONVERT(varchar(40), s.[{0}], 120)))) AS V1, MAX(LTRIM(RTRIM(CONVERT(varchar(40), s.[{0}], 120)))) AS V2 FROM T_KENSIN s WHERE $WHO" -f $cn) @{ f = $From; t = $To }).Rows)[0]
        W ("  {0,-22} ({1,-9}) 入っている {2,3} 人 / {3} 人   値の範囲: {4} 〜 {5}" -f $cn, [string]$c.T, (N0 $one.NV), (N0 $one.NA), (T0 $one.V1), (T0 $one.V2))
    }
}
finally { $conn.Close() }

W ''
W '=== 読み方 ==='
W '  結果票に出る総合判定は、総合判定(編集) です。2 の「入り」が全員なら、総合判定まで済んでいます。'
W '  5 に出た人は、総合判定(編集) がまだの人です。'
W '  ・自動判定「まだ」の人は、自動判定をまだ実行していません。'
W '  ・結果の入った項目が少ない人は、検査の結果がまだそろっていない見込みです。'
W '  6 は、結果票を確定・印刷したかの手がかりです。欄の意味は、値を見てから確かめます。'
W '  ★氏名は出していません。このまま貼って大丈夫です。'
Save-Out
