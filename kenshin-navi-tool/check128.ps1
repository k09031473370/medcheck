<#
  新島の受診者の「便潜血2日法」の請求もれを調べる (check128.ps1)
  check128.bat をダブルクリックすると実行され、結果 r_check128.txt がメモ帳で開きます。
  DBは読むだけ (SELECT のみ)。氏名は出さない (事業所名・コース・金額・件数だけ)。

  もとになる決まり (新島 検査項目一覧表 2026 年):
    A・定期健康診断・東京土建 40 歳以上 … 便潜血はコースに入っている
    AA・若年層健診・C・D              … ※2 便潜血あり: 申込があれば別途 1,430 円を請求する
  見るもの:
    1. 便潜血の項目コード
    2. コースごとに、便潜血のオプションが料金明細に付いている人数と、その金額
    3. ★※2 のコース (AA・C・D) で、便潜血のオプションが 0 円の人 (事業所ごと)。請求もれの候補
    4. コース B: 事業所ごとのコースの料金と、便潜血のオプションの付き方 (若年層 9,900 円 / 定期 12,430 円)
    5. 便潜血のオプションの登録 (M_OPTION)
    6. 便潜血以外のオプション: 金額が事業所負担 (団体の欄) になっているか
    7. 便潜血の結果が入っている人と、便潜血の請求の突き合わせ (請求もれ・二重請求の候補)
#>
[CmdletBinding()]
param(
    [string]$From = '2026/11/22',
    [string]$To = '2026/11/24',
    [int]$MaxUke = 999,
    [string]$Extra = 'AA,C,D',      # 一覧表で「便潜血は申込があれば別途請求 (※2)」のコース
    [decimal]$Price = 1430,
    [string]$ConnFile = '\\KNSV\KenshinNavi\SQLSV\SQLServerConnect.txt',
    [string]$ConnectionString
)
$ErrorActionPreference = 'Stop'
$Here = $PSScriptRoot
if (-not $Here) { $Here = Split-Path -Parent $MyInvocation.MyCommand.Path }
$out = Join-Path $Here 'r_check128.txt'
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
foreach ($d in @($From, $To)) { if ($d -notmatch '^\d{4}/\d{2}/\d{2}$') { throw "日付は 2026/11/22 の形 (月日は 2 けた) で: $d" } }
$extraList = @(($Extra -split '[,、\s]+') | Where-Object { $_ -ne '' } | ForEach-Object { $_.Trim().ToUpper() })
foreach ($x in $extraList) { if ($x -notmatch '^[A-Z0-9]{1,10}$') { throw "コースの記号は英数字で: $x" } }

function V([string]$expr) { return "LTRIM(RTRIM(ISNULL(CONVERT(nvarchar(100), $expr), N'')))" }
# 値を見せる形にする (空は (空)、金額のような数字は 7,005 の形)
function S($v) {
    if ($null -eq $v -or $v -is [DBNull]) { return '(空)' }
    if ($v -is [decimal] -or $v -is [double] -or $v -is [single]) { $x = [decimal]$v; if ($x -eq [math]::Floor($x)) { return ('{0:N0}' -f $x) } else { return [string]$x } }
    $t = ([string]$v).Trim()
    if ($t -eq '') { return '(空)' }
    return $t
}
$WHO = "s.F_TORIKESI = 0 AND s.D_KENSIN BETWEEN @f AND @t AND ISNULL(s.UKE_NO_KENSA, 0) BETWEEN 1 AND $MaxUke"
# 新島の事業所 = 期間に受診者がいる事業所
$NIIJIMA_D = "SELECT DISTINCT s.DANTAI_CD1 FROM T_KENSIN s WHERE $WHO"
$PF = @{ f = $From; t = $To }


W ("=== 便潜血2日法の請求もれの下調べ ({0}〜{1} の新島の受診者)  {2} ===" -f $From, $To, (Get-Date -Format 'yyyy/MM/dd HH:mm'))
W '  ★氏名は出していません。DBは読むだけ。'
W ("  一覧表の ※2 のコース: {0} (申込があれば別途 {1} 円)" -f ($extraList -join '・'), (S $Price))

$conn = Open-Db
try {
    # ---- 1. 便潜血の項目コード ----
    W ''
    W '--- 1. 名前に「便潜血」が入る項目 (T_KOMOKU) ---'
    $ben = @((Invoke-DbQuery $conn "SELECT LTRIM(RTRIM(KOMOKU_CD)) AS KC, MAX($(V 'MEISYO1')) AS NM FROM T_KOMOKU WHERE MEISYO1 LIKE N'%便潜血%' GROUP BY LTRIM(RTRIM(KOMOKU_CD)) ORDER BY 1").Rows)
    foreach ($r in $ben) { W ("    {0,-10} {1}" -f [string]$r.KC, [string]$r.NM) }
    if ($ben.Count -eq 0) { W '  見つかりません。'; Save-Out; return }
    $BENSQL = "SELECT LTRIM(RTRIM(KOMOKU_CD)) FROM T_KOMOKU WHERE MEISYO1 LIKE N'%便潜血%'"

    # ---- 2. コースごと ----
    W ''
    W '--- 2. コースごとの人数と、料金明細に付いている便潜血のオプション (REN 2〜98) ---'
    $tot = @{}
    foreach ($r in (Invoke-DbQuery $conn "SELECT $(V 's.COURSE_CD') AS CCD, COUNT(*) AS N FROM T_KENSIN s WHERE $WHO GROUP BY $(V 's.COURSE_CD') ORDER BY 1" $PF).Rows) { $tot[[string]$r.CCD] = [int]$r.N }
    $opt = @((Invoke-DbQuery $conn @"
SELECT $(V 's.COURSE_CD') AS CCD, $(V 'r.KOMOKU_CD') AS KC, r.KENPO_RYOUKIN AS A1, r.DANTAI_RYOUKIN AS A2, r.KOJIN_RYOUKIN AS A3, r.DAIKOU_RYOUKIN AS A4, r.GOUKEI AS A5, COUNT(*) AS N
FROM T_KENSIN s JOIN T_RYOUKIN r ON r.PK_SEQ = s.PK_SEQ AND r.REN BETWEEN 2 AND 98
WHERE $WHO AND LTRIM(RTRIM(r.KOMOKU_CD)) IN ($BENSQL)
GROUP BY $(V 's.COURSE_CD'), $(V 'r.KOMOKU_CD'), r.KENPO_RYOUKIN, r.DANTAI_RYOUKIN, r.KOJIN_RYOUKIN, r.DAIKOU_RYOUKIN, r.GOUKEI
ORDER BY 1, 2
"@ $PF).Rows)
    foreach ($ccd in ($tot.Keys | Sort-Object)) {
        $mine = @($opt | Where-Object { [string]$_.CCD -eq $ccd })
        $nOpt = 0; foreach ($m in $mine) { $nOpt += [int]$m.N }
        W ("  {0,-4} {1,4} 人  便潜血のオプションあり {2,4} 件{3}" -f $ccd, $tot[$ccd], $nOpt, $(if ($extraList -contains $ccd) { '   ← ※2 のコース' } else { '' }))
        foreach ($m in $mine) {
            W ("        {0,-8} 健保 {1,6} / 団体 {2,6} / 個人 {3,6} / 代行 {4,6} / 合計 {5,6}  × {6} 件" -f [string]$m.KC, (S $m.A1), (S $m.A2), (S $m.A3), (S $m.A4), (S $m.A5), [int]$m.N)
        }
    }

    # ---- 3. ※2 のコースで 0 円 ----
    W ''
    W ("--- 3. ★※2 のコース ({0}) で、便潜血のオプションが 0 円の人 (事業所ごと) ---" -f ($extraList -join '・'))
    $exLit = "'" + ($extraList -join "','") + "'"
    $zero = @((Invoke-DbQuery $conn @"
SELECT $(V 's.COURSE_CD') AS CCD, $(V 's.DANTAI_CD1') AS DCD, $(V 'd.MEISYO1') AS DNM, COUNT(*) AS N
FROM T_KENSIN s JOIN T_RYOUKIN r ON r.PK_SEQ = s.PK_SEQ AND r.REN BETWEEN 2 AND 98
     LEFT JOIN M_DANTAI d ON d.DANTAI_CD1 = s.DANTAI_CD1
WHERE $WHO AND LTRIM(RTRIM(r.KOMOKU_CD)) IN ($BENSQL) AND $(V 's.COURSE_CD') IN ($exLit) AND ISNULL(r.GOUKEI, 0) = 0
GROUP BY $(V 's.COURSE_CD'), $(V 's.DANTAI_CD1'), $(V 'd.MEISYO1')
ORDER BY 1, 2
"@ $PF).Rows)
    $nZero = 0
    foreach ($r in $zero) { $nZero += [int]$r.N; W ("    {0,-4} {1,-10} {2,3} 人  {3}" -f [string]$r.CCD, [string]$r.DCD, [int]$r.N, [string]$r.DNM) }
    foreach ($g in ($zero | Group-Object CCD)) { $n = 0; foreach ($x in $g.Group) { $n += [int]$x.N }; W ("    小計 {0}: {1} 人" -f $g.Name, $n) }
    W ("  → 0 円の便潜血: {0} 人 / 1 人 {1} 円とすると {2} 円" -f $nZero, (S $Price), (S ([decimal]$nZero * $Price)))
    # 便潜血の検査の枠はあるのに、料金明細にオプションの行がない人
    $noRow = @((Invoke-DbQuery $conn @"
SELECT $(V 's.COURSE_CD') AS CCD, COUNT(DISTINCT s.PK_SEQ) AS N
FROM T_KENSIN s
WHERE $WHO AND $(V 's.COURSE_CD') IN ($exLit)
  AND EXISTS (SELECT 1 FROM T_KENSA k WHERE k.PK_SEQ = s.PK_SEQ AND LTRIM(RTRIM(k.KOMOKU_CD)) IN ($BENSQL))
  AND NOT EXISTS (SELECT 1 FROM T_RYOUKIN r WHERE r.PK_SEQ = s.PK_SEQ AND r.REN BETWEEN 2 AND 98 AND LTRIM(RTRIM(r.KOMOKU_CD)) IN ($BENSQL))
GROUP BY $(V 's.COURSE_CD') ORDER BY 1
"@ $PF).Rows)
    if ($noRow.Count -eq 0) { W '  便潜血の検査の枠があるのに、料金明細にオプションの行がない人: いません。' }
    else { W ('  ★便潜血の検査の枠があるのに、料金明細にオプションの行がない人: ' + (($noRow | ForEach-Object { '{0} {1} 人' -f [string]$_.CCD, [int]$_.N }) -join ' / ')) }

    # ---- 4. コース B ----
    W ''
    W '--- 4. コース B: 事業所ごとの、コースの料金 (REN 1) と便潜血の付き方 ---'
    W '  (一覧表では、若年層健診 [はまゆう会のみ] 9,900 円 = 便なしの料金 / 定期健康診断 12,430 円)'
    foreach ($r in (Invoke-DbQuery $conn @"
SELECT $(V 's.DANTAI_CD1') AS DCD, $(V 'd.MEISYO1') AS DNM, r1.KENPO_RYOUKIN AS A1, r1.DANTAI_RYOUKIN AS A2, r1.KOJIN_RYOUKIN AS A3, r1.GOUKEI AS A5,
       COUNT(*) AS N,
       SUM(CASE WHEN ob.PK_SEQ IS NOT NULL THEN 1 ELSE 0 END) AS NOPT,
       SUM(CASE WHEN kb.PK_SEQ IS NOT NULL THEN 1 ELSE 0 END) AS NKEN
FROM T_KENSIN s
     LEFT JOIN T_RYOUKIN r1 ON r1.PK_SEQ = s.PK_SEQ AND r1.REN = 1
     LEFT JOIN M_DANTAI d ON d.DANTAI_CD1 = s.DANTAI_CD1
     LEFT JOIN (SELECT DISTINCT r.PK_SEQ FROM T_RYOUKIN r WHERE r.REN BETWEEN 2 AND 98 AND LTRIM(RTRIM(r.KOMOKU_CD)) IN ($BENSQL)) ob ON ob.PK_SEQ = s.PK_SEQ
     LEFT JOIN (SELECT DISTINCT k.PK_SEQ FROM T_KENSA k WHERE LTRIM(RTRIM(k.KOMOKU_CD)) IN ($BENSQL)) kb ON kb.PK_SEQ = s.PK_SEQ
WHERE $WHO AND $(V 's.COURSE_CD') = 'B'
GROUP BY $(V 's.DANTAI_CD1'), $(V 'd.MEISYO1'), r1.KENPO_RYOUKIN, r1.DANTAI_RYOUKIN, r1.KOJIN_RYOUKIN, r1.GOUKEI
ORDER BY 1, 6
"@ $PF).Rows) {
        W ("    {0,-10} {1,3} 人  健保 {2,6} / 団体 {3,6} / 個人 {4,6} / 合計 {5,6}  便潜血: オプション {6} 人・検査の枠 {7} 人  {8}" -f [string]$r.DCD, [int]$r.N, (S $r.A1), (S $r.A2), (S $r.A3), (S $r.A5), [int]$r.NOPT, [int]$r.NKEN, [string]$r.DNM)
    }

    # ---- 5. オプションの登録 ----
    W ''
    W '--- 5. 新島の事業所の、便潜血のオプションの登録 (M_OPTION) ---'
    $ops = @((Invoke-DbQuery $conn "SELECT $(V 'o.COURSE_CD') AS CCD, $(V 'o.KOMOKU_CD') AS KC, o.KOJIN_RYOUKIN AS A3, o.DANTAI_RYOUKIN AS A2, $(V 'o.K_ADD_DEL') AS AD, COUNT(DISTINCT o.DANTAI_CD1) AS ND FROM M_OPTION o WHERE LTRIM(RTRIM(o.KOMOKU_CD)) IN ($BENSQL) AND o.DANTAI_CD1 IN ($NIIJIMA_D) GROUP BY $(V 'o.COURSE_CD'), $(V 'o.KOMOKU_CD'), o.KOJIN_RYOUKIN, o.DANTAI_RYOUKIN, $(V 'o.K_ADD_DEL') ORDER BY 1, 2" $PF).Rows)
    if ($ops.Count -eq 0) { W '  登録がありません。' }
    foreach ($r in $ops) { W ("    コース {0,-4} {1,-8} 個人 {2,6} / 団体 {3,6} / 追加削除 {4} / 事業所 {5} か所" -f [string]$r.CCD, [string]$r.KC, (S $r.A3), (S $r.A2), (S $r.AD), [int]$r.ND) }
    $ocols = @((Invoke-DbQuery $conn "SELECT COLUMN_NAME AS C FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'M_OPTION' ORDER BY ORDINAL_POSITION").Rows | ForEach-Object { [string]$_.C })
    W ('  M_OPTION の欄: ' + ($ocols -join ', '))

    # ---- 6. 便潜血以外のオプション ----
    W ''
    W '--- 6. ★便潜血以外のオプション (料金明細の REN 2〜98): 金額がどの欄に入っているか ---'
    W '  (決まり: 便潜血以外のオプションは、すべて事業所負担 = 団体の欄)'
    W '  印: ★ = 健保・個人・代行の欄に金額がある / ☆ = 全部 0 円 / 無印 = 団体の欄だけ'
    $oth = @((Invoke-DbQuery $conn @"
SELECT $(V 's.COURSE_CD') AS CCD, $(V 'r.KOMOKU_CD') AS KC, $(V 'r.F_ADD_DEL') AS AD,
       r.KENPO_RYOUKIN AS A1, r.DANTAI_RYOUKIN AS A2, r.KOJIN_RYOUKIN AS A3, r.DAIKOU_RYOUKIN AS A4, r.GOUKEI AS A5,
       COUNT(*) AS N, COUNT(DISTINCT s.DANTAI_CD1) AS ND
FROM T_KENSIN s JOIN T_RYOUKIN r ON r.PK_SEQ = s.PK_SEQ AND r.REN BETWEEN 2 AND 98
WHERE $WHO AND LTRIM(RTRIM(r.KOMOKU_CD)) NOT IN ($BENSQL)
GROUP BY $(V 's.COURSE_CD'), $(V 'r.KOMOKU_CD'), $(V 'r.F_ADD_DEL'), r.KENPO_RYOUKIN, r.DANTAI_RYOUKIN, r.KOJIN_RYOUKIN, r.DAIKOU_RYOUKIN, r.GOUKEI
ORDER BY 2, 1, 4, 5
"@ $PF).Rows)
    $knm = @{}
    foreach ($r in (Invoke-DbQuery $conn "SELECT LTRIM(RTRIM(KOMOKU_CD)) AS KC, MAX($(V 'MEISYO1')) AS NM FROM T_KOMOKU GROUP BY LTRIM(RTRIM(KOMOKU_CD))").Rows) { $knm[[string]$r.KC] = [string]$r.NM }
    function Z($v) { if ($null -eq $v -or $v -is [DBNull]) { return [decimal]0 } else { return [decimal]$v } }
    $nOk = 0; $nBad = 0; $nFree = 0; $sumBad = [decimal]0
    if ($oth.Count -eq 0) { W '  便潜血以外のオプションはありません。' }
    foreach ($r in $oth) {
        $notDantai = (Z $r.A1) + (Z $r.A3) + (Z $r.A4)
        $mark = '  '
        if ($notDantai -ne 0) { $mark = '★'; $nBad += [int]$r.N; $sumBad += $notDantai * [int]$r.N }
        elseif ((Z $r.A2) -eq 0 -and (Z $r.A5) -eq 0) { $mark = '☆'; $nFree += [int]$r.N }
        else { $nOk += [int]$r.N }
        $kc = [string]$r.KC
        W ("  {0} {1,-4} {2,-8} {3,-22} 健保 {4,6} / 団体 {5,6} / 個人 {6,6} / 代行 {7,6} / 合計 {8,6}  × {9,3} 件 (事業所 {10})  追加削除 {11}" -f $mark, [string]$r.CCD, $kc, $(if ($knm.ContainsKey($kc)) { $knm[$kc] } else { '' }), (S $r.A1), (S $r.A2), (S $r.A3), (S $r.A4), (S $r.A5), [int]$r.N, [int]$r.ND, [string]$r.AD)
    }
    W ("  → 団体の欄だけ: {0} 件 / ★健保・個人・代行に金額あり: {1} 件 (その金額の合計 {2} 円) / ☆0 円: {3} 件" -f $nOk, $nBad, (S $sumBad), $nFree)

    # ---- 7. 便潜血を実際に出した人と、請求の突き合わせ ----
    W ''
    W '--- 7. ★便潜血の結果が入っている人と、便潜血の請求 (全コース) ---'
    W '  結果 = 便潜血1回目・2回目 (069245・069246) のどちらかに結果が入っている / 枠 = その検査の枠が予約に付いている'
    W '  請求 = 料金明細の便潜血のオプション (OP0009 など) の合計。「行なし」はオプションの行そのものがない'
    $mx = @((Invoke-DbQuery $conn @"
SELECT $(V 's.COURSE_CD') AS CCD, $(V 's.DANTAI_CD1') AS DCD, $(V 'd.MEISYO1') AS DNM, ISNULL(r1.GOUKEI, 0) AS CFEE,
       CASE WHEN kr.PK_SEQ IS NOT NULL THEN 1 ELSE 0 END AS HASRES,
       CASE WHEN kf.PK_SEQ IS NOT NULL THEN 1 ELSE 0 END AS HASFRM,
       CASE WHEN ob.PK_SEQ IS NULL THEN -1 ELSE ob.AMT END AS AMT,
       COUNT(*) AS N
FROM T_KENSIN s
     LEFT JOIN M_DANTAI d ON d.DANTAI_CD1 = s.DANTAI_CD1
     LEFT JOIN T_RYOUKIN r1 ON r1.PK_SEQ = s.PK_SEQ AND r1.REN = 1
     LEFT JOIN (SELECT DISTINCT k.PK_SEQ FROM T_KENSA k WHERE LTRIM(RTRIM(k.KOMOKU_CD)) IN ('069245', '069246') AND LTRIM(RTRIM(ISNULL(CONVERT(nvarchar(100), k.KEKKA), N''))) <> N'') kr ON kr.PK_SEQ = s.PK_SEQ
     LEFT JOIN (SELECT DISTINCT k.PK_SEQ FROM T_KENSA k WHERE LTRIM(RTRIM(k.KOMOKU_CD)) IN ('069245', '069246')) kf ON kf.PK_SEQ = s.PK_SEQ
     LEFT JOIN (SELECT r.PK_SEQ, SUM(ISNULL(r.GOUKEI, 0)) AS AMT FROM T_RYOUKIN r WHERE r.REN BETWEEN 2 AND 98 AND LTRIM(RTRIM(r.KOMOKU_CD)) LIKE 'OP%' AND LTRIM(RTRIM(r.KOMOKU_CD)) IN ($BENSQL) GROUP BY r.PK_SEQ) ob ON ob.PK_SEQ = s.PK_SEQ
WHERE $WHO
GROUP BY $(V 's.COURSE_CD'), $(V 's.DANTAI_CD1'), $(V 'd.MEISYO1'), ISNULL(r1.GOUKEI, 0),
         CASE WHEN kr.PK_SEQ IS NOT NULL THEN 1 ELSE 0 END, CASE WHEN kf.PK_SEQ IS NOT NULL THEN 1 ELSE 0 END, CASE WHEN ob.PK_SEQ IS NULL THEN -1 ELSE ob.AMT END
ORDER BY 1, 2
"@ $PF).Rows)
    function AmtText($v) { $x = [decimal]$v; if ($x -lt 0) { return '行なし' } else { return ((S $x) + ' 円') } }
    W '  [コースごと]  結果あり / 結果なし(枠あり) / 枠なし  ×  請求'
    foreach ($g in ($mx | Group-Object CCD | Sort-Object Name)) {
        $parts = @($g.Group | Group-Object { '{0}|{1}|{2}' -f [int]$_.HASRES, [int]$_.HASFRM, [decimal]$_.AMT } | Sort-Object Name -Descending | ForEach-Object {
            $f = $_.Group[0]; $n = 0; foreach ($x in $_.Group) { $n += [int]$x.N }
            $st = $(if ([int]$f.HASRES -eq 1) { '結果あり' } elseif ([int]$f.HASFRM -eq 1) { '結果なし(枠あり)' } else { '枠なし' })
            '{0}・請求 {1}: {2} 人' -f $st, (AmtText $f.AMT), $n
        })
        W ("    {0,-4} {1}" -f $g.Name, ($parts -join ' / '))
    }
    W '  [請求もれの候補]  便潜血の結果が入っているのに、便潜血の請求が 0 円か行なし (コースの料金に便潜血が入っていないコース)'
    W ("    対象: {0}、および B のうちコースの料金が 9,900 円 (便なしの料金) の人" -f ($extraList -join '・'))
    $nMiss = 0
    foreach ($r in $mx) {
        $isExtra = (($extraList -contains [string]$r.CCD) -or ([string]$r.CCD -eq 'B' -and [decimal]$r.CFEE -eq 9900))
        if ($isExtra -and [int]$r.HASRES -eq 1 -and [decimal]$r.AMT -le 0) {
            $nMiss += [int]$r.N
            W ("    ★ {0,-4} {1,-10} {2,3} 人  請求 {3}  コースの料金 {4}  {5}" -f [string]$r.CCD, [string]$r.DCD, [int]$r.N, (AmtText $r.AMT), (S ([decimal]$r.CFEE)), [string]$r.DNM)
        }
    }
    W ("    → {0} 人 / 1 人 {1} 円とすると {2} 円" -f $nMiss, (S $Price), (S ([decimal]$nMiss * $Price)))
    W '  [二重請求の候補]  コースの料金に便潜血が入っているコース (A、B の 12,430 円、F) なのに、便潜血のオプションに金額がある'
    $nDup = 0
    foreach ($r in $mx) {
        $incl = (([string]$r.CCD -eq 'A') -or ([string]$r.CCD -eq 'F') -or ([string]$r.CCD -eq 'B' -and [decimal]$r.CFEE -ne 9900))
        if ($incl -and [decimal]$r.AMT -gt 0) {
            $nDup += [int]$r.N
            W ("    ★ {0,-4} {1,-10} {2,3} 人  請求 {3}  コースの料金 {4}  {5}" -f [string]$r.CCD, [string]$r.DCD, [int]$r.N, (AmtText $r.AMT), (S ([decimal]$r.CFEE)), [string]$r.DNM)
        }
    }
    if ($nDup -eq 0) { W '    ありません。' }
    W '  [出していないのに請求の候補]  便潜血の請求に金額があるのに、結果が入っていない (結果の入力がまだのこともある)'
    $nNoRes = 0
    foreach ($r in $mx) {
        if ([decimal]$r.AMT -gt 0 -and [int]$r.HASRES -eq 0) {
            $nNoRes += [int]$r.N
            W ("    ☆ {0,-4} {1,-10} {2,3} 人  請求 {3}  {4}  {5}" -f [string]$r.CCD, [string]$r.DCD, [int]$r.N, (AmtText $r.AMT), $(if ([int]$r.HASFRM -eq 1) { '枠あり' } else { '枠なし' }), [string]$r.DNM)
        }
    }
    if ($nNoRes -eq 0) { W '    ありません。' }

    # 上の候補の人を、氏名入りで out のファイルに出す (院内で確かめる用。画面とメモ帳には氏名を出さない)
    $cand = @((Invoke-DbQuery $conn @"
SELECT $(V 's.COURSE_CD') AS CCD, $(V 's.DANTAI_CD1') AS DCD, $(V 'd.MEISYO1') AS DNM, $(V 's.D_KENSIN') AS DK, s.UKE_NO_KENSA AS UKE,
       LTRIM(RTRIM(ISNULL(g.KANJI_SIMEI, N''))) AS NAME, ISNULL(r1.GOUKEI, 0) AS CFEE,
       CASE WHEN kr.PK_SEQ IS NOT NULL THEN 1 ELSE 0 END AS HASRES,
       CASE WHEN ob.PK_SEQ IS NULL THEN -1 ELSE ob.AMT END AS AMT
FROM T_KENSIN s
     LEFT JOIN M_DANTAI d ON d.DANTAI_CD1 = s.DANTAI_CD1
     LEFT JOIN T_KOJIN1 g ON g.KOJIN_ID = s.KOJIN_ID
     LEFT JOIN T_RYOUKIN r1 ON r1.PK_SEQ = s.PK_SEQ AND r1.REN = 1
     LEFT JOIN (SELECT DISTINCT k.PK_SEQ FROM T_KENSA k WHERE LTRIM(RTRIM(k.KOMOKU_CD)) IN ('069245', '069246') AND LTRIM(RTRIM(ISNULL(CONVERT(nvarchar(100), k.KEKKA), N''))) <> N'') kr ON kr.PK_SEQ = s.PK_SEQ
     LEFT JOIN (SELECT r.PK_SEQ, SUM(ISNULL(r.GOUKEI, 0)) AS AMT FROM T_RYOUKIN r WHERE r.REN BETWEEN 2 AND 98 AND LTRIM(RTRIM(r.KOMOKU_CD)) LIKE 'OP%' AND LTRIM(RTRIM(r.KOMOKU_CD)) IN ($BENSQL) GROUP BY r.PK_SEQ) ob ON ob.PK_SEQ = s.PK_SEQ
WHERE $WHO
ORDER BY s.DANTAI_CD1, s.D_KENSIN, s.UKE_NO_KENSA
"@ $PF).Rows)
    $named = New-Object System.Collections.Generic.List[object]
    foreach ($r in $cand) {
        $ccd = [string]$r.CCD; $cfee = [decimal]$r.CFEE; $amt = [decimal]$r.AMT
        $kind = ''
        if ((($extraList -contains $ccd) -or ($ccd -eq 'B' -and $cfee -eq 9900)) -and [int]$r.HASRES -eq 1 -and $amt -le 0) { $kind = '請求もれの候補' }
        elseif ((($ccd -eq 'A') -or ($ccd -eq 'F') -or ($ccd -eq 'B' -and $cfee -ne 9900)) -and $amt -gt 0) { $kind = '二重請求の候補' }
        if ($kind -eq '') { continue }
        $named.Add([pscustomobject]@{ '区分' = $kind; '事業所コード' = [string]$r.DCD; '事業所名' = [string]$r.DNM; '受診日' = [string]$r.DK; '受付番号' = [string]$r.UKE; '氏名' = [string]$r.NAME; 'コース' = $ccd; 'コースの料金' = $cfee; '便潜血の請求' = $(if ($amt -lt 0) { '行なし' } else { [string]$amt }) })
    }
    $OutDir = Join-Path $Here 'out'
    if (-not (Test-Path $OutDir)) { [void](New-Item -ItemType Directory -Path $OutDir) }
    $fileWho = Join-Path $OutDir ("便潜血_確かめる人_{0}.csv" -f (Get-Date -Format 'yyyyMMdd_HHmmss'))
    $named | Export-Csv -Path $fileWho -NoTypeInformation -Encoding UTF8
    W ''
    W ("  上の候補 {0} 人の氏名入りの一覧 (院内だけ。チャットやメールに貼らない): {1}" -f $named.Count, $fileWho)
}
finally { $conn.Close() }

W ''
W '=== 読み方 ==='
W '  3 が、申込があったのに 0 円のままになっている便潜血の候補です (一覧表の ※2: 申込があれば別途請求)。'
W '  4 で、はまゆう会の B が 9,900 円、ほかが 12,430 円になっているか、便なしの人に便潜血が付いていないかを見ます。'
W '  6 の ★ は、事業所負担のはずのオプションが、健保・個人・代行の欄に入っているものです。☆ は 0 円のオプションです。'
W '  ★氏名は出していません。このまま貼って大丈夫です。'
Save-Out
