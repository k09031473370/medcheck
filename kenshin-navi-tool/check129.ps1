<#
  新島の東京土建のコース (E・E2・F・F2) の、料金の登録と、今年の予約に入っている料金を調べる (check129.ps1)
  check129.bat をダブルクリックすると実行され、結果 r_check129.txt がメモ帳で開きます。
  DBは読むだけ (SELECT のみ)。氏名は出さない (事業所名・コース名・金額・人数だけ)。

  受診者 = 期間 (既定 2026/11/22〜24) の予約のうち、取消でなく、受付番号が 1〜999 の人 (check124〜128 と同じ)。
  一覧表 (新島 検査項目一覧表 2026年) の事業所への請求額:
    E  東京土建 39 歳以下   加入者 無料 / 未加入者 8,381 円
    F  東京土建 40〜74 歳   加入者 無料 / 未加入者 9,604 円
    F2 は「東京土建 40〜74 歳 (未加入)」(2026/12/15 事務員さんの回答)。E2 は 39 歳以下の未加入と思われる (この調査で名前を確かめる)。
  見るもの:
    1. コースの登録 (T_COURSE1): 名前・略称・健診種別・結果票が、新島の事業所でそろっているか
    2. コースの料金の登録 (T_COURSE3): 金額の組み合わせごとの事業所の数
    3. 今年の受診者 (氏名なし): コース × 事業所ごとの人数、年齢、保険者番号、コースの料金 (料金明細の連番 1)
    4. 予約に入っている料金と、登録の料金の食い違い
    5. 一覧表との比べ: 団体料金 (事業所への請求) が、E・F は 0 円、E2 は 8,381 円、F2 は 9,604 円になっているか
#>
[CmdletBinding()]
param(
    [string]$From = '2026/11/22',
    [string]$To = '2026/11/24',
    [int]$MaxUke = 999,
    [string]$Codes = 'E,E2,F,F2',
    [string]$Expect = 'E=0,E2=8381,F=0,F2=9604',
    [string]$ConnFile = '\\KNSV\KenshinNavi\SQLSV\SQLServerConnect.txt',
    [string]$ConnectionString
)
$ErrorActionPreference = 'Stop'
$Here = $PSScriptRoot
if (-not $Here) { $Here = Split-Path -Parent $MyInvocation.MyCommand.Path }
$out = Join-Path $Here 'r_check129.txt'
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
$codeList = @(($Codes -split '[,、\s]+') | ForEach-Object { $_.Trim().ToUpper() } | Where-Object { $_ -ne '' })
foreach ($c in $codeList) { if ($c -notmatch '^[A-Z0-9]{1,10}$') { throw "コースの記号は英数字で: $c" } }
$codeLit = "'" + ($codeList -join "','") + "'"
$want = @{}
foreach ($e in (($Expect -split '[,、\s]+') | Where-Object { $_ -match '=' })) { $kv = $e -split '='; $want[$kv[0].Trim().ToUpper()] = [decimal]$kv[1] }

function V([string]$expr) { return "LTRIM(RTRIM(ISNULL(CONVERT(nvarchar(100), $expr), N'')))" }
function S($v) {
    if ($null -eq $v -or $v -is [DBNull]) { return '(空)' }
    if ($v -is [decimal] -or $v -is [double] -or $v -is [single]) { $x = [decimal]$v; if ($x -eq [math]::Floor($x)) { return ('{0:N0}' -f $x) } else { return [string]$x } }
    $t = ([string]$v).Trim()
    if ($t -eq '') { return '(空)' }
    return $t
}
function Z($v) { if ($null -eq $v -or $v -is [DBNull]) { return [decimal]0 } else { return [decimal]$v } }
function Yen($v) { return ('{0:N0}' -f [decimal]$v) }
$WHO = "s.F_TORIKESI = 0 AND s.D_KENSIN BETWEEN @f AND @t AND ISNULL(s.UKE_NO_KENSA, 0) BETWEEN 1 AND $MaxUke"
$NIIJIMA_D = "SELECT DISTINCT s.DANTAI_CD1 FROM T_KENSIN s WHERE $WHO"
$PF = @{ f = $From; t = $To }
$FEE = @('KENPO_RYOUKIN', 'DANTAI_RYOUKIN', 'KOJIN_RYOUKIN', 'DAIKOU_RYOUKIN', 'SONOTA_RYOUKIN')
$FEEJ = @{ KENPO_RYOUKIN = '健保'; DANTAI_RYOUKIN = '団体'; KOJIN_RYOUKIN = '個人'; DAIKOU_RYOUKIN = '代行'; SONOTA_RYOUKIN = 'その他' }

W ("=== 新島の東京土建のコース ({0}) の料金の調べ ({1}〜{2} の受診者)  {3} ===" -f ($codeList -join '・'), $From, $To, (Get-Date -Format 'yyyy/MM/dd HH:mm'))
W '  ★氏名は出していません。DBは読むだけ。'
W ("  一覧表の事業所への請求額 (団体料金) の見込み: {0}" -f ((@($codeList | Where-Object { $want.ContainsKey($_) } | ForEach-Object { '{0} = {1} 円' -f $_, (Yen $want[$_]) })) -join ' / '))

$conn = Open-Db
try {
    # ---- 1. コースの登録 ----
    W ''
    W '--- 1. コースの登録 (T_COURSE1): 新島の事業所で、名前・略称・健診種別・結果票がそろっているか ---'
    $reg = @((Invoke-DbQuery $conn @"
SELECT $(V 'c.COURSE_CD') AS CCD, $(V 'c.DANTAI_CD1') AS DCD, $(V 'd.MEISYO1') AS DNM, $(V 'c.MEISYO') AS NM, $(V 'c.MEISYO_RYAKUSYO') AS RK,
       $(V 'c.KENSIN_SYUBETU') AS SY, $(V 'c.TYOHYO') AS TY,
       (SELECT COUNT(*) FROM T_KENSIN s WHERE $WHO AND s.DANTAI_CD1 = c.DANTAI_CD1 AND s.COURSE_CD = c.COURSE_CD) AS N
FROM T_COURSE1 c LEFT JOIN M_DANTAI d ON d.DANTAI_CD1 = c.DANTAI_CD1
WHERE $(V 'c.COURSE_CD') IN ($codeLit) AND c.DANTAI_CD1 IN ($NIIJIMA_D)
ORDER BY c.COURSE_CD, c.DANTAI_CD1
"@ $PF).Rows)
    foreach ($cc in $codeList) {
        $mine = @($reg | Where-Object { [string]$_.CCD -eq $cc })
        if ($mine.Count -eq 0) { W ("  {0,-3} 新島の事業所に登録がありません。" -f $cc); continue }
        $grp = @($mine | Group-Object { '{0} / 略称 {1} / 種別 {2} / 結果票 {3}' -f (S $_.NM), (S $_.RK), (S $_.SY), (S $_.TY) } | Sort-Object Count -Descending)
        W ("  {0,-3} 登録している新島の事業所 {1} か所 / 登録の形 {2} 通り{3}" -f $cc, $mine.Count, $grp.Count, $(if ($grp.Count -gt 1) { '  ★そろっていない' } else { '' }))
        foreach ($g in $grp) {
            $np = 0; foreach ($x in $g.Group) { $np += [int]$x.N }
            W ("        {0}  … 事業所 {1} か所 (今年の受診者 {2} 人)" -f $g.Name, $g.Count, $np)
            if ($grp.Count -gt 1 -and $g.Count -le 6) { W ('            ' + (($g.Group | ForEach-Object { S $_.DNM }) -join '、')) }
        }
    }

    # ---- 2. コースの料金の登録 ----
    W ''
    W '--- 2. コースの料金の登録 (T_COURSE3): 金額の組み合わせごとの事業所の数 ---'
    $c3cols = @((Invoke-DbQuery $conn "SELECT COLUMN_NAME AS C FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'T_COURSE3' ORDER BY ORDINAL_POSITION").Rows | ForEach-Object { [string]$_.C })
    $feeCols = @($FEE | Where-Object { $c3cols -contains $_ })
    $moneyCols = @($c3cols | Where-Object { $_ -match 'RYOUKIN|JOUGEN' })
    if ($feeCols.Count -eq 0) { W ('  ★T_COURSE3 に料金の欄 (KENPO_RYOUKIN など) が見つかりません。欄: ' + ($c3cols -join ', ')) }
    function Lbl([string]$col) { if ($FEEJ.ContainsKey($col)) { return $FEEJ[$col] } else { return $col } }
    $c3 = @((Invoke-DbQuery $conn @"
SELECT x.*, $(V 'd.MEISYO1') AS X_DNM,
       (SELECT COUNT(*) FROM T_KENSIN s WHERE $WHO AND s.DANTAI_CD1 = x.DANTAI_CD1 AND s.COURSE_CD = x.COURSE_CD) AS X_N
FROM T_COURSE3 x LEFT JOIN M_DANTAI d ON d.DANTAI_CD1 = x.DANTAI_CD1
WHERE $(V 'x.COURSE_CD') IN ($codeLit) AND x.DANTAI_CD1 IN ($NIIJIMA_D)
ORDER BY x.COURSE_CD, x.DANTAI_CD1
"@ $PF).Rows)
    $regFee = @{}
    foreach ($r in $c3) { $regFee[('{0}|{1}' -f ([string]$r.DANTAI_CD1).Trim(), ([string]$r.COURSE_CD).Trim().ToUpper())] = $r }
    foreach ($cc in $codeList) {
        $mine = @($c3 | Where-Object { ([string]$_.COURSE_CD).Trim().ToUpper() -eq $cc })
        if ($mine.Count -eq 0) { W ("  {0,-3} 料金の登録がありません。" -f $cc); continue }
        $grp = @($mine | Group-Object { $row = $_; (($moneyCols | ForEach-Object { '{0} {1}' -f (Lbl $_), (S $row.$_) }) -join ' / ') } | Sort-Object Count -Descending)
        W ("  {0,-3} 料金を登録している新島の事業所 {1} か所 / 金額の組み合わせ {2} 通り{3}" -f $cc, $mine.Count, $grp.Count, $(if ($grp.Count -gt 1) { '  ★そろっていない' } else { '' }))
        foreach ($g in $grp) {
            $np = 0; foreach ($x in $g.Group) { $np += [int]$x.X_N }
            W ("        {0}  … 事業所 {1} か所 (今年の受診者 {2} 人)" -f $g.Name, $g.Count, $np)
            if ($grp.Count -gt 1 -and $g.Count -le 6) { W ('            ' + (($g.Group | ForEach-Object { S $_.X_DNM }) -join '、')) }
        }
        if ($want.ContainsKey($cc) -and ($feeCols -contains 'DANTAI_RYOUKIN')) {
            $bad = @($mine | Where-Object { (Z $_.DANTAI_RYOUKIN) -ne $want[$cc] })
            if ($bad.Count -eq 0) { W ("        → 団体料金は、全部の事業所で一覧表どおり ({0} 円)。" -f (Yen $want[$cc])) }
            else { W ("        ★団体料金が一覧表 ({0} 円) と違う事業所: {1} か所" -f (Yen $want[$cc]), $bad.Count) }
        }
    }

    # ---- 3. 今年の受診者 ----
    W ''
    W '--- 3. 今年の受診者 (氏名なし): コース × 事業所ごとの人数と、コースの料金 (料金明細の連番 1) ---'
    $ageCol = @((Invoke-DbQuery $conn "SELECT COLUMN_NAME AS C FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'T_KENSIN' AND COLUMN_NAME LIKE '%NENREI%' ORDER BY ORDINAL_POSITION").Rows | ForEach-Object { [string]$_.C } | Select-Object -First 1)
    $ageSel = $(if ($ageCol.Count -gt 0) { V ('s.[' + $ageCol[0] + ']') } else { "N''" })
    $people = @((Invoke-DbQuery $conn @"
SELECT s.PK_SEQ AS PK, $(V 's.COURSE_CD') AS CCD, $(V 's.DANTAI_CD1') AS DCD, $(V 'd.MEISYO1') AS DNM, $(V 's.T_KENPO_HOKENSYANO') AS HK, $ageSel AS AGE,
       r.KENPO_RYOUKIN AS KENPO_RYOUKIN, r.DANTAI_RYOUKIN AS DANTAI_RYOUKIN, r.KOJIN_RYOUKIN AS KOJIN_RYOUKIN, r.DAIKOU_RYOUKIN AS DAIKOU_RYOUKIN, r.SONOTA_RYOUKIN AS SONOTA_RYOUKIN,
       r.GOUKEI AS GOUKEI, CASE WHEN r.PK_SEQ IS NULL THEN 0 ELSE 1 END AS HAS1
FROM T_KENSIN s
     LEFT JOIN M_DANTAI d ON d.DANTAI_CD1 = s.DANTAI_CD1
     LEFT JOIN T_RYOUKIN r ON r.PK_SEQ = s.PK_SEQ AND r.REN = 1
WHERE $WHO AND $(V 's.COURSE_CD') IN ($codeLit)
ORDER BY s.COURSE_CD, s.DANTAI_CD1, s.PK_SEQ
"@ $PF).Rows)
    W ("  受診者: {0} 人{1}" -f $people.Count, $(if ($ageCol.Count -gt 0) { '  (年齢は T_KENSIN.' + $ageCol[0] + '。空のこともある)' } else { '  (年齢の欄が見つからないので、年齢は出していません)' }))
    function FeeText($r) { return ((@('KENPO_RYOUKIN', 'DANTAI_RYOUKIN', 'KOJIN_RYOUKIN', 'DAIKOU_RYOUKIN') | ForEach-Object { '{0} {1}' -f $FEEJ[$_], (Yen (Z $r.$_)) }) -join ' / ') + ' / 合計 ' + (Yen (Z $r.GOUKEI)) }
    foreach ($cc in $codeList) {
        $mine = @($people | Where-Object { [string]$_.CCD -eq $cc })
        W ("  [{0}] {1} 人" -f $cc, $mine.Count)
        foreach ($g in ($mine | Group-Object { [string]$_.DCD })) {
            $ages = @($g.Group | ForEach-Object { [string]$_.AGE } | Where-Object { $_ -match '^\d+$' } | ForEach-Object { [int]$_ } | Sort-Object)
            $ageText = $(if ($ages.Count -eq 0) { '年齢 (空)' } elseif ($ages[0] -eq $ages[-1]) { '年齢 {0}' -f $ages[0] } else { '年齢 {0}〜{1}' -f $ages[0], $ages[-1] })
            $hk = @($g.Group | Group-Object { S $_.HK } | ForEach-Object { '{0} × {1}' -f $_.Name, $_.Count }) -join '、'
            W ("    {0,-10} {1,2} 人  {2}  保険者番号 {3}  {4}" -f $g.Name, $g.Count, $ageText, $hk, (S $g.Group[0].DNM))
            foreach ($fg in ($g.Group | Group-Object { if ([int]$_.HAS1 -eq 0) { '(料金明細の連番 1 がない)' } else { FeeText $_ } })) { W ("                 {0}  × {1} 人" -f $fg.Name, $fg.Count) }
        }
    }

    # ---- 4. 予約の料金と登録の料金 ----
    W ''
    W '--- 4. 予約に入っている料金 (料金明細の連番 1) と、登録の料金 (T_COURSE3) の食い違い ---'
    $diffN = 0
    foreach ($p in $people) {
        $key = '{0}|{1}' -f [string]$p.DCD, [string]$p.CCD
        if ([int]$p.HAS1 -eq 0) { $diffN++; W ("  ★{0} {1}: 料金明細の連番 1 がない" -f [string]$p.CCD, (S $p.DNM)); continue }
        if (-not $regFee.ContainsKey($key)) { $diffN++; W ("  ★{0} {1}: 料金の登録がない (予約: {2})" -f [string]$p.CCD, (S $p.DNM), (FeeText $p)); continue }
        $rf = $regFee[$key]
        $dd = @($feeCols | Where-Object { (Z $p.$_) -ne (Z $rf.$_) } | ForEach-Object { '{0} 予約 {1} / 登録 {2}' -f $FEEJ[$_], (Yen (Z $p.$_)), (Yen (Z $rf.$_)) })
        if ($dd.Count -gt 0) { $diffN++; W ("  ★{0} {1}: {2}" -f [string]$p.CCD, (S $p.DNM), ($dd -join '、')) }
    }
    if ($diffN -eq 0) { W '  食い違いはありません (全員、予約の料金が登録の料金と同じ)。' } else { W ("  → 食い違い {0} 人" -f $diffN) }

    # ---- 5. 一覧表との比べ ----
    W ''
    W '--- 5. 一覧表との比べ: 予約に入っている団体料金 (事業所への請求) ---'
    foreach ($cc in $codeList) {
        $mine = @($people | Where-Object { [string]$_.CCD -eq $cc -and [int]$_.HAS1 -eq 1 })
        if ($mine.Count -eq 0) { W ("  {0,-3} 今年の受診者なし" -f $cc); continue }
        if (-not $want.ContainsKey($cc)) { W ("  {0,-3} {1} 人 (一覧表の金額の見込みなし)" -f $cc, $mine.Count); continue }
        $bad = @($mine | Where-Object { (Z $_.DANTAI_RYOUKIN) -ne $want[$cc] })
        if ($bad.Count -eq 0) { W ("  {0,-3} {1} 人とも、団体料金は一覧表どおり ({2} 円)。" -f $cc, $mine.Count, (Yen $want[$cc])) }
        else {
            W ("  ★{0,-3} {1} 人のうち {2} 人が、団体料金が一覧表 ({3} 円) と違う" -f $cc, $mine.Count, $bad.Count, (Yen $want[$cc]))
            foreach ($g in ($bad | Group-Object { '{0}  団体 {1}' -f (S $_.DNM), (Yen (Z $_.DANTAI_RYOUKIN)) })) { W ("        {0}  × {1} 人" -f $g.Name, $g.Count) }
        }
    }
    $tot = [decimal]0; foreach ($p in $people) { $tot += (Z $p.DANTAI_RYOUKIN) }
    W ("  今年の東京土建のコースの、事業所への請求 (団体料金) の合計: {0} 円 ({1} 人)" -f (Yen $tot), $people.Count)
}
finally { $conn.Close() }

W ''
W '=== 読み方 ==='
W '  1・2 の「★そろっていない」は、事業所によって登録が違うところです。今年の受診者がいる事業所の分が大事です。'
W '  4 は、予約したあとで登録が変わった、または予約の料金を手で直した人です。'
W '  5 は、加入者 (E・F) は事業所への請求 0 円、未加入者 (E2・F2) は 8,381 円・9,604 円、という一覧表との比べです。'
W '  ★氏名は出していません。このまま貼って大丈夫です。'
Save-Out
