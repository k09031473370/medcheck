<#
  新島のコース AA (協会けんぽの若年の健診。今年 4 人) の詳細を調べる (check127.ps1)
  check127.bat をダブルクリックすると実行され、結果 r_check127.txt がメモ帳で開きます。
  DBは読むだけ (SELECT のみ)。氏名は出さない (事業所名・コース名・金額・件数だけ)。

  受診者 = 期間 (既定 2026/11/22〜24) の予約のうち、取消でなく、受付番号が 1〜999 の人 (check124〜126 と同じ)。
  見るもの:
    1. コースの登録 (T_COURSE1): AA を登録している事業所と、名前・略称・健診種別・結果票などが事業所でそろっているか
    2. コースの料金 (T_COURSE3): 健保・団体・個人・代行の料金が事業所でそろっているか
    3. コースに入っている検査項目 (T_COURSE2): 事業所でそろっているか、中身、A との違い
    4. 今年の AA の受診者 (氏名なし): 事業所・年齢・本人/家族・保険者番号・料金明細
    5. 今年の予約に実際に付いている検査項目 (T_KENSA): AA と A の違い
    6. AA に登録されているオプション (M_OPTION)
    7. 過去の AA の予約 (年ごと)
    8. 前回値の引き継ぎ: 予約に健診種別が写してあるか (A・AA・C・D)
#>
[CmdletBinding()]
param(
    [string]$From = '2026/11/22',
    [string]$To = '2026/11/24',
    [int]$MaxUke = 999,
    [string]$Code = 'AA',
    [string]$Compare = 'A',
    [string]$ConnFile = '\\KNSV\KenshinNavi\SQLSV\SQLServerConnect.txt',
    [string]$ConnectionString
)
$ErrorActionPreference = 'Stop'
$Here = $PSScriptRoot
if (-not $Here) { $Here = Split-Path -Parent $MyInvocation.MyCommand.Path }
$out = Join-Path $Here 'r_check127.txt'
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
$Code = $Code.Trim().ToUpper(); $Compare = $Compare.Trim().ToUpper()
if ($Code -notmatch '^[A-Z0-9]{1,10}$' -or $Compare -notmatch '^[A-Z0-9]{1,10}$') { throw "コースの記号は英数字で: $Code / $Compare" }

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
$PC = @{ f = $From; t = $To; cc = $Code }

# 表の行を、欄ごとに「全部同じ」か「違いあり」かに分けて書く。$njCol = 新島の事業所なら 1 の欄
function Show-Values($rows, [string[]]$cols, [string]$njCol) {
    $same = New-Object System.Collections.Generic.List[string]
    $diffLines = New-Object System.Collections.Generic.List[string]
    foreach ($col in $cols) {
        $grp = @($rows | Group-Object { S $_.$col })
        if ($grp.Count -le 1) { $same.Add(('{0}={1}' -f $col, $(if ($grp.Count -eq 1) { $grp[0].Name } else { '' }))); continue }
        if ($grp.Count -gt 12) { $diffLines.Add(("    {0}: 値が {1} 種類 (日時や連番のような欄と思われるので省略)" -f $col, $grp.Count)); continue }
        $parts = @($grp | Sort-Object Count -Descending | ForEach-Object {
            $nj = @($_.Group | Where-Object { [int]$_.$njCol -eq 1 }).Count
            '{0} (新島 {1}・ほか {2})' -f $_.Name, $nj, ($_.Count - $nj)
        })
        $diffLines.Add(("  ★{0}: {1}" -f $col, ($parts -join ' / ')))
    }
    W '  [事業所によって値が違う欄]'
    if ($diffLines.Count -eq 0) { W '    ありません (全部の事業所で同じ)。' } else { foreach ($l in $diffLines) { W $l } }
    W '  [全部の事業所で同じ欄]'
    $buf = ''
    foreach ($x in $same) {
        if (($buf.Length + $x.Length) -gt 100) { W ('    ' + $buf); $buf = '' }
        $buf += $(if ($buf -eq '') { '' } else { ', ' }) + $x
    }
    if ($buf -ne '') { W ('    ' + $buf) }
}

W ("=== コース {0} の詳細 ({1}〜{2} の新島の受診者)  {3} ===" -f $Code, $From, $To, (Get-Date -Format 'yyyy/MM/dd HH:mm'))
W '  ★氏名は出していません。DBは読むだけ。'

$conn = Open-Db
try {
    $kname = @{}
    foreach ($r in (Invoke-DbQuery $conn "SELECT LTRIM(RTRIM(KOMOKU_CD)) AS KC, MAX($(V 'MEISYO1')) AS NM FROM T_KOMOKU GROUP BY LTRIM(RTRIM(KOMOKU_CD))").Rows) { $kname[[string]$r.KC] = [string]$r.NM }
    function KN([string]$kc) { if ($kname.ContainsKey($kc)) { return $kname[$kc] } else { return '' } }

    # ---- 1. コースの登録 ----
    W ''
    W ("--- 1. コース {0} の登録 (T_COURSE1) ---" -f $Code)
    $dt1 = Invoke-DbQuery $conn @"
SELECT c.*, $(V 'd.MEISYO1') AS X_DNM,
       CASE WHEN c.DANTAI_CD1 IN ($NIIJIMA_D) THEN 1 ELSE 0 END AS X_NJ,
       (SELECT COUNT(*) FROM T_KENSIN s WHERE $WHO AND s.DANTAI_CD1 = c.DANTAI_CD1 AND s.COURSE_CD = c.COURSE_CD) AS X_N
FROM T_COURSE1 c LEFT JOIN M_DANTAI d ON d.DANTAI_CD1 = c.DANTAI_CD1
WHERE $(V 'c.COURSE_CD') = @cc
ORDER BY c.DANTAI_CD1
"@ $PC
    $reg = @($dt1.Rows)
    if ($reg.Count -eq 0) { W ("  コース {0} を登録している事業所がありません。" -f $Code); Save-Out; return }
    $regNj = @($reg | Where-Object { [int]$_.X_NJ -eq 1 })
    W ("  登録している事業所: {0} か所 (うち新島の事業所 {1} か所)" -f $reg.Count, $regNj.Count)
    W '  [新島の事業所の登録]  事業所CD / 今年の人数 / 名前 / 略称 / 健診種別 / 結果票 / 事業所名'
    foreach ($r in $regNj) {
        W ("    {0,-10} {1,3}人  {2} / {3} / 種別 {4} / 結果票 {5} / {6}" -f (S $r.DANTAI_CD1), [int]$r.X_N, (S $r.MEISYO), (S $r.MEISYO_RYAKUSYO), (S $r.KENSIN_SYUBETU), (S $r.TYOHYO), (S $r.X_DNM))
    }
    $cols1 = @($dt1.Columns | ForEach-Object { $_.ColumnName } | Where-Object { $_ -notin @('DANTAI_CD1', 'COURSE_CD', 'X_DNM', 'X_NJ', 'X_N') })
    Show-Values $reg $cols1 'X_NJ'

    # ---- 2. コースの料金 ----
    W ''
    W ("--- 2. コース {0} の料金 (T_COURSE3) ---" -f $Code)
    $dt3 = Invoke-DbQuery $conn @"
SELECT x.*, $(V 'd.MEISYO1') AS X_DNM,
       CASE WHEN x.DANTAI_CD1 IN ($NIIJIMA_D) THEN 1 ELSE 0 END AS X_NJ,
       (SELECT COUNT(*) FROM T_KENSIN s WHERE $WHO AND s.DANTAI_CD1 = x.DANTAI_CD1 AND s.COURSE_CD = x.COURSE_CD) AS X_N
FROM T_COURSE3 x LEFT JOIN M_DANTAI d ON d.DANTAI_CD1 = x.DANTAI_CD1
WHERE $(V 'x.COURSE_CD') = @cc
ORDER BY x.DANTAI_CD1
"@ $PC
    $fee = @($dt3.Rows)
    if ($fee.Count -eq 0) { W '  料金の登録がありません。' }
    else {
        $cols3 = @($dt3.Columns | ForEach-Object { $_.ColumnName } | Where-Object { $_ -notin @('DANTAI_CD1', 'COURSE_CD', 'X_DNM', 'X_NJ', 'X_N') })
        $money = @($cols3 | Where-Object { $_ -like '*RYOUKIN*' -or $_ -like '*JOUGEN*' })
        W ("  料金を登録している事業所: {0} か所 (うち新島 {1} か所)" -f $fee.Count, @($fee | Where-Object { [int]$_.X_NJ -eq 1 }).Count)
        W '  [新島の事業所の料金]  0 と空の欄は省略'
        foreach ($r in @($fee | Where-Object { [int]$_.X_NJ -eq 1 })) {
            $m = @($money | Where-Object { -not ($r.$_ -is [DBNull]) -and [decimal]$r.$_ -ne 0 } | ForEach-Object { '{0}={1}' -f $_, (S $r.$_) })
            W ("    {0,-10} {1,3}人  {2}  / {3}" -f (S $r.DANTAI_CD1), [int]$r.X_N, $(if ($m.Count -gt 0) { $m -join ', ' } else { '(料金は全部 0)' }), (S $r.X_DNM))
        }
        Show-Values $fee $cols3 'X_NJ'
        $noFee = @($regNj | Where-Object { $dcd = [string]$_.DANTAI_CD1; @($fee | Where-Object { [string]$_.DANTAI_CD1 -eq $dcd }).Count -eq 0 })
        if ($noFee.Count -gt 0) { W ('  ★登録はあるのに料金の登録がない新島の事業所: ' + (($noFee | ForEach-Object { S $_.X_DNM }) -join '、')) }
    }

    # ---- 3. コースに入っている検査項目 ----
    W ''
    W ("--- 3. コース {0} に入っている検査項目 (T_COURSE2) ---" -f $Code)
    $c2 = @((Invoke-DbQuery $conn "SELECT $(V 'x.DANTAI_CD1') AS DCD, $(V 'x.KOMOKU_CD') AS KC, $(V 'x.SET_CD') AS SC FROM T_COURSE2 x WHERE $(V 'x.COURSE_CD') = @cc" (@{ cc = $Code })).Rows)
    if ($c2.Count -eq 0) { W '  検査項目の登録がありません。' }
    else {
        function ItemKey($r) { return ('{0}|{1}' -f [string]$r.KC, [string]$r.SC) }
        function ItemText([string]$key) { $p = $key.Split('|'); return ('{0,-10} {1}{2}' -f $p[0], (KN $p[0]), $(if ($p[1] -ne '') { '  [セット ' + $p[1] + ']' } else { '' })) }
        $sig = @{}; $set = @{}
        foreach ($g in ($c2 | Group-Object DCD)) {
            $keys = @($g.Group | ForEach-Object { ItemKey $_ } | Sort-Object -Unique)
            $set[$g.Name] = $keys; $sig[$g.Name] = ($keys -join ',')
        }
        $njCodes = @($regNj | ForEach-Object { ([string]$_.DANTAI_CD1).Trim() })
        # 手本にする事業所 = 今年の AA の人数がいちばん多い新島の事業所 (いなければ、登録のある最初の事業所)
        $mainD = @($regNj | Sort-Object { [int]$_.X_N } -Descending | ForEach-Object { ([string]$_.DANTAI_CD1).Trim() } | Where-Object { $set.ContainsKey($_) } | Select-Object -First 1)
        if ($mainD.Count -eq 0) { $mainD = @($set.Keys | Sort-Object | Select-Object -First 1) }
        $mainD = [string]$mainD[0]
        $mainName = S (@($reg | Where-Object { ([string]$_.DANTAI_CD1).Trim() -eq $mainD })[0].X_DNM)
        $pat = @($sig.GetEnumerator() | Group-Object Value | Sort-Object Count -Descending)
        W ("  検査項目を登録している事業所: {0} か所 / 中身の種類: {1} 種類" -f $set.Count, $pat.Count)
        $pi = 0
        foreach ($p in $pat) {
            $pi++
            $ds = @($p.Group | ForEach-Object { [string]$_.Key })
            $nj = @($ds | Where-Object { $njCodes -contains $_ }).Count
            $isMain = ($ds -contains $mainD)
            W ("    種類 {0}: {1} 項目 / 事業所 {2} か所 (新島 {3}・ほか {4}){5}" -f $pi, @($set[$ds[0]]).Count, $ds.Count, $nj, ($ds.Count - $nj), $(if ($isMain) { '  ← 下に中身を出した事業所を含む' } else { '' }))
            if (-not $isMain) {
                $plus = @($set[$ds[0]] | Where-Object { $set[$mainD] -notcontains $_ }); $minus = @($set[$mainD] | Where-Object { $set[$ds[0]] -notcontains $_ })
                foreach ($k in $plus) { W ('        ＋多い: ' + (ItemText $k)) }
                foreach ($k in $minus) { W ('        －無い: ' + (ItemText $k)) }
            }
        }
        W ("  [中身]  {0} {1} の {2} ({3} 項目)" -f $mainD, $mainName, $Code, @($set[$mainD]).Count)
        foreach ($k in $set[$mainD]) { W ('    ' + (ItemText $k)) }
        # 比べるコース (A) との違い。同じ事業所の登録どうしで比べる
        $cmp = @((Invoke-DbQuery $conn "SELECT $(V 'x.KOMOKU_CD') AS KC, $(V 'x.SET_CD') AS SC FROM T_COURSE2 x WHERE $(V 'x.COURSE_CD') = @cp AND $(V 'x.DANTAI_CD1') = @d" (@{ cp = $Compare; d = $mainD })).Rows | ForEach-Object { ItemKey $_ } | Sort-Object -Unique)
        W ("  [{0} との違い]  同じ事業所 ({1}) の {0} は {2} 項目" -f $Compare, $mainName, $cmp.Count)
        if ($cmp.Count -eq 0) { W ("    この事業所には {0} の検査項目の登録がありません。" -f $Compare) }
        else {
            $onlyMain = @($set[$mainD] | Where-Object { $cmp -notcontains $_ }); $onlyCmp = @($cmp | Where-Object { $set[$mainD] -notcontains $_ })
            W ("    {0} にだけある: {1} 項目" -f $Code, $onlyMain.Count); foreach ($k in $onlyMain) { W ('        ' + (ItemText $k)) }
            W ("    {0} にだけある: {1} 項目" -f $Compare, $onlyCmp.Count); foreach ($k in $onlyCmp) { W ('        ' + (ItemText $k)) }
        }
    }

    # ---- 4. 今年の受診者 ----
    W ''
    W ("--- 4. 今年のコース {0} の受診者 (氏名なし) と料金明細 ---" -f $Code)
    $ageCol = @((Invoke-DbQuery $conn "SELECT COLUMN_NAME AS C FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'T_KENSIN' AND COLUMN_NAME LIKE '%NENREI%' ORDER BY ORDINAL_POSITION").Rows | ForEach-Object { [string]$_.C } | Select-Object -First 1)
    $ageSel = $(if ($ageCol.Count -gt 0) { V ('s.[' + $ageCol[0] + ']') } else { "N''" })
    $people = @((Invoke-DbQuery $conn @"
SELECT s.PK_SEQ AS PK, $(V 's.D_KENSIN') AS DK, $(V 'd.MEISYO1') AS DNM, $(V 's.T_KENPO_HOKENSYANO') AS HK, $(V 'k2.KENPO_ZOKU') AS Z, $ageSel AS AGE
FROM T_KENSIN s LEFT JOIN M_DANTAI d ON d.DANTAI_CD1 = s.DANTAI_CD1 LEFT JOIN T_KOJIN2 k2 ON k2.KOJIN_ID = s.KOJIN_ID
WHERE $WHO AND $(V 's.COURSE_CD') = @cc
ORDER BY s.D_KENSIN, s.DANTAI_CD1, s.PK_SEQ
"@ $PC).Rows)
    W ("  受診者: {0} 人{1}" -f $people.Count, $(if ($ageCol.Count -gt 0) { '  (年齢は T_KENSIN.' + $ageCol[0] + ')' } else { '  (年齢の欄が見つからないので、年齢は出していません)' }))
    $no = 0
    foreach ($p in $people) {
        $no++
        $z = switch ([string]$p.Z) { '1' { '本人' } '2' { '家族' } '' { '(空)' } default { [string]$p.Z } }
        W ("  [{0} 人目]  {1}  {2}  年齢 {3}  {4}  保険者番号 {5}" -f $no, [string]$p.DK, (S $p.DNM), (S $p.AGE), $z, (S $p.HK))
        foreach ($r in (Invoke-DbQuery $conn "SELECT r.REN, $(V 'r.KOMOKU_CD') AS KC, r.KENPO_RYOUKIN AS A1, r.DANTAI_RYOUKIN AS A2, r.KOJIN_RYOUKIN AS A3, r.DAIKOU_RYOUKIN AS A4, r.GOUKEI AS A5 FROM T_RYOUKIN r WHERE r.PK_SEQ = @pk ORDER BY r.REN" (@{ pk = $p.PK })).Rows) {
            $ren = [int]$r.REN
            $what = $(if ($ren -eq 1) { 'コース' } elseif ($ren -eq 99) { '合計' } else { 'オプション ' + [string]$r.KC + ' ' + (KN ([string]$r.KC)) })
            W ("      REN {0,2}  健保 {1,7} / 団体 {2,7} / 個人 {3,7} / 代行 {4,7} / 合計 {5,7}   {6}" -f $ren, (S $r.A1), (S $r.A2), (S $r.A3), (S $r.A4), (S $r.A5), $what)
        }
    }

    # ---- 5. 予約に付いている検査項目 ----
    W ''
    W ("--- 5. 今年の予約に実際に付いている検査項目 (T_KENSA)。{0} と {1} の比べ ---" -f $Code, $Compare)
    $tot = @{}
    foreach ($r in (Invoke-DbQuery $conn "SELECT $(V 's.COURSE_CD') AS CCD, COUNT(*) AS N FROM T_KENSIN s WHERE $WHO AND $(V 's.COURSE_CD') IN (@cc, @cp) GROUP BY $(V 's.COURSE_CD')" (@{ f = $From; t = $To; cc = $Code; cp = $Compare })).Rows) { $tot[[string]$r.CCD] = [int]$r.N }
    $nMain = $(if ($tot.ContainsKey($Code)) { $tot[$Code] } else { 0 }); $nCmp = $(if ($tot.ContainsKey($Compare)) { $tot[$Compare] } else { 0 })
    W ("  {0}: {1} 人 / {2}: {3} 人" -f $Code, $nMain, $Compare, $nCmp)
    $cnt = @{}
    foreach ($r in (Invoke-DbQuery $conn "SELECT $(V 's.COURSE_CD') AS CCD, LTRIM(RTRIM(k.KOMOKU_CD)) AS KC, COUNT(DISTINCT s.PK_SEQ) AS N FROM T_KENSIN s JOIN T_KENSA k ON k.PK_SEQ = s.PK_SEQ WHERE $WHO AND $(V 's.COURSE_CD') IN (@cc, @cp) GROUP BY $(V 's.COURSE_CD'), LTRIM(RTRIM(k.KOMOKU_CD))" (@{ f = $From; t = $To; cc = $Code; cp = $Compare })).Rows) {
        $kc = [string]$r.KC
        if (-not $cnt.ContainsKey($kc)) { $cnt[$kc] = @{} }
        $cnt[$kc][[string]$r.CCD] = [int]$r.N
    }
    function Cnt([string]$kc, [string]$ccd) { if ($cnt.ContainsKey($kc) -and $cnt[$kc].ContainsKey($ccd)) { return [int]$cnt[$kc][$ccd] } else { return 0 } }
    $onlyA = New-Object System.Collections.Generic.List[string]; $onlyB = New-Object System.Collections.Generic.List[string]; $both = 0
    foreach ($kc in ($cnt.Keys | Sort-Object)) {
        $a = Cnt $kc $Code; $b = Cnt $kc $Compare
        $pa = $(if ($nMain -gt 0) { [math]::Round(100.0 * $a / $nMain) } else { 0 }); $pb = $(if ($nCmp -gt 0) { [math]::Round(100.0 * $b / $nCmp) } else { 0 })
        $line = ("    {0,-10} {1,-28} {2}: {3}/{4} 人 / {5}: {6}%" -f $kc, (KN $kc), $Code, $a, $nMain, $Compare, $pb)
        if ($pa -ge 50 -and $pb -lt 10) { $onlyA.Add($line) }
        elseif ($pa -eq 0 -and $pb -ge 90) { $onlyB.Add($line) }
        elseif ($pa -ge 50 -and $pb -ge 50) { $both++ }
    }
    W ("  両方に付いている項目 (どちらも半分以上の人): {0} 項目" -f $both)
    W ("  [{0} に付いていて、{1} にはほとんど付いていない項目]  {2} 項目" -f $Code, $Compare, $onlyA.Count); foreach ($l in $onlyA) { W $l }
    W ("  [{0} のほぼ全員に付いていて、{1} には付いていない項目]  {2} 項目" -f $Compare, $Code, $onlyB.Count); foreach ($l in $onlyB) { W $l }

    # ---- 6. オプション ----
    W ''
    W ("--- 6. 新島の事業所でコース {0} に登録されているオプション (M_OPTION) ---" -f $Code)
    $ops = @((Invoke-DbQuery $conn "SELECT $(V 'o.KOMOKU_CD') AS KC, o.KOJIN_RYOUKIN AS A3, o.DANTAI_RYOUKIN AS A2, $(V 'o.K_ADD_DEL') AS AD, COUNT(DISTINCT o.DANTAI_CD1) AS ND FROM M_OPTION o WHERE $(V 'o.COURSE_CD') = @cc AND o.DANTAI_CD1 IN ($NIIJIMA_D) GROUP BY $(V 'o.KOMOKU_CD'), o.KOJIN_RYOUKIN, o.DANTAI_RYOUKIN, $(V 'o.K_ADD_DEL') ORDER BY 1, 5 DESC" $PC).Rows)
    if ($ops.Count -eq 0) { W '  登録がありません。' }
    foreach ($r in $ops) { W ("    {0,-10} {1,-28} 個人 {2,7} / 団体 {3,7} / 追加削除 {4} / 事業所 {5} か所" -f [string]$r.KC, (KN ([string]$r.KC)), (S $r.A3), (S $r.A2), (S $r.AD), [int]$r.ND) }

    # ---- 7. 過去の予約 ----
    W ''
    W ("--- 7. コース {0} の予約が、年ごとに何件あるか (取消を除く) ---" -f $Code)
    foreach ($r in (Invoke-DbQuery $conn "SELECT LEFT($(V 's2.D_KENSIN'), 4) AS Y, SUM(CASE WHEN nj.DANTAI_CD1 IS NOT NULL THEN 1 ELSE 0 END) AS NJ, COUNT(*) AS N FROM T_KENSIN s2 LEFT JOIN ($NIIJIMA_D) nj ON nj.DANTAI_CD1 = s2.DANTAI_CD1 WHERE s2.F_TORIKESI = 0 AND $(V 's2.COURSE_CD') = @cc GROUP BY LEFT($(V 's2.D_KENSIN'), 4) ORDER BY 1" $PC).Rows) {
        W ("  {0}  新島の事業所 {1,5} 件 / 全体 {2,5} 件" -f [string]$r.Y, [int]$r.NJ, [int]$r.N)
    }

    # ---- 8. 前回値の引き継ぎ ----
    W ''
    W '--- 8. 前回値の引き継ぎ: 予約 (T_KENSIN) に健診種別が写してあるか ---'
    W '  (結果報告書の画面の「前回値の取得条件」に「同じ種別(親)」がある。C・D は登録の種別を 10 → 12 に直したので、'
    W '   予約のほうに古い種別が残っていると、来年の結果票で今年の結果が前回値に出ないことがある)'
    $sbCols = @((Invoke-DbQuery $conn "SELECT COLUMN_NAME AS C FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'T_KENSIN' AND COLUMN_NAME LIKE '%SYUBETU%' ORDER BY ORDINAL_POSITION").Rows | ForEach-Object { [string]$_.C })
    if ($sbCols.Count -eq 0) {
        W '  予約には種別の欄がありません。種別はコースの登録から引いているので、過去の予約も今の登録の種別で扱われます。'
    }
    else {
        W ('  予約にある種別らしい欄: ' + ($sbCols -join ', '))
        $cdLit = "'" + ((@($Code, $Compare, 'C', 'D') | Sort-Object -Unique) -join "','") + "'"
        foreach ($sc in $sbCols) {
            W ("  [{0}]  新島の事業所の予約 (取消を除く)。年 / コース / 値 / 件数" -f $sc)
            foreach ($r in (Invoke-DbQuery $conn ("SELECT LEFT($(V 's2.D_KENSIN'), 4) AS Y, $(V 's2.COURSE_CD') AS CCD, {0} AS VAL, COUNT(*) AS N FROM T_KENSIN s2 JOIN ($NIIJIMA_D) nj ON nj.DANTAI_CD1 = s2.DANTAI_CD1 WHERE s2.F_TORIKESI = 0 AND $(V 's2.COURSE_CD') IN ($cdLit) GROUP BY LEFT($(V 's2.D_KENSIN'), 4), $(V 's2.COURSE_CD'), {0} ORDER BY 2, 1, 3" -f (V ('s2.[' + $sc + ']'))) (@{ f = $From; t = $To })).Rows) {
                W ("    {0}  {1,-4} 値 {2,-6} {3,5} 件" -f [string]$r.Y, [string]$r.CCD, (S $r.VAL), [int]$r.N)
            }
        }
    }
    # 健診種別のマスタ (親の種別がどこに書いてあるか)
    $mt = @((Invoke-DbQuery $conn "SELECT DISTINCT TABLE_NAME AS T FROM INFORMATION_SCHEMA.COLUMNS WHERE COLUMN_NAME LIKE '%SYUBETU%' AND TABLE_NAME LIKE 'M[_]%' AND TABLE_NAME IN (SELECT TABLE_NAME FROM INFORMATION_SCHEMA.TABLES WHERE TABLE_TYPE = 'BASE TABLE') ORDER BY 1").Rows | ForEach-Object { [string]$_.T })
    W ('  種別の欄があるマスタ: ' + $(if ($mt.Count -gt 0) { $mt -join ', ' } else { '(なし)' }))
    foreach ($t1 in @($mt | Where-Object { $_ -like '*SYUBETU*' })) {
        $dtm = Invoke-DbQuery $conn "SELECT TOP 61 * FROM [$t1]"
        if ($dtm.Rows.Count -gt 60) { W ("  [{0}] 行が多いので省略" -f $t1); continue }
        W ("  [{0}] の中身 ({1} 行)" -f $t1, $dtm.Rows.Count)
        $mc = @($dtm.Columns | ForEach-Object { $_.ColumnName })
        foreach ($r in $dtm.Rows) { W ('    ' + (($mc | Where-Object { (S $r.$_) -ne '(空)' } | ForEach-Object { '{0}={1}' -f $_, (S $r.$_) }) -join ', ')) }
    }
}
finally { $conn.Close() }

W ''
W '=== 読み方 ==='
W '  1・2 の「事業所によって値が違う欄」に ★ があれば、A・C・D のときと同じように、事業所で登録が食い違っています。'
W '  3 の「中身の種類」が 1 種類なら、どの事業所でも同じ検査項目です。'
W '  4 の料金明細は、REN 1 がコースの料金、REN 99 が合計です。2 のコースの料金と同じになっているかを見ます。'
W '  8 で、予約の種別の値が年やコースで違っていれば、来年の結果票の前回値に影響するかを確かめます。'
W '  ★氏名は出していません。このまま貼って大丈夫です。'
Save-Out
