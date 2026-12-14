<#
  新島の事業所のコース名を「（）付き」にそろえるための下調べ (check126.ps1)
  check126.bat をダブルクリックすると実行され、結果 r_check126.txt がメモ帳で開きます。
  DBは読むだけ (SELECT のみ)。氏名は出さない (事業所名・コース名・件数だけ)。

  そろえる先 (2026/12/14 業務判断):
    A → 協会生活習慣病予防健診(加入者35歳以上)
    C → 特定健診(家族40歳以上)
    D → 特定健診Plus(家族40歳以上)
  見るもの:
    1. コース名がどこに入っているか (コースの記号だけで結び付いているか、予約にも名前が写してあるか)
    2. ★直す一覧: 新島の事業所ごとの A・C・D の今の名前と健診種別
    3. 同じ名前のコースを使っている、新島以外の事業所の数
    4. コースの料金がどこに登録されているか (事業所 × コースの料金の表)
    5. C・D の人は本人か家族か (名前を「家族40歳以上」にしてよいか)
    6. 過去の予約: 同じ事業所・同じコース記号で何件あるか (名前を変えても記号が同じなら、過去の予約とのつながりは変わらない)
#>
[CmdletBinding()]
param(
    [string]$From = '2026/11/22',
    [string]$To = '2026/11/24',
    [int]$MaxUke = 999,
    [string]$Codes = 'A,C,D',
    [string]$ConnFile = '\\KNSV\KenshinNavi\SQLSV\SQLServerConnect.txt',
    [string]$ConnectionString
)
$ErrorActionPreference = 'Stop'
$out = Join-Path $PSScriptRoot 'r_check126.txt'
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

function V([string]$expr) { return "LTRIM(RTRIM(ISNULL(CONVERT(nvarchar(100), $expr), N'')))" }
$codeList = @(($Codes -split '[,、\s]+') | Where-Object { $_ -ne '' } | ForEach-Object { $_.Trim().ToUpper() })
$codeLit = "'" + ($codeList -join "','") + "'"
$WHO = "s.F_TORIKESI = 0 AND s.D_KENSIN BETWEEN @f AND @t AND ISNULL(s.UKE_NO_KENSA, 0) BETWEEN 1 AND $MaxUke"
$P = @{ f = $From; t = $To }
# 新島の事業所 = 期間に受診者がいる事業所
$NIIJIMA_D = "SELECT DISTINCT s.DANTAI_CD1 FROM T_KENSIN s WHERE $WHO"
$GOOD = @{ 'A' = '協会生活習慣病予防健診(加入者35歳以上)'; 'C' = '特定健診(家族40歳以上)'; 'D' = '特定健診Plus(家族40歳以上)' }
function Norm([string]$s) { return ($s -replace '[\s　]', '').Normalize([System.Text.NormalizationForm]::FormKC) }

W ("=== 新島の事業所のコース名をそろえるための下調べ ({0}〜{1})  {2} ===" -f $From, $To, (Get-Date -Format 'yyyy/MM/dd HH:mm'))
W '  ★氏名は出していません。DBは読むだけ。'
W ('  そろえる先: ' + (($codeList | ForEach-Object { '{0} → {1}' -f $_, $GOOD[$_] }) -join ' / '))

$conn = Open-Db
try {
    # ---- 1. コース名がどこに入っているか ----
    W ''
    W '--- 1. コースの記号・名前らしい欄を持つ表 ---'
    $cc = @((Invoke-DbQuery $conn "SELECT TABLE_NAME AS T, COLUMN_NAME AS C, DATA_TYPE AS D, CHARACTER_MAXIMUM_LENGTH AS L FROM INFORMATION_SCHEMA.COLUMNS WHERE (COLUMN_NAME LIKE '%COURSE%') AND TABLE_NAME IN (SELECT TABLE_NAME FROM INFORMATION_SCHEMA.TABLES WHERE TABLE_TYPE = 'BASE TABLE') ORDER BY TABLE_NAME, ORDINAL_POSITION").Rows)
    foreach ($g in ($cc | Group-Object T)) { W ("  {0,-16} {1}" -f $g.Name, (($g.Group | ForEach-Object { '{0}({1}{2})' -f $_.C, $_.D, $(if ($_.L -is [DBNull]) { '' } else { ' ' + $_.L }) }) -join ', ')) }
    $kcols = @((Invoke-DbQuery $conn "SELECT COLUMN_NAME AS C FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'T_KENSIN' AND (COLUMN_NAME LIKE '%MEISYO%' OR COLUMN_NAME LIKE '%COURSE%NM%' OR COLUMN_NAME LIKE '%COURSE%NAME%')").Rows | ForEach-Object { [string]$_.C })
    if ($kcols.Count -gt 0) { W ('  ★予約 (T_KENSIN) にも名前らしい欄があります: ' + ($kcols -join ', ') + '  (2 のあとに、中身を見ます)') }
    else { W '  予約 (T_KENSIN) にはコースの名前の欄がありません。予約はコースの記号だけで結び付いています。' }

    # ---- 2. 直す一覧 ----
    W ''
    W '--- 2. ★直す一覧: 新島の事業所の A・C・D (事業所ごとのコースの登録 T_COURSE1) ---'
    W '  直す  事業所CD     記号  健診種別  新島の受診者  今の名前  /  事業所名'
    $rows = @((Invoke-DbQuery $conn @"
SELECT $(V 'c.DANTAI_CD1') AS DCD, $(V 'd.MEISYO1') AS DNM, $(V 'c.COURSE_CD') AS CCD, $(V 'c.MEISYO') AS CNM, c.KENSIN_SYUBETU AS SB,
       (SELECT COUNT(*) FROM T_KENSIN s WHERE $WHO AND s.DANTAI_CD1 = c.DANTAI_CD1 AND s.COURSE_CD = c.COURSE_CD) AS N
FROM T_COURSE1 c LEFT JOIN M_DANTAI d ON d.DANTAI_CD1 = c.DANTAI_CD1
WHERE c.DANTAI_CD1 IN ($NIIJIMA_D) AND $(V 'c.COURSE_CD') IN ($codeLit)
ORDER BY 3, 4, 2
"@ $P).Rows)
    $nFix = 0; $sbFix = 0
    foreach ($r in $rows) {
        $goodName = $GOOD[[string]$r.CCD]
        $isOk = ((Norm ([string]$r.CNM)) -eq (Norm $goodName))
        if (-not $isOk) { $nFix++ }
        $sb = $(if ($r.SB -is [DBNull]) { '' } else { [string]$r.SB })
        W ("  {0}  {1,-10}  {2,-4}  {3,-6}  {4,10}人  {5}  /  {6}" -f $(if ($isOk) { '  ' } else { '★' }), [string]$r.DCD, [string]$r.CCD, $sb, [int]$r.N, [string]$r.CNM, [string]$r.DNM)
    }
    W ("  → 直すもの (★): {0} 件 / 事業所 × コースの登録 {1} 件のうち" -f $nFix, $rows.Count)
    # 正しい名前の登録の健診種別 (C・D は 12 のはず)
    W '  正しい名前の登録の健診種別 (直すときに、種別もこれに合わせるか見る):'
    foreach ($g in ($rows | Group-Object CCD)) {
        $goodRows = @($g.Group | Where-Object { (Norm ([string]$_.CNM)) -eq (Norm $GOOD[[string]$_.CCD]) })
        $badRows = @($g.Group | Where-Object { (Norm ([string]$_.CNM)) -ne (Norm $GOOD[[string]$_.CCD]) })
        W ("    {0}: 正しい名前 {1} 件 (種別 {2}) / 直す {3} 件 (種別 {4})" -f $g.Name, $goodRows.Count, ((@($goodRows | ForEach-Object { [string]$_.SB }) | Sort-Object -Unique) -join ','), $badRows.Count, ((@($badRows | ForEach-Object { [string]$_.SB }) | Sort-Object -Unique) -join ','))
    }

    if ($kcols.Count -gt 0) {
        W ''
        W '--- 2b. 予約 (T_KENSIN) の名前らしい欄の中身 (新島の受診者、A・C・D だけ) ---'
        foreach ($kc in $kcols) {
            foreach ($r in (Invoke-DbQuery $conn ("SELECT {0} AS CCD, {1} AS VAL, COUNT(*) AS N FROM T_KENSIN s WHERE $WHO AND {0} IN ($codeLit) GROUP BY {0}, {1} ORDER BY 1, 2" -f (V 's.COURSE_CD'), (V ('s.[' + $kc + ']'))) $P).Rows) {
                W ("  {0,-20} {1,-4} {2,4} 件  [{3}]" -f $kc, [string]$r.CCD, [int]$r.N, [string]$r.VAL)
            }
        }
    }

    # ---- 3. 新島以外 ----
    W ''
    W '--- 3. 同じ記号・同じ名前のコースを登録している、新島以外の事業所の数 ---'
    foreach ($r in (Invoke-DbQuery $conn "SELECT $(V 'c.COURSE_CD') AS CCD, $(V 'c.MEISYO') AS CNM, COUNT(*) AS N FROM T_COURSE1 c WHERE c.DANTAI_CD1 NOT IN ($NIIJIMA_D) AND $(V 'c.COURSE_CD') IN ($codeLit) GROUP BY $(V 'c.COURSE_CD'), $(V 'c.MEISYO') ORDER BY 1, 3 DESC" $P).Rows) {
        W ("  {0,-4} {1,4} 事業所  {2}" -f [string]$r.CCD, [int]$r.N, [string]$r.CNM)
    }

    # ---- 4. コースの料金の登録 ----
    W ''
    W '--- 4. コースの料金がどこに登録されているか (健保料金・団体料金の欄がある表。料金明細 T_RYOUKIN を除く) ---'
    $pt = @((Invoke-DbQuery $conn "SELECT DISTINCT TABLE_NAME AS T FROM INFORMATION_SCHEMA.COLUMNS WHERE COLUMN_NAME IN ('KENPO_RYOUKIN','DANTAI_RYOUKIN') AND TABLE_NAME <> 'T_RYOUKIN' AND TABLE_NAME IN (SELECT TABLE_NAME FROM INFORMATION_SCHEMA.TABLES WHERE TABLE_TYPE = 'BASE TABLE') ORDER BY 1").Rows | ForEach-Object { [string]$_.T })
    if ($pt.Count -eq 0) { W '  見つかりませんでした。' }
    foreach ($t in $pt) {
        $tc = @((Invoke-DbQuery $conn "SELECT COLUMN_NAME AS C FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = '$t' ORDER BY ORDINAL_POSITION").Rows | ForEach-Object { [string]$_.C })
        W ("  {0}: {1}" -f $t, ($tc -join ', '))
        if (($tc -contains 'DANTAI_CD1') -and ($tc -contains 'COURSE_CD')) {
            $money = @($tc | Where-Object { $_ -like '*RYOUKIN*' -or $_ -eq 'GOUKEI' })
            $sel = ($money | ForEach-Object { "ISNULL(CONVERT(varchar(20), x.[$_]), '') + '/'" }) -join ' + '
            W ('    新島の事業所の A・C・D (' + ($money -join '/') + ' の組み合わせごと):')
            foreach ($r in (Invoke-DbQuery $conn ("SELECT {0} AS CCD, {1} AS CNM, $sel AS M, COUNT(*) AS N FROM [$t] x LEFT JOIN T_COURSE1 c ON c.DANTAI_CD1 = x.DANTAI_CD1 AND c.COURSE_CD = x.COURSE_CD WHERE x.DANTAI_CD1 IN ($NIIJIMA_D) AND {0} IN ($codeLit) GROUP BY {0}, {1}, $sel ORDER BY 1, 2" -f (V 'x.COURSE_CD'), (V 'c.MEISYO')) $P).Rows) {
                W ("      {0,-4} {1,-40} {2}  ({3} 行)" -f [string]$r.CCD, [string]$r.CNM, ([string]$r.M).TrimEnd('/'), [int]$r.N)
            }
        }
    }

    # ---- 5. 本人か家族か ----
    W ''
    W '--- 5. C・D の受診者は本人か家族か (個人マスタ2 の本人/家族 KENPO_ZOKU。1 = 本人、2 = 家族) ---'
    foreach ($r in (Invoke-DbQuery $conn "SELECT $(V 's.COURSE_CD') AS CCD, $(V 'c.MEISYO') AS CNM, $(V 'k2.KENPO_ZOKU') AS Z, COUNT(*) AS N FROM T_KENSIN s LEFT JOIN T_COURSE1 c ON c.COURSE_CD = s.COURSE_CD AND c.DANTAI_CD1 = s.DANTAI_CD1 LEFT JOIN T_KOJIN2 k2 ON k2.KOJIN_ID = s.KOJIN_ID WHERE $WHO AND $(V 's.COURSE_CD') IN ($codeLit) GROUP BY $(V 's.COURSE_CD'), $(V 'c.MEISYO'), $(V 'k2.KENPO_ZOKU') ORDER BY 1, 2, 3" $P).Rows) {
        $z = switch ([string]$r.Z) { '1' { '本人' } '2' { '家族' } '' { '(空)' } default { [string]$r.Z } }
        W ("  {0,-4} {1,-40} {2,-4} {3,4} 人" -f [string]$r.CCD, [string]$r.CNM, $z, [int]$r.N)
    }

    # ---- 6. 過去の予約 ----
    W ''
    W '--- 6. 過去の予約: 新島の事業所の A・C・D の予約が、年ごとに何件あるか (取消を除く) ---'
    W '  (名前を変えてもコースの記号は変わらないので、過去の予約は同じコースのまま残ります)'
    foreach ($r in (Invoke-DbQuery $conn "SELECT LEFT($(V 's.D_KENSIN'), 4) AS Y, $(V 's.COURSE_CD') AS CCD, COUNT(*) AS N FROM T_KENSIN s WHERE s.F_TORIKESI = 0 AND s.DANTAI_CD1 IN ($NIIJIMA_D) AND $(V 's.COURSE_CD') IN ($codeLit) GROUP BY LEFT($(V 's.D_KENSIN'), 4), $(V 's.COURSE_CD') ORDER BY 1, 2" $P).Rows) {
        W ("  {0}  {1,-4} {2,5} 件" -f [string]$r.Y, [string]$r.CCD, [int]$r.N)
    }
}
finally { $conn.Close() }

W ''
W '=== 読み方 ==='
W '  1 で予約にコースの名前の欄が無ければ、名前を変えても過去の予約・結果とのつながりは変わりません (記号で結び付いているため)。'
W '  2 の ★ が、健診ナビの画面で名前を直す事業所とコースです。種別も、正しい名前の登録に合わせるかを決めます。'
W '  4 は、事業所ごとのコースの料金の登録です。来年の予約の金額は、ここを直さないと変わりません。'
W '  5 で C・D に本人 (1) の人がいれば、「家族40歳以上」の名前に合わない人がいることになります。'
W '  ★氏名は出していません。このまま貼って大丈夫です。'
Save-Out
