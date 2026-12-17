<#
  新島の協会けんぽのコース (A・AA) について、協会けんぽへの請求額を、実施した検査から計算して、いまの料金明細と比べる (check131.ps1)
  check131.bat をダブルクリックすると実行され、結果 r_check131.txt がメモ帳で開きます。
  DBは読むだけ (SELECT のみ)。氏名は出さない (受診日・受付番号・事業所名・コースだけ)。

  協会けんぽの料金 (令和 8 年度。2026/08/09 に 6 月の事業所の請求明細書と 1 円まで合わせた決まり。form\seikyu_prices.csv と同じ):
    巡回は胃部 X 線がないので「胃部 X 線 未実施」の区分。
      便潜血 2 本          協会 7,005 円 / 本人 (事業所) 2,730 円
      便潜血 1 本のみ      協会 6,718 円 / 本人 (事業所) 2,610 円
      便潜血 未実施        協会 6,421 円 / 本人 (事業所) 2,500 円
    若年 (AA) は便潜血が補助の外なので、いつも 協会 6,421 円 / 本人 2,500 円。
    尿検査 (蛋白・糖・潜血) を 3 つとも受けていない人は、協会 -206 円 / 本人 -80 円。
  見るもの:
    1. 実施の組み合わせごとの人数と、決まりどおりの金額
    2. いまの料金明細 (連番 1) の 健保・団体 との比べ
    3. 決まりどおりの金額と違う人の一覧 (氏名なし)
  ★これは下調べ。料金明細は変えない。金額をどうするかは業務判断。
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
$Here = $PSScriptRoot
if (-not $Here) { $Here = Split-Path -Parent $MyInvocation.MyCommand.Path }
$out = Join-Path $Here 'r_check131.txt'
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
function Z($v) { if ($null -eq $v -or $v -is [DBNull]) { return [decimal]0 } else { return [decimal]$v } }
function Yen($v) { return ('{0:N0}' -f [decimal]$v) }
foreach ($d in @($From, $To)) { if ($d -notmatch '^\d{4}/\d{2}/\d{2}$') { throw "日付は 2026/11/22 の形 (月日は 2 けた) で: $d" } }
$FILLED = "LTRIM(RTRIM(ISNULL(k.KEKKA,''))) <> ''"

W ("=== 新島の協会けんぽのコース (A・AA): 実施した検査から計算した請求額と、いまの料金明細の比べ ({0}〜{1})  {2} ===" -f $From, $To, (Get-Date -Format 'yyyy/MM/dd HH:mm'))
W '  ★氏名は出していません。DBは読むだけ。料金明細は変えません。'

$conn = Open-Db
try {
    $rows = @((Invoke-DbQuery $conn @"
SELECT s.PK_SEQ AS PK, s.D_KENSIN AS DK, s.UKE_NO_KENSA AS UK, UPPER(LTRIM(RTRIM(ISNULL(s.COURSE_CD,'')))) AS CCD, LTRIM(RTRIM(ISNULL(d.MEISYO1,''))) AS DNM,
       SUM(CASE WHEN LTRIM(RTRIM(k.KOMOKU_CD)) IN ('069245','069246') THEN 1 ELSE 0 END) AS BF,
       SUM(CASE WHEN LTRIM(RTRIM(k.KOMOKU_CD)) IN ('069245','069246') AND $FILLED THEN 1 ELSE 0 END) AS BV,
       SUM(CASE WHEN LTRIM(RTRIM(k.KOMOKU_CD)) IN ('069206','069207','069211') THEN 1 ELSE 0 END) AS UF,
       SUM(CASE WHEN LTRIM(RTRIM(k.KOMOKU_CD)) IN ('069206','069207','069211') AND $FILLED THEN 1 ELSE 0 END) AS UV,
       MAX(r.KENPO_RYOUKIN) AS RK, MAX(r.DANTAI_RYOUKIN) AS RD, MAX(r.KOJIN_RYOUKIN) AS RJ, MAX(CASE WHEN r.PK_SEQ IS NULL THEN 0 ELSE 1 END) AS HAS1
FROM T_KENSIN s
     LEFT JOIN M_DANTAI d ON d.DANTAI_CD1 = s.DANTAI_CD1
     LEFT JOIN T_KENSA k ON k.PK_SEQ = s.PK_SEQ AND LTRIM(RTRIM(k.KOMOKU_CD)) IN ('069245','069246','069206','069207','069211')
     LEFT JOIN T_RYOUKIN r ON r.PK_SEQ = s.PK_SEQ AND r.REN = 1
WHERE s.F_TORIKESI = 0 AND s.D_KENSIN BETWEEN @f AND @t AND ISNULL(s.UKE_NO_KENSA, 0) BETWEEN 1 AND $MaxUke
  AND UPPER(LTRIM(RTRIM(ISNULL(s.COURSE_CD,'')))) IN ('A','AA')
GROUP BY s.PK_SEQ, s.D_KENSIN, s.UKE_NO_KENSA, s.COURSE_CD, d.MEISYO1
ORDER BY s.D_KENSIN, s.UKE_NO_KENSA
"@ @{ f = $From; t = $To }).Rows)
    $people = @()
    foreach ($r in $rows) {
        $cc = [string]$r.CCD; $bv = [int]$r.BV; $bf = [int]$r.BF; $uv = [int]$r.UV; $uf = [int]$r.UF
        $ben = $(if ($cc -eq 'AA') { '若年' } elseif ($bv -ge 2) { '便 2 本' } elseif ($bv -eq 1) { '便 1 本のみ' } elseif ($bf -eq 0) { '便 未実施 (枠なし)' } else { '便 未実施 (枠あり・結果なし)' })
        $kyo = [decimal]$(if ($cc -eq 'AA') { 6421 } elseif ($bv -ge 2) { 7005 } elseif ($bv -eq 1) { 6718 } else { 6421 })
        $hon = [decimal]$(if ($cc -eq 'AA') { 2500 } elseif ($bv -ge 2) { 2730 } elseif ($bv -eq 1) { 2610 } else { 2500 })
        $nyo = $(if ($uv -gt 0) { '尿あり' } elseif ($uf -eq 0) { '尿 未実施 (枠なし)' } else { '尿 未実施 (枠あり・結果なし)' })
        if ($uv -eq 0) { $kyo -= 206; $hon -= 80 }
        $people += New-Object PSObject -Property @{ DK = [string]$r.DK; UK = [int]$r.UK; CCD = $cc; DNM = [string]$r.DNM; PAT = ('{0} / {1}' -f $ben, $nyo); KYO = $kyo; HON = $hon
            RK = (Z $r.RK); RD = (Z $r.RD); RJ = (Z $r.RJ); HAS1 = [int]$r.HAS1 }
    }

    W ''
    W ("--- 1. 実施の組み合わせごとの人数と、協会けんぽの決まりどおりの金額 (A・AA {0} 人) ---" -f $people.Count)
    foreach ($cc in @('A', 'AA')) {
        $mine = @($people | Where-Object { $_.CCD -eq $cc })
        W ("  [{0}] {1} 人" -f $cc, $mine.Count)
        foreach ($pg in ($mine | Group-Object PAT | Sort-Object Count -Descending)) {
            W ("      {0,-34} {1,3} 人   協会 {2,6} 円 / 本人 (事業所) {3,5} 円" -f $pg.Name, $pg.Count, (Yen $pg.Group[0].KYO), (Yen $pg.Group[0].HON))
        }
    }

    W ''
    W '--- 2. 合計の比べ: 決まりどおりの金額 と いまの料金明細 (連番 1 = コースの行) ---'
    foreach ($cc in @('A', 'AA')) {
        $mine = @($people | Where-Object { $_.CCD -eq $cc })
        $a1 = [decimal]0; $a2 = [decimal]0; $b1 = [decimal]0; $b2 = [decimal]0
        foreach ($p in $mine) { $a1 += $p.KYO; $a2 += $p.RK; $b1 += $p.HON; $b2 += ($p.RD + $p.RJ) }
        W ("  [{0}] 協会けんぽへの請求: 決まりどおり {1,10} 円 / いまの料金明細 (健保) {2,10} 円 / 差 {3} 円" -f $cc, (Yen $a1), (Yen $a2), (Yen ($a2 - $a1)))
        W ("       事業所・本人の負担:   決まりどおり {0,10} 円 / いまの料金明細 (団体+個人) {1,10} 円 / 差 {2} 円" -f (Yen $b1), (Yen $b2), (Yen ($b2 - $b1)))
    }
    $ta = [decimal]0; $tb = [decimal]0; foreach ($p in $people) { $ta += $p.KYO; $tb += $p.RK }
    W ("  [A・AA の合計] 協会けんぽへの請求: 決まりどおり {0} 円 / いまの料金明細 {1} 円 / 差 {2} 円" -f (Yen $ta), (Yen $tb), (Yen ($tb - $ta)))
    W '  差が ＋ = いまの料金明細のほうが多い (そのまま出すと、協会けんぽに多く請求することになる)'

    W ''
    W '--- 3. 決まりどおりの金額と、いまの料金明細が違う人 (氏名なし) ---'
    $bad = @($people | Where-Object { $_.HAS1 -eq 0 -or $_.KYO -ne $_.RK -or $_.HON -ne ($_.RD + $_.RJ) })
    W ("  {0} 人" -f $bad.Count)
    foreach ($p in $bad) {
        W ("      {0} 受付 {1,3}  {2,-2} {3}  決まり: 協会 {4} / 本人 {5}  いま: 健保 {6} / 団体 {7} / 個人 {8}  {9}" -f $p.DK, $p.UK, $p.CCD, $p.PAT, (Yen $p.KYO), (Yen $p.HON), (Yen $p.RK), (Yen $p.RD), (Yen $p.RJ), $p.DNM)
    }
}
finally { $conn.Close() }

W ''
W '=== 読み方 ==='
W '  協会けんぽは、受けなかった検査の分を引いた金額で請求する決まりです (便潜血を出さなかった人、尿検査を受けなかった人)。'
W '  3 に出た人は、いまの料金明細が「全部受けた人」の金額のままになっている人です。'
W '  ・「受けなかった」のか「結果をまだ入れていないだけ」なのかを、まず確かめます。'
W '  ・事業所の負担を一覧表の 2,730 円のままにするか、協会の決まりどおり下げるかは、業務判断です。'
W '  ★氏名は出していません。このまま貼って大丈夫です。'
Save-Out
