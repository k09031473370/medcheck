<#
.SYNOPSIS
  新島健診の雑費請求書のために、受診者を請求先ごとに数える (niijima_zappi.ps1)

.DESCRIPTION
  雑費 (飛行機代・宿泊代など) を、請求先ごとの受診人数で按分する請求書を作るための下ごしらえ。
  - データベースは読むだけ (SELECT のみ)。健診ナビには何も書き込まない
  - 指定した期間 (既定 2026/11/22〜2026/11/24) の予約のうち、取消でなく、受付番号が入っている人を「受診者」として数える
  - 受付番号が -MaxUke (既定 999) より大きい人は、同じ日に院内で受けた人とみなして数えない (新島は 3 日で通し番号 1〜)
  - 事業所名で絞らない (島の事業所でも名前に「新島」が入らないことがあるため)。期間と受付番号で決める
  - 請求先の決め方 (2025 年の請求書と同じ):
      コース A・AA・C・D → 協会けんぽ (1 枚にまとめる)。AA = 協会若年健診 (2026/12/04 業務判断)
      コース E・F・F2   → 東京土建 (1 枚にまとめる)。F2 = 東京土建 (未加入) も含める (2026/12/04 業務判断)
      コース B      → 事業所ごとに 1 枚
    コースコードが英字でないときは、コース名 (生活習慣病・特定健診 / 土建 / 定期) で決める。どちらでも決まらないコースは「未分類」として出す
  - 請求額 = 雑費合計 × その請求先の人数 ÷ 全体の人数 (円未満は四捨五入)。雑費合計は聞かれる (Enter だけなら人数だけ出す)
  出すもの:
    r_niijima_zappi.txt                          人数のまとめ。氏名は出さない (事業所名は出る)。そのまま貼ってよい
    out\新島雑費_請求先別人数_<日時>.csv         請求先・宛名・人数・請求額。氏名は出さない
    out\新島雑費_受診者一覧_<日時>.csv           1 人 1 行 (受診日・受付番号・氏名・事業所・コース・請求先)。★氏名が入る。院内だけで使う
  例:
    niijima_zappi.ps1
    niijima_zappi.ps1 -From 2026/11/22 -To 2026/11/24 -Total 1094230
#>
[CmdletBinding()]
param(
    [string]$From = '2026/11/22',
    [string]$To = '2026/11/24',
    [string]$Kyokai = 'A,AA,C,D',   # 協会けんぽに請求するコースコード
    [string]$Doken = 'E,F,F2',      # 東京土建に請求するコースコード
    [string]$Jigyosho = 'B',        # 事業所ごとに請求するコースコード
    [int]$MaxUke = 999,             # これより大きい受付番号は院内の人とみなして数えない
    [string]$Total,                 # 雑費の合計 (税込・円)。指定しなければ聞く
    [switch]$NoAsk,                 # 雑費の合計を聞かない (人数だけ出す)
    [string]$ConnFile = '\\KNSV\KenshinNavi\SQLSV\SQLServerConnect.txt',
    [string]$ConnectionString
)
$ErrorActionPreference = 'Stop'
trap { Write-Host (" エラー: {0}`n   {1} 行目: {2}" -f $_.Exception.Message, $_.InvocationInfo.ScriptLineNumber, ([string]$_.InvocationInfo.Line).Trim()) -ForegroundColor Red; break }
$Core = Join-Path $PSScriptRoot 'form_import.ps1'
if (-not (Test-Path $Core)) { throw "form_import.ps1 が同じフォルダにありません: $PSScriptRoot" }
$src = Get-Content $Core -Raw
function Get-Part([string]$a, [string]$b) { $i = $src.IndexOf($a); $j = $src.IndexOf($b, $i); if ($i -lt 0 -or $j -lt 0) { throw "form_import.ps1 の構成が変わっています ($a)" }; return $src.Substring($i, $j - $i) }
Invoke-Expression (Get-Part 'function Normalize-Text' 'function Read-TextShared')
Invoke-Expression (Get-Part 'function Get-LocalConnFile' 'function Resolve-PkSeq')

foreach ($d in @($From, $To)) { if ($d -notmatch '^\d{4}/\d{2}/\d{2}$') { throw "日付は 2026/11/22 の形 (月日は 2 桁) で: $d" } }
function Split-Codes([string]$s) { return @(($s -split '[,、\s]+') | ForEach-Object { $_.Trim().ToUpper() } | Where-Object { $_ -ne '' }) }
$setKyokai = Split-Codes $Kyokai; $setDoken = Split-Codes $Doken; $setJigyo = Split-Codes $Jigyosho

# 雑費の合計 (聞く。Enter だけなら人数だけ)
$zappi = [long]0
if (-not $Total -and -not $NoAsk) { $Total = Read-Host '雑費の合計 (税込・円。例 1094230。まだ決まっていなければ Enter だけ)' }
if ($Total) {
    $tv = ([string]$Total).Normalize([System.Text.NormalizationForm]::FormKC) -replace '[,，円\s]', ''
    if ($tv -ne '') {
        if ($tv -notmatch '^\d+$') { throw "雑費の合計は数字で入れてください: $Total" }
        $zappi = [long]$tv
    }
}

Write-Host ''
Write-Host (" 新島健診 雑費請求書のための人数を数えます ({0}〜{1})。データベースは読むだけ" -f $From, $To) -ForegroundColor Cyan
$conn = Open-Db
try {
    $rows = @((Invoke-DbQuery $conn @"
SELECT s.PK_SEQ AS PK, s.D_KENSIN AS KDATE,
       LTRIM(RTRIM(ISNULL(s.DANTAI_CD1,''))) AS DCD, LTRIM(RTRIM(ISNULL(d.MEISYO1,''))) AS DNAME,
       LTRIM(RTRIM(ISNULL(k.KANJI_SIMEI,''))) AS KANJI,
       LTRIM(RTRIM(ISNULL(s.COURSE_CD,''))) AS CCD, LTRIM(RTRIM(ISNULL(c.MEISYO,''))) AS CNAME,
       ISNULL(s.UKE_NO_KENSA, 0) AS UKE
FROM T_KENSIN s
LEFT JOIN T_KOJIN1 k ON k.KOJIN_ID = s.KOJIN_ID
LEFT JOIN M_DANTAI d ON d.DANTAI_CD1 = s.DANTAI_CD1
LEFT JOIN T_COURSE1 c ON c.COURSE_CD = s.COURSE_CD AND c.DANTAI_CD1 = s.DANTAI_CD1
WHERE s.F_TORIKESI = 0 AND s.D_KENSIN BETWEEN @f AND @t
ORDER BY s.D_KENSIN, s.UKE_NO_KENSA, s.PK_SEQ
"@ @{ f = $From; t = $To }).Rows)
} finally { $conn.Close() }
if ($rows.Count -eq 0) { Write-Host ' この期間の予約がありません。期間を確かめてください。何も書き出していません。' -ForegroundColor Yellow; return }

# 請求先を決める: コースコード → 無ければコース名
function Get-Seikyu([string]$ccd, [string]$cname) {
    $cu = $ccd.ToUpper()
    if ($setKyokai -contains $cu) { return @('協会けんぽ', 'コード') }
    if ($setDoken -contains $cu)  { return @('東京土建', 'コード') }
    if ($setJigyo -contains $cu)  { return @('事業所', 'コード') }
    if ($cname -match '土建') { return @('東京土建', '名前') }
    if ($cname -match '生活習慣病|特定健診|特定健康診査') { return @('協会けんぽ', '名前') }
    if ($cname -match '定期') { return @('事業所', '名前') }
    return @('未分類', '')
}

$seen = @{}; $people = @()
foreach ($r in $rows) {
    $pk = [string]$r.PK
    if ($seen.ContainsKey($pk)) { continue }   # コースの表との結合で同じ予約が 2 行になったときの用心
    $seen[$pk] = 1
    $ukeNo = 0; [void][int]::TryParse(([string]$r.UKE -replace '\.0+$', ''), [ref]$ukeNo)
    $kind = $(if ($ukeNo -le 0) { '受付番号なし' } elseif ($ukeNo -gt $MaxUke) { '院内など' } else { '受診者' })
    $sk = Get-Seikyu ([string]$r.CCD) ([string]$r.CNAME)
    $atena = switch ($sk[0]) {
        '協会けんぽ' { '協会けんぽ' }
        '東京土建'   { '東京土建' }
        '事業所'     { $(if ([string]$r.DNAME -ne '') { [string]$r.DNAME } else { '(事業所名なし ' + [string]$r.DCD + ')' }) }
        default      { '未分類: コース ' + [string]$r.CCD + ' ' + [string]$r.CNAME }
    }
    $keyS = $(if ($sk[0] -eq '事業所') { '事業所|' + [string]$r.DCD } else { $sk[0] + '|' + $atena })
    $people += New-Object PSObject -Property @{ 受診日 = ([string]$r.KDATE).Trim(); 受付番号 = $ukeNo; 氏名 = [string]$r.KANJI; 事業所コード = [string]$r.DCD; 事業所名 = [string]$r.DNAME
        コースCD = [string]$r.CCD; コース名 = [string]$r.CNAME; 区分 = $kind; 請求先 = $sk[0]; 宛名 = $atena; 決め方 = $sk[1]; Key = $keyS }
}
$count = @($people | Where-Object { $_.区分 -eq '受診者' })
$nAll = $count.Count

# 請求先ごと (協会けんぽ → 東京土建 → 事業所 (人数の多い順) → 未分類)
$order = @{ '協会けんぽ' = 1; '東京土建' = 2; '事業所' = 3; '未分類' = 4 }
$groups = @($count | Group-Object Key | ForEach-Object {
    $g0 = $_.Group[0]
    New-Object PSObject -Property @{ 請求先 = $g0.請求先; 宛名 = $g0.宛名; 事業所コード = $(if ($g0.請求先 -eq '事業所') { $g0.事業所コード } else { '' }); 人数 = $_.Count; 請求額 = [long]0; Ord = $order[$g0.請求先] }
} | Sort-Object Ord, @{ Expression = '人数'; Descending = $true }, 宛名)
$sumGaku = [long]0
if ($zappi -gt 0 -and $nAll -gt 0) {
    foreach ($g in $groups) {
        $g.請求額 = [long][math]::Round(([decimal]$zappi * $g.人数 / $nAll), 0, [System.MidpointRounding]::AwayFromZero)
        $sumGaku += $g.請求額
    }
}

# ---- まとめ (氏名は出さない) ----
$txt = New-Object System.Collections.Generic.List[string]
function T([string]$s) { $txt.Add($s) }
T ("=== 新島健診 雑費請求書のための人数 ({0}〜{1})  {2} ===" -f $From, $To, (Get-Date -Format 'yyyy/MM/dd HH:mm'))
T '  ★氏名は出していません (事業所名は出ます)。DBは読むだけ。'
T ''
T '--- 1. 受診日ごと ---'
T '  受診日       予約  数える人  院内など(数えない)  受付番号なし(数えない)'
foreach ($dg in ($people | Group-Object 受診日 | Sort-Object Name)) {
    T ("  {0}  {1,5}  {2,8}  {3,10}  {4,12}" -f $dg.Name, $dg.Count, @($dg.Group | Where-Object { $_.区分 -eq '受診者' }).Count,
        @($dg.Group | Where-Object { $_.区分 -eq '院内など' }).Count, @($dg.Group | Where-Object { $_.区分 -eq '受付番号なし' }).Count)
}
T ("  合計         {0,5}  {1,8}  {2,10}  {3,12}" -f $people.Count, $nAll, @($people | Where-Object { $_.区分 -eq '院内など' }).Count, @($people | Where-Object { $_.区分 -eq '受付番号なし' }).Count)
T ("  数える人 = 取消でなく、受付番号が 1〜{0} の人。院内など = 受付番号が {0} より大きい人。" -f $MaxUke)
T ''
T '--- 2. コースごと (数える人だけ) ---'
T '  コースCD  人数  請求先      決め方  コース名'
foreach ($cg in ($count | Group-Object コースCD, コース名 | Sort-Object { $_.Group[0].コースCD }, { $_.Group[0].コース名 })) {
    $c0 = $cg.Group[0]
    T ("  {0,-8}  {1,4}  {2,-10}  {3,-6}  {4}" -f $c0.コースCD, $cg.Count, $c0.請求先, $c0.決め方, $c0.コース名)
}
T ''
T ("--- 3. ★請求先ごと (請求書 {0} 枚分。全体 {1} 人) ---" -f $groups.Count, $nAll)
if ($zappi -gt 0) { T ("  雑費の合計: {0:N0} 円  /  請求額 = 雑費の合計 × 人数 ÷ {1} (円未満は四捨五入)" -f $zappi, $nAll) }
else { T '  雑費の合計が入っていないので、人数だけ出しています。' }
T '   No  人数  請求額        請求先      宛名'
$no = 0
foreach ($g in $groups) {
    $no++
    T ("  {0,3}  {1,4}  {2,12}  {3,-10}  {4}" -f $no, $g.人数, $(if ($zappi -gt 0) { '{0:N0}' -f $g.請求額 } else { '' }), $g.請求先, $g.宛名)
}
T ("  合計 {0,4}  {1,12}" -f $nAll, $(if ($zappi -gt 0) { '{0:N0}' -f $sumGaku } else { '' }))
if ($zappi -gt 0) {
    $diff = $sumGaku - $zappi
    T ("  請求額の合計と雑費の合計の差: {0} 円 {1}" -f $diff, $(if ($diff -eq 0) { '(ぴったり)' } else { '(四捨五入のため。総額に合わせるなら、どこか 1 枚で調整する)' }))
}
T ''
T '--- 4. 確かめること ---'
$mi = @($count | Where-Object { $_.請求先 -eq '未分類' })
if ($mi.Count -gt 0) { T ("  ★請求先が決まらないコースの人が {0} 人います (3 の「未分類」)。どこに請求するかを決めてください。" -f $mi.Count) }
$byName = @($count | Where-Object { $_.決め方 -eq '名前' })
if ($byName.Count -gt 0) { T ("  ★コース名で請求先を決めた人が {0} 人います (2 の「決め方」が 名前)。合っているか見てください。" -f $byName.Count) }
$noD = @($count | Where-Object { $_.請求先 -eq '事業所' -and $_.事業所名 -eq '' })
if ($noD.Count -gt 0) { T ("  ★事業所ごとに請求する人のうち、事業所名が空の人が {0} 人います。" -f $noD.Count) }
$noUke = @($people | Where-Object { $_.区分 -eq '受付番号なし' })
if ($noUke.Count -gt 0) { T ("  受付番号が無い予約が {0} 件あります (来なかった人のはず)。数えていません。来た人が混ざっていないか、受診者一覧で見てください。" -f $noUke.Count) }
$inn = @($people | Where-Object { $_.区分 -eq '院内など' })
if ($inn.Count -gt 0) { T ("  受付番号が {0} より大きい人が {1} 人います (同じ日に院内で受けた人のはず)。数えていません。" -f $MaxUke, $inn.Count) }
$dupU = @($count | Group-Object 受付番号 | Where-Object { $_.Count -gt 1 })
if ($dupU.Count -gt 0) { T ("  ★同じ受付番号が 2 人以上にあります: {0}" -f (($dupU | ForEach-Object { $_.Name }) -join ', ')) }
if ($mi.Count -eq 0 -and $byName.Count -eq 0 -and $noD.Count -eq 0 -and $dupU.Count -eq 0) { T '  ★の付く気になる点はありません。' }
T ''
T '=== 読み方 ==='
T '  3 の表が、そのまま請求書 1 枚ずつになります (宛名・受診人数・ご請求金額)。'
T '  同じ会社でも、協会けんぽのコースの人は協会けんぽ側に数えています。会社宛に載るのは事業所コース (B) の人だけです。'

$OutDir = Join-Path $PSScriptRoot 'out'
if (-not (Test-Path $OutDir)) { [void](New-Item -ItemType Directory -Path $OutDir) }
$stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
$fileSum = Join-Path $OutDir ("新島雑費_請求先別人数_{0}.csv" -f $stamp)
$fileAll = Join-Path $OutDir ("新島雑費_受診者一覧_{0}.csv" -f $stamp)
$groups | Select-Object 請求先, 宛名, 事業所コード, 人数, 請求額 | Export-Csv -Path $fileSum -NoTypeInformation -Encoding UTF8
$people | Sort-Object 受診日, 受付番号 | Select-Object 受診日, 受付番号, 氏名, 事業所コード, 事業所名, コースCD, コース名, 区分, 請求先, 宛名 | Export-Csv -Path $fileAll -NoTypeInformation -Encoding UTF8
T ''
T ("  請求先ごとの表 (氏名なし): {0}" -f $fileSum)
T ("  1 人 1 行の一覧 (★氏名あり。院内だけで使う): {0}" -f $fileAll)

$outTxt = Join-Path $PSScriptRoot 'r_niijima_zappi.txt'
[System.IO.File]::WriteAllLines($outTxt, $txt, (New-Object System.Text.UTF8Encoding($true)))
foreach ($line in $txt) { Write-Host $line }
Start-Process notepad.exe $outTxt
