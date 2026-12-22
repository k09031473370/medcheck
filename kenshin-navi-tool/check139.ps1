<#
  新島の東京土建の受診者: 何人で、どの会社か。氏名入りの一覧は院内のファイルに書く (check139.ps1)
  check139.bat をダブルクリックすると実行され、結果 r_check139.txt がメモ帳で開きます。
  DBは読むだけ (SELECT のみ)。
  ・r_check139.txt … 人数だけ (会社ごと・コースごと・受付番号)。氏名なし。貼ってよい。
  ・out\東京土建_新島_<日時>_氏名あり.csv … 1 人 1 行。氏名・カナ・生年月日あり。★院内だけで使う。貼らない・送らない。
  東京土建のコース = コース記号が -Codes (初期値 E,F,F2) のコース、または名前に -Word (初期値 土建) を含むコース。
  例: check139.bat
  ★これは下調べ。健診ナビのデータは何も書き換えない。
#>
[CmdletBinding()]
param(
    [string]$From = '2026/11/22',
    [string]$To = '2026/11/24',
    [int]$MaxUke = 999,
    [string]$Codes = 'E,F,F2',
    [string]$Word = '土建',
    [string]$ConnFile = '\\KNSV\KenshinNavi\SQLSV\SQLServerConnect.txt',
    [string]$ConnectionString
)
$ErrorActionPreference = 'Stop'
$Here = $PSScriptRoot
if (-not $Here) { $Here = Split-Path -Parent $MyInvocation.MyCommand.Path }
$out = Join-Path $Here 'r_check139.txt'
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
foreach ($d in @($From, $To)) { if ($d -notmatch '^\d{4}/\d{2}/\d{2}$') { throw "日付は 2026/11/22 の形 (月日は 2 けた) で: $d" } }
$codeList = @($Codes -split ',' | ForEach-Object { $_.Trim().ToUpper() } | Where-Object { $_ -match '^[A-Z0-9_\-]+$' })
$lit = "'" + ($codeList -join "','") + "'"
$OutDir = Join-Path $Here 'out'
if (-not (Test-Path $OutDir)) { [void](New-Item -ItemType Directory -Path $OutDir) }

W ("=== 新島の東京土建の受診者 ({0}〜{1}、受付番号 1〜{2})  {3} ===" -f $From, $To, $MaxUke, (Get-Date -Format 'yyyy/MM/dd HH:mm'))
W '  ★この結果には氏名を出していません。DBは読むだけ。'
W ("  東京土建のコース = 記号が {0}、または名前に「{1}」を含むコース" -f ($codeList -join '・'), $Word)

$conn = Open-Db
try {
    $rows = @((Invoke-DbQuery $conn @"
SELECT s.PK_SEQ AS PK, LTRIM(RTRIM(s.D_KENSIN)) AS YMD, s.UKE_NO_KENSA AS UK,
       UPPER(LTRIM(RTRIM(ISNULL(s.COURSE_CD,'')))) AS CCD, LTRIM(RTRIM(ISNULL(c.MEISYO,''))) AS CNM,
       LTRIM(RTRIM(ISNULL(s.DANTAI_CD1,''))) AS DCD, LTRIM(RTRIM(ISNULL(d.MEISYO1,''))) AS DNM,
       LTRIM(RTRIM(ISNULL(k.KANJI_SIMEI,''))) AS KANJI, LTRIM(RTRIM(ISNULL(k.KANA_SIMEI,''))) AS KANA,
       LTRIM(RTRIM(ISNULL(CONVERT(varchar(5), k.SEIBETU),''))) AS SEX, k.D_SEINEN AS BIRTH,
       r9.KENPO_RYOUKIN AS K9, r9.DANTAI_RYOUKIN AS D9, r9.KOJIN_RYOUKIN AS J9, r9.DAIKOU_RYOUKIN AS A9
FROM T_KENSIN s
LEFT JOIN T_COURSE1 c ON c.COURSE_CD = s.COURSE_CD AND c.DANTAI_CD1 = s.DANTAI_CD1
LEFT JOIN M_DANTAI d ON d.DANTAI_CD1 = s.DANTAI_CD1
LEFT JOIN T_KOJIN1 k ON k.KOJIN_ID = s.KOJIN_ID
LEFT JOIN T_RYOUKIN r9 ON r9.PK_SEQ = s.PK_SEQ AND r9.REN = 99
WHERE s.F_TORIKESI = 0 AND s.D_KENSIN BETWEEN @f AND @t AND ISNULL(s.UKE_NO_KENSA, 0) BETWEEN 1 AND $MaxUke
  AND (UPPER(LTRIM(RTRIM(ISNULL(s.COURSE_CD,'')))) IN ($lit) OR c.MEISYO LIKE @w)
ORDER BY d.MEISYO1, s.COURSE_CD, s.D_KENSIN, s.UKE_NO_KENSA
"@ @{ f = $From; t = $To; w = ('%' + $Word + '%') }).Rows)
}
finally { $conn.Close() }

function Ymd2($v) { if ($null -eq $v -or $v -is [DBNull]) { return '' } elseif ($v -is [datetime]) { return $v.ToString('yyyy/MM/dd') } else { return ([string]$v).Trim() } }
$list = @()
foreach ($r in $rows) {
    $list += [pscustomobject]@{ 受診日 = (T0 $r.YMD); 受付番号 = [int](N0 $r.UK); コース = (T0 $r.CCD); コース名 = (T0 $r.CNM); 事業所コード = (T0 $r.DCD); 事業所名 = (T0 $r.DNM)
        氏名 = (T0 $r.KANJI); フリガナ = (T0 $r.KANA); 性別 = (T0 $r.SEX); 生年月日 = (Ymd2 $r.BIRTH)
        健保 = [int](N0 $r.K9); 事業所負担 = [int](N0 $r.D9); 本人 = [int](N0 $r.J9); 代行 = [int](N0 $r.A9) }
}

W ''
W ("--- 1. 人数: 全部で {0} 人 ---" -f $list.Count)
foreach ($g in ($list | Group-Object { '{0}|{1}' -f $_.コース, $_.コース名 } | Sort-Object Name)) { $pp = $g.Name -split '\|'; W ("      {0,3} 人   {1,-4} {2}" -f $g.Count, $pp[0], $pp[1]) }

W ''
W '--- 2. 会社ごと ---'
W '      人数   コースの内訳          事業所名'
foreach ($g in ($list | Group-Object 事業所名 | Sort-Object Count -Descending)) {
    $cc = (@($g.Group | Group-Object コース | Sort-Object Name | ForEach-Object { '{0} {1}' -f $_.Name, $_.Count })) -join ' / '
    W ("      {0,3} 人   {1,-20} {2}" -f $g.Count, $cc, $g.Name)
}

W ''
W '--- 3. 会社ごとの受付番号 (氏名なし) ---'
foreach ($g in ($list | Group-Object 事業所名 | Sort-Object Count -Descending)) {
    W ("  {0} ({1} 人)" -f $g.Name, $g.Count)
    foreach ($h in ($g.Group | Group-Object コース | Sort-Object Name)) { W ("      {0,-3}: {1}" -f $h.Name, ((@($h.Group | Sort-Object 受付番号 | ForEach-Object { $_.受付番号 })) -join '・')) }
}

W ''
W '--- 4. 健診ナビの料金 (合計の行) の入り方 ---'
foreach ($g in ($list | Group-Object { '{0}|{1}|{2}|{3}|{4}' -f $_.コース, $_.健保, $_.事業所負担, $_.本人, $_.代行 } | Sort-Object Name)) {
    $z = $g.Group[0]
    W ("      {0,3} 人   {1,-3} 健保 {2,7} / 事業所 {3,7} / 本人 {4,7} / 代行 {5,7}" -f $g.Count, $z.コース, (Yen $z.健保), (Yen $z.事業所負担), (Yen $z.本人), (Yen $z.代行))
}

W ''
if ($list.Count -gt 0) {
    $csv = Join-Path $OutDir ("東京土建_新島_{0}_氏名あり.csv" -f (Get-Date -Format 'yyyyMMdd_HHmmss'))
    $list | Sort-Object 事業所名, コース, 受付番号 | Select-Object 事業所名, コース, コース名, 受診日, 受付番号, 氏名, フリガナ, 性別, 生年月日, 健保, 事業所負担, 本人, 代行, 事業所コード | Export-Csv -Path $csv -NoTypeInformation -Encoding UTF8
    W ("--- 5. 氏名入りの一覧 (★院内だけ。貼らない・送らない) ---")
    W ("  書いたファイル: {0}" -f $csv)
    W '  Excel で開けます。会社ごと・コースごと・受付番号の順に並んでいます。'
}
W ''
W '  ★この結果 (r_check139.txt) には氏名が入っていないので、このまま貼って大丈夫です。'
Save-Out
if ($list.Count -gt 0) { Start-Process explorer.exe ('/select,"' + $csv + '"') }
