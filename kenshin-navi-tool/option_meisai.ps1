<#
  新島の受診者のオプションを、事業所ごと・人ごとに一覧にする (option_meisai.ps1)
  オプション明細を出す.bat をダブルクリックすると実行されます。DBは読むだけ (SELECT のみ)。

  請求書を作るときに、「どの事業所の、だれが、どのオプションを受けて、いくらか」を見るためのもの。
  出すもの (この道具のフォルダの out の中):
    新島オプション明細_<日時>.csv        1 行 = 1 人の 1 オプション。★氏名が入る。院内だけで使う (チャットやメールに貼らない)
    新島オプション_事業所別_<日時>.csv   事業所 × オプションごとの人数と金額。氏名は入らない
  画面とメモ帳 (r_option_meisai.txt) には、事業所ごとの人数と金額だけを出す (氏名は出さない)。

  受診者 = 期間 (既定 2026/11/22〜24) の予約のうち、取消でなく、受付番号が 1〜999 の人。
  オプション = 料金明細 (T_RYOUKIN) の REN 2〜98 の行。金額は、健保 / 事業所 (団体) / 個人 / 代行 の欄ごとに出す。
#>
[CmdletBinding()]
param(
    [string]$From = '2026/11/22',
    [string]$To = '2026/11/24',
    [int]$MaxUke = 999,
    [string]$ConnFile = '\\KNSV\KenshinNavi\SQLSV\SQLServerConnect.txt',
    [string]$ConnectionString,
    [switch]$NoOpen
)
$ErrorActionPreference = 'Stop'
$Here = $PSScriptRoot
if (-not $Here) { $Here = Split-Path -Parent $MyInvocation.MyCommand.Path }
$out = Join-Path $Here 'r_option_meisai.txt'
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
function Z($v) { if ($null -eq $v -or $v -is [DBNull]) { return [decimal]0 } else { return [decimal]$v } }
$OutDir = Join-Path $Here 'out'
if (-not (Test-Path $OutDir)) { [void](New-Item -ItemType Directory -Path $OutDir) }
$stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
$fileAll = Join-Path $OutDir ("新島オプション明細_{0}.csv" -f $stamp)
$fileSum = Join-Path $OutDir ("新島オプション_事業所別_{0}.csv" -f $stamp)

$conn = Open-Db
try {
    $rows = @((Invoke-DbQuery $conn @"
SELECT $(V 's.DANTAI_CD1') AS DCD, $(V 'd.MEISYO1') AS DNM, $(V 's.D_KENSIN') AS DK, s.UKE_NO_KENSA AS UKE,
       LTRIM(RTRIM(ISNULL(g.KANJI_SIMEI, N''))) AS NAME, $(V 's.COURSE_CD') AS CCD, $(V 'c.MEISYO') AS CNM,
       r.REN AS REN, $(V 'r.KOMOKU_CD') AS KC, ISNULL(k.NM, N'') AS KNM,
       r.KENPO_RYOUKIN AS A1, r.DANTAI_RYOUKIN AS A2, r.KOJIN_RYOUKIN AS A3, r.DAIKOU_RYOUKIN AS A4, r.GOUKEI AS A5
FROM T_KENSIN s
     JOIN T_RYOUKIN r ON r.PK_SEQ = s.PK_SEQ AND r.REN BETWEEN 2 AND 98
     LEFT JOIN M_DANTAI d ON d.DANTAI_CD1 = s.DANTAI_CD1
     LEFT JOIN T_KOJIN1 g ON g.KOJIN_ID = s.KOJIN_ID
     LEFT JOIN T_COURSE1 c ON c.COURSE_CD = s.COURSE_CD AND c.DANTAI_CD1 = s.DANTAI_CD1
     LEFT JOIN (SELECT LTRIM(RTRIM(KOMOKU_CD)) AS KC, MAX($(V 'MEISYO1')) AS NM FROM T_KOMOKU GROUP BY LTRIM(RTRIM(KOMOKU_CD))) k ON k.KC = LTRIM(RTRIM(r.KOMOKU_CD))
WHERE $WHO
ORDER BY s.DANTAI_CD1, s.D_KENSIN, s.UKE_NO_KENSA, r.REN
"@ $PF).Rows)
    $nPeople = [int](Invoke-DbQuery $conn "SELECT COUNT(*) AS N FROM T_KENSIN s WHERE $WHO" $PF).Rows[0].N
}
finally { $conn.Close() }

# 1 行 = 1 人の 1 オプション (氏名入り。院内だけで使う)
$detail = @($rows | ForEach-Object {
    [pscustomobject]@{
        '事業所コード' = [string]$_.DCD; '事業所名' = [string]$_.DNM; '受診日' = [string]$_.DK; '受付番号' = [string]$_.UKE; '氏名' = [string]$_.NAME
        'コース' = [string]$_.CCD; 'コース名' = [string]$_.CNM; 'オプションCD' = [string]$_.KC; 'オプション名' = [string]$_.KNM
        '健保' = (Z $_.A1); '事業所負担' = (Z $_.A2); '個人' = (Z $_.A3); '代行' = (Z $_.A4); '合計' = (Z $_.A5)
    }
})
$detail | Export-Csv -Path $fileAll -NoTypeInformation -Encoding UTF8

# 事業所 × オプション (氏名なし)
$sumRows = New-Object System.Collections.Generic.List[object]
W ("=== 新島のオプション: 事業所ごとの人数と金額 ({0}〜{1})  {2} ===" -f $From, $To, (Get-Date -Format 'yyyy/MM/dd HH:mm'))
W '  ★この画面とメモ帳には氏名を出していません。氏名入りの一覧は out の中の「新島オプション明細_…csv」です。'
W ("  受診者 {0} 人 / オプションの行 {1} 件 / オプションがある人 {2} 人" -f $nPeople, $rows.Count, @($rows | Group-Object { '{0}|{1}|{2}' -f $_.DCD, $_.DK, $_.UKE }).Count)
$tAll = @(0, 0, 0, 0, 0)
foreach ($g in ($rows | Group-Object DCD)) {
    $tD = @(0, 0, 0, 0, 0)
    W ''
    W (" [{0}] {1}  (オプションがある人 {2} 人)" -f $g.Name, [string]$g.Group[0].DNM, @($g.Group | Group-Object { '{0}|{1}' -f $_.DK, $_.UKE }).Count)
    foreach ($o in ($g.Group | Group-Object KC | Sort-Object Name)) {
        $t = @(0, 0, 0, 0, 0)
        foreach ($r in $o.Group) { $t[0] += (Z $r.A1); $t[1] += (Z $r.A2); $t[2] += (Z $r.A3); $t[3] += (Z $r.A4); $t[4] += (Z $r.A5) }
        for ($i = 0; $i -lt 5; $i++) { $tD[$i] += $t[$i]; $tAll[$i] += $t[$i] }
        $onm = [string]$o.Group[0].KNM
        W ("    {0,-8} {1,-24} {2,3} 件  事業所 {3,8} / 個人 {4,8} / 健保 {5,8} / 代行 {6,8} / 合計 {7,8}" -f $o.Name, $onm, $o.Count, (S $t[1]), (S $t[2]), (S $t[0]), (S $t[3]), (S $t[4]))
        $sumRows.Add([pscustomobject]@{ '事業所コード' = $g.Name; '事業所名' = [string]$g.Group[0].DNM; 'オプションCD' = $o.Name; 'オプション名' = $onm; '件数' = $o.Count; '健保' = $t[0]; '事業所負担' = $t[1]; '個人' = $t[2]; '代行' = $t[3]; '合計' = $t[4] })
    }
    W ("    {0,-8} {1,-24} {2,3} 件  事業所 {3,8} / 個人 {4,8} / 健保 {5,8} / 代行 {6,8} / 合計 {7,8}" -f '小計', '', $g.Count, (S $tD[1]), (S $tD[2]), (S $tD[0]), (S $tD[3]), (S $tD[4]))
}
$sumRows | Export-Csv -Path $fileSum -NoTypeInformation -Encoding UTF8
W ''
W (" 全体: {0} 件  事業所 {1} / 個人 {2} / 健保 {3} / 代行 {4} / 合計 {5}" -f $rows.Count, (S $tAll[1]), (S $tAll[2]), (S $tAll[0]), (S $tAll[3]), (S $tAll[4]))
W ''
W ' 作ったファイル:'
W ("   ★氏名入り (院内だけ): {0}" -f $fileAll)
W ("   氏名なし:             {0}" -f $fileSum)
W ' 氏名入りのファイルは Excel で開けます。事業所名で絞り込むと、その事業所の「だれが・どのオプションで・いくら」が出ます。'
W ' ★氏名入りのファイルは、チャットやメールに貼らないでください。このメモ帳の中身は貼って大丈夫です。'
Write-Host ''
Write-Host (" オプションの行 {0} 件を書き出しました。" -f $rows.Count) -ForegroundColor Green
Write-Host ("   氏名入り (院内だけ): {0}" -f $fileAll)
Write-Host ("   氏名なし:             {0}" -f $fileSum)
[System.IO.File]::WriteAllLines($out, $lines, (New-Object System.Text.UTF8Encoding($true)))
if (-not $NoOpen) { Start-Process notepad.exe $out; Start-Process explorer.exe ('/select,"{0}"' -f $fileAll) }
