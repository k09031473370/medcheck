<#
  協会けんぽ 令和9年度対応の調査 その2 (check145.ps1)
  check145.bat をダブルクリックすると実行され、結果 r_check145.txt がメモ帳で開きます。
  DBは読むだけ。氏名・住所・番号の中身は出さない (人数だけ)。

  見るもの:
    1. 協会けんぽのコースの受診者 (直近 1 年) のうち、郵便番号・住所・電話・保険証の記号/番号・枝番が入っている人数。本人/家族の人数
    2. 項目マスタ (T_KOMOKU) の列の一覧と、列ごとの値ありの数 (協会けんぽの項目番号の持ち場所を探す)
    3. 喀痰・肥満度・便潜血の項目の、項目マスタの中身 (マスタ。個人情報なし)
    4. 健診種別 (T_KEN_SYUBETU) の名前
#>
[CmdletBinding()]
param(
    [string]$ConnFile = '\\KNSV\KenshinNavi\SQLSV\SQLServerConnect.txt',
    [string]$ConnectionString,
    [string]$KyokaiWord = '協会'
)
$ErrorActionPreference = 'Stop'
$Here = $PSScriptRoot
if (-not $Here) { $Here = Split-Path -Parent $MyInvocation.MyCommand.Path }
$out = Join-Path $Here 'r_check145.txt'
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
$OutDir = Join-Path $Here 'out'
if (-not (Test-Path $OutDir)) { [void](New-Item -ItemType Directory -Path $OutDir) }
$stamp = Get-Date -Format 'yyyyMMdd_HHmm'
function Sec([string]$title, [scriptblock]$block) {
    W ''; W $title
    try { & $block } catch { W ("  ★この部分は読めませんでした: {0}" -f $_.Exception.Message) }
}
function Q([string]$sql, $prm) { $arr = @((Invoke-DbQuery $conn $sql $prm).Rows); return ,$arr }
function Safe([string]$name) { return ($name -match '^[A-Za-z0-9_]+$') }
$BigRows = 300000
function RowsOf([string]$name) { $x = @($script:tables | Where-Object { (T0 $_.T) -eq $name }); if ($x.Count -gt 0) { return [long](N0 $x[0].N) } else { return [long]0 } }
$today = Get-Date -Format 'yyyy/MM/dd'
$yearAgo = (Get-Date).AddYears(-1).ToString('yyyy/MM/dd')

W ("=== 協会けんぽ 令和9年度対応の調査 その2  {0} ===" -f (Get-Date -Format 'yyyy/MM/dd HH:mm'))
W '  ★氏名・住所・番号の中身は出していません (人数と列名だけ)。DBは読むだけ。'
$conn = Open-Db
try {
    Sec ("--- 1. 協会けんぽのコースの受診者 ({0}〜{1}) の、住所などの入り方 (人数) ---" -f $yearAgo, $today) {
        $r = Q "SELECT LTRIM(RTRIM(ISNULL(s.COURSE_CD,''))) AS CC, COUNT(*) AS N, SUM(CASE WHEN LTRIM(RTRIM(ISNULL(k.YUUBIN,''))) <> '' THEN 1 ELSE 0 END) AS YB, SUM(CASE WHEN LTRIM(RTRIM(ISNULL(k.JYUSYO1,''))) <> '' THEN 1 ELSE 0 END) AS JS, SUM(CASE WHEN LEN(LTRIM(RTRIM(ISNULL(k.JYUSYO1,''))) + LTRIM(RTRIM(ISNULL(k.JYUSYO2,''))) + LTRIM(RTRIM(ISNULL(k.JYUSYO3,'')))) > 40 THEN 1 ELSE 0 END) AS J40, SUM(CASE WHEN LTRIM(RTRIM(ISNULL(k.TEL,''))) <> '' THEN 1 ELSE 0 END) AS TL, SUM(CASE WHEN LTRIM(RTRIM(ISNULL(s.T_KENPO_KIGO,''))) <> '' AND LTRIM(RTRIM(ISNULL(s.T_KENPO_BANGO,''))) <> '' THEN 1 ELSE 0 END) AS KB, SUM(CASE WHEN LTRIM(RTRIM(ISNULL(s.T_KENPO_ZOKU,''))) = '1' THEN 1 ELSE 0 END) AS Z1, SUM(CASE WHEN LTRIM(RTRIM(ISNULL(s.T_KENPO_ZOKU,''))) = '2' THEN 1 ELSE 0 END) AS Z2, SUM(CASE WHEN LTRIM(RTRIM(ISNULL(s.T_KENPO_BANGO_EDA,''))) <> '' THEN 1 ELSE 0 END) AS ED, SUM(CASE WHEN k.KOJIN_ID IS NULL THEN 1 ELSE 0 END) AS NK FROM T_KENSIN s LEFT JOIN T_KOJIN2 k ON k.KOJIN_ID = s.KOJIN_ID WHERE s.F_TORIKESI = 0 AND s.D_KENSIN BETWEEN @f AND @t AND EXISTS (SELECT 1 FROM T_COURSE1 c WHERE c.COURSE_CD = s.COURSE_CD AND c.DANTAI_CD1 = s.DANTAI_CD1 AND c.MEISYO LIKE @w) GROUP BY LTRIM(RTRIM(ISNULL(s.COURSE_CD,''))) ORDER BY 1" @{ f = $yearAgo; t = $today; w = ('%' + $KyokaiWord + '%') }
        W '    コース      受診者  郵便番号  住所  (40字超)  電話  記号番号  本人  家族  枝番  個人の行なし'
        $tot = @{ N = 0; YB = 0; JS = 0; J40 = 0; TL = 0; KB = 0; Z1 = 0; Z2 = 0; ED = 0; NK = 0 }
        foreach ($x in $r) {
            W ("    {0,-10} {1,6} {2,8} {3,6} {4,8} {5,6} {6,8} {7,6} {8,5} {9,5} {10,8}" -f (T0 $x.CC), [long](N0 $x.N), [long](N0 $x.YB), [long](N0 $x.JS), [long](N0 $x.J40), [long](N0 $x.TL), [long](N0 $x.KB), [long](N0 $x.Z1), [long](N0 $x.Z2), [long](N0 $x.ED), [long](N0 $x.NK))
            foreach ($key in @($tot.Keys)) { $tot[$key] += [long](N0 $x[$key]) }
        }
        W ("    {0,-10} {1,6} {2,8} {3,6} {4,8} {5,6} {6,8} {7,6} {8,5} {9,5} {10,8}" -f '合計', $tot.N, $tot.YB, $tot.JS, $tot.J40, $tot.TL, $tot.KB, $tot.Z1, $tot.Z2, $tot.ED, $tot.NK)
        W '    (40字超 = 住所1〜3 をつないで 40 文字を超える人。令和9年度の上限は全角 40 文字)'
    }
    Sec '--- 2. 項目マスタ (T_KOMOKU) の列と、値ありの数 ---' {
        $cl = Q "SELECT COLUMN_NAME AS C, DATA_TYPE AS DT FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'T_KOMOKU' ORDER BY ORDINAL_POSITION" $null
        foreach ($c in $cl) {
            $cn = T0 $c.C
            if (-not (Safe $cn)) { continue }
            try {
                $v = Q ("SELECT SUM(CASE WHEN [" + $cn + "] IS NULL OR LTRIM(RTRIM(CONVERT(nvarchar(200), [" + $cn + "]))) IN ('', '0') THEN 0 ELSE 1 END) AS F, COUNT(DISTINCT CONVERT(nvarchar(200), [" + $cn + "])) AS D FROM T_KOMOKU") $null
                W ("    {0,-24} {1,-10} 値あり (空・0 以外) {2,4} / 種類 {3,4}" -f $cn, (T0 $c.DT), [long](N0 $v[0].F), [long](N0 $v[0].D))
            } catch { W ("    {0,-24} {1,-10} (数えられず)" -f $cn, (T0 $c.DT)) }
        }
    }
    Sec '--- 3. 喀痰・肥満度・便潜血の項目の、項目マスタの中身 (空の列は省く) ---' {
        $rows = Q "SELECT * FROM T_KOMOKU WHERE MEISYO1 LIKE N'%喀痰%' OR MEISYO1 LIKE N'%肥満度%' OR MEISYO1 LIKE N'%便潜血%回目%' ORDER BY KOMOKU_CD" $null
        foreach ($x in $rows) {
            $parts = @()
            foreach ($col in $x.Table.Columns) { $val = T0 $x[$col.ColumnName]; if ($val -ne '' -and $val -ne '0') { $parts += ($col.ColumnName + '=' + $val) } }
            W ("    " + ($parts -join ' / '))
        }
        if ($rows.Count -eq 0) { W '  該当なし' }
    }
    Sec '--- 4. 健診種別の名前 (T_KEN_SYUBETU) ---' {
        $r4 = Q "SELECT * FROM T_KEN_SYUBETU ORDER BY KENSIN_SYUBETU" $null
        foreach ($x in $r4) { W ("    {0,3}  {1}  ({2})" -f (T0 $x.KENSIN_SYUBETU), (T0 $x.SYUBETU_MEISYO), (T0 $x.OYA_MEISYO)) }
    }
}
finally { $conn.Close() }
W ''
W '  ★氏名・住所・番号の中身は出していません。このまま貼って大丈夫です。'
Save-Out
