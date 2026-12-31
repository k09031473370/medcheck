<#
  試し用の人 (テスト 花子) の過去の受付と、試し用の事業所のコースを調べる (check148.ps1)
  check148.bat をダブルクリックすると実行され、結果 r_check148.txt がメモ帳で開きます。
  DBは読むだけ。氏名は出さない。
    1. 試し用の人 (-KojinId) の過去の受付: 受診日・事業所番号・コース・種別・取消の印
    2. 試し用の事業所 (-Dantai) に登録されているコース
    3. 受診の表 (T_KENSIN) の列の名前 (協会の受付番号などの持ち場所を探す)
#>
[CmdletBinding()]
param(
    [string]$ConnFile = '\\KNSV\KenshinNavi\SQLSV\SQLServerConnect.txt',
    [string]$ConnectionString,
    [string]$KojinId = '1004516',
    [string]$Dantai = '9999999996'
)
$ErrorActionPreference = 'Stop'
$Here = $PSScriptRoot
if (-not $Here) { $Here = Split-Path -Parent $MyInvocation.MyCommand.Path }
$out = Join-Path $Here 'r_check148.txt'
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

W ("=== 試し用の人の過去の受付と、試し用の事業所のコース  {0} ===" -f (Get-Date -Format 'yyyy/MM/dd HH:mm'))
W '  ★氏名は出していません。DBは読むだけ。'
$conn = Open-Db
try {
    Sec ("--- 1. 試し用の人 (管理ID {0}) の過去の受付 ---" -f $KojinId) {
        $r = Q "SELECT s.PK_SEQ, s.D_KENSIN, s.UKE_NO_KENSA, LTRIM(RTRIM(ISNULL(CONVERT(varchar(30), s.DANTAI_CD1),''))) AS DC, LTRIM(RTRIM(ISNULL(s.COURSE_CD,''))) AS CC, s.F_TORIKESI, LTRIM(RTRIM(ISNULL(s.T_KENPO_ZOKU,''))) AS ZK, (SELECT COUNT(*) FROM T_KENSA k WHERE k.PK_SEQ = s.PK_SEQ) AS NK, (SELECT COUNT(*) FROM T_KENSA k WHERE k.PK_SEQ = s.PK_SEQ AND LTRIM(RTRIM(ISNULL(k.KEKKA,''))) <> '') AS NV, (SELECT TOP 1 c.MEISYO FROM T_COURSE1 c WHERE c.COURSE_CD = s.COURSE_CD AND c.DANTAI_CD1 = s.DANTAI_CD1) AS CM, (SELECT TOP 1 c.KENSIN_SYUBETU FROM T_COURSE1 c WHERE c.COURSE_CD = s.COURSE_CD AND c.DANTAI_CD1 = s.DANTAI_CD1) AS SY FROM T_KENSIN s WHERE s.KOJIN_ID = @k ORDER BY s.D_KENSIN" @{ k = $KojinId }
        W '    受診日      受付番号  事業所番号    コース      種別  取消  本人/家族  項目の枠  値あり  コース名'
        foreach ($x in $r) { W ("    {0,-10} {1,8}  {2,-12}  {3,-10} {4,4} {5,5} {6,9} {7,8} {8,7}  {9}" -f (T0 $x.D_KENSIN), (T0 $x.UKE_NO_KENSA), (T0 $x.DC), (T0 $x.CC), (T0 $x.SY), (T0 $x.F_TORIKESI), (T0 $x.ZK), [long](N0 $x.NK), [long](N0 $x.NV), (T0 $x.CM)) }
        if ($r.Count -eq 0) { W '  受付がありません (管理ID が受診の表の番号と違うのかもしれません)' }
    }
    Sec ("--- 2. 試し用の事業所 ({0}) に登録されているコース ---" -f $Dantai) {
        $r2 = Q "SELECT LTRIM(RTRIM(ISNULL(c.COURSE_CD,''))) AS CC, c.MEISYO AS CM, c.KENSIN_SYUBETU AS SY FROM T_COURSE1 c WHERE LTRIM(RTRIM(CONVERT(varchar(30), c.DANTAI_CD1))) = @d ORDER BY 1" @{ d = $Dantai }
        foreach ($x in $r2) { W ("    {0,-10} 種別 {1,3}  {2}" -f (T0 $x.CC), (T0 $x.SY), (T0 $x.CM)) }
        W ("  {0} 個" -f $r2.Count)
    }
    Sec '--- 3. 受診の表 (T_KENSIN) の列の名前 ---' {
        $r3 = Q "SELECT COLUMN_NAME AS C FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'T_KENSIN' ORDER BY ORDINAL_POSITION" $null
        $names = @($r3 | ForEach-Object { T0 $_.C })
        for ($p = 0; $p -lt $names.Count; $p += 8) { W ("    " + (($names[$p..([Math]::Min($p + 7, $names.Count - 1))]) -join ', ')) }
    }
}
finally { $conn.Close() }
W ''
W '  ★氏名は出していません。このまま貼って大丈夫です。'
Save-Out
