<#
  変換の試しのあと: できたファイルと、DBに入ったものを探す (check149.ps1)
  check149.bat をダブルクリックすると実行され、結果 r_check149.txt がメモ帳で開きます。
  DBは読むだけ。ファイルは名前を見るだけ (開かない)。
    1. 直近 -Minutes 分のあいだに作られた・書き換えられたファイル (健診ナビのフォルダ、C:\ の直下、デスクトップなど)
    2. 試し用の人 (-KojinId) の -Day の受付の印 (受付・提出などのフラグ)
    3. その受付の番号 (PK_SEQ) を持つ行が、どのテーブルに何行あるか
#>
[CmdletBinding()]
param(
    [string]$ConnFile = '\\KNSV\KenshinNavi\SQLSV\SQLServerConnect.txt',
    [string]$ConnectionString,
    [string]$KojinId = '1004516',
    [string]$Day = '2027/04/01',
    [int]$Minutes = 45,
    [string]$Share = '\\KNSV\KenshinNavi'
)
$ErrorActionPreference = 'Stop'
$Here = $PSScriptRoot
if (-not $Here) { $Here = Split-Path -Parent $MyInvocation.MyCommand.Path }
$out = Join-Path $Here 'r_check149.txt'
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

W ("=== 変換の試しのあとの調べ  {0} ===" -f (Get-Date -Format 'yyyy/MM/dd HH:mm'))
W '  ★ファイルは名前を見るだけ。DBは読むだけ。'
Sec ("--- 1. 直近 {0} 分に作られた・書き換えられたファイル ---" -f $Minutes) {
    $since = (Get-Date).AddMinutes(-$Minutes)
    $spots = @(
        @{ P = 'C:\'; R = $false }, @{ P = 'C:\KenshinNavi'; R = $true },
        @{ P = [Environment]::GetFolderPath('Desktop'); R = $true }, @{ P = [Environment]::GetFolderPath('MyDocuments'); R = $false },
        @{ P = $Share; R = $false }, @{ P = (Join-Path $Share 'CSV'); R = $true }, @{ P = (Join-Path $Share 'XmlTemp'); R = $true }
    )
    $n = 0
    foreach ($sp in $spots) {
        if (-not (Test-Path $sp.P)) { continue }
        $rec = [bool]$sp.R; $fs = @(Get-ChildItem -Path $sp.P -File -Recurse:$rec -ErrorAction SilentlyContinue | Where-Object { ($_.LastWriteTime -ge $since -or $_.CreationTime -ge $since) -and $_.Name -notmatch '^r_check' })
        foreach ($f in ($fs | Sort-Object LastWriteTime | Select-Object -First 40)) { W ("    {0}  {1,10:N0} バイト  {2}" -f $f.LastWriteTime.ToString('HH:mm:ss'), $f.Length, $f.FullName); $n++ }
    }
    # ドライブの直下も見る (D: E: など)
    foreach ($dv in @(Get-PSDrive -PSProvider FileSystem | Where-Object { $_.Root -match '^[D-Z]:\\$' -and $_.DisplayRoot -eq $null })) {
        $fs = @(Get-ChildItem -Path $dv.Root -File -ErrorAction SilentlyContinue | Where-Object { $_.LastWriteTime -ge $since })
        foreach ($f in $fs) { W ("    {0}  {1,10:N0} バイト  {2}" -f $f.LastWriteTime.ToString('HH:mm:ss'), $f.Length, $f.FullName); $n++ }
    }
    if ($n -eq 0) { W '  見つかりません (ファイルではなく、DBの中に入ったのかもしれません)' }
}
$conn = Open-Db
try {
    $script:pk = $null
    Sec ("--- 2. 試し用の人 (管理ID {0}) の {1} の受付 ---" -f $KojinId, $Day) {
        $r = Q "SELECT * FROM T_KENSIN WHERE KOJIN_ID = @k AND D_KENSIN = @d" @{ k = $KojinId; d = $Day }
        if ($r.Count -eq 0) { W '  受付がありません'; return }
        foreach ($x in $r) {
            $script:pk = $x.PK_SEQ
            $parts = @()
            foreach ($col in $x.Table.Columns) {
                $cn = $col.ColumnName
                if ($cn -match 'KENPO_KIGO|KENPO_BANGO|HOKENSYANO|BIKO|TYUUI|MEMO') { continue }
                $val = T0 $x[$cn]; if ($val -ne '' -and $val -ne '0') { $parts += ($cn + '=' + $val) }
            }
            W ("    " + ($parts -join ' / '))
        }
    }
    Sec '--- 3. その受付の番号 (PK_SEQ) を持つ行が、どのテーブルに何行あるか ---' {
        if ($null -eq $script:pk) { W '  受付がないので調べません'; return }
        $tb = Q "SELECT c.TABLE_NAME AS T FROM INFORMATION_SCHEMA.COLUMNS c JOIN INFORMATION_SCHEMA.TABLES t ON t.TABLE_NAME = c.TABLE_NAME AND t.TABLE_TYPE = 'BASE TABLE' WHERE c.COLUMN_NAME = 'PK_SEQ' ORDER BY 1" $null
        foreach ($t in $tb) {
            $tn = T0 $t.T; if (-not (Safe $tn)) { continue }
            try { $c = Q ("SELECT COUNT(*) AS N FROM [" + $tn + "] WHERE PK_SEQ = @p") @{ p = $script:pk }; $nn = [long](N0 $c[0].N); if ($nn -gt 0) { W ("    {0,-24} {1,6} 行" -f $tn, $nn) } } catch { W ("    {0,-24} (数えられず)" -f $tn) }
        }
        try {
            $g = Q "SELECT G_SEQ, KEN_YMD, KEN_NO, FLG_GET, (SELECT COUNT(*) FROM T_KEKKA_G e WHERE e.G_SEQ = a.G_SEQ) AS NE FROM T_KANJA_G a WHERE a.PK_SEQ = @p" @{ p = $script:pk }
            foreach ($x in $g) { W ("    T_KANJA_G: G_SEQ={0} KEN_YMD={1} KEN_NO={2} FLG_GET={3} / T_KEKKA_G {4} 行" -f (T0 $x.G_SEQ), (T0 $x.KEN_YMD), (T0 $x.KEN_NO), (T0 $x.FLG_GET), [long](N0 $x.NE)) }
        } catch { }
    }
}
finally { $conn.Close() }
W ''
W '  ★試し用の人の情報だけです。このまま貼って大丈夫です。'
Save-Out
