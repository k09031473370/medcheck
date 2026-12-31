<#
  変換の出力先さがし その2 (check150.ps1)
  check150.bat をダブルクリックすると実行され、結果 r_check150.txt がメモ帳で開きます。数分かかります。
  DBは読むだけ。ファイルは名前を見るだけ (開かない)。
    1. 今日の -From 〜 -To の間に書き換えられたファイルを、C ドライブ全体と健診ナビの共有フォルダから探す
       (Windows・ブラウザの作業用フォルダ・報告書PDF は除く)
    2. SQL Server にあるデータベースの名前
    3. その時間に書き込みがあったテーブル (全データベース)
#>
[CmdletBinding()]
param(
    [string]$ConnFile = '\\KNSV\KenshinNavi\SQLSV\SQLServerConnect.txt',
    [string]$ConnectionString,
    [string]$From = '12:14',
    [string]$To = '12:18',
    [string]$Share = '\\KNSV\KenshinNavi',
    [int]$Max = 150
)
$ErrorActionPreference = 'Stop'
$Here = $PSScriptRoot
if (-not $Here) { $Here = Split-Path -Parent $MyInvocation.MyCommand.Path }
$out = Join-Path $Here 'r_check150.txt'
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

W ("=== 変換の出力先さがし その2  {0} ===" -f (Get-Date -Format 'yyyy/MM/dd HH:mm'))
W '  ★ファイルは名前を見るだけ。DBは読むだけ。'
$t1 = [datetime]::Today.Add([timespan]::Parse($From)); $t2 = [datetime]::Today.Add([timespan]::Parse($To))
Sec ("--- 1. 今日の {0}〜{1} に書き換えられたファイル ---" -f $From, $To) {
    $skip = '\\Windows\\|\\Microsoft\\Edge|\\Packages\\|\\OneDrive\\|\\報告書PDF\\|\\\$Recycle|\\Google\\Chrome|\\Mozilla\\|\\AppData\\Local\\Microsoft\\|\\AppData\\Roaming\\Microsoft\\|\\ProgramData\\Microsoft\\|\\Claude|\\AnthropicClaude|\\CrashDumps|\\INetCache|\\D3DSCache|\\Outlook|r_check|\\excel_tools\\'
    $n = 0
    foreach ($root in @('C:\', $Share)) {
        if (-not (Test-Path $root)) { W ("  {0}: 見えません" -f $root); continue }
        $stack = New-Object System.Collections.Generic.Stack[string]; $stack.Push($root)
        while ($stack.Count -gt 0) {
            $d = $stack.Pop()
            if (($d + '\') -match $skip) { continue }
            try {
                foreach ($f in [System.IO.Directory]::EnumerateFiles($d)) {
                    try { $lw = [System.IO.File]::GetLastWriteTime($f) } catch { continue }
                    if ($lw -ge $t1 -and $lw -le $t2 -and $f -notmatch $skip) {
                        $n++; if ($n -le $Max) { W ("    {0}  {1,10:N0} バイト  {2}" -f $lw.ToString('HH:mm:ss'), (New-Object System.IO.FileInfo($f)).Length, $f) }
                    }
                }
                foreach ($sd in [System.IO.Directory]::EnumerateDirectories($d)) {
                    try { if (((New-Object System.IO.DirectoryInfo($sd)).Attributes -band [System.IO.FileAttributes]::ReparsePoint) -eq 0) { $stack.Push($sd) } } catch { }
                }
            } catch { }
        }
    }
    W ("  {0} 個 (多いときは {1} 個まで表示)" -f $n, $Max)
}
$conn = Open-Db
try {
    Sec '--- 2. SQL Server にあるデータベース ---' {
        $r = Q "SELECT name AS N, create_date AS C FROM sys.databases ORDER BY database_id" $null
        foreach ($x in $r) { W ("    {0,-30} 作成 {1}" -f (T0 $x.N), ([datetime]$x.C).ToString('yyyy/MM/dd')) }
    }
    Sec ("--- 3. 今日の {0} 以降に書き込みがあったテーブル (全データベース) ---" -f $From) {
        $r3 = Q "SELECT DB_NAME(s.database_id) AS D, OBJECT_NAME(s.object_id, s.database_id) AS T, MAX(s.last_user_update) AS U FROM sys.dm_db_index_usage_stats s WHERE s.last_user_update >= @f GROUP BY s.database_id, s.object_id ORDER BY 3" @{ f = $t1 }
        foreach ($x in $r3) { W ("    {0}  {1,-22} {2}" -f ([datetime]$x.U).ToString('HH:mm:ss'), (T0 $x.D), (T0 $x.T)) }
        if ($r3.Count -eq 0) { W '  ありません' }
    }
}
finally { $conn.Close() }
W ''
W '  ★中身は出していません。'
Save-Out
