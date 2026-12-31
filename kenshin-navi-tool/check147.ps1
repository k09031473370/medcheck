<#
  協会けんぽの固定長ファイル KPNC.TXT の形を調べる (check147.ps1)
  check147.bat をダブルクリックすると実行され、結果 r_check147.txt がメモ帳で開きます。
  ファイルは読むだけ (書かない)。DBにはつながない。
  ★中身 (氏名・番号・検査値) は出さない。出すのは 場所・行数・長さ・「何バイト目が空か」・先頭と末尾の形 (数字=9 などに置き換えたもの) だけ。
  -File で KPNC.TXT の場所を直接指定できる。指定しないと -Roots のフォルダから探す (C:\Windows などは見ない)。
#>
[CmdletBinding()]
param(
    [string]$File = '',
    [string]$Roots = 'C:\Users,C:\KenshinNavi,D:\',
    [int]$Head = 120,
    [int]$Tail = 260
)
$ErrorActionPreference = 'Stop'
$Here = $PSScriptRoot
if (-not $Here) { $Here = Split-Path -Parent $MyInvocation.MyCommand.Path }
$out = Join-Path $Here 'r_check147.txt'
$lines = New-Object System.Collections.Generic.List[string]
function W([string]$s) { $lines.Add($s) }
function Save-Out { [System.IO.File]::WriteAllLines($out, $lines, (New-Object System.Text.UTF8Encoding($true))); Start-Process notepad.exe $out }
trap {
    W ''; W (" エラー: {0}`n   {1} 行目: {2}" -f $_.Exception.Message, $_.InvocationInfo.ScriptLineNumber, ([string]$_.InvocationInfo.Line).Trim())
    Save-Out; break
}
$sjis = [System.Text.Encoding]::GetEncoding(932)
W ("=== KPNC.TXT の形の調べ  {0} ===" -f (Get-Date -Format 'yyyy/MM/dd HH:mm'))
W '  ★氏名・番号・検査値の中身は出していません (形と数だけ)。ファイルは読むだけ。'
$list = @()
if ($File -ne '') { $list = @(Get-Item $File) }
else {
    foreach ($r in ($Roots -split ',')) { $rt = $r.Trim(); if (Test-Path $rt) { $list += @(Get-ChildItem -Path $rt -Recurse -File -ErrorAction SilentlyContinue | Where-Object { $_.Name -match '^(KPNC|KNPC).*\.TXT$' }) } }
    if ($list.Count -eq 0 -and (Test-Path 'C:\KPNC.TXT')) { $list = @(Get-Item 'C:\KPNC.TXT') }
    foreach ($x in @(Get-ChildItem -Path 'C:\' -File -ErrorAction SilentlyContinue | Where-Object { $_.Name -match '^(KPNC|KNPC).*\.TXT$' })) { if (@($list | Where-Object { $_.FullName -eq $x.FullName }).Count -eq 0) { $list += $x } }
}
$list = @($list | Sort-Object LastWriteTime -Descending)
W ''
W ("--- 1. 見つかった KPNC / KNPC ファイル {0} 個 (新しい順) ---" -f $list.Count)
foreach ($f in ($list | Select-Object -First 30)) { W ("    {0}  {1,10:N0} バイト  {2}" -f $f.LastWriteTime.ToString('yyyy/MM/dd HH:mm'), $f.Length, $f.FullName) }
if ($list.Count -eq 0) { W '  見つかりません。-File で場所を指定してください。'; Save-Out; return }

$t = $list[0]
$by = [System.IO.File]::ReadAllBytes($t.FullName)
# 行に分ける (CRLF / LF)
$rows = New-Object System.Collections.Generic.List[object]
$st = 0
for ($p = 0; $p -lt $by.Length; $p++) {
    if ($by[$p] -eq 10) { $en = $p; if ($en -gt $st -and $by[$en - 1] -eq 13) { $en-- }; if ($en -gt $st) { $seg = New-Object 'byte[]' ($en - $st); [Array]::Copy($by, $st, $seg, 0, $en - $st); $rows.Add($seg) }; $st = $p + 1 }
}
if ($st -lt $by.Length) { $seg = New-Object 'byte[]' ($by.Length - $st); [Array]::Copy($by, $st, $seg, 0, $by.Length - $st); $rows.Add($seg) }
W ''
W ("--- 2. いちばん新しいファイルの形: {0} ---" -f $t.FullName)
$lens = @($rows | ForEach-Object { $_.Length } | Group-Object | Sort-Object { [int]$_.Name })
W ("  行数 {0} / 1 行の長さ: {1}" -f $rows.Count, ((@($lens | ForEach-Object { ($_.Name + ' バイト × ' + $_.Count + ' 行') })) -join ', '))
$len = [int](($rows | ForEach-Object { $_.Length } | Measure-Object -Minimum).Minimum)

function ShapeOf([byte[]]$b, [int]$from, [int]$n) {
    # 1 バイトずつ形にする: 数字=9 英字=A 半角カナ=ｶ 空白=_ 全角の 1 バイト目=漢 2 バイト目=. その他の記号はそのまま
    $sb = New-Object System.Text.StringBuilder; $k = $from
    while ($k -lt ($from + $n) -and $k -lt $b.Length) {
        $c = $b[$k]
        if ($c -eq 32) { [void]$sb.Append('_') }
        elseif ($c -ge 48 -and $c -le 57) { [void]$sb.Append('9') }
        elseif (($c -ge 65 -and $c -le 90) -or ($c -ge 97 -and $c -le 122)) { [void]$sb.Append('A') }
        elseif ($c -ge 161 -and $c -le 223) { [void]$sb.Append('ｶ') }
        elseif (($c -ge 129 -and $c -le 159) -or ($c -ge 224 -and $c -le 252)) { [void]$sb.Append('漢.'); $k++ }
        else { [void]$sb.Append([char]$c) }
        $k++
    }
    return $sb.ToString()
}
W ''
W ("--- 3. 先頭 {0} バイトの形 (1 行目と 2 行目。数字=9 英字=A 半角カナ=ｶ 空白=_ 全角=漢.) ---" -f $Head)
for ($q = 0; $q -lt [Math]::Min(2, $rows.Count); $q++) { W ("    " + (ShapeOf $rows[$q] 0 $Head)) }
W ''
W ("--- 4. 末尾 {0} バイトの形 (1 行目と 2 行目) ---" -f $Tail)
for ($q = 0; $q -lt [Math]::Min(2, $rows.Count); $q++) { $fr = [Math]::Max(0, $rows[$q].Length - $Tail); W ("    {0} バイト目から: {1}" -f ($fr + 1), (ShapeOf $rows[$q] $fr $Tail)) }
W ''
W '--- 5. 全部の行で空白になっている場所 (何バイト目〜何バイト目。20 バイト以上続くところだけ) ---'
$blank = New-Object 'bool[]' $len
for ($p = 0; $p -lt $len; $p++) { $ok = $true; foreach ($rw in $rows) { if ($rw[$p] -ne 32) { $ok = $false; break } }; $blank[$p] = $ok }
$tot = 0; $p = 0
while ($p -lt $len) {
    if ($blank[$p]) { $s0 = $p; while ($p -lt $len -and $blank[$p]) { $p++ }; $tot += ($p - $s0); if (($p - $s0) -ge 20) { W ("    {0,5} 〜 {1,5} バイト目  ({2} バイト)" -f ($s0 + 1), $p, ($p - $s0)) } }
    else { $p++ }
}
W ("  空白の合計 {0} / {1} バイト" -f $tot, $len)
W ''
W '  ★中身は出していません。このまま貼って大丈夫です。'
Save-Out
