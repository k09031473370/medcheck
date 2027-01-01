<#
  結果票のひな形 (201 番など) が、判定の記号をどう刷るかを調べる (check155.ps1)
  ひな形の Excel を読むだけで開き、判定の記号の説明 (凡例) の文字と、記号を読み替えていそうな数式を出す。
  check155.bat をダブルクリックすると実行され、結果 r_check155.txt がメモ帳で開きます。
  ファイルは読むだけで、一切変更しない。DB は使わない。ひな形なので氏名は入っていない。
#>
[CmdletBinding()]
param(
    [string]$Nos = '201,101,301',
    [string]$Folder = '\\KNSV\KenshinNavi\11_健康診断結果報告書',
    [string]$Words = '精密,精検,再検,治療,経過観察,要観察,異常なし,異常を認め,軽度異常,判定区分,判定不能,主治医',
    [int]$MaxLines = 40
)
$ErrorActionPreference = 'Stop'
$Here = $PSScriptRoot
if (-not $Here) { $Here = Split-Path -Parent $MyInvocation.MyCommand.Path }
$out = Join-Path $Here 'r_check155.txt'
$lines = New-Object System.Collections.Generic.List[string]
function W([string]$s) { $lines.Add($s) }
function Save-Out { [System.IO.File]::WriteAllLines($out, $lines, (New-Object System.Text.UTF8Encoding($true))); Start-Process notepad.exe $out }
trap {
    W ''; W (" エラー: {0}`n   {1} 行目: {2}" -f $_.Exception.Message, $_.InvocationInfo.ScriptLineNumber, ([string]$_.InvocationInfo.Line).Trim())
    Save-Out; break
}
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
function Dec([string]$s) { return [System.Net.WebUtility]::HtmlDecode($s) }
function Cut([string]$s, [int]$n) { $x = ($s -replace '\s+', ' ').Trim(); if ($x.Length -gt $n) { return $x.Substring(0, $n) + '…' } else { return $x } }
W ("=== 結果票のひな形は、判定の記号をどう刷るか  ({0}) ===" -f (Get-Date -Format 'yyyy/MM/dd HH:mm'))
W '  ★ひな形を読むだけです。何も書き換えていません。'
W ('  フォルダ: ' + $Folder)
if (-not (Test-Path $Folder)) { throw "ひな形のフォルダが見つかりません: $Folder" }
$noList = @($Nos -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ -match '^\d+$' })
$wordList = @($Words -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' })
$all = @(Get-ChildItem -LiteralPath $Folder -File | Where-Object { $_.Name -notlike '~$*' -and $_.Extension -match '^\.xls[xm]$' })
W ''
W ("--- 0. フォルダにあるひな形 ({0} 個。番号の若い順に名前だけ) ---" -f $all.Count)
foreach ($f in ($all | Sort-Object Name)) { W ('    {0}   ({1:yyyy/MM/dd})' -f $f.Name, $f.LastWriteTime) }
foreach ($no in $noList) {
    $hit = @($all | Where-Object { $_.Name -like ($no + '*') })
    W ''
    W ("=== {0} 番 ===" -f $no)
    if ($hit.Count -eq 0) { W '    この番号で始まるひな形がありません'; continue }
    foreach ($f in $hit) {
        W ('  ■ ' + $f.Name)
        $fs = $null; $zip = $null
        try {
            $fs = New-Object System.IO.FileStream($f.FullName, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
            $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Read)
            $texts = New-Object System.Collections.Generic.List[string]
            $forms = New-Object System.Collections.Generic.List[string]
            foreach ($e in $zip.Entries) {
                $en = $e.FullName
                if ($en -notmatch '\.xml$') { continue }
                if ($en -notmatch '^xl/(sharedStrings\.xml|worksheets/[^/]+\.xml|drawings/[^/]+\.xml|comments[^/]*\.xml)$') { continue }
                $sr = New-Object System.IO.StreamReader($e.Open(), [System.Text.Encoding]::UTF8)
                $xml = $sr.ReadToEnd(); $sr.Close()
                if ($en -eq 'xl/sharedStrings.xml') {
                    foreach ($m in [regex]::Matches($xml, '<si>(.*?)</si>', 'Singleline')) {
                        $one = ''
                        foreach ($t in [regex]::Matches($m.Groups[1].Value, '<t[^>]*>(.*?)</t>', 'Singleline')) { $one += $t.Groups[1].Value }
                        $one = (Dec $one); if ($one.Trim() -ne '') { $texts.Add($one) }
                    }
                }
                elseif ($en -match '^xl/worksheets/') {
                    foreach ($m in [regex]::Matches($xml, '<f[^>]*>(.*?)</f>', 'Singleline')) { $fx = (Dec $m.Groups[1].Value); if ($fx -ne '') { $forms.Add($fx) } }
                }
                else {
                    foreach ($m in [regex]::Matches($xml, '<a:p>(.*?)</a:p>|<text>(.*?)</text>', 'Singleline')) {
                        $one = ''
                        foreach ($t in [regex]::Matches($m.Value, '<(?:a:)?t[^>]*>(.*?)</(?:a:)?t>', 'Singleline')) { $one += $t.Groups[1].Value }
                        $one = (Dec $one); if ($one.Trim() -ne '') { $texts.Add($one) }
                    }
                }
            }
            W ('    文字 {0:N0} 個 / 数式 {1:N0} 個' -f $texts.Count, $forms.Count)
            W '    (1) 判定の説明らしい文字'
            $seen = @{}; $n1 = 0
            foreach ($tx in $texts) {
                $ok = $false; foreach ($wd in $wordList) { if ($tx.Contains($wd)) { $ok = $true; break } }
                if (-not $ok) { continue }
                $c1 = (Cut $tx 160); if ($seen.ContainsKey($c1)) { continue }; $seen[$c1] = 1
                if ($n1 -ge $MaxLines) { continue }; $n1++
                W ('        ' + $c1)
            }
            if ($seen.Count -eq 0) { W '        見つかりません' } elseif ($seen.Count -gt $n1) { W ('        … ほかに {0} 個' -f ($seen.Count - $n1)) }
            W '    (2) 1〜3 文字だけの文字 (記号の見出しかもしれないもの)'
            $short = @{}
            foreach ($tx in $texts) { $sx = $tx.Trim(); if ($sx.Length -ge 1 -and $sx.Length -le 3 -and $sx -match '^[A-Za-zＡ-Ｚ0-9０-９]+$') { $short[$sx] = 1 } }
            if ($short.Count -eq 0) { W '        ありません' } else { W ('        ' + (@($short.Keys | Sort-Object) -join '  ')) }
            W '    (3) 記号を読み替えていそうな数式 (引用符つきの 1 文字の英字を 2 つ以上含むもの)'
            $seenF = @{}; $n2 = 0
            foreach ($fx in $forms) {
                if ([regex]::Matches($fx, '"[A-Za-zＡ-Ｚ]"').Count -lt 2) { continue }
                $c2 = (Cut $fx 220); if ($seenF.ContainsKey($c2)) { continue }; $seenF[$c2] = 1
                if ($n2 -ge 25) { continue }; $n2++
                W ('        ' + $c2)
            }
            if ($seenF.Count -eq 0) { W '        ありません' } elseif ($seenF.Count -gt $n2) { W ('        … ほかに {0} 個' -f ($seenF.Count - $n2)) }
        }
        catch { W ('    読めませんでした: ' + $_.Exception.Message) }
        finally { if ($zip) { $zip.Dispose() }; if ($fs) { $fs.Dispose() } }
    }
}
W ''
W '  ★ひな形を読んだだけです。氏名は入っていません。このまま貼って大丈夫です。'
Save-Out
