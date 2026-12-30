<#
  協会けんぽの提出ファイル (今の健診ナビが出しているもの) の形を調べる (check146.ps1)
  check146.bat をダブルクリックすると実行され、結果 r_check146.txt がメモ帳で開きます。
  DBにはつながない。ファイルは読むだけ (書かない・動かさない・消さない)。
  ★中身 (氏名・番号・住所・検査値) は出さない。出すのは ファイル名・行数・項目の数・「何番目の項目が何行で埋まっているか」だけ。

  見るもの:
    1. 健診ナビの協会けんぽの設定ファイル (出力先のパスなど。中身はパスだけ)
    2. 出力先のフォルダにあるファイルの名前 (新しい順)
    3. いちばん新しい 結果データ CSV・請求データ CSV・固定長 TXT の形
       (行数、1 行の項目の数、埋まっている項目の番号、令和9年度で変わる項目 = 14・503・504・505 番の埋まり方)
  -Dir で、提出ファイルのあるフォルダを直接指定できる (例: check146.bat -Dir "D:\協会提出")
#>
[CmdletBinding()]
param(
    [string]$Share = '\\KNSV\KenshinNavi',
    [string]$Dir = '',
    [int]$MaxFiles = 40
)
$ErrorActionPreference = 'Stop'
$Here = $PSScriptRoot
if (-not $Here) { $Here = Split-Path -Parent $MyInvocation.MyCommand.Path }
$out = Join-Path $Here 'r_check146.txt'
$lines = New-Object System.Collections.Generic.List[string]
function W([string]$s) { $lines.Add($s) }
function Save-Out { [System.IO.File]::WriteAllLines($out, $lines, (New-Object System.Text.UTF8Encoding($true))); Start-Process notepad.exe $out }
trap {
    W ''; W (" エラー: {0}`n   {1} 行目: {2}" -f $_.Exception.Message, $_.InvocationInfo.ScriptLineNumber, ([string]$_.InvocationInfo.Line).Trim())
    Save-Out; break
}
function Sec([string]$title, [scriptblock]$block) {
    W ''; W $title
    try { & $block } catch { W ("  ★この部分は読めませんでした: {0}" -f $_.Exception.Message) }
}
$sjis = [System.Text.Encoding]::GetEncoding(932)
function Ranges($nums) {
    $a = @($nums | Sort-Object -Unique); if ($a.Count -eq 0) { return '(なし)' }
    $outp = New-Object System.Collections.Generic.List[string]; $st = $a[0]; $pv = $a[0]
    for ($k = 1; $k -le $a.Count; $k++) {
        if ($k -lt $a.Count -and $a[$k] -eq $pv + 1) { $pv = $a[$k]; continue }
        if ($st -eq $pv) { $outp.Add([string]$st) } else { $outp.Add(([string]$st + '-' + [string]$pv)) }
        if ($k -lt $a.Count) { $st = $a[$k]; $pv = $a[$k] }
    }
    return ($outp -join ', ')
}
function Shape([string]$v) {
    # 値そのものは出さず、形だけ (数字=9, 英字=A, カナ=ｶ, 漢字かな=漢, 記号はそのまま) にする
    $t = $v -replace '[0-9０-９]', '9' -replace '[A-Za-zＡ-Ｚａ-ｚ]', 'A' -replace '[ｦ-ﾟァ-ヶー]', 'ｶ' -replace '[ぁ-ん一-龥々]', '漢'
    if ($t.Length -gt 24) { $t = $t.Substring(0, 24) + '…' }
    return $t
}
function Read-Csv([string]$path) {
    Add-Type -AssemblyName Microsoft.VisualBasic
    $p = New-Object Microsoft.VisualBasic.FileIO.TextFieldParser($path, $sjis)
    $p.TextFieldType = [Microsoft.VisualBasic.FileIO.FieldType]::Delimited; $p.SetDelimiters(','); $p.HasFieldsEnclosedInQuotes = $true
    $rows = New-Object System.Collections.Generic.List[object]
    try { while (-not $p.EndOfData) { $rows.Add($p.ReadFields()) } } finally { $p.Close() }
    return ,$rows
}
function Show-Csv([string]$path, [int[]]$focus) {
    $fi = Get-Item $path
    W ("  ファイル: {0}  ({1:N0} バイト, {2})" -f $fi.Name, $fi.Length, $fi.LastWriteTime.ToString('yyyy/MM/dd HH:mm'))
    $rows = Read-Csv $path
    if ($rows.Count -eq 0) { W '    0 行'; return }
    $cnts = @($rows | ForEach-Object { $_.Count } | Group-Object | Sort-Object { [int]$_.Name })
    W ("    行数 {0} / 1 行の項目の数: {1}" -f $rows.Count, ((@($cnts | ForEach-Object { ($_.Name + ' 個 × ' + $_.Count + ' 行') })) -join ', '))
    $maxc = [int](($rows | ForEach-Object { $_.Count } | Measure-Object -Maximum).Maximum)
    $fill = New-Object 'int[]' ($maxc + 1)
    foreach ($r in $rows) { for ($c = 0; $c -lt $r.Count; $c++) { if (([string]$r[$c]).Trim() -ne '') { $fill[$c + 1]++ } } }
    $allF = @(); $someF = @(); $noneF = @()
    for ($c = 1; $c -le $maxc; $c++) { if ($fill[$c] -eq $rows.Count) { $allF += $c } elseif ($fill[$c] -gt 0) { $someF += $c } else { $noneF += $c } }
    W ("    全行で埋まっている項目: {0}" -f (Ranges $allF))
    W ("    一部の行で埋まっている項目: {0}" -f (Ranges $someF))
    W ("    全行で空の項目: {0}" -f (Ranges $noneF))
    foreach ($c in $focus) {
        if ($c -gt $maxc) { W ("    {0} 番: この番号の項目はありません" -f $c); continue }
        $vals = @($rows | ForEach-Object { if ($_.Count -ge $c) { ([string]$_[$c - 1]).Trim() } } | Where-Object { $_ -ne '' })
        $shapes = @($vals | ForEach-Object { Shape $_ } | Group-Object | Sort-Object Count -Descending | Select-Object -First 4)
        W ("    {0} 番: 値あり {1} / {2} 行   形: {3}" -f $c, $vals.Count, $rows.Count, $(if ($shapes.Count) { ((@($shapes | ForEach-Object { ('「' + $_.Name + '」×' + $_.Count) })) -join ' ') } else { '(空)' }))
    }
}

W ("=== 協会けんぽの提出ファイルの形の調べ  {0} ===" -f (Get-Date -Format 'yyyy/MM/dd HH:mm'))
W '  ★氏名・番号・住所・検査値の中身は出していません (形と数だけ)。ファイルは読むだけ。'

$dirs = New-Object System.Collections.Generic.List[string]
if ($Dir -ne '') { $dirs.Add($Dir) }
Sec '--- 1. 健診ナビの協会けんぽの設定ファイル ---' {
    $cfg = @((Join-Path $Share 'CSV\協会けんぽ\協会_出力先.txt'), (Join-Path $Share '協会管掌出力パス.ini'), (Join-Path $Share 'CSV\協会けんぽ\協会予定者名簿取込先パス.txt'), (Join-Path $Share 'CSV\協会けんぽ\協会_保険者番号参照先.txt'), (Join-Path $Share 'CSV\協会けんぽ\協会_一般健診眼底検査自動判別.txt'), (Join-Path $Share 'CSV\協会けんぽ\協会_尿沈渣結果自動作成.txt'))
    foreach ($f in $cfg) {
        if (-not (Test-Path $f)) { W ("  {0}: 見えません" -f $f); continue }
        $tx = [System.IO.File]::ReadAllText($f, $sjis)
        $ln = @($tx -split "`r?`n" | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' } | Select-Object -First 6)
        W ("  {0}:" -f $f.Substring($Share.Length))
        foreach ($l in $ln) { W ("      {0}" -f $l); if ($l -match '^([A-Za-z]:\\|\\\\)') { $dirs.Add($l) } }
    }
}
Sec '--- 2. 出力先のフォルダにあるファイル (新しい順) ---' {
    $script:found = @()
    foreach ($d in @($dirs | Sort-Object -Unique)) {
        if (-not (Test-Path $d)) { W ("  {0}: 見えません" -f $d); continue }
        $fs = @(Get-ChildItem -Path $d -File -Recurse -ErrorAction SilentlyContinue | Where-Object { $_.Name -match 'HLE-|KPNC|MPNC|SIKAKU|KENSHIN|SEIKYU|\.csv$|\.txt$' } | Sort-Object LastWriteTime -Descending)
        W ("  {0}: {1} 個" -f $d, $fs.Count)
        foreach ($f in ($fs | Select-Object -First $MaxFiles)) {
            # ファイル名に氏名が入ることはない形 (HLE-…・KPNC など) だけ名前を出す。それ以外は拡張子と大きさだけ
            $nm = $(if ($f.Name -match '^(HLE-|KPNC|MPNC|SIKAKU)') { $f.Name } else { ('(名前は出しません)' + $f.Extension) })
            W ("    {0}  {1,12:N0} バイト  {2}" -f $f.LastWriteTime.ToString('yyyy/MM/dd HH:mm'), $f.Length, $nm)
        }
        $script:found += $fs
    }
    if ($dirs.Count -eq 0) { W '  出力先のパスが設定ファイルから読めませんでした。-Dir でフォルダを指定してください。' }
}
Sec '--- 3. いちばん新しい提出ファイルの形 ---' {
    $ke = @($script:found | Where-Object { $_.Name -match '^HLE-KENSHIN-KETUKA' } | Select-Object -First 1)
    $se = @($script:found | Where-Object { $_.Name -match '^HLE-KENSHIN-SEIKYU' } | Select-Object -First 1)
    $kp = @($script:found | Where-Object { $_.Name -match '^KPNC' } | Select-Object -First 1)
    if ($ke.Count) { W ' [結果データ CSV]'; Show-Csv $ke[0].FullName @(1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 261, 262, 263, 264, 419, 420, 441, 503, 504, 505) } else { W ' [結果データ CSV] HLE-KENSHIN-KETUKA で始まるファイルは見つかりません' }
    if ($se.Count) { W ' [請求データ CSV]'; Show-Csv $se[0].FullName @(1, 2, 3, 4, 5, 6, 7, 8, 9, 10) } else { W ' [請求データ CSV] HLE-KENSHIN-SEIKYU で始まるファイルは見つかりません' }
    if ($kp.Count) {
        W ' [固定長 KPNC]'
        $by = [System.IO.File]::ReadAllBytes($kp[0].FullName)
        $tx2 = $sjis.GetString($by); $ls = @($tx2 -split "`r?`n" | Where-Object { $_ -ne '' })
        $lens = @($ls | ForEach-Object { $sjis.GetByteCount($_) } | Group-Object | Sort-Object { [int]$_.Name })
        W ("  ファイル: {0}  ({1:N0} バイト, {2})  行数 {3} / 1 行の長さ: {4}" -f $kp[0].Name, $by.Length, $kp[0].LastWriteTime.ToString('yyyy/MM/dd HH:mm'), $ls.Count, ((@($lens | ForEach-Object { ($_.Name + ' バイト × ' + $_.Count + ' 行') })) -join ', '))
    } else { W ' [固定長 KPNC] KPNC で始まるファイルは見つかりません' }
}
W ''
W '  ★中身は出していません。このまま貼って大丈夫です。'
Save-Out
