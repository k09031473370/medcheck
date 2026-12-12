<#
.SYNOPSIS
  裏面の「医療生協」の枠を当院の案内に入れ替えた結果報告書 305 を、健診ナビのテンプレートのフォルダに足す (place_305.ps1)

.DESCRIPTION
  - 同じフォルダの 305_当院案内.xlsx (301 をもとに作ったもの) を、301 と同じ名前の頭を 305 にして、最後に _当院 を付けて置く
  - 元の 301 には触らない。305 が既にあれば何もしない (上書きしない)
  - 301 が、305 を作ったときの 301 と同じかを確かめる (違えば知らせて止まる。健診ナビの更新などで 301 が変わったとき用)
  - y を押したときだけ置く
  - 消すときは、excel_tools の テンプレート305削除.bat (template_copy.ps1 -Undo 305)
#>
[CmdletBinding()]
param(
    [string]$Folder = '\\KNSV\KenshinNavi\11_健康診断結果報告書',
    [string]$Made = (Join-Path $PSScriptRoot '305_当院案内.xlsx'),
    [string]$Expect301 = '799b7c1c5a8a773ac48ebeeb312b767b5f4248913faf2ddfff8985b999009770',
    [switch]$Force
)
$ErrorActionPreference = 'Stop'
trap { Write-Host (" エラー: {0}" -f $_.Exception.Message) -ForegroundColor Red; break }
if (-not (Test-Path $Folder)) { throw "テンプレートのフォルダが見つかりません: $Folder" }
if (-not (Test-Path $Made)) { throw "305_当院案内.xlsx が同じフォルダにありません: $PSScriptRoot" }
$src = @(Get-ChildItem $Folder -Filter '301_*.xlsx' -File)
if ($src.Count -ne 1) { throw "301 のテンプレートが 1 つに決まりません ($($src.Count) 個): $Folder" }
$src = $src[0]
$exist = @(Get-ChildItem $Folder -Filter '305_*.xlsx' -File)
if ($exist.Count -gt 0) { throw "305 のテンプレートは既にあります: $($exist[0].Name)。先に テンプレート305削除.bat で消してから、もう一度実行してください" }

# 301 が、305 を作ったときと同じか (開いたまま・使用中でも読めるように共有で開く)
$fs = [System.IO.File]::Open($src.FullName, 'Open', 'Read', 'ReadWrite')
try { $hash = -join ([System.Security.Cryptography.SHA256]::Create().ComputeHash($fs) | ForEach-Object { $_.ToString('x2') }) } finally { $fs.Dispose() }
if ($hash -ne $Expect301) {
    Write-Host " ★今の 301 は、305 を作ったときの 301 と違います (健診ナビの更新や、Excel で開いて保存したなど)。" -ForegroundColor Yellow
    Write-Host '   305 は前の 301 をもとにしているので、表面などが今の 301 と食い違うかもしれません。' -ForegroundColor Yellow
    if (-not $Force) { Write-Host '   置かずに終わります。今の 301 を送ってもらえれば、それをもとに作り直します。'; return }
}

$newName = '305' + $src.Name.Substring(3) -replace '\.xlsx$', '_当院.xlsx'
$dest = Join-Path $Folder $newName
Write-Host ''
Write-Host ' 裏面を当院の案内に入れ替えた 305 を足します (元の 301 は変えません)' -ForegroundColor Cyan
Write-Host "   置く場所: $dest"
$ans = Read-Host ' 置きますか？ (y で置く)'
if ($ans -ne 'y') { Write-Host ' やめました。何も置いていません。'; return }
if (Test-Path $dest) { throw "既にあります: $dest" }
Copy-Item $Made $dest
Write-Host " 置きました: $dest" -ForegroundColor Green
Write-Host ' 健診ナビで結果報告書を印刷するとき、305 を選んでください (画面を開き直すと一覧に出ます)。'
Write-Host ' 出ない・プレビューでエラーになるときは、テンプレート305削除.bat で消せば元どおりです。'
