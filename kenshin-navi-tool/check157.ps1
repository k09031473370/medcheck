<#
  エコー以外の検査 (視力・BMI・腹囲 など) に判定「M」が付いている人を、受診日・受付番号・氏名で一覧にする (check157.ps1)
  check157.bat をダブルクリックすると実行され、結果 out\M判定の人_氏名あり.txt がメモ帳で開きます。
  DBは読むだけ (SELECT のみ)。★氏名が入るので、結果は out フォルダにだけ出す。チャットには貼らない。
#>
[CmdletBinding()]
param(
    [string]$From = '2026/04/01',
    [string]$To = '',
    [string]$Sym = 'M',
    [string]$ConnFile = '\\KNSV\KenshinNavi\SQLSV\SQLServerConnect.txt',
    [string]$ConnectionString
)
$ErrorActionPreference = 'Stop'
$Here = $PSScriptRoot
if (-not $Here) { $Here = Split-Path -Parent $MyInvocation.MyCommand.Path }
$OutDir = Join-Path $Here 'out'
if (-not (Test-Path $OutDir)) { [void](New-Item -ItemType Directory -Path $OutDir) }
$out = Join-Path $OutDir 'M判定の人_氏名あり.txt'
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
if ($To -eq '') { $To = (Get-Date -Format 'yyyy/MM/dd') }
if ($From -notmatch '^\d{4}/\d{2}/\d{2}$' -or $To -notmatch '^\d{4}/\d{2}/\d{2}$') { throw "日付は 2026/04/01 の形で: $From $To" }
if ($Sym -notmatch '^[A-Za-z0-9]{1,4}$') { throw "記号は英数字で: $Sym" }
W ("=== エコー以外の検査に判定「{0}」が付いている人  {1} 〜 {2}  ({3}) ===" -f $Sym, $From, $To, (Get-Date -Format 'yyyy/MM/dd HH:mm'))
W '  ★★ 氏名が入っています。このファイルはチャットやメールに貼らないでください。院内で見るだけにしてください。 ★★'
W '  DBは読むだけ。何も変えていません。'
$conn = Open-Db
try {
    $rows = @((Invoke-DbQuery $conn "SELECT s.PK_SEQ AS PK, CONVERT(varchar(10), s.D_KENSIN, 111) AS YMD, s.UKE_NO_KENSA AS UKE, UPPER(LTRIM(RTRIM(ISNULL(s.COURSE_CD,'')))) AS CC, LTRIM(RTRIM(ISNULL(g.KANJI_SIMEI,''))) AS NAME, UPPER(LTRIM(RTRIM(k.KOMOKU_CD))) AS CD, LTRIM(RTRIM(ISNULL(m.MEISYO1,''))) AS NM, LTRIM(RTRIM(ISNULL(k.KEKKA,''))) AS KV, LTRIM(RTRIM(ISNULL(k.HL,''))) AS HL FROM T_KENSIN s JOIN T_KENSA k ON k.PK_SEQ = s.PK_SEQ LEFT JOIN T_KOJIN1 g ON g.KOJIN_ID = s.KOJIN_ID LEFT JOIN T_KOMOKU m ON LTRIM(RTRIM(m.KOMOKU_CD)) = LTRIM(RTRIM(k.KOMOKU_CD)) WHERE s.F_TORIKESI = 0 AND s.D_KENSIN >= @f AND s.D_KENSIN <= @t AND UPPER(LTRIM(RTRIM(ISNULL(k.HANTEI_KIGO,'')))) = @s AND LTRIM(RTRIM(k.KOMOKU_CD)) NOT LIKE '077731%' AND LTRIM(RTRIM(k.KOMOKU_CD)) NOT LIKE '01730%' ORDER BY s.D_KENSIN, s.UKE_NO_KENSA, k.KOMOKU_CD" @{ f = $From; t = $To; s = $Sym.ToUpper() }).Rows)
}
finally { $conn.Close() }
W ''
$last = ''; $np = 0
foreach ($r in $rows) {
    $pk = [string]$r.PK
    if ($pk -ne $last) {
        $last = $pk; $np++
        W ''
        W ("■ {0}  受付 {1}  コース {2}  {3}" -f (T0 $r.YMD), (T0 $r.UKE), (T0 $r.CC), (T0 $r.NAME))
    }
    $v = (T0 $r.KV); if ($v.Length -gt 30) { $v = $v.Substring(0, 30) + '…' }
    $hl = (T0 $r.HL); if ($hl -ne '') { $hl = ' [' + $hl + ']' }
    W ("      {0,-10} {1}  値 {2}{3}  判定 {4}" -f (T0 $r.CD), (T0 $r.NM), $v, $hl, $Sym)
}
W ''
W ("  合計 {0} 人 / {1} 件" -f $np, $rows.Count)
W ''
W '  確かめ方: 健診ナビの結果入力の画面で、受診日と受付番号からその人を開き、上の検査の判定の欄を見てください。'
W '  ★★ 氏名が入っています。貼らないでください。 ★★'
Save-Out
Write-Host ''
Write-Host ("  {0} 人 / {1} 件。結果は out フォルダに出しました (氏名あり。貼らないでください)。" -f $np, $rows.Count)
