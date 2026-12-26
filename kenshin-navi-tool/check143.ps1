<#
  ある日・ある受付番号の人の、血糖・中性脂肪まわりの項目が DB にどの記号で入っているかを見る (check143.ps1)
  結果票に値が出ない理由 (空腹時と随時で記号が違う、など) を調べるため。比べる相手の受付番号も並べる。
  check143.bat をダブルクリックすると実行され、結果 r_check143.txt がメモ帳で開きます。
  DBは読むだけ (SELECT のみ)。氏名は出さない。
#>
[CmdletBinding()]
param(
    [string]$Day = '2026/12/16',
    [string]$Uke = '4,1,7',
    [string]$Words = '血糖,グルコース,中性脂肪,トリグリ,TG,ＴＧ,採血,食後,空腹,メタボ,保健指導',
    [string]$ConnFile = '\\KNSV\KenshinNavi\SQLSV\SQLServerConnect.txt',
    [string]$ConnectionString
)
$ErrorActionPreference = 'Stop'
$Here = $PSScriptRoot
if (-not $Here) { $Here = Split-Path -Parent $MyInvocation.MyCommand.Path }
$out = Join-Path $Here 'r_check143.txt'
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
if ($Day -notmatch '^\d{4}/\d{2}/\d{2}$') { throw "日付は 2026/12/16 の形で: $Day" }
$ukeList = @($Uke -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ -match '^\d+$' })
$wordList = @($Words -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' })
W ("=== {0} 受付 {1} の 血糖・中性脂肪まわりの項目  {2} ===" -f $Day, ($ukeList -join '・'), (Get-Date -Format 'yyyy/MM/dd HH:mm'))
W '  ★氏名は出していません。DBは読むだけ。'
$conn = Open-Db
try {
    $prm = @{ d = $Day }; $cond = @()
    for ($i = 0; $i -lt $wordList.Count; $i++) { $prm[('w' + $i)] = ('%' + $wordList[$i] + '%'); $cond += ('m.MEISYO1 LIKE @w' + $i) }
    $rows = @((Invoke-DbQuery $conn ("SELECT s.UKE_NO_KENSA AS UKE, LTRIM(RTRIM(ISNULL(s.COURSE_CD,''))) AS CC, UPPER(LTRIM(RTRIM(k.KOMOKU_CD))) AS KC, LTRIM(RTRIM(ISNULL(m.MEISYO1,''))) AS NM, LTRIM(RTRIM(ISNULL(k.KEKKA,''))) AS KV, LTRIM(RTRIM(ISNULL(k.HL,''))) AS HL, LTRIM(RTRIM(ISNULL(k.HANTEI_KIGO,''))) AS HK FROM T_KENSIN s JOIN T_KENSA k ON k.PK_SEQ = s.PK_SEQ JOIN T_KOMOKU m ON LTRIM(RTRIM(m.KOMOKU_CD)) = LTRIM(RTRIM(k.KOMOKU_CD)) WHERE s.F_TORIKESI = 0 AND s.D_KENSIN = @d AND s.UKE_NO_KENSA IN (" + ($ukeList -join ',') + ") AND (" + ($cond -join ' OR ') + ") ORDER BY k.KOMOKU_CD, s.UKE_NO_KENSA") $prm).Rows)
}
finally { $conn.Close() }
W ''
W '--- 項目ごとに、受付番号を横に並べる (値 [HL/判定]。「枠なし」= その項目の行が無い、「空」= 行はあるが値が無い) ---'
$codes = @($rows | ForEach-Object { T0 $_.KC } | Select-Object -Unique)
$hd = '    記号         '; foreach ($u in $ukeList) { $hd += ('{0,-18}' -f ('受付 ' + $u)) }; W ($hd + '項目名')
foreach ($kc in $codes) {
    $line = ('    {0,-12} ' -f $kc); $nm = ''
    foreach ($u in $ukeList) {
        $r = @($rows | Where-Object { (T0 $_.KC) -eq $kc -and (T0 $_.UKE) -eq $u })
        if ($r.Count -eq 0) { $cell = '枠なし' }
        else { $nm = (T0 $r[0].NM); $v = (T0 $r[0].KV); if ($v.Length -gt 10) { $v = $v.Substring(0, 10) + '…' }; $cell = $(if ($v -eq '') { '空' } else { $v }); $ex = ((T0 $r[0].HL) + '/' + (T0 $r[0].HK)).Trim('/'); if ($ex -ne '') { $cell += (' [' + $ex + ']') } }
        $line += ('{0,-18}' -f $cell)
    }
    if ($nm -eq '') { $nm = (T0 (@($rows | Where-Object { (T0 $_.KC) -eq $kc })[0]).NM) }
    W ($line + $nm)
}
if ($codes.Count -eq 0) { W '  該当なし' }
W ''
W '  ★氏名は出していません。このまま貼って大丈夫です。'
Save-Out
