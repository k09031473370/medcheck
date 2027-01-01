<#
  試し用の人 (管理ID 1004516) の受付について、自動判定が入れた判定とコメントをそのまま出す (check161.ps1)
  東振協のコースで自動判定を押したとき、東振協のコード表の文が自動で入るかを確かめるため。
  check161.bat をダブルクリックすると実行され、結果 r_check161.txt がメモ帳で開きます。
  DBは読むだけ (SELECT のみ)。試し用の人だけを見る。
#>
[CmdletBinding()]
param(
    [string]$KojinId = '1004516',
    [string]$From = '2027/01/01',
    [string]$ConnFile = '\\KNSV\KenshinNavi\SQLSV\SQLServerConnect.txt',
    [string]$ConnectionString
)
$ErrorActionPreference = 'Stop'
$Here = $PSScriptRoot
if (-not $Here) { $Here = Split-Path -Parent $MyInvocation.MyCommand.Path }
$out = Join-Path $Here 'r_check161.txt'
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
if ($KojinId -notmatch '^\d+$') { throw "管理IDは数字で: $KojinId" }
if ($From -notmatch '^\d{4}/\d{2}/\d{2}$') { throw "日付は 2027/01/01 の形で: $From" }
function Cut([string]$s, [int]$n) { $x = ($s -replace '\s+', ' ').Trim(); if ($x.Length -gt $n) { return $x.Substring(0, $n) + '…' } else { return $x } }
W ("=== 試し用の人 (管理ID {0}) の判定とコメント  受診日 {1} から  ({2}) ===" -f $KojinId, $From, (Get-Date -Format 'yyyy/MM/dd HH:mm'))
W '  ★試し用の人だけです。DBは読むだけ。'
$conn = Open-Db
try {
    $ks = @((Invoke-DbQuery $conn "SELECT s.PK_SEQ AS PK, CONVERT(varchar(10), s.D_KENSIN, 111) AS YMD, s.UKE_NO_KENSA AS UKE, UPPER(LTRIM(RTRIM(ISNULL(s.COURSE_CD,'')))) AS CC, LTRIM(RTRIM(ISNULL(CONVERT(varchar(30), s.DANTAI_CD1),''))) AS DC, s.F_TORIKESI AS FT FROM T_KENSIN s WHERE s.KOJIN_ID = @k AND s.D_KENSIN >= @f ORDER BY s.D_KENSIN, s.PK_SEQ" @{ k = $KojinId; f = $From }).Rows)
    if ($ks.Count -eq 0) { W ''; W '  受付がありません (予約と受付が済んでいるかを見てください)' }
    foreach ($s1 in $ks) {
        $pk = $s1.PK
        W ''
        W ("■ 受診日 {0}  受付 {1}  コース {2}  取消 {3}  (PK_SEQ {4})" -f (T0 $s1.YMD), (T0 $s1.UKE), (T0 $s1.CC), (T0 $s1.FT), $pk)
        try {
            $c1 = @((Invoke-DbQuery $conn "SELECT LTRIM(RTRIM(ISNULL(MEISYO,''))) AS NM, KIJUN_CD, TYOHYO, F_KYOKAI, F_TOSINKYO, F_TOKUTEI FROM T_COURSE1 WHERE LTRIM(RTRIM(CONVERT(varchar(30), DANTAI_CD1))) = @d AND UPPER(LTRIM(RTRIM(COURSE_CD))) = @c" @{ d = (T0 $s1.DC); c = (T0 $s1.CC) }).Rows)
            foreach ($c in $c1) { W ("  コースの設定: {0} / 基準の組 {1} / 帳票 {2} / 協会の印 {3} / 東振協の印 {4} / 特定健診の印 {5}" -f (T0 $c.NM), (T0 $c.KIJUN_CD), (T0 $c.TYOHYO), (T0 $c.F_KYOKAI), (T0 $c.F_TOSINKYO), (T0 $c.F_TOKUTEI)) }
        } catch { W ('  コースの設定は読めませんでした: ' + $_.Exception.Message) }
        $rows = @((Invoke-DbQuery $conn "SELECT UPPER(LTRIM(RTRIM(k.KOMOKU_CD))) AS CD, LTRIM(RTRIM(ISNULL(m.MEISYO1,''))) AS NM, LTRIM(RTRIM(ISNULL(k.KEKKA,''))) AS KV, LTRIM(RTRIM(ISNULL(k.KEKKA_CD,''))) AS KC, LTRIM(RTRIM(ISNULL(k.HL,''))) AS HL, LTRIM(RTRIM(ISNULL(k.HANTEI_KIGO,''))) AS HK, LTRIM(RTRIM(ISNULL(k.HANTEI_CD,''))) AS HC FROM T_KENSA k LEFT JOIN T_KOMOKU m ON LTRIM(RTRIM(m.KOMOKU_CD)) = LTRIM(RTRIM(k.KOMOKU_CD)) WHERE k.PK_SEQ = @p ORDER BY k.KOMOKU_CD" @{ p = $pk }).Rows)
        W ("  項目の行 {0} 個" -f $rows.Count)
        W '  --- 値か判定が入っている項目 (コメントの枠を除く) ---'
        W '      記号        値                 HL  判定  文の番号      項目名'
        $n = 0
        foreach ($r in $rows) {
            $cd = (T0 $r.CD); if ($cd -match '^110[0-2][0-9]$') { continue }
            if ((T0 $r.KV) -eq '' -and (T0 $r.HK) -eq '') { continue }
            $n++; W ('      {0,-10}  {1,-18} {2,-3} {3,-4}  {4,-12}  {5}' -f $cd, (Cut (T0 $r.KV) 16), (T0 $r.HL), (T0 $r.HK), (T0 $r.HC), (T0 $r.NM))
        }
        if ($n -eq 0) { W '      まだ何も入っていません' }
        W '  --- コメントの枠 (11000 = 総合判定、11001 から = 医師指示事項) ---'
        $n = 0
        foreach ($r in $rows) {
            $cd = (T0 $r.CD); if ($cd -notmatch '^110[0-2][0-9]$') { continue }
            if ((T0 $r.KV) -eq '' -and (T0 $r.HK) -eq '' -and (T0 $r.KC) -eq '') { continue }
            $n++; W ('      {0}  判定 {1,-3} 番号 {2,-8} {3}' -f $cd, (T0 $r.HK), (T0 $r.KC), (Cut (T0 $r.KV) 90))
        }
        if ($n -eq 0) { W '      まだ何も入っていません (総合判定の前)' }
    }
}
finally { $conn.Close() }
W ''
W '  見方: コメントが【 】で始まれば健診ナビの自動の文。「血圧検査 …」の形で番号が 04030 のようなら東振協のコード表の文です。'
W '  ★試し用の人の情報だけです。このまま貼って大丈夫です。'
Save-Out
