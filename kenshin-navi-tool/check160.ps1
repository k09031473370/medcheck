<#
  東振協のコード表の文が、なぜ手で入れ直す形になっているかを DB から調べる (check160.ps1)
  (1) 文が「一覧から選んだ形」(番号つき) で入っているか  (2) 一覧 (T_SYOKEN2) の中での持ち方
  (3) 自動の文のマスタ (T_HANTEIS) に東振協の文があるか  (4) コースに判定や文の型を切り替える欄があるか
  (5) 東振協・指示・所見に関係しそうな表の名前
  check160.bat をダブルクリックすると実行され、結果 r_check160.txt がメモ帳で開きます。
  DBは読むだけ (SELECT のみ)。氏名・受付番号・担当者名は出さない。
#>
[CmdletBinding()]
param(
    [string]$From = '2026/10/01',
    [string]$To = '',
    [string]$ConnFile = '\\KNSV\KenshinNavi\SQLSV\SQLServerConnect.txt',
    [string]$ConnectionString
)
$ErrorActionPreference = 'Stop'
$Here = $PSScriptRoot
if (-not $Here) { $Here = Split-Path -Parent $MyInvocation.MyCommand.Path }
$out = Join-Path $Here 'r_check160.txt'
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
if ($From -notmatch '^\d{4}/\d{2}/\d{2}$' -or $To -notmatch '^\d{4}/\d{2}/\d{2}$') { throw "日付は 2026/10/01 の形で: $From $To" }
function Nz([string]$s) { return ($s -replace '[\s\u3000]+', '') }
function Cut([string]$s, [int]$n) { $x = ($s -replace '\s+', ' ').Trim(); if ($x.Length -gt $n) { return $x.Substring(0, $n) + '…' } else { return $x } }
function Sec([string]$title, [scriptblock]$blk) { W ''; W $title; try { & $blk } catch { W ('    読めませんでした: ' + $_.Exception.Message) } }
function Qr([string]$sql, $prm) { if ($prm) { return , @((Invoke-DbQuery $conn $sql $prm).Rows) } else { return , @((Invoke-DbQuery $conn $sql).Rows) } }
W ("=== 東振協の文は、なぜ手で入れ直す形なのか (DB から)  {0} 〜 {1}  ({2}) ===" -f $From, $To, (Get-Date -Format 'yyyy/MM/dd HH:mm'))
W '  ★氏名・受付番号・担当者名は出していません。DBは読むだけ。'
$conn = Open-Db
try {
    $mst = Qr "SELECT LTRIM(RTRIM(ISNULL(SYOKEN_CD,''))) AS SC, LTRIM(RTRIM(ISNULL(KEKKA_CD,''))) AS KC, ISNULL(SYOKEN,'') AS SY FROM T_SYOKEN2 WHERE ISNULL(SYOKEN,'') <> ''" $null
    $byText = @{}; foreach ($m in $mst) { $k = Nz (T0 $m.SY); if ($k -ne '' -and -not $byText.ContainsKey($k)) { $byText[$k] = @{ SC = (T0 $m.SC); KC = (T0 $m.KC) } } }

    Sec '--- 1. 東振協のコースのコメントは、一覧から選んだ形 (番号つき) で入っているか ---' {
        $rows = Qr "SELECT LTRIM(RTRIM(k.KOMOKU_CD)) AS CD, ISNULL(k.KEKKA,'') AS KV, LTRIM(RTRIM(ISNULL(k.KEKKA_CD,''))) AS KC FROM T_KENSIN s JOIN T_KENSA k ON k.PK_SEQ = s.PK_SEQ WHERE s.F_TORIKESI = 0 AND s.D_KENSIN >= @f AND s.D_KENSIN <= @t AND (UPPER(LTRIM(RTRIM(s.COURSE_CD))) LIKE 'T%' OR UPPER(LTRIM(RTRIM(s.COURSE_CD))) LIKE 'SHT%') AND LTRIM(RTRIM(k.KOMOKU_CD)) LIKE '110[0-2][0-9]' AND LTRIM(RTRIM(k.KOMOKU_CD)) <> '11000' AND LTRIM(RTRIM(ISNULL(k.KEKKA,''))) NOT IN ('','#')" @{ f = $From; t = $To }
        $c = @{ '一覧と同じ文・同じ番号' = 0; '一覧と同じ文・番号が違う' = 0; '一覧と同じ文・番号なし' = 0; '一覧にない文・番号あり' = 0; '一覧にない文・番号なし' = 0 }
        $scCnt = @{}
        foreach ($r in $rows) {
            $k = Nz (T0 $r.KV); $kc = (T0 $r.KC)
            if ($byText.ContainsKey($k)) {
                $sc = $byText[$k].SC; if ($scCnt.ContainsKey($sc)) { $scCnt[$sc]++ } else { $scCnt[$sc] = 1 }
                if ($kc -eq '') { $c['一覧と同じ文・番号なし']++ } elseif ($kc -eq $byText[$k].KC) { $c['一覧と同じ文・同じ番号']++ } else { $c['一覧と同じ文・番号が違う']++ }
            }
            else { if ($kc -eq '') { $c['一覧にない文・番号なし']++ } else { $c['一覧にない文・番号あり']++ } }
        }
        W ('    コメント {0:N0} 個' -f $rows.Count)
        foreach ($k in @('一覧と同じ文・同じ番号', '一覧と同じ文・番号が違う', '一覧と同じ文・番号なし', '一覧にない文・番号あり', '一覧にない文・番号なし')) { W ('      {0,-16} {1,6:N0} 個' -f $k, $c[$k]) }
        W ('    一覧のどの組の文か: ' + (@($scCnt.Keys | Sort-Object | ForEach-Object { ('{0}:{1}' -f $_, $scCnt[$_]) }) -join '  '))
        W '    見方: 「同じ番号」が多い = 画面の一覧から選んで入れている / 「番号なし」が多い = 文字を貼っているか、別の道具で入れている'
    }

    Sec '--- 2. 一覧 (T_SYOKEN2) の中で、東振協のコード表の文はどう持たれているか ---' {
        $g = @{}
        foreach ($m in $mst) { $sc = (T0 $m.SC); if (-not $g.ContainsKey($sc)) { $g[$sc] = @{ N = 0; T = 0 } }; $g[$sc].N++; if ((T0 $m.SY) -match '年１回の健診|項目については|６ヶ月後|３ヶ月後') { $g[$sc].T++ } }
        foreach ($sc in ($g.Keys | Sort-Object)) { if ($g[$sc].T -gt 0) { W ('    組 {0,-10} 文 {1,5:N0} 個 / うち東振協らしい文 {2,5:N0} 個' -f $sc, $g[$sc].N, $g[$sc].T) } }
        W '    例 (番号 | 文。血圧・脂質・総合の文から 30 個まで):'
        $n = 0
        foreach ($m in ($mst | Sort-Object @{ Expression = { T0 $_.SC } }, @{ Expression = { T0 $_.KC } })) {
            $sy = (T0 $m.SY); if ($sy -notmatch '^(血圧検査|脂質代謝検査|総合コメント|内科診察)') { continue }
            if ($n -ge 30) { break }; $n++
            W ('      {0,-8} {1,-8} {2}' -f (T0 $m.SC), (T0 $m.KC), (Cut $sy 70))
        }
        $t1 = Qr "SELECT * FROM T_SYOKEN1 WHERE LTRIM(RTRIM(SYOKEN_CD)) = 'SOUGOU'" $null
        if ($t1.Count -gt 0) { $cols = @($t1[0].Table.Columns | ForEach-Object { $_.ColumnName }); W ('    T_SYOKEN1 の SOUGOU の行: ' + (@($cols | ForEach-Object { $_ + '=' + (Cut (T0 $t1[0][$_]) 30) }) -join ' | ')) }
    }

    Sec '--- 3. 自動の文のマスタ (T_HANTEIS) に、東振協のコード表の文はあるか ---' {
        $h = Qr "SELECT LTRIM(RTRIM(HANTEI_CD)) AS HC, ISNULL(SYOKEN,'') AS SY FROM T_HANTEIS" $null
        $hit = @($h | Where-Object { (T0 $_.SY) -match '年１回の健診|項目については|６ヶ月後|３ヶ月後|専門外来' })
        $br = @($h | Where-Object { (T0 $_.SY) -match '^\s*【' })
        W ('    全部で {0:N0} 行 / 【 】で始まる文 {1:N0} 行 / 東振協らしい文 {2:N0} 行' -f $h.Count, $br.Count, $hit.Count)
        $n = 0; foreach ($r in $hit) { if ($n -ge 15) { break }; $n++; W ('      {0,-12} {1}' -f (T0 $r.HC), (Cut (T0 $r.SY) 70)) }
        $suf = @{}
        foreach ($r in $h) { $hc = (T0 $r.HC); $s2 = '(ほか)'; if ($hc -match '([HL]?[A-Z][0-9]?)$') { $s2 = $Matches[1] }; if ($suf.ContainsKey($s2)) { $suf[$s2]++ } else { $suf[$s2] = 1 } }
        W ('    番号の末尾の種類: ' + (@($suf.Keys | Sort-Object | ForEach-Object { ('{0}:{1}' -f $_, $suf[$_]) }) -join '  '))
    }

    Sec '--- 4. コース (T_COURSE1) に、判定や文の型を切り替えそうな欄はあるか ---' {
        $cols = Qr "SELECT COLUMN_NAME AS CN, DATA_TYPE AS DT FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'T_COURSE1' ORDER BY ORDINAL_POSITION" $null
        W ('    欄の名前: ' + (@($cols | ForEach-Object { T0 $_.CN }) -join ', '))
        foreach ($cdef in $cols) {
            $cn = (T0 $cdef.CN)
            if ($cn -notmatch '^[A-Za-z0-9_]+$') { continue }
            if ($cn -notmatch 'HANTEI|KIJUN|SYOKEN|COMMENT|PTN|PATTERN|KBN|KUBUN|SYUBETU|TYOHYO|HOKEN|KENPO|TYPE|FLG|^F_') { continue }
            $d = Qr ("SELECT CASE WHEN UPPER(LTRIM(RTRIM(COURSE_CD))) LIKE 'SHT%' THEN '東振協院内' WHEN UPPER(LTRIM(RTRIM(COURSE_CD))) LIKE 'T%' THEN '東振協巡回' ELSE 'ほか' END AS G, LTRIM(RTRIM(ISNULL(CONVERT(varchar(40), [$cn]),''))) AS V, COUNT(*) AS N FROM T_COURSE1 GROUP BY CASE WHEN UPPER(LTRIM(RTRIM(COURSE_CD))) LIKE 'SHT%' THEN '東振協院内' WHEN UPPER(LTRIM(RTRIM(COURSE_CD))) LIKE 'T%' THEN '東振協巡回' ELSE 'ほか' END, LTRIM(RTRIM(ISNULL(CONVERT(varchar(40), [$cn]),'')))") $null
            if (@($d | ForEach-Object { T0 $_.V } | Select-Object -Unique).Count -gt 12) { W ('    {0,-20} (値の種類が多いので省略)' -f $cn); continue }
            $line = ('    {0,-20}' -f $cn)
            foreach ($gname in @('東振協院内', '東振協巡回', 'ほか')) { $line += (' [' + $gname + '] ' + (@($d | Where-Object { (T0 $_.G) -eq $gname } | Sort-Object @{ Expression = { T0 $_.V } } | ForEach-Object { ('{0}:{1}' -f $(if ((T0 $_.V) -eq '') { '空' } else { T0 $_.V }), $_.N) }) -join ' ')) }
            W $line
        }
    }

    Sec '--- 5. 東振協・指示・所見・判定・基準に関係しそうな表の名前と行数 ---' {
        $tb = Qr "SELECT TABLE_NAME AS TN FROM INFORMATION_SCHEMA.TABLES WHERE TABLE_TYPE = 'BASE TABLE' AND (TABLE_NAME LIKE '%TOS%' OR TABLE_NAME LIKE '%TOU%' OR TABLE_NAME LIKE '%TSK%' OR TABLE_NAME LIKE '%SIJI%' OR TABLE_NAME LIKE '%SHIJI%' OR TABLE_NAME LIKE '%COMMENT%' OR TABLE_NAME LIKE '%SYOKEN%' OR TABLE_NAME LIKE '%HANTEI%' OR TABLE_NAME LIKE '%KIJUN%' OR TABLE_NAME LIKE '%SOUGOU%' OR TABLE_NAME LIKE '%SOGO%' OR TABLE_NAME LIKE '%HENKAN%' OR TABLE_NAME LIKE '%SETTEI%' OR TABLE_NAME LIKE '%CONFIG%') ORDER BY 1" $null
        foreach ($r in $tb) {
            $tn = (T0 $r.TN); if ($tn -notmatch '^[A-Za-z0-9_]+$') { continue }
            $n = 0; try { $n = [int](Qr ("SELECT COUNT(*) AS N FROM [$tn]") $null)[0].N } catch { $n = -1 }
            $cl = Qr "SELECT COLUMN_NAME AS CN FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = @t ORDER BY ORDINAL_POSITION" @{ t = $tn }
            W ('    {0,-24} {1,7:N0} 行   欄: {2}' -f $tn, $n, (Cut (@($cl | ForEach-Object { T0 $_.CN }) -join ', ') 150))
        }
        if ($tb.Count -eq 0) { W '    見つかりません' }
    }

    Sec '--- 6. T_KENSA の欄の名前 (入れた人・入れた時刻を持っているか) ---' {
        $cl = Qr "SELECT COLUMN_NAME AS CN FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'T_KENSA' ORDER BY ORDINAL_POSITION" $null
        W ('    ' + (@($cl | ForEach-Object { T0 $_.CN }) -join ', '))
    }
}
finally { $conn.Close() }
W ''
W '  ★氏名・受付番号・担当者名は出していません。このまま貼って大丈夫です。'
Save-Out
