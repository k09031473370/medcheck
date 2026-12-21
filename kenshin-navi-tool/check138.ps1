<#
  問診 22 項目のうち、どの質問が空かを人ごとに調べる (check138.ps1)
  check138.bat をダブルクリックすると実行され、結果 r_check138.txt がメモ帳で開きます。
  DBは読むだけ (SELECT のみ)。氏名は出さない。回答の中身は人ごとには出さない (入っているか空かだけ)。

  2026/12/21: 読み取りの Excel では 11/22 の受付 1 も 3 も問診 19 (飲酒量) が空なのに、健診ナビでは 1 は 22/22、3 は 21/22 だった。
  どの質問が空なのか、問診 19 がどう入っているのかを確かめる。
  見るもの:
    1. -Uke の人 (初期値 1・3・50・94) の、空の質問の番号
    2. 期間の全員: 質問ごとの「入り / 空 / 枠なし」の人数
    3. 問診 18 (飲酒頻度) と 問診 19 (飲酒量) の組み合わせの人数 (合計だけ。人ごとには出さない)
    4. 問診が 22 項目そろっていない人の一覧 (空の質問の番号つき)
  例: check138.bat
      check138.bat -Uke 1,3,50,94 -From 2026/11/22 -To 2026/11/24
  ★これは下調べ。何も書き換えない。
#>
[CmdletBinding()]
param(
    [string]$From = '2026/11/22',
    [string]$To = '2026/11/24',
    [string]$Uke = '1,3,50,94',
    [int]$MaxUke = 999,
    [string]$ConnFile = '\\KNSV\KenshinNavi\SQLSV\SQLServerConnect.txt',
    [string]$ConnectionString
)
$ErrorActionPreference = 'Stop'
$Here = $PSScriptRoot
if (-not $Here) { $Here = Split-Path -Parent $MyInvocation.MyCommand.Path }
$out = Join-Path $Here 'r_check138.txt'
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
foreach ($d in @($From, $To)) { if ($d -notmatch '^\d{4}/\d{2}/\d{2}$') { throw "日付は 2026/11/22 の形 (月日は 2 けた) で: $d" } }
$Q = @('084001', '084002', '084003', '084004', '084005', '084006', '084007', '084008', '084009', '084010', '084011', '084012', 'H30-0061', '084014', '084015', 'H30-0062', '084017', '084018', '084019', '084020', '084021', 'R06-0004')
$QN = @('服薬(血圧)', '服薬(血糖)', '服薬(脂質)', '脳卒中', '心臓病', '腎臓病', '貧血', '喫煙', '体重 20 歳から 10kg 増', '運動習慣', '身体活動', '歩行速度', 'かんで食べる', '食べる速度', '遅い夕食', '間食', '朝食ぬき', '飲酒頻度', '飲酒量', '睡眠・休養', '生活習慣の改善', '保健指導')
$qNo = @{}; for ($i = 0; $i -lt $Q.Count; $i++) { $qNo[$Q[$i]] = $i + 1 }
$lit = "'" + ($Q -join "','") + "'"
$ukeList = @($Uke -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ -match '^\d+$' } | ForEach-Object { [int]$_ })

W ("=== 問診 22 項目: どの質問が空かの調べ ({0}〜{1}、受付番号 1〜{2})  {3} ===" -f $From, $To, $MaxUke, (Get-Date -Format 'yyyy/MM/dd HH:mm'))
W '  ★氏名は出していません。回答の中身は、人ごとには出していません。DBは読むだけ。'

$conn = Open-Db
try {
    $rows = @((Invoke-DbQuery $conn @"
SELECT s.PK_SEQ AS PK, LTRIM(RTRIM(s.D_KENSIN)) AS YMD, s.UKE_NO_KENSA AS UK, UPPER(LTRIM(RTRIM(ISNULL(s.COURSE_CD,'')))) AS CCD,
       UPPER(LTRIM(RTRIM(k.KOMOKU_CD))) AS KC, LTRIM(RTRIM(ISNULL(k.KEKKA,''))) AS KV
FROM T_KENSIN s
LEFT JOIN T_KENSA k ON k.PK_SEQ = s.PK_SEQ AND UPPER(LTRIM(RTRIM(k.KOMOKU_CD))) IN ($lit)
WHERE s.F_TORIKESI = 0 AND s.D_KENSIN BETWEEN @f AND @t AND ISNULL(s.UKE_NO_KENSA, 0) BETWEEN 1 AND $MaxUke
ORDER BY s.D_KENSIN, s.UKE_NO_KENSA
"@ @{ f = $From; t = $To }).Rows)
}
finally { $conn.Close() }

$P = [ordered]@{}
foreach ($r in $rows) {
    $key = [string]$r.PK
    if (-not $P.Contains($key)) { $P[$key] = [pscustomobject]@{ Ymd = (T0 $r.YMD); Uke = [int](N0 $r.UK); Ccd = (T0 $r.CCD); V = @{} } }
    $kc = T0 $r.KC
    if ($kc -ne '') { $P[$key].V[$kc] = (T0 $r.KV) }
}
$all = @($P.Values)
function EmptyOf($o) { $e = @(); foreach ($c in $Q) { if ($o.V.ContainsKey($c) -and $o.V[$c] -eq '') { $e += ('問診' + $qNo[$c]) } }; return $e }
function NoFrameOf($o) { $e = @(); foreach ($c in $Q) { if (-not $o.V.ContainsKey($c)) { $e += ('問診' + $qNo[$c]) } }; return $e }

W ''
W ("--- 1. 受付番号 {0} の人 ---" -f ($ukeList -join '・'))
foreach ($u in $ukeList) {
    $hit = @($all | Where-Object { $_.Uke -eq $u })
    if ($hit.Count -eq 0) { W ("  受付 {0,3}: 期間の中にいません" -f $u); continue }
    foreach ($o in $hit) {
        $e = @(EmptyOf $o); $n = @(NoFrameOf $o)
        W ("  {0} 受付 {1,3}  {2,-4} 入り {3,2} / 22   空: {4}   枠なし: {5}" -f $o.Ymd, $o.Uke, $o.Ccd, (22 - $e.Count - $n.Count), $(if ($e.Count -gt 0) { $e -join '・' } else { 'なし' }), $(if ($n.Count -gt 0) { $n -join '・' } else { 'なし' }))
    }
}

W ''
W ("--- 2. 質問ごとの人数 (全 {0} 人) ---" -f $all.Count)
W '      番号  入り    空   枠なし   質問'
for ($i = 0; $i -lt $Q.Count; $i++) {
    $c = $Q[$i]; $a = 0; $b = 0; $n = 0
    foreach ($o in $all) { if (-not $o.V.ContainsKey($c)) { $n++ } elseif ($o.V[$c] -eq '') { $b++ } else { $a++ } }
    W ("      {0,3}  {1,5} {2,5}  {3,5}     {4} ({5})" -f ($i + 1), $a, $b, $n, $QN[$i], $c)
}

W ''
W '--- 3. 問診 18 (飲酒頻度) と 問診 19 (飲酒量) の組み合わせ (人数だけ) ---'
W '  問診 18 が「8 = 飲まない」の人は、受診票では問診 19 を書かないのが普通です。健診ナビに何が入っているかを見ます。'
W '      人数   問診18   問診19'
foreach ($g in ($all | Group-Object { '{0}|{1}' -f $(if ($_.V.ContainsKey('084018')) { $(if ($_.V['084018'] -eq '') { '(空)' } else { $_.V['084018'] }) } else { '(枠なし)' }), $(if ($_.V.ContainsKey('084019')) { $(if ($_.V['084019'] -eq '') { '(空)' } else { $_.V['084019'] }) } else { '(枠なし)' }) } | Sort-Object Name)) {
    $pp = $g.Name -split '\|'
    W ("      {0,4}   {1,-8} {2}" -f $g.Count, $pp[0], $pp[1])
}

$bad = @($all | Where-Object { (@(EmptyOf $_).Count + @(NoFrameOf $_).Count) -gt 0 })
W ''
W ("--- 4. 問診が 22 項目そろっていない人 ({0} 人。氏名なし) ---" -f $bad.Count)
foreach ($o in $bad) {
    $e = @(EmptyOf $o); $n = @(NoFrameOf $o)
    W ("      {0} 受付 {1,3}  {2,-4} 空: {3}   枠なし: {4}" -f $o.Ymd, $o.Uke, $o.Ccd, $(if ($e.Count -gt 0) { $e -join '・' } else { 'なし' }), $(if ($n.Count -gt 0) { $n -join '・' } else { 'なし' }))
}

W ''
W '=== 読み方 ==='
W '  3 で、問診 18 が 8 の人の問診 19 に同じ値がそろって入っていれば、取り込みのとき (または健診ナビ) が、飲まない人の飲酒量を決まった値で埋めています。'
W '  ★氏名も、人ごとの回答も出していません。このまま貼って大丈夫です。'
Save-Out
