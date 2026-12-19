<#
  協会けんぽのコースで、胃の検査の結果がないのに「胃あり」の金額で健保に請求している人を調べる (check137.ps1)
  check137.bat をダブルクリックすると実行され、結果 r_check137.txt がメモ帳で開きます。
  DBは読むだけ (SELECT のみ)。氏名は出さない (受診日・受付番号・事業所名・コースだけ)。検査の値・所見は出さない (入っているかどうかだけ)。

  2026/12/19 の check136 で、協会一般健診(院内) に「胃部X線の枠も内視鏡もないのに、健保 14,135 円」の人が 21 人いた。
  胃の検査をやっていないのに胃ありの金額のままなのか、別の項目に結果が入っているのかを見分ける。
  決めごと:
    協会のコース      = コースの名前に「協会」を含むコース (-KyokaiWord)
    胃の検査を受けた  = -DoneCodes の項目 (初期値 077300A 胃部X線、077811A・B・C 胃部内視鏡) のどれかに結果か判定がある
    胃ありの金額      = コースの行 (連番 1) の健保料金が -MinKenpo (初期値 10,000 円) 以上
    受診したか        = その人の検査の表に、結果の入っている行が 1 つでもあるか (0 なら、予約だけで来ていない見込み)
  見るもの:
    0. 名前に胃の検査らしい言葉を含む項目と、協会のコースの人での入り方
    1. コース × コース料金 × 胃の状態 の人数
    2. 対象の人 (胃の結果がないのに胃ありの金額) のまとめ
    3. 対象の人の一覧 (胃に関係する項目の入り方つき)
  ★これは下調べ。何も書き換えない。
#>
[CmdletBinding()]
param(
    [string]$From = '2026/04/01',
    [string]$To = '',
    [string]$KyokaiWord = '協会',
    [string]$DoneCodes = '077300A,077811A,077811B,077811C',
    [string]$Words = '胃部,胃Ｘ,胃X,胃透視,胃内視鏡,バリウム,上部消化管',
    [int]$MinKenpo = 10000,
    [int]$MaxList = 300,
    [string]$ConnFile = '\\KNSV\KenshinNavi\SQLSV\SQLServerConnect.txt',
    [string]$ConnectionString
)
$ErrorActionPreference = 'Stop'
$Here = $PSScriptRoot
if (-not $Here) { $Here = Split-Path -Parent $MyInvocation.MyCommand.Path }
$out = Join-Path $Here 'r_check137.txt'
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
foreach ($d in @($From, $To)) { if ($d -notmatch '^\d{4}/\d{2}/\d{2}$') { throw "日付は 2026/04/01 の形 (月日は 2 けた) で: $d" } }
$wordList = @($Words -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' })
$doneList = @($DoneCodes -split ',' | ForEach-Object { $_.Trim().ToUpper() } | Where-Object { $_ -match '^[A-Z0-9_\-]+$' })
if ($doneList.Count -eq 0) { throw '-DoneCodes が空です。' }

W ("=== 協会のコース: 胃の検査の結果がないのに、胃ありの金額で請求している人の調べ ({0}〜{1})  {2} ===" -f $From, $To, (Get-Date -Format 'yyyy/MM/dd HH:mm'))
W '  ★氏名も検査の値も出していません。DBは読むだけ。'
W ("  胃の検査を受けた = {0} のどれかに結果がある / 胃ありの金額 = コースの行の健保が {1} 円以上" -f ($doneList -join '・'), (Yen $MinKenpo))

$WHO = "s.F_TORIKESI = 0 AND s.D_KENSIN BETWEEN @f AND @t AND c.MEISYO LIKE @kw"
$JOINC = "JOIN T_COURSE1 c ON c.COURSE_CD = s.COURSE_CD AND c.DANTAI_CD1 = s.DANTAI_CD1"
$base = @{ f = $From; t = $To; kw = ('%' + $KyokaiWord + '%') }
$conn = Open-Db
try {
    $prm = @{}; $cond = @()
    for ($i = 0; $i -lt $wordList.Count; $i++) { $prm[('w' + $i)] = ('%' + $wordList[$i] + '%'); $cond += ('MEISYO1 LIKE @w' + $i) }
    $itemRows = @((Invoke-DbQuery $conn ("SELECT UPPER(LTRIM(RTRIM(KOMOKU_CD))) AS KC, MAX(LTRIM(RTRIM(ISNULL(MEISYO1,'')))) AS NM FROM T_KOMOKU WHERE " + ($cond -join ' OR ') + " GROUP BY UPPER(LTRIM(RTRIM(KOMOKU_CD))) ORDER BY 1") $prm).Rows)
    $ITEM = [ordered]@{}
    foreach ($r in $itemRows) { $kc = T0 $r.KC; if ($kc -match '^[A-Z0-9_\-]+$') { $ITEM[$kc] = (T0 $r.NM) } }
    foreach ($c in $doneList) { if (-not $ITEM.Contains($c)) { $ITEM[$c] = '(名前では見つからなかった項目)' } }
    $lit = "'" + (@($ITEM.Keys) -join "','") + "'"

    $people = @((Invoke-DbQuery $conn @"
SELECT s.PK_SEQ AS PK, LTRIM(RTRIM(s.D_KENSIN)) AS YMD, s.UKE_NO_KENSA AS UK,
       UPPER(LTRIM(RTRIM(ISNULL(s.COURSE_CD,'')))) AS CCD, LTRIM(RTRIM(ISNULL(c.MEISYO,''))) AS CNM,
       LTRIM(RTRIM(ISNULL(d.MEISYO1,''))) AS DNM,
       r1.KENPO_RYOUKIN AS K1, r1.DANTAI_RYOUKIN AS D1, r1.KOJIN_RYOUKIN AS J1, r9.KENPO_RYOUKIN AS K9,
       ISNULL(a.NV, 0) AS NV, ISNULL(a.NR, 0) AS NR
FROM T_KENSIN s
$JOINC
LEFT JOIN M_DANTAI d ON d.DANTAI_CD1 = s.DANTAI_CD1
LEFT JOIN T_RYOUKIN r1 ON r1.PK_SEQ = s.PK_SEQ AND r1.REN = 1
LEFT JOIN T_RYOUKIN r9 ON r9.PK_SEQ = s.PK_SEQ AND r9.REN = 99
LEFT JOIN (SELECT k.PK_SEQ, COUNT(*) AS NR, SUM(CASE WHEN LTRIM(RTRIM(ISNULL(k.KEKKA,''))) <> '' THEN 1 ELSE 0 END) AS NV
           FROM T_KENSA k JOIN T_KENSIN s2 ON s2.PK_SEQ = k.PK_SEQ WHERE s2.F_TORIKESI = 0 AND s2.D_KENSIN BETWEEN @f AND @t GROUP BY k.PK_SEQ) a ON a.PK_SEQ = s.PK_SEQ
WHERE $WHO
ORDER BY s.D_KENSIN, s.UKE_NO_KENSA
"@ $base).Rows)
    $kensaRows = @((Invoke-DbQuery $conn "SELECT s.PK_SEQ AS PK, UPPER(LTRIM(RTRIM(k.KOMOKU_CD))) AS KC, MAX(CASE WHEN LTRIM(RTRIM(ISNULL(k.KEKKA,''))) <> '' OR LTRIM(RTRIM(ISNULL(k.HANTEI_KIGO,''))) <> '' THEN 1 ELSE 0 END) AS HV FROM T_KENSIN s $JOINC JOIN T_KENSA k ON k.PK_SEQ = s.PK_SEQ WHERE $WHO AND UPPER(LTRIM(RTRIM(k.KOMOKU_CD))) IN ($lit) GROUP BY s.PK_SEQ, UPPER(LTRIM(RTRIM(k.KOMOKU_CD)))" $base).Rows)
}
finally { $conn.Close() }

$P = @{}
foreach ($r in $people) {
    $P[[string]$r.PK] = [pscustomobject]@{ Ymd = (T0 $r.YMD); Uke = (T0 $r.UK); Ccd = (T0 $r.CCD); Cnm = (T0 $r.CNM); Dnm = (T0 $r.DNM)
        K1 = (N0 $r.K1); D1 = (N0 $r.D1); J1 = (N0 $r.J1); K9 = (N0 $r.K9); NV = [int](N0 $r.NV); NR = [int](N0 $r.NR); Res = @(); Frame = @(); Done = $false }
}
$itemStat = @{}
foreach ($kc in $ITEM.Keys) { $itemStat[$kc] = [pscustomobject]@{ Frame = 0; Res = 0 } }
foreach ($k in $kensaRows) {
    $key = [string]$k.PK; $kc = T0 $k.KC
    if (-not $P.ContainsKey($key)) { continue }
    $itemStat[$kc].Frame++
    if ([int](N0 $k.HV) -eq 1) { $P[$key].Res += $kc; $itemStat[$kc].Res++; if ($doneList -contains $kc) { $P[$key].Done = $true } } else { $P[$key].Frame += $kc }
}
$all = @($P.Values)
function StateOf($o) { if ($o.Done) { return '胃の結果あり' } elseif (@($o.Frame | Where-Object { $doneList -contains $_ }).Count -gt 0) { return '胃の枠だけ' } else { return '胃の枠なし' } }

W ''
W ("--- 0. 胃の検査らしい名前の項目 ({0} 個)。協会のコースの人 {1} 人での入り方 ---" -f $ITEM.Count, $all.Count)
W '    記号        枠のある人  結果のある人   名前'
foreach ($kc in $ITEM.Keys) { W ("    {0,-10} {1,6} 人   {2,6} 人    {3}{4}" -f $kc, $itemStat[$kc].Frame, $itemStat[$kc].Res, $ITEM[$kc], $(if ($doneList -contains $kc) { '   ← 「受けた」の判定に使う' } else { '' })) }

W ''
W '--- 1. コース × コースの行の料金 × 胃の状態 ---'
W '      人数  うち結果が 1 つもない人 (来ていない見込み)   コース      健保 / 事業所 / 本人        胃の状態'
foreach ($g in ($all | Group-Object { '{0}|{1}|{2}|{3}|{4}' -f $_.Ccd, $_.K1, $_.D1, $_.J1, (StateOf $_) } | Sort-Object { $_.Group[0].Ccd }, { - $_.Count })) {
    $z = $g.Group[0]
    W ("      {0,4}    {1,4}                                        {2,-9} {3,7} / {4,7} / {5,7}    {6}{7}" -f $g.Count, @($g.Group | Where-Object { $_.NV -eq 0 }).Count, $z.Ccd, (Yen $z.K1), (Yen $z.D1), (Yen $z.J1), (StateOf $z), $(if (-not $z.Done -and $z.K1 -ge $MinKenpo) { '   ★' } else { '' }))
}

$target = @($all | Where-Object { -not $_.Done -and $_.K1 -ge $MinKenpo })
$came = @($target | Where-Object { $_.NV -gt 0 }); $noshow = @($target | Where-Object { $_.NV -eq 0 })
W ''
W '--- 2. 対象の人 (胃の結果がないのに、胃ありの金額) ---'
W ("  全部で {0} 人。うち、ほかの検査に結果が入っている人 (受診した人) {1} 人 / 結果が 1 つもない人 (来ていない見込み) {2} 人" -f $target.Count, $came.Count, $noshow.Count)
W '      受診した人  来ていない見込み  健保の合計 (受診した人)   コース'
foreach ($g in ($target | Group-Object { '{0}|{1}' -f $_.Ccd, $_.Cnm } | Sort-Object Count -Descending)) {
    $z = $g.Group[0]; $sumK = [decimal]0; $n1 = 0; $n0 = 0
    foreach ($o in $g.Group) { if ($o.NV -gt 0) { $n1++; $sumK += $o.K1 } else { $n0++ } }
    W ("        {0,4} 人      {1,4} 人           {2,10} 円         {3} {4}" -f $n1, $n0, (Yen $sumK), $z.Ccd, $z.Cnm)
}
W '  月ごと (受診した人だけ):'
foreach ($g in ($came | Group-Object { $_.Ymd.Substring(0, 7) } | Sort-Object Name)) { W ("      {0}  {1,4} 人  ({2})" -f $g.Name, $g.Count, ((@($g.Group | Group-Object Ccd | ForEach-Object { '{0} {1}' -f $_.Name, $_.Count })) -join ' / ')) }

W ''
W ("--- 3. 対象の人の一覧 ({0} 人。氏名なし。受診した人を先に) ---" -f $target.Count)
W '  胃の項目: 記号=結 は結果あり、記号=枠 は枠だけ。何も書いていなければ、胃に関係する項目が 1 つもない。'
$cnt = 0
foreach ($o in ($target | Sort-Object @{ Expression = { if ($_.NV -gt 0) { 0 } else { 1 } } }, Ccd, Ymd, { [int]('0' + ($_.Uke -replace '\D', '')) })) {
    if ($cnt -ge $MaxList) { W '      … 多いので、ここまで'; break }
    $it = @(@($o.Res | Sort-Object | ForEach-Object { $_ + '=結' }) + @($o.Frame | Sort-Object | ForEach-Object { $_ + '=枠' }))
    W ("      {0} 受付 {1,5}  {2,-8} 健保 {3,7} / 事業所 {4,7} / 本人 {5,7}   結果のある項目 {6,3} / {7,3}   胃の項目: {8}   {9}" -f $o.Ymd, $o.Uke, $o.Ccd, (Yen $o.K1), (Yen $o.D1), (Yen $o.J1), $o.NV, $o.NR, $(if ($it.Count -gt 0) { $it -join ' ' } else { '(なし)' }), $o.Dnm)
    $cnt++
}

W ''
W '=== 読み方 ==='
W '  3 で「胃の項目: (なし)」の人は、健診ナビに胃の検査の枠そのものがない人です。胃をやっていないなら、健保の金額が胃ありのままです。'
W '  「記号=結」が付いている人は、胃部X線・内視鏡とは別の項目に結果が入っている人です。0 の表でその項目の名前を見てください。'
W '  「結果のある項目 0」の人は、予約だけで来ていない見込みです (請求に入れない人なら問題なし)。'
W '  ★氏名も検査の値も出していません。このまま貼って大丈夫です。'
Save-Out
