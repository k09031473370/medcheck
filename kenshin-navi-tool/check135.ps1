<#
  新島の当日オプション (受診者リストの記号) について、検査をやったか (結果が健診ナビにあるか) と、請求があるかを調べる (check135.ps1)
  使い方: check135.bat をダブルクリック。結果 r_check135.txt がメモ帳で開きます。受診者リストの CSV は check134 と同じ探し方です。
  DBは読むだけ (SELECT のみ)。CSV も読むだけ。氏名は出さない (受付番号・コース・事業所名だけ)。検査の値は出さない (入っているかどうかだけ)。

  記号とオプションの対応 (★仮。F〜K は福生のアプリの表から、R は漁協の 4 人から、P・Q は推測):
    F=OP0001 男性用血液検査セット (PSA 067818・NT-proBNP 068690) 4,400 円
    G=OP0004 女性用血液検査セット (CA15-3 067812・CA125 067823) 4,400 円
    H=OP0005 消化器系がん検査セット (CEA 067802・AFP 067804・CA19-9 067809) 5,500 円
    I=OP0007 胃がんリスクABC (068205・068206・068211・168611) 4,400 円
    J=OP0006 脳梗塞リスク (067841) 7,700 円
    K=OP0008 アレルギー39種 (068360〜068399) 8,800 円
    P=OP0002 前立腺がん検査 (PSA 067818) 2,750 円   ★推測
    Q=OP0003 心不全の検査 (NT-proBNP 068690) 2,200 円   ★推測
    R=068689 HbA1c 660 円
    対応を変えるとき: check135.bat -Map "F=OP0001,G=OP0004,…"
  見るもの:
    1. 記号ごと: リストの人数 / 請求がある人 / 請求がなくて結果がある人 / 結果もない人
    2. 記号とは関係なく、オプションの中身の検査に結果が入っている人数 (対応の確かめ)
    3. 事業所ごとの、請求がない金額
    4. 請求がない人の一覧
    5. 足す行の指示の表を excel_tools\オプションを足す指示.csv に書く (氏名なし。健診ナビには書かない。書きたくないときは -NoOrder)
       載せるのは「結果が入っている人」と「結果を別の用紙で配るオプション (-PaperCodes。初期値 OP0008 アレルギー) の人」だけ
  ★これは下調べ。健診ナビのデータは何も書き換えない (指示の表のファイルを 1 つ書くだけ)。
#>
[CmdletBinding()]
param(
    [string]$Csv = '',
    [string]$From = '2026/11/22',
    [string]$To = '2026/11/24',
    [int]$MaxUke = 999,
    [string]$Map = 'F=OP0001,G=OP0004,H=OP0005,I=OP0007,J=OP0006,K=OP0008,P=OP0002,Q=OP0003,R=068689',
    [int]$MaxList = 400,
    [string]$PaperCodes = 'OP0008',
    [switch]$NoOrder,
    [string]$ConnFile = '\\KNSV\KenshinNavi\SQLSV\SQLServerConnect.txt',
    [string]$ConnectionString
)
$ErrorActionPreference = 'Stop'
$Here = $PSScriptRoot
if (-not $Here) { $Here = Split-Path -Parent $MyInvocation.MyCommand.Path }
$out = Join-Path $Here 'r_check135.txt'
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
function Squash([string]$s) { return (($s -replace '[\s　]', '')).ToUpper() }
function Wide2Half([string]$s) {
    $sb = New-Object System.Text.StringBuilder
    foreach ($ch in $s.ToCharArray()) { $c = [int]$ch; if ($c -ge 0xFF01 -and $c -le 0xFF5E) { [void]$sb.Append([char]($c - 0xFEE0)) } else { [void]$sb.Append($ch) } }
    return $sb.ToString()
}
foreach ($d in @($From, $To)) { if ($d -notmatch '^\d{4}/\d{2}/\d{2}$') { throw "日付は 2026/11/22 の形 (月日は 2 けた) で: $d" } }
$OPNAME = @{ 'OP0001' = '男性用血液検査セット'; 'OP0002' = '前立腺がん検査'; 'OP0003' = '心不全の検査'; 'OP0004' = '女性用血液検査セット'; 'OP0005' = '消化器系がん検査セット'; 'OP0006' = '脳梗塞リスク'; 'OP0007' = '胃がんリスクABC'; 'OP0008' = 'アレルギー39種'; 'OP0009' = '便潜血2日法'; '068689' = 'HbA1c' }

# ---- 受診者リストを読む ----
if ($Csv -eq '') {
    # excel_tools → ダウンロード → デスクトップ → ドキュメント の順に、名前に「受診者リスト」が入った CSV を探す
    $places = @($Here, (Join-Path $env:USERPROFILE 'Downloads'), [Environment]::GetFolderPath('Desktop'), [Environment]::GetFolderPath('MyDocuments'))
    $cand = @()
    foreach ($pl in $places) {
        if ($pl -and (Test-Path $pl)) { $cand += @(Get-ChildItem -Path $pl -Filter '*.csv' -File -ErrorAction SilentlyContinue | Where-Object { $_.Name -like '*受診者リスト*' }) }
    }
    $cand = @($cand | Sort-Object LastWriteTime -Descending)
    if ($cand.Count -gt 0) { $Csv = $cand[0].FullName }
    else {
        # 見つからなければ、ファイルを選ぶ窓を出す
        Add-Type -AssemblyName System.Windows.Forms
        $dlg = New-Object System.Windows.Forms.OpenFileDialog
        $dlg.Title = '受診者リストの CSV を選んでください'
        $dlg.Filter = 'CSV (*.csv)|*.csv'
        $dlg.InitialDirectory = (Join-Path $env:USERPROFILE 'Downloads')
        if ($dlg.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) { throw '受診者リストの CSV が選ばれませんでした。' }
        $Csv = $dlg.FileName
    }
}
if (-not (Test-Path $Csv)) { throw "CSV がありません: $Csv" }
$raw = @(Import-Csv -Path $Csv -Encoding UTF8)
if ($raw.Count -eq 0) { throw 'CSV に行がありません。' }
$heads = @($raw[0].PSObject.Properties.Name)
foreach ($h in @('受付番号', '会社名', '当日コース', '当日オプション', '便提出本数')) { if (-not ($heads -contains $h)) { throw "CSV に「$h」の列がありません (見出し: $($heads -join ','))" } }
$LST = @{}; $dupNo = @(); $noNumber = @()
foreach ($x in $raw) {
    $no = (Wide2Half (T0 $x.受付番号))
    if ($no -notmatch '^\d+$') { $noNumber += $x; continue }
    $n = [int]$no
    if ($LST.ContainsKey($n)) { $dupNo += $n; continue }
    $ops = @((Wide2Half (T0 $x.当日オプション)).ToUpper() -split '[\.,、・\s]+' | Where-Object { $_ -ne '' } | Sort-Object -Unique)
    $LST[$n] = [pscustomobject]@{ No = $n; Co = (T0 $x.会社名); Course = (Wide2Half (T0 $x.当日コース)).ToUpper(); Ops = $ops; Ben = (Wide2Half (T0 $x.便提出本数)) }
}

$OPT = [ordered]@{
    'OP0001' = @{ Name = '男性用血液検査セット'; Yen = 4400; Items = @('067818', '068690') }
    'OP0002' = @{ Name = '前立腺がん検査'; Yen = 2750; Items = @('067818') }
    'OP0003' = @{ Name = '心不全の検査'; Yen = 2200; Items = @('068690') }
    'OP0004' = @{ Name = '女性用血液検査セット'; Yen = 4400; Items = @('067812', '067823') }
    'OP0005' = @{ Name = '消化器系がん検査セット'; Yen = 5500; Items = @('067802', '067804', '067809') }
    'OP0006' = @{ Name = '脳梗塞リスク'; Yen = 7700; Items = @('067841') }
    'OP0007' = @{ Name = '胃がんリスクABC'; Yen = 4400; Items = @('068205', '068206', '068211', '168611') }
    'OP0008' = @{ Name = 'アレルギー39種'; Yen = 8800; Items = @('068360') }
    '068689' = @{ Name = 'HbA1c'; Yen = 660; Items = @('068689') }
}
$LMAP = [ordered]@{}
foreach ($pair in ($Map -split ',')) {
    if ($pair -match '^\s*([A-Za-z])\s*=\s*([A-Za-z0-9]+)\s*$') { $lk = $Matches[1].ToUpper(); $cv = $Matches[2].ToUpper(); if (-not $OPT.Contains($cv)) { throw "対応表のコードが分かりません: $cv" }; $LMAP[$lk] = $cv }
    else { throw "対応表の書き方が違います: $pair (例 F=OP0001)" }
}
$allItems = @($OPT.Values | ForEach-Object { $_.Items } | Sort-Object -Unique)
$itemLit = "'" + ($allItems -join "','") + "'"

W ("=== 新島の当日オプション: 検査をやったか・請求があるか ({0}〜{1})  {2} ===" -f $From, $To, (Get-Date -Format 'yyyy/MM/dd HH:mm'))
W '  ★氏名も検査の値も出していません。DBも CSV も読むだけ。受付番号で突き合わせています。'
W ("  受診者リスト: {0}  (受付番号のある人 {1} 人)" -f (Split-Path -Leaf $Csv), $LST.Count)
W ("  記号とオプションの対応 (★仮): {0}" -f (($LMAP.Keys | ForEach-Object { '{0}={1} {2}' -f $_, $LMAP[$_], $OPT[$LMAP[$_]].Name }) -join ' / '))

$WHO = "s.F_TORIKESI = 0 AND s.D_KENSIN BETWEEN @f AND @t AND ISNULL(s.UKE_NO_KENSA, 0) BETWEEN 1 AND $MaxUke"
$conn = Open-Db
try {
    $rows = @((Invoke-DbQuery $conn "SELECT s.PK_SEQ AS PK, s.UKE_NO_KENSA AS UK, LTRIM(RTRIM(s.D_KENSIN)) AS YMD, UPPER(LTRIM(RTRIM(ISNULL(s.COURSE_CD,'')))) AS CCD, LTRIM(RTRIM(ISNULL(d.MEISYO1,''))) AS DNM FROM T_KENSIN s LEFT JOIN M_DANTAI d ON d.DANTAI_CD1 = s.DANTAI_CD1 WHERE $WHO" @{ f = $From; t = $To }).Rows)
    $krow = @((Invoke-DbQuery $conn "SELECT s.UKE_NO_KENSA AS UK, LTRIM(RTRIM(k.KOMOKU_CD)) AS KCD, MAX(CASE WHEN LTRIM(RTRIM(ISNULL(k.KEKKA,''))) <> '' THEN 1 ELSE 0 END) AS HASV FROM T_KENSIN s JOIN T_KENSA k ON k.PK_SEQ = s.PK_SEQ AND LTRIM(RTRIM(k.KOMOKU_CD)) IN ($itemLit) WHERE $WHO GROUP BY s.UKE_NO_KENSA, LTRIM(RTRIM(k.KOMOKU_CD))" @{ f = $From; t = $To }).Rows)
    $orow = @((Invoke-DbQuery $conn "SELECT s.UKE_NO_KENSA AS UK, UPPER(LTRIM(RTRIM(r.KOMOKU_CD))) AS KCD, SUM(ISNULL(r.KENPO_RYOUKIN,0) + ISNULL(r.DANTAI_RYOUKIN,0) + ISNULL(r.KOJIN_RYOUKIN,0) + ISNULL(r.DAIKOU_RYOUKIN,0)) AS AMT FROM T_KENSIN s JOIN T_RYOUKIN r ON r.PK_SEQ = s.PK_SEQ AND r.REN BETWEEN 2 AND 98 WHERE $WHO GROUP BY s.UKE_NO_KENSA, UPPER(LTRIM(RTRIM(r.KOMOKU_CD)))" @{ f = $From; t = $To }).Rows)
}
finally { $conn.Close() }

$NAV = @{}
foreach ($r in $rows) { $NAV[[int](N0 $r.UK)] = [pscustomobject]@{ CCD = (T0 $r.CCD); DNM = (T0 $r.DNM); Ymd = (T0 $r.YMD); Item = @{}; Bill = @{} } }
foreach ($k in $krow) { $u = [int](N0 $k.UK); if ($NAV.ContainsKey($u)) { $NAV[$u].Item[(T0 $k.KCD)] = [int](N0 $k.HASV) } }
foreach ($o in $orow) { $u = [int](N0 $o.UK); if ($NAV.ContainsKey($u)) { $NAV[$u].Bill[(T0 $o.KCD)] = (N0 $o.AMT) } }
# その人の、そのオプションの中身の検査: 'あり' = 全部に結果 / '一部' / '空' = 枠はあるが結果なし / 'なし' = 枠もない
function ItemState($p, [string]$code) {
    $its = @($OPT[$code].Items); $frame = 0; $val = 0
    foreach ($it in $its) { if ($p.Item.ContainsKey($it)) { $frame++; if ($p.Item[$it] -eq 1) { $val++ } } }
    if ($val -eq $its.Count) { return 'あり' } elseif ($val -gt 0) { return '一部' } elseif ($frame -gt 0) { return '空' } else { return 'なし' }
}
$both = @($LST.Keys | Where-Object { $NAV.ContainsKey($_) } | Sort-Object)

# ---- 1. 記号ごと ----
W ''
W '--- 1. 記号ごと: リストの人数と、健診ナビの請求・結果 ---'
W '    記号 オプション                         単価   リスト   請求あり   請求なし→ 結果あり  結果一部  結果空(枠だけ)  枠もなし    請求なしの金額'
$missing = @(); $unknown = @{}
$sumMiss = [decimal]0; $sumMissDone = [decimal]0
foreach ($lk in $LMAP.Keys) {
    $code = $LMAP[$lk]; $o = $OPT[$code]
    $nL = 0; $nB = 0; $st = @{ 'あり' = 0; '一部' = 0; '空' = 0; 'なし' = 0 }
    foreach ($n in $both) {
        if (-not ($LST[$n].Ops -contains $lk)) { continue }
        $nL++; $p = $NAV[$n]
        if ($p.Bill.ContainsKey($code) -and $p.Bill[$code] -gt 0) { $nB++; continue }
        $s1 = ItemState $p $code
        $st[$s1]++
        $missing += [pscustomobject]@{ No = $n; L = $lk; Code = $code; Yen = $o.Yen; State = $s1; Zero = ($p.Bill.ContainsKey($code)) }
    }
    $nm = $nL - $nB; $amt = [decimal]($nm * $o.Yen)
    $sumMiss += $amt; $sumMissDone += [decimal](($st['あり'] + $st['一部']) * $o.Yen)
    W ("    {0}    {1,-8} {2,-14} {3,6}  {4,4} 人   {5,4} 人        {6,4} 人    {7,4} 人     {8,4} 人        {9,4} 人   {10,10} 円" -f $lk, $code, $o.Name, (Yen $o.Yen), $nL, $nB, $st['あり'], $st['一部'], $st['空'], $st['なし'], (Yen $amt))
}
foreach ($n in $both) { foreach ($a in $LST[$n].Ops) { if (-not $LMAP.Contains($a)) { if (-not $unknown.ContainsKey($a)) { $unknown[$a] = 0 }; $unknown[$a]++ } } }
if ($unknown.Count -gt 0) { W ("  ★対応表にない記号: {0}" -f (($unknown.Keys | Sort-Object | ForEach-Object { '{0} {1} 人' -f $_, $unknown[$_] }) -join ' / ')) }
W ("  請求がない分の合計: {0} 円 (うち、結果が入っている分 {1} 円)" -f (Yen $sumMiss), (Yen $sumMissDone))

# ---- 2. 中身の検査に結果がある人数 ----
W ''
W '--- 2. オプションの中身の検査に、結果が入っている人数 (記号とは関係なく、349 人の中で) ---'
W '  記号の人数と近ければ、その記号はそのオプションで合っている見込みです。'
foreach ($code in $OPT.Keys) {
    $o = $OPT[$code]
    $nAll = 0; $nPart = 0; $nFrame = 0; $nBill = 0
    foreach ($n in $NAV.Keys) { $s1 = ItemState $NAV[$n] $code; if ($s1 -eq 'あり') { $nAll++ } elseif ($s1 -eq '一部') { $nPart++ } elseif ($s1 -eq '空') { $nFrame++ }; if ($NAV[$n].Bill.ContainsKey($code) -and $NAV[$n].Bill[$code] -gt 0) { $nBill++ } }
    $lets = @($LMAP.Keys | Where-Object { $LMAP[$_] -eq $code })
    $nLet = 0; foreach ($n in $both) { foreach ($lk in $lets) { if ($LST[$n].Ops -contains $lk) { $nLet++ } } }
    W ("    {0,-8} {1,-14} 中身 ({2}): 全部に結果 {3,3} 人 / 一部 {4,3} 人 / 枠だけ {5,3} 人   請求あり {6,3} 人   リストの記号 {7} {8,3} 人" -f $code, $o.Name, ($o.Items -join '・'), $nAll, $nPart, $nFrame, $nBill, $(if ($lets.Count -gt 0) { $lets -join '・' } else { '-' }), $nLet)
}

# ---- 3. 事業所ごと ----
W ''
W '--- 3. 事業所ごとの、請求がないオプション ---'
W '      件数    金額 (全部)   うち結果あり・一部   事業所名'
foreach ($g in ($missing | Group-Object { $NAV[$_.No].DNM } | Sort-Object Name)) {
    $a1 = [decimal]0; $a2 = [decimal]0
    foreach ($m in $g.Group) { $a1 += $m.Yen; if ($m.State -eq 'あり' -or $m.State -eq '一部') { $a2 += $m.Yen } }
    W ("      {0,3} 件  {1,10} 円   {2,10} 円        {3}" -f $g.Count, (Yen $a1), (Yen $a2), $g.Name)
}

# ---- 4. 一覧 ----
W ''
W ("--- 4. リストに記号があるのに、請求がない人 ({0} 件。氏名なし) ---" -f $missing.Count)
W '  結果: あり = 中身の検査ぜんぶに結果 / 一部 / 空 = 枠はあるが結果なし / なし = 検査の枠もない'
$cnt = 0
foreach ($g in ($missing | Group-Object No | Sort-Object { [int]$_.Name })) {
    if ($cnt -ge $MaxList) { W '      … 多いので、ここまで'; break }
    $n = [int]$g.Name; $p = $NAV[$n]
    $txt = @($g.Group | ForEach-Object { '{0} {1} (結果 {2}{3})' -f $_.L, $_.Code, $_.State, $(if ($_.Zero) { '・0 円の行あり' } else { '' }) })
    W ("      受付 {0,3}  {1,-3} {2}   {3}" -f $n, $p.CCD, $p.DNM, ($txt -join ' / '))
    $cnt++
}

# ---- 5. 指示の表 (オプションの行を足す道具が読む) ----
W ''
W '--- 5. 指示の表 (オプションの行を足す道具が読むファイル) ---'
$paper = @($PaperCodes -split ',' | ForEach-Object { $_.Trim().ToUpper() } | Where-Object { $_ -ne '' })
$ordLines = @('受診日,受付番号,オプションCD,事業所負担,メモ'); $ordSum = [decimal]0; $left = @()
foreach ($m in ($missing | Sort-Object { $NAV[$_.No].Ymd }, No, Code)) {
    $okRow = ($m.State -eq 'あり') -or ($m.State -eq '空' -and ($paper -contains $m.Code))
    if ($m.Zero) { $okRow = $false }
    if (-not $okRow) { $left += $m; continue }
    $ordLines += ('{0},{1},{2},{3},{4}' -f $NAV[$m.No].Ymd, $m.No, $m.Code, [int]$m.Yen, ('記号 ' + $m.L + $(if ($m.State -eq '空') { ' 結果は別の用紙' } else { '' })))
    $ordSum += [decimal]$m.Yen
}
W ("  載せた行: {0} 行 / {1} 円 (結果が入っている人と、結果を別の用紙で配るオプション {2} の人)" -f ($ordLines.Count - 1), (Yen $ordSum), ($paper -join '・'))
if ($left.Count -gt 0) {
    W ("  ★載せなかった行: {0} 行 (結果が一部・空・枠なし、または 0 円の行がもうある人。人が確かめてから)" -f $left.Count)
    foreach ($m in $left) { W ("      受付 {0,3}  {1} {2} (結果 {3}{4})" -f $m.No, $m.L, $m.Code, $m.State, $(if ($m.Zero) { '・0 円の行あり' } else { '' })) }
}
if ($NoOrder) { W '  -NoOrder が付いているので、ファイルは書いていません。' }
elseif ($ordLines.Count -le 1) { W '  載せる行がないので、ファイルは書いていません。' }
else {
    $ordFile = Join-Path $Here 'オプションを足す指示.csv'
    [System.IO.File]::WriteAllLines($ordFile, [string[]]$ordLines, (New-Object System.Text.UTF8Encoding($true)))
    W ("  書いたファイル: {0}" -f $ordFile)
    W '  このファイルは氏名なし (受診日・受付番号・オプション・金額だけ)。健診ナビのデータには何も書いていません。'
    W '  次: オプションの行を足す_ファイルから.bat を押す → 一覧 (プレビュー) が出たところで止めて、画面を見せてください。'
}

W ''
W '=== 読み方 ==='
W '  1 の「請求なし → 結果あり」は、検査をやって結果も入っているのに、料金明細にオプションの行がない人です (請求もれの見込み)。'
W '  「枠もなし」は、健診ナビにその検査がそもそも入っていない人です。検査をやっていないか、結果を健診ナビに入れていないかのどちらかです。'
W '  記号とオプションの対応は仮です。2 で、記号の人数と、結果が入っている人数が近いかを見て確かめます。'
W '  ★氏名も検査の値も出していません。このまま貼って大丈夫です。'
Save-Out
