<#
  新島の受診者リスト (受付アプリの実績 CSV) と、健診ナビの予約・請求 (料金明細) が合っているかを調べる (check134.ps1)
  使い方: check134.bat をダブルクリック。結果 r_check134.txt がメモ帳で開きます。
          CSV は、excel_tools・ダウンロード・デスクトップ・ドキュメントから、名前に「受診者リスト」が入ったいちばん新しいものを自動で使います。
          見つからないときは、ファイルを選ぶ窓が出ます。
  DBは読むだけ (SELECT のみ)。CSV も読むだけ。
  氏名は出さない: リストと健診ナビは「受付番号」で突き合わせる。結果には 受付番号・コース・事業所名 だけ出す。

  受診者リストの列: 受付番号,氏名,カナ氏名,会社名,予定コース,当日コース,予定オプション,当日オプション,便提出本数,受付メモ
  見るもの:
    1. 人数と受付番号 (リストにあって健診ナビにない / その逆)
    2. コースの違い
    3. 事業所の違い
    4. 便潜血: リストの提出本数 と 健診ナビの結果の本数・請求
    5. オプション: リストの記号 と 健診ナビの料金明細のオプション (記号とコードの対応は、重なりから見つける)
    6. コースの料金の入り方 (コースごと)
    7. 事業所ごとの人数と請求額
    8. 受付番号のない予約 (来なかった人) に請求が残っていないか
  ★これは下調べ。何も書き換えない。
#>
[CmdletBinding()]
param(
    [string]$Csv = '',
    [string]$From = '2026/11/22',
    [string]$To = '2026/11/24',
    [int]$MaxUke = 999,
    [string]$ConnFile = '\\KNSV\KenshinNavi\SQLSV\SQLServerConnect.txt',
    [string]$ConnectionString
)
$ErrorActionPreference = 'Stop'
$Here = $PSScriptRoot
if (-not $Here) { $Here = Split-Path -Parent $MyInvocation.MyCommand.Path }
$out = Join-Path $Here 'r_check134.txt'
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

W ("=== 新島の受診者リストと健診ナビの請求の突き合わせ ({0}〜{1})  {2} ===" -f $From, $To, (Get-Date -Format 'yyyy/MM/dd HH:mm'))
W '  ★氏名は出していません。DBも CSV も読むだけ。受付番号で突き合わせています。'
W ("  受診者リスト: {0}" -f (Split-Path -Leaf $Csv))
W ("    受付番号のある人 {0} 人 / 受付番号のない人 (来なかった人) {1} 人" -f $LST.Count, $noNumber.Count)
if ($dupNo.Count -gt 0) { W ("    ★リストの中で受付番号が重なっている: {0}" -f (($dupNo | Sort-Object -Unique) -join '、')) }

$WHO = "s.F_TORIKESI = 0 AND s.D_KENSIN BETWEEN @f AND @t"
$conn = Open-Db
try {
    $rows = @((Invoke-DbQuery $conn @"
SELECT s.PK_SEQ AS PK, s.D_KENSIN AS DK, ISNULL(s.UKE_NO_KENSA, 0) AS UK,
       UPPER(LTRIM(RTRIM(ISNULL(s.COURSE_CD,'')))) AS CCD, LTRIM(RTRIM(ISNULL(d.MEISYO1,''))) AS DNM,
       (SELECT COUNT(*) FROM T_KENSA k WHERE k.PK_SEQ = s.PK_SEQ AND LTRIM(RTRIM(k.KOMOKU_CD)) IN ('069245','069246') AND LTRIM(RTRIM(ISNULL(k.KEKKA,''))) <> '') AS BV,
       r1.KENPO_RYOUKIN AS RK, r1.DANTAI_RYOUKIN AS RD, r1.KOJIN_RYOUKIN AS RJ, r1.DAIKOU_RYOUKIN AS RX,
       r9.KENPO_RYOUKIN AS TK, r9.DANTAI_RYOUKIN AS TD, r9.KOJIN_RYOUKIN AS TJ, r9.DAIKOU_RYOUKIN AS TX
FROM T_KENSIN s
     LEFT JOIN M_DANTAI d ON d.DANTAI_CD1 = s.DANTAI_CD1
     LEFT JOIN T_RYOUKIN r1 ON r1.PK_SEQ = s.PK_SEQ AND r1.REN = 1
     LEFT JOIN T_RYOUKIN r9 ON r9.PK_SEQ = s.PK_SEQ AND r9.REN = 99
WHERE $WHO
ORDER BY s.D_KENSIN, s.UKE_NO_KENSA
"@ @{ f = $From; t = $To }).Rows)
    $orow = @((Invoke-DbQuery $conn @"
SELECT s.PK_SEQ AS PK, LTRIM(RTRIM(r.KOMOKU_CD)) AS KCD,
       ISNULL(r.KENPO_RYOUKIN,0) + ISNULL(r.DANTAI_RYOUKIN,0) + ISNULL(r.KOJIN_RYOUKIN,0) + ISNULL(r.DAIKOU_RYOUKIN,0) AS AMT,
       LTRIM(RTRIM(ISNULL(m.MEISYO1,''))) AS KNM
FROM T_KENSIN s
     JOIN T_RYOUKIN r ON r.PK_SEQ = s.PK_SEQ AND r.REN BETWEEN 2 AND 98
     LEFT JOIN (SELECT LTRIM(RTRIM(KOMOKU_CD)) AS KOMOKU_CD, MAX(MEISYO1) AS MEISYO1 FROM T_KOMOKU GROUP BY LTRIM(RTRIM(KOMOKU_CD))) m ON m.KOMOKU_CD = LTRIM(RTRIM(r.KOMOKU_CD))
WHERE $WHO
"@ @{ f = $From; t = $To }).Rows)
}
finally { $conn.Close() }

# ---- 健診ナビの人 ----
$optByPk = @{}; $optName = @{}
foreach ($o in $orow) {
    $pk = [string]$o.PK; $kc = (T0 $o.KCD)
    if (-not $optByPk.ContainsKey($pk)) { $optByPk[$pk] = @{} }
    if (-not $optByPk[$pk].ContainsKey($kc)) { $optByPk[$pk][$kc] = [decimal]0 }
    $optByPk[$pk][$kc] += (N0 $o.AMT)
    if (-not $optName.ContainsKey($kc)) { $optName[$kc] = $(if ($OPNAME.ContainsKey($kc)) { $OPNAME[$kc] } else { (T0 $o.KNM) }) }
}
$NAV = @{}; $navDup = @(); $navNoUke = @(); $navInnai = 0
foreach ($r in $rows) {
    $uk = [int](N0 $r.UK)
    $pk = [string]$r.PK
    $p = [pscustomobject]@{
        PK = $pk; DK = (T0 $r.DK); UK = $uk; CCD = (T0 $r.CCD); DNM = (T0 $r.DNM); BV = [int](N0 $r.BV)
        RK = (N0 $r.RK); RD = (N0 $r.RD); RJ = (N0 $r.RJ); RX = (N0 $r.RX)
        TK = (N0 $r.TK); TD = (N0 $r.TD); TJ = (N0 $r.TJ); TX = (N0 $r.TX)
        Opt = $(if ($optByPk.ContainsKey($pk)) { $optByPk[$pk] } else { @{} })
    }
    if ($uk -gt $MaxUke) { $navInnai++; continue }
    if ($uk -lt 1) { $navNoUke += $p; continue }
    if ($NAV.ContainsKey($uk)) { $navDup += $uk; continue }
    $NAV[$uk] = $p
}
function Who($n) { $p = $NAV[$n]; return ('受付 {0,3}  {1,-3} {2}' -f $n, $p.CCD, $p.DNM) }

# ---- 1. 人数 ----
W ''
W '--- 1. 人数と受付番号 ---'
W ("  受診者リスト {0} 人 / 健診ナビ (受付番号 1〜{1}) {2} 人" -f $LST.Count, $MaxUke, $NAV.Count)
$onlyL = @($LST.Keys | Where-Object { -not $NAV.ContainsKey($_) } | Sort-Object)
$onlyN = @($NAV.Keys | Where-Object { -not $LST.ContainsKey($_) } | Sort-Object)
W ("  リストにあって健診ナビにない受付番号: {0}" -f $(if ($onlyL.Count -gt 0) { $onlyL -join '、' } else { 'なし' }))
W ("  健診ナビにあってリストにない受付番号: {0}" -f $(if ($onlyN.Count -gt 0) { $onlyN -join '、' } else { 'なし' }))
if ($navDup.Count -gt 0) { W ("  ★健診ナビで受付番号が重なっている: {0}" -f (($navDup | Sort-Object -Unique) -join '、')) }
$both = @($LST.Keys | Where-Object { $NAV.ContainsKey($_) } | Sort-Object)

# ---- 2. コース ----
W ''
W '--- 2. コースの違い (リストの当日コース と 健診ナビのコース) ---'
$cb = @(); $cblank = @{}
foreach ($n in $both) {
    $lc = $LST[$n].Course; $nc = $NAV[$n].CCD
    if ($lc -eq '') { if (-not $cblank.ContainsKey($nc)) { $cblank[$nc] = @() }; $cblank[$nc] += $n; continue }
    if ($lc -ne $nc) { $cb += ('      {0}   リスト {1} / 健診ナビ {2}' -f (Who $n), $lc, $nc) }
}
W ("  違う人: {0} 人" -f $cb.Count)
foreach ($t in $cb) { W $t }
foreach ($k in ($cblank.Keys | Sort-Object)) { W ("  リストのコースが空の人 → 健診ナビでは {0}: 受付 {1}" -f $k, ($cblank[$k] -join '、')) }

# ---- 3. 事業所 ----
W ''
W '--- 3. 事業所の違い (空白をのぞいて比べる) ---'
$db = @()
foreach ($n in $both) { if ((Squash $LST[$n].Co) -ne (Squash $NAV[$n].DNM)) { $db += ('      受付 {0,3}  リスト「{1}」 / 健診ナビ「{2}」' -f $n, $LST[$n].Co, $NAV[$n].DNM) } }
W ("  違う人: {0} 人" -f $db.Count)
foreach ($t in $db) { W $t }

# ---- 4. 便潜血 ----
W ''
W '--- 4. 便潜血: リストの提出本数 と 健診ナビ ---'
$bb = @(); $bLater = @(); $bOther = @()
$KYO = @{ 2 = 7005; 1 = 6718; 0 = 6421 }; $HON = @{ 2 = 2730; 1 = 2610; 0 = 2500 }
$aBad = @(); $aZero = @(); $opBen = @()
foreach ($n in $both) {
    $l = $LST[$n]; $p = $NAV[$n]
    if ($l.Ben -match '^\d+$') { if ([int]$l.Ben -ne $p.BV) { $bb += ('      {0}   リスト {1} 本 / 健診ナビの結果 {2} 本' -f (Who $n), $l.Ben, $p.BV) } }
    elseif ($l.Ben -eq '') { $bOther += ('      {0}   リスト 空 / 健診ナビの結果 {1} 本' -f (Who $n), $p.BV) }
    else { $bLater += ('      {0}   リスト「{1}」 / 健診ナビの結果 {2} 本' -f (Who $n), $l.Ben, $p.BV) }
    if ($p.CCD -eq 'A') {
        if ($p.RK -eq 0 -and $p.RD -eq 0) { $aZero += $n }
        elseif ($p.RK -ne $KYO[$p.BV] -or ($p.RD + $p.RJ) -ne $HON[$p.BV]) { $aBad += ('      {0}   結果 {1} 本 → 決まり 協会 {2} / 事業所 {3}   いま 健保 {4} / 事業所 {5}' -f (Who $n), $p.BV, (Yen $KYO[$p.BV]), (Yen $HON[$p.BV]), (Yen $p.RK), (Yen ($p.RD + $p.RJ))) }
    }
    $ob = $(if ($p.Opt.ContainsKey('OP0009')) { $p.Opt['OP0009'] } else { $null })
    if (@('AA', 'C', 'D') -contains $p.CCD) {
        if ($p.BV -gt 0 -and ($null -eq $ob -or $ob -eq 0)) { $opBen += ('      {0}   便の結果 {1} 本あるのに、便潜血 (OP0009) の請求がない' -f (Who $n), $p.BV) }
        if ($p.BV -eq 0 -and $null -ne $ob -and $ob -gt 0) { $opBen += ('      {0}   便の結果がないのに、便潜血 (OP0009) を {1} 円請求している' -f (Who $n), (Yen $ob)) }
    }
}
W ("  本数が違う人: {0} 人" -f $bb.Count)
foreach ($t in $bb) { W $t }
W ("  リストが「後日」などの人: {0} 人" -f $bLater.Count)
foreach ($t in $bLater) { W $t }
if ($bOther.Count -gt 0) { W ("  リストの本数が空の人: {0} 人" -f $bOther.Count); foreach ($t in $bOther) { W $t } }
W ("  A コースで、健診ナビの便の本数と、コースの料金が合っていない人: {0} 人" -f $aBad.Count)
foreach ($t in $aBad) { W $t }
W ("  A コースで、健保も事業所も 0 円の人 (補助を使わない扱い): {0}" -f $(if ($aZero.Count -gt 0) { '受付 ' + ($aZero -join '、') } else { 'なし' }))
W ("  AA・C・D で、便の結果と便潜血の請求が合っていない人: {0} 人" -f $opBen.Count)
foreach ($t in $opBen) { W $t }

# ---- 5. オプション ----
W ''
W '--- 5. オプション: リストの記号 と 健診ナビの料金明細のオプション ---'
$letN = @{}; $codN = @{}; $cross = @{}
foreach ($n in $both) {
    foreach ($a in $LST[$n].Ops) { if (-not $letN.ContainsKey($a)) { $letN[$a] = 0; $cross[$a] = @{} }; $letN[$a]++ }
    foreach ($c in $NAV[$n].Opt.Keys) { if (-not $codN.ContainsKey($c)) { $codN[$c] = 0 }; $codN[$c]++ }
    foreach ($a in $LST[$n].Ops) { foreach ($c in $NAV[$n].Opt.Keys) { if (-not $cross[$a].ContainsKey($c)) { $cross[$a][$c] = 0 }; $cross[$a][$c]++ } }
}
W '  健診ナビの料金明細にあるオプション (連番 2〜98):'
foreach ($c in ($codN.Keys | Sort-Object)) {
    $sum = [decimal]0; foreach ($n in $both) { if ($NAV[$n].Opt.ContainsKey($c)) { $sum += $NAV[$n].Opt[$c] } }
    W ("      {0,-8} {1,-22} {2,4} 人  合計 {3,9} 円" -f $c, $optName[$c], $codN[$c], (Yen $sum))
}
W '  リストの記号ごとに、その記号の人が健診ナビで持っているオプション (多い順に 3 つ):'
$map = @{}
foreach ($a in ($letN.Keys | Sort-Object)) {
    $top = @($cross[$a].GetEnumerator() | Sort-Object -Property Value -Descending | Select-Object -First 3)
    $txt = @($top | ForEach-Object { '{0} {1} {2} 人' -f $_.Key, $optName[$_.Key], $_.Value })
    $best = $(if ($top.Count -gt 0) { $top[0] } else { $null })
    $mark = ''
    if ($null -ne $best -and ($best.Value * 10) -ge ($letN[$a] * 7) -and $best.Key -ne 'OP0009') { $map[$a] = [string]$best.Key; $mark = ('  → 記号 {0} = {1} と見る' -f $a, $best.Key) }
    else { $mark = '  → ★対応する請求がはっきりしない' }
    W ("      記号 {0}  {1,3} 人:  {2}{3}" -f $a, $letN[$a], $(if ($txt.Count -gt 0) { $txt -join ' / ' } else { '(オプションの請求なし)' }), $mark)
}
$miss = @(); $extra = @()
$mapped = @($map.Values | Sort-Object -Unique)
foreach ($n in $both) {
    foreach ($a in $LST[$n].Ops) { if ($map.ContainsKey($a) -and -not $NAV[$n].Opt.ContainsKey($map[$a])) { $miss += ('      {0}   記号 {1} ({2} {3}) がリストにあるのに、請求がない' -f (Who $n), $a, $map[$a], $optName[$map[$a]]) } }
    foreach ($c in $NAV[$n].Opt.Keys) {
        if ($mapped -contains $c) {
            $has = $false; foreach ($a in $LST[$n].Ops) { if ($map.ContainsKey($a) -and $map[$a] -eq $c) { $has = $true } }
            if (-not $has) { $extra += ('      {0}   {1} {2} を {3} 円請求しているが、リストに記号がない' -f (Who $n), $c, $optName[$c], (Yen $NAV[$n].Opt[$c])) }
        }
    }
}
W ("  リストに記号があるのに、請求がない人: {0} 件" -f $miss.Count)
foreach ($t in $miss) { W $t }
W ("  請求があるのに、リストに記号がない人: {0} 件" -f $extra.Count)
foreach ($t in $extra) { W $t }

# ---- 6. コースの料金 ----
W ''
W '--- 6. コースの料金の入り方 (料金明細の連番 1。コースごと、金額の組み合わせごとの人数) ---'
foreach ($g in (@($both | ForEach-Object { $NAV[$_] }) | Group-Object CCD | Sort-Object Name)) {
    W ("  [{0}] {1} 人" -f $g.Name, $g.Count)
    foreach ($h in ($g.Group | Group-Object { '健保 {0,6} / 事業所 {1,6} / 個人 {2,6} / 代行 {3,6}' -f (Yen $_.RK), (Yen $_.RD), (Yen $_.RJ), (Yen $_.RX) } | Sort-Object Count -Descending)) {
        W ("      {0}   {1,4} 人" -f $h.Name, $h.Count)
    }
}

# ---- 7. 事業所ごと ----
W ''
W '--- 7. 事業所ごとの人数と請求額 (健診ナビの料金明細の合計の行) ---'
W '    リスト  健診ナビ    健保        事業所      個人      代行     事業所名'
$coL = @{}; foreach ($n in $LST.Keys) { $k = (Squash $LST[$n].Co); if (-not $coL.ContainsKey($k)) { $coL[$k] = 0 }; $coL[$k]++ }
$sumK = [decimal]0; $sumD = [decimal]0; $sumJ = [decimal]0; $sumX = [decimal]0
$seen = @{}
foreach ($g in (@($NAV.Values) | Group-Object DNM | Sort-Object Name)) {
    $k = (Squash $g.Name); $seen[$k] = 1
    $a1 = [decimal]0; $a2 = [decimal]0; $a3 = [decimal]0; $a4 = [decimal]0
    foreach ($p in $g.Group) { $a1 += $p.TK; $a2 += $p.TD; $a3 += $p.TJ; $a4 += $p.TX }
    $sumK += $a1; $sumD += $a2; $sumJ += $a3; $sumX += $a4
    $ln = $(if ($coL.ContainsKey($k)) { $coL[$k] } else { 0 })
    W ("    {0,4} 人  {1,4} 人 {2,10} {3,10} {4,8} {5,9}   {6}{7}" -f $ln, $g.Count, (Yen $a1), (Yen $a2), (Yen $a3), (Yen $a4), $g.Name, $(if ($ln -ne $g.Count) { '  ★人数が違う' } else { '' }))
}
foreach ($k in ($coL.Keys | Sort-Object)) { if (-not $seen.ContainsKey($k)) { W ("    {0,4} 人     0 人                                              (リストだけにある事業所) {1}  ★" -f $coL[$k], $k) } }
W ("    合計            {0,10} {1,10} {2,8} {3,9}" -f (Yen $sumK), (Yen $sumD), (Yen $sumJ), (Yen $sumX))

# ---- 8. 受付番号のない予約 ----
W ''
W '--- 8. 健診ナビで、受付番号のない予約 (取消でないもの) ---'
W ("  リストで受付番号のない人 (来なかった人): {0} 人 / 健診ナビで受付番号のない予約: {1} 件" -f $noNumber.Count, $navNoUke.Count)
foreach ($g in ($navNoUke | Group-Object DNM | Sort-Object Name)) {
    $amt = [decimal]0; foreach ($p in $g.Group) { $amt += ($p.TK + $p.TD + $p.TJ + $p.TX) }
    W ("      {0,3} 件  料金明細の合計 {1,9} 円   {2}{3}" -f $g.Count, (Yen $amt), $g.Name, $(if ($amt -gt 0) { '  ★請求が残っている' } else { '' }))
}
W ("  (同じ日に、受付番号が {0} より大きい人 = 院内の受診者が {1} 人います。新島の人ではないので、比べていません)" -f $MaxUke, $navInnai)

W ''
W '=== 読み方 ==='
W '  1〜3 が「なし」「0 人」なら、リストの人・コース・事業所は健診ナビと合っています。'
W '  4 は、便潜血の本数と請求です。「後日」の人は、あとから出したかどうかを健診ナビの結果の本数で見ます。'
W '  5 は、リストの記号と健診ナビのオプションの対応を、重なりから見つけています。★が付いた記号は、対応が決められなかったものです。'
W '  7 の ★ は、リストと健診ナビで、その事業所の人数が違うところです。'
W '  8 の ★ は、来なかった人の予約に料金が残っているところです (取消にしていない予約)。'
W '  ★氏名は出していません。このまま貼って大丈夫です。'
Save-Out
