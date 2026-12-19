<#
  内視鏡を受けた人について、協会けんぽ (健保) への請求があるかを調べる (check136.ps1)
  check136.bat をダブルクリックすると実行され、結果 r_check136.txt がメモ帳で開きます。
  DBは読むだけ (SELECT のみ)。氏名は出さない (受診日・受付番号・事業所名・コースだけ)。検査の値・所見は出さない (入っているかどうかだけ)。

  内視鏡の見つけ方 (健診ナビでどう登録しているかを、この道具はまだ知らないので、名前で探す):
    ・項目の名前 (T_KOMOKU の MEISYO1) に「内視鏡」「胃カメラ」「胃ファイバー」「ＧＦ」を含む項目・オプション
      (「大腸」「下部」を含むものは除く。-Words / -Exclude で変えられる)
    ・コースの名前に同じ言葉を含むコース
  「受けた」= その項目に結果か判定が入っている人。枠だけ・料金の行だけの人は別に数える。
  協会けんぽのコース = コースの名前に「協会」を含むコース (-KyokaiWord で変えられる)。

  見るもの:
    0. 見つかった項目・オプション・コース
    1. まとめ (受けた人数、協会のコースの人の健保請求あり・なし)
    2. 協会のコースの人の、コースの行 (連番 1) の健保料金の分布。内視鏡を受けた人 / 胃部X線を受けた人 / どちらもない人 で比べる
    3. 内視鏡の料金の行 (オプション) の払い先
    4. コースごとの人数
    5. 受けた人の一覧
  例: check136.bat                     (2026/04/01 から今日まで)
      check136.bat -From 2026/09/01 -To 2026/09/30
  ★これは下調べ。何も書き換えない。
#>
[CmdletBinding()]
param(
    [string]$From = '2026/04/01',
    [string]$To = '',
    [string]$Words = '内視鏡,胃カメラ,胃ｶﾒﾗ,胃ファイバー,ＧＦ',
    [string]$Exclude = '大腸,下部',
    [string]$KyokaiWord = '協会',
    [string]$XrayCode = '077300A',
    [int]$MaxList = 400,
    [string]$ConnFile = '\\KNSV\KenshinNavi\SQLSV\SQLServerConnect.txt',
    [string]$ConnectionString
)
$ErrorActionPreference = 'Stop'
$Here = $PSScriptRoot
if (-not $Here) { $Here = Split-Path -Parent $MyInvocation.MyCommand.Path }
$out = Join-Path $Here 'r_check136.txt'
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
$exList = @($Exclude -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' })
if ($wordList.Count -eq 0) { throw '-Words が空です。' }
function Is-Excluded([string]$name) { foreach ($e in $exList) { if ($name.Contains($e)) { return $true } }; return $false }

W ("=== 内視鏡を受けた人の、協会けんぽ (健保) への請求の調べ ({0}〜{1})  {2} ===" -f $From, $To, (Get-Date -Format 'yyyy/MM/dd HH:mm'))
W '  ★氏名も検査の値も出していません。DBは読むだけ。'
W ("  探した言葉: {0}  (除いた言葉: {1})   協会のコース = 名前に「{2}」を含むコース" -f ($wordList -join '・'), ($exList -join '・'), $KyokaiWord)

$conn = Open-Db
try {
    # ---- 項目・オプションを名前で探す ----
    $prm = @{}; $cond = @()
    for ($i = 0; $i -lt $wordList.Count; $i++) { $prm[('w' + $i)] = ('%' + $wordList[$i] + '%'); $cond += ('MEISYO1 LIKE @w' + $i) }
    $itemRows = @((Invoke-DbQuery $conn ("SELECT UPPER(LTRIM(RTRIM(KOMOKU_CD))) AS KC, MAX(LTRIM(RTRIM(ISNULL(MEISYO1,'')))) AS NM FROM T_KOMOKU WHERE " + ($cond -join ' OR ') + " GROUP BY UPPER(LTRIM(RTRIM(KOMOKU_CD))) ORDER BY 1") $prm).Rows)
    $ITEM = [ordered]@{}; $dropped = @()
    foreach ($r in $itemRows) {
        $kc = T0 $r.KC; $nm = T0 $r.NM
        if ($kc -notmatch '^[A-Z0-9_\-]+$') { continue }
        if (Is-Excluded $nm) { $dropped += ('{0} {1}' -f $kc, $nm); continue }
        $ITEM[$kc] = $nm
    }
    # ---- コースを名前で探す ----
    $cprm = @{}; $ccond = @()
    for ($i = 0; $i -lt $wordList.Count; $i++) { $cprm[('w' + $i)] = ('%' + $wordList[$i] + '%'); $ccond += ('MEISYO LIKE @w' + $i) }
    $courseRows = @((Invoke-DbQuery $conn ("SELECT DISTINCT UPPER(LTRIM(RTRIM(COURSE_CD))) AS CC, LTRIM(RTRIM(ISNULL(MEISYO,''))) AS NM FROM T_COURSE1 WHERE " + ($ccond -join ' OR ')) $cprm).Rows)
    $ECOURSE = @{}
    foreach ($r in $courseRows) { if (-not (Is-Excluded (T0 $r.NM))) { $ECOURSE[(T0 $r.CC)] = (T0 $r.NM) } }

    # ---- 期間の人 ぜんぶ ----
    $people = @((Invoke-DbQuery $conn @"
SELECT s.PK_SEQ AS PK, LTRIM(RTRIM(s.D_KENSIN)) AS YMD, s.UKE_NO_KENSA AS UK,
       UPPER(LTRIM(RTRIM(ISNULL(s.COURSE_CD,'')))) AS CCD, LTRIM(RTRIM(ISNULL(c.MEISYO,''))) AS CNM, c.KENSIN_SYUBETU AS SYU,
       LTRIM(RTRIM(ISNULL(d.MEISYO1,''))) AS DNM,
       r1.KENPO_RYOUKIN AS K1, r1.DANTAI_RYOUKIN AS D1, r1.KOJIN_RYOUKIN AS J1,
       r9.KENPO_RYOUKIN AS K9, r9.DANTAI_RYOUKIN AS D9, r9.KOJIN_RYOUKIN AS J9, r9.DAIKOU_RYOUKIN AS A9,
       CASE WHEN r9.PK_SEQ IS NULL THEN 0 ELSE 1 END AS HAS9,
       x.FR AS XF, x.HV AS XV
FROM T_KENSIN s
LEFT JOIN T_COURSE1 c ON c.COURSE_CD = s.COURSE_CD AND c.DANTAI_CD1 = s.DANTAI_CD1
LEFT JOIN M_DANTAI d ON d.DANTAI_CD1 = s.DANTAI_CD1
LEFT JOIN T_RYOUKIN r1 ON r1.PK_SEQ = s.PK_SEQ AND r1.REN = 1
LEFT JOIN T_RYOUKIN r9 ON r9.PK_SEQ = s.PK_SEQ AND r9.REN = 99
LEFT JOIN (SELECT k.PK_SEQ, 1 AS FR, MAX(CASE WHEN LTRIM(RTRIM(ISNULL(k.KEKKA,''))) <> '' OR LTRIM(RTRIM(ISNULL(k.HANTEI_KIGO,''))) <> '' THEN 1 ELSE 0 END) AS HV
           FROM T_KENSA k WHERE UPPER(LTRIM(RTRIM(k.KOMOKU_CD))) = @x GROUP BY k.PK_SEQ) x ON x.PK_SEQ = s.PK_SEQ
WHERE s.F_TORIKESI = 0 AND s.D_KENSIN BETWEEN @f AND @t
ORDER BY s.D_KENSIN, s.UKE_NO_KENSA
"@ @{ f = $From; t = $To; x = $XrayCode.ToUpper() }).Rows)

    $kensaRows = @(); $ryoRows = @()
    if ($ITEM.Count -gt 0) {
        $lit = "'" + (@($ITEM.Keys) -join "','") + "'"
        $kensaRows = @((Invoke-DbQuery $conn "SELECT s.PK_SEQ AS PK, UPPER(LTRIM(RTRIM(k.KOMOKU_CD))) AS KC, MAX(CASE WHEN LTRIM(RTRIM(ISNULL(k.KEKKA,''))) <> '' OR LTRIM(RTRIM(ISNULL(k.HANTEI_KIGO,''))) <> '' THEN 1 ELSE 0 END) AS HV FROM T_KENSIN s JOIN T_KENSA k ON k.PK_SEQ = s.PK_SEQ WHERE s.F_TORIKESI = 0 AND s.D_KENSIN BETWEEN @f AND @t AND UPPER(LTRIM(RTRIM(k.KOMOKU_CD))) IN ($lit) GROUP BY s.PK_SEQ, UPPER(LTRIM(RTRIM(k.KOMOKU_CD)))" @{ f = $From; t = $To }).Rows)
        $ryoRows = @((Invoke-DbQuery $conn "SELECT s.PK_SEQ AS PK, UPPER(LTRIM(RTRIM(r.KOMOKU_CD))) AS KC, SUM(ISNULL(r.KENPO_RYOUKIN,0)) AS AK, SUM(ISNULL(r.DANTAI_RYOUKIN,0)) AS AD, SUM(ISNULL(r.KOJIN_RYOUKIN,0)) AS AJ, SUM(ISNULL(r.DAIKOU_RYOUKIN,0)) AS AA FROM T_KENSIN s JOIN T_RYOUKIN r ON r.PK_SEQ = s.PK_SEQ AND r.REN BETWEEN 2 AND 98 WHERE s.F_TORIKESI = 0 AND s.D_KENSIN BETWEEN @f AND @t AND UPPER(LTRIM(RTRIM(r.KOMOKU_CD))) IN ($lit) GROUP BY s.PK_SEQ, UPPER(LTRIM(RTRIM(r.KOMOKU_CD)))" @{ f = $From; t = $To }).Rows)
    }
}
finally { $conn.Close() }

# ---- 人ごとにまとめる ----
$P = @{}
foreach ($r in $people) {
    $cnm = T0 $r.CNM; $ccd = T0 $r.CCD
    $P[[string]$r.PK] = [pscustomobject]@{
        Ymd = (T0 $r.YMD); Uke = (T0 $r.UK); Ccd = $ccd; Cnm = $cnm; Syu = (T0 $r.SYU); Dnm = (T0 $r.DNM)
        K1 = (N0 $r.K1); D1 = (N0 $r.D1); J1 = (N0 $r.J1); K9 = (N0 $r.K9); D9 = (N0 $r.D9); J9 = (N0 $r.J9); A9 = (N0 $r.A9); Has9 = ([int](N0 $r.HAS9) -eq 1)
        Xray = $(if ($r.XF -is [DBNull]) { 'なし' } elseif ([int](N0 $r.XV) -eq 1) { '実施' } else { '枠だけ' })
        Kyokai = ($KyokaiWord -ne '' -and $cnm.Contains($KyokaiWord)); ByCourse = $ECOURSE.ContainsKey($ccd)
        Res = @(); Frame = @(); Bill = @(); BK = [decimal]0; BD = [decimal]0; BJ = [decimal]0; BA = [decimal]0
    }
}
$itemStat = @{}
foreach ($kc in $ITEM.Keys) { $itemStat[$kc] = [pscustomobject]@{ Frame = 0; Res = 0; Bill = 0; K = [decimal]0; D = [decimal]0; J = [decimal]0; A = [decimal]0; NK = 0; ND = 0; NJ = 0 } }
foreach ($k in $kensaRows) {
    $key = [string]$k.PK; $kc = T0 $k.KC
    if (-not $P.ContainsKey($key)) { continue }
    $itemStat[$kc].Frame++
    if ([int](N0 $k.HV) -eq 1) { $P[$key].Res += $kc; $itemStat[$kc].Res++ } else { $P[$key].Frame += $kc }
}
foreach ($y in $ryoRows) {
    $key = [string]$y.PK; $kc = T0 $y.KC
    if (-not $P.ContainsKey($key)) { continue }
    $o = $P[$key]; $o.Bill += $kc
    $o.BK += (N0 $y.AK); $o.BD += (N0 $y.AD); $o.BJ += (N0 $y.AJ); $o.BA += (N0 $y.AA)
    $st = $itemStat[$kc]; $st.Bill++
    $st.K += (N0 $y.AK); $st.D += (N0 $y.AD); $st.J += (N0 $y.AJ); $st.A += (N0 $y.AA)
    if ((N0 $y.AK) -gt 0) { $st.NK++ }; if ((N0 $y.AD) -gt 0) { $st.ND++ }; if ((N0 $y.AJ) -gt 0) { $st.NJ++ }
}
$all = @($P.Values)
$done = @($all | Where-Object { $_.Res.Count -gt 0 })
$frameOnly = @($all | Where-Object { $_.Res.Count -eq 0 -and $_.Frame.Count -gt 0 })
$billOnly = @($all | Where-Object { $_.Res.Count -eq 0 -and $_.Frame.Count -eq 0 -and $_.Bill.Count -gt 0 })
$courseOnly = @($all | Where-Object { $_.Res.Count -eq 0 -and $_.Frame.Count -eq 0 -and $_.Bill.Count -eq 0 -and $_.ByCourse })

# ---- 0. 見つかったもの ----
W ''
W ("--- 0. 名前で見つかった項目・オプション ({0} 個)。期間の中の人数 ---" -f $ITEM.Count)
if ($ITEM.Count -eq 0) { W '  ★見つかりませんでした。内視鏡を健診ナビでどう登録しているか (項目の名前・オプションの名前・コースの名前) を教えてください。' }
else {
    W '    記号        枠のある人  結果のある人  料金の行のある人 (健保あり / 事業所あり / 本人あり)   金額: 健保 / 事業所 / 本人 / 代行      名前'
    foreach ($kc in $ITEM.Keys) {
        $st = $itemStat[$kc]
        W ("    {0,-10} {1,6} 人   {2,6} 人      {3,5} 人 ({4,4} / {5,4} / {6,4})            {7,9} / {8,9} / {9,9} / {10,7}   {11}" -f $kc, $st.Frame, $st.Res, $st.Bill, $st.NK, $st.ND, $st.NJ, (Yen $st.K), (Yen $st.D), (Yen $st.J), (Yen $st.A), $ITEM[$kc])
    }
}
if ($dropped.Count -gt 0) { W ("  除いた項目 (名前に {0} を含む): {1}" -f ($exList -join '・'), ($dropped -join ' / ')) }
W ("  名前で見つかったコース: {0}" -f $(if ($ECOURSE.Count -eq 0) { 'なし' } else { (@($ECOURSE.Keys | Sort-Object | ForEach-Object { '{0} {1} ({2} 人)' -f $_, $ECOURSE[$_], @($all | Where-Object Ccd -eq $_).Count }) -join ' / ') }))

# ---- 1. まとめ ----
W ''
W '--- 1. まとめ ---'
W ("  期間の予約 (取消を除く): {0} 人" -f $all.Count)
W ("  内視鏡の項目に結果がある人 (= 受けた人): {0} 人" -f $done.Count)
W ("  枠はあるが結果がない人: {0} 人 / 料金の行だけの人: {1} 人 / 内視鏡のコースだが項目がない人: {2} 人" -f $frameOnly.Count, $billOnly.Count, $courseOnly.Count)
$dk = @($done | Where-Object { $_.Kyokai }); $dn = @($done | Where-Object { -not $_.Kyokai })
$dkYes = @($dk | Where-Object { $_.K9 -gt 0 }); $dkNo = @($dk | Where-Object { $_.K9 -le 0 })
$sumK = [decimal]0; foreach ($o in $dkYes) { $sumK += $o.K9 }
W ("  受けた人のうち、協会のコースの人: {0} 人" -f $dk.Count)
W ("      健保への請求あり (合計の行の健保 > 0): {0} 人 / 健保の合計 {1} 円" -f $dkYes.Count, (Yen $sumK))
W ("      健保への請求なし (0 円): {0} 人  ← 下の一覧で ★" -f $dkNo.Count)
$dnYes = @($dn | Where-Object { $_.K9 -gt 0 })
W ("  受けた人のうち、協会のコースでない人: {0} 人 (うち健保の金額が入っている人 {1} 人)" -f $dn.Count, $dnYes.Count)

# ---- 2. 協会のコース: コースの行の健保料金の分布 ----
W ''
W '--- 2. 協会のコースの人: コースの行 (連番 1) の料金の分布 (胃の検査ごと) ---'
W '  内視鏡を受けた人の健保料金が、胃部X線を受けた人と同じか、「胃なし」の人と同じかを見ます。'
$ky = @($all | Where-Object { $_.Kyokai })
function StomachOf($o) { if ($o.Res.Count -gt 0) { return '1 内視鏡を受けた' } elseif ($o.Xray -eq '実施') { return '2 胃部X線を受けた' } elseif ($o.Frame.Count -gt 0) { return '3 内視鏡の枠だけ' } elseif ($o.Xray -eq '枠だけ') { return '4 胃部X線の枠だけ' } else { return '5 胃の検査なし' } }
foreach ($g in ($ky | Group-Object { StomachOf $_ } | Sort-Object Name)) {
    W ("  [{0}] {1} 人" -f $g.Name.Substring(2), $g.Count)
    foreach ($h in ($g.Group | Group-Object { '{0}|{1}|{2}|{3}' -f $_.Ccd, $_.K1, $_.D1, $_.J1 } | Sort-Object Count -Descending | Select-Object -First 12)) {
        $z = $h.Group[0]
        W ("      {0,4} 人  {1,-8} 健保 {2,7} / 事業所 {3,7} / 本人 {4,7}   {5}" -f $h.Count, $z.Ccd, (Yen $z.K1), (Yen $z.D1), (Yen $z.J1), $z.Cnm)
    }
}
if ($ky.Count -eq 0) { W '  協会のコースの人がいません (コースの名前に「協会」が入っていない?)。' }

# ---- 3. 内視鏡の料金の行 ----
W ''
W '--- 3. 内視鏡の料金の行 (オプション) が付いている人 ---'
$withBill = @($all | Where-Object { $_.Bill.Count -gt 0 })
W ("  付いている人: {0} 人 (うち協会のコース {1} 人)" -f $withBill.Count, @($withBill | Where-Object { $_.Kyokai }).Count)
foreach ($h in ($withBill | Group-Object { '{0}|{1}|{2}|{3}|{4}' -f $_.Kyokai, (($_.Bill | Sort-Object) -join '+'), $_.BK, $_.BD, $_.BJ } | Sort-Object Count -Descending | Select-Object -First 20)) {
    $z = $h.Group[0]
    W ("      {0,4} 人  {1}  {2,-18} 健保 {3,7} / 事業所 {4,7} / 本人 {5,7} / 代行 {6,6}" -f $h.Count, $(if ($z.Kyokai) { '協会  ' } else { '協会外' }), (($z.Bill | Sort-Object) -join '+'), (Yen $z.BK), (Yen $z.BD), (Yen $z.BJ), (Yen $z.BA))
}

# ---- 4. コースごと ----
W ''
W '--- 4. 内視鏡を受けた人: コースごと ---'
W '      人数  健保あり  健保 0   種別  コース'
foreach ($g in ($done | Group-Object { '{0}|{1}' -f $_.Ccd, $_.Cnm } | Sort-Object Count -Descending)) {
    $z = $g.Group[0]
    W ("      {0,4}    {1,4}    {2,4}    {3,3}   {4} {5}{6}" -f $g.Count, @($g.Group | Where-Object { $_.K9 -gt 0 }).Count, @($g.Group | Where-Object { $_.K9 -le 0 }).Count, $z.Syu, $z.Ccd, $z.Cnm, $(if ($z.Kyokai) { '  [協会]' } else { '' }))
}

# ---- 5. 一覧 ----
W ''
W ("--- 5. 内視鏡を受けた人の一覧 ({0} 人。氏名なし) ---" -f $done.Count)
W '  ★ = 協会のコースなのに、健保への請求が 0 円の人。金額は 合計の行 (連番 99) の 健保 / 事業所 / 本人。'
$cnt = 0
foreach ($o in ($done | Sort-Object @{ Expression = { if ($_.Kyokai -and $_.K9 -le 0) { 0 } else { 1 } } }, Ymd, { [int]('0' + ($_.Uke -replace '\D', '')) })) {
    if ($cnt -ge $MaxList) { W '      … 多いので、ここまで'; break }
    $mark = $(if ($o.Kyokai -and $o.K9 -le 0) { '★' } else { '  ' })
    W ("   {0} {1} 受付 {2,5}  {3,-8} 健保 {4,7} / 事業所 {5,7} / 本人 {6,7}   コースの行の健保 {7,7}   胃部X線 {8}   内視鏡の料金の行 {9}   {10}{11}" -f $mark, $o.Ymd, $o.Uke, $o.Ccd, (Yen $o.K9), (Yen $o.D9), (Yen $o.J9), (Yen $o.K1), $o.Xray, $(if ($o.Bill.Count -gt 0) { (($o.Bill | Sort-Object) -join '+') } else { 'なし' }), $o.Dnm, $(if (-not $o.Has9) { '  (合計の行なし)' } else { '' }))
    $cnt++
}
if ($frameOnly.Count -gt 0) {
    W ''
    W ("--- 5b. 内視鏡の枠はあるが、結果がない人 ({0} 人) ---" -f $frameOnly.Count)
    $cnt = 0
    foreach ($o in ($frameOnly | Sort-Object Ymd, { [int]('0' + ($_.Uke -replace '\D', '')) })) {
        if ($cnt -ge 60) { W '      … 多いので、ここまで'; break }
        W ("      {0} 受付 {1,5}  {2,-8} 健保 {3,7} / 事業所 {4,7} / 本人 {5,7}   胃部X線 {6}   {7}" -f $o.Ymd, $o.Uke, $o.Ccd, (Yen $o.K9), (Yen $o.D9), (Yen $o.J9), $o.Xray, $o.Dnm)
        $cnt++
    }
}

W ''
W '=== 読み方 ==='
W '  0 で、内視鏡が健診ナビのどの項目・オプションとして入っているかが分かります。違うものが混ざっていたら教えてください。'
W '  2 で、内視鏡を受けた人のコースの行の健保料金が、胃部X線を受けた人と同じなら、協会けんぽに胃の分まで請求している形です。'
W '  「胃の検査なし」の人と同じ金額なら、協会けんぽには胃の分を請求していない形です。'
W '  ★氏名も検査の値も出していません。このまま貼って大丈夫です。'
Save-Out
