<#
.SYNOPSIS
  新島健診の予約に入っている料金 (料金明細 T_RYOUKIN) を、決めた金額に直す (ryoukin_fix.ps1)

.DESCRIPTION
  2026/12/12 の check125 で、同じコースなのに名前によって料金が違っていた (例 A 生活習慣病予防健診は 健保 0・団体 5,282)。
  2026/12/14 業務判断で、名前の付いた方 (加入者35歳以上・家族40歳以上) と同じ金額にそろえる。直す金額は form\ryoukin_niijima_2026.csv。
  2026/12/14 追加の業務判断: C・D (家族の特定健診) の 7,150 円は、支払基金への請求なので「代行料金」に入れる (健保料金は 0)。
  表に Daikou の列があれば代行料金も直す (空なら代行料金には触らない)。名前は全角・半角のかっこの違いを同じに扱う。
  直すところ:
    ・料金明細の連番 1 (コースそのものの行) の 健保料金・団体料金 と 合計
    ・連番 99 (合計の行) の同じ欄。差の分だけ足し引きする (オプションの行 = 連番 2〜 には触らない)
  触らないもの: 事業所ごとのコースの登録 (T_COURSE1。健診ナビの画面で直す)、個人料金・代行料金・その他料金、オプションの行
  書かない人 (一覧に理由を出す):
    ・連番 1 か 連番 99 が無い / 連番 99 がほかの連番の合計と合っていない
    ・伝票番号か領収日が入っている (もう請求・領収した)
    ・請求の表 (T_SEIKYU1 に PK_SEQ の欄があれば) に行がある
    ・健診ナビの画面で開かれている
  受診者 = 期間 (既定 2026/11/22〜24) の予約のうち、取消でなく、受付番号が 1〜999 の人。
  プレビュー → y で書く。書く前に、対象の人の料金明細を backup\T_RYOUKIN_<日時>.csv に残し、変えた内容を backup\ryoukin_fix_<日時>.csv に残す。
  元に戻すときは -Undo ask (料金明細_元に戻す.bat)。
  例:
    ryoukin_fix.ps1                (プレビュー → y)
    ryoukin_fix.ps1 -Undo ask
#>
[CmdletBinding()]
param(
    [string]$From = '2026/11/22',
    [string]$To = '2026/11/24',
    [int]$MaxUke = 999,
    [string]$Rule,
    [switch]$PreviewOnly,
    [string]$Undo,
    [string]$ConnFile = '\\KNSV\KenshinNavi\SQLSV\SQLServerConnect.txt',
    [string]$ConnectionString
)
$ErrorActionPreference = 'Stop'
trap { Write-Host (" エラー: {0}`n   {1} 行目: {2}" -f $_.Exception.Message, $_.InvocationInfo.ScriptLineNumber, ([string]$_.InvocationInfo.Line).Trim()) -ForegroundColor Red; break }
$Core = Join-Path $PSScriptRoot 'form_import.ps1'
if (-not (Test-Path $Core)) { throw "form_import.ps1 が同じフォルダにありません: $PSScriptRoot" }
$src = Get-Content $Core -Raw
function Get-Part([string]$a, [string]$b) { $i = $src.IndexOf($a); $j = $src.IndexOf($b, $i); if ($i -lt 0 -or $j -lt 0) { throw "form_import.ps1 の構成が変わっています ($a)" }; return $src.Substring($i, $j - $i) }
Invoke-Expression (Get-Part 'function Normalize-Text' 'function Read-TextShared')
Invoke-Expression (Get-Part 'function Get-LocalConnFile' 'function Resolve-PkSeq')
Invoke-Expression (Get-Part 'function Test-Locked' 'function Commit-Plan')
$BackupDir = Join-Path $PSScriptRoot 'backup'
if (-not (Test-Path $BackupDir)) { [void](New-Item -ItemType Directory -Path $BackupDir) }
$OutDir = Join-Path $PSScriptRoot 'out'
if (-not (Test-Path $OutDir)) { [void](New-Item -ItemType Directory -Path $OutDir) }
function Line { Write-Host ('-' * 76) -ForegroundColor DarkGray }
function D0($v) { if ($null -eq $v -or $v -is [DBNull]) { return [decimal]0 } else { return [decimal]$v } }
function Yen($v) { return ('{0:N0}' -f [decimal]$v) }
function Norm([string]$s) { return ($s -replace '[\s　]', '').Normalize([System.Text.NormalizationForm]::FormKC) }
function RuleDaikou($ru) { if ($ru.PSObject.Properties.Name -contains 'Daikou' -and ([string]$ru.Daikou).Trim() -ne '') { return [decimal]$ru.Daikou } else { return $null } }
$COLS = @('KENPO_RYOUKIN', 'DANTAI_RYOUKIN', 'KOJIN_RYOUKIN', 'GOUKEI', 'DAIKOU_RYOUKIN', 'SONOTA_RYOUKIN')

# ============================================================
# 元に戻す
# ============================================================
if ($Undo) {
    if ($Undo -eq 'ask') {
        $files = @(Get-ChildItem -Path $BackupDir -Filter 'ryoukin_fix_*.csv' -File | Sort-Object LastWriteTime -Descending)
        if ($files.Count -eq 0) { Write-Host '戻せる記録 (backup\ryoukin_fix_*.csv) がありません。'; return }
        for ($i = 0; $i -lt $files.Count; $i++) { Write-Host ("  {0}: {1}  ({2})" -f ($i + 1), $files[$i].Name, $files[$i].LastWriteTime) }
        $ans = Read-Host '戻す記録の番号 (それ以外 = やめる)'
        if ($ans -notmatch '^\d+$' -or [int]$ans -lt 1 -or [int]$ans -gt $files.Count) { Write-Host 'やめました。'; return }
        $Undo = $files[[int]$ans - 1].FullName
    }
    $urows = @(Import-Csv -Path $Undo -Encoding UTF8)
    Write-Host ("この記録で直した料金明細 {0} 行 ({1} 人) を、直す前の金額に戻します: {2}" -f $urows.Count, @($urows | Group-Object PK_SEQ).Count, $Undo) -ForegroundColor Yellow
    Write-Host '  直したあとで人が書き換えた行には触りません。'
    $ans = Read-Host '戻しますか (y = 戻す / それ以外 = やめる)'
    if (($ans -as [string]).Trim().ToLower() -ne 'y') { Write-Host 'やめました。'; return }
    $conn = Open-Db
    try {
        $back = 0; $kept = 0
        foreach ($pg in ($urows | Group-Object PK_SEQ)) {
            $tran = $conn.BeginTransaction()
            try {
                Acquire-AppLock $conn $tran ('RYOUKIN_FIX:' + $pg.Name)
                foreach ($r in $pg.Group) {
                    # 代行料金の列が無い記録 (12/14 の 1 回目) は、代行料金を変えていない
                    $hasDai = ($r.PSObject.Properties.Name -contains '前の代行料金') -and ([string]$r.前の代行料金 -ne '')
                    $odai = $(if ($hasDai) { [decimal]$r.前の代行料金 } else { [decimal]0 }); $ndai = $(if ($hasDai) { [decimal]$r.新しい代行料金 } else { [decimal]0 })
                    $sqlU = $(if ($hasDai) { 'UPDATE T_RYOUKIN SET KENPO_RYOUKIN = @ok, DANTAI_RYOUKIN = @od, DAIKOU_RYOUKIN = @oa, GOUKEI = @og WHERE PK_SEQ = @p AND REN = @r AND ISNULL(KENPO_RYOUKIN,0) = @nk AND ISNULL(DANTAI_RYOUKIN,0) = @nd AND ISNULL(DAIKOU_RYOUKIN,0) = @na AND ISNULL(GOUKEI,0) = @ng' }
                              else { 'UPDATE T_RYOUKIN SET KENPO_RYOUKIN = @ok, DANTAI_RYOUKIN = @od, GOUKEI = @og WHERE PK_SEQ = @p AND REN = @r AND ISNULL(KENPO_RYOUKIN,0) = @nk AND ISNULL(DANTAI_RYOUKIN,0) = @nd AND ISNULL(GOUKEI,0) = @ng' })
                    $prmU = @{ ok = [decimal]$r.前の健保料金; od = [decimal]$r.前の団体料金; og = [decimal]$r.前の合計; p = [decimal]$r.PK_SEQ; r = [int]$r.REN
                               nk = [decimal]$r.新しい健保料金; nd = [decimal]$r.新しい団体料金; ng = [decimal]$r.新しい合計 }
                    if ($hasDai) { $prmU['oa'] = $odai; $prmU['na'] = $ndai }
                    $n = Invoke-DbExec $conn $tran $sqlU $prmU
                    if ($n -eq 1) { $back++ } else { $kept++ }
                }
                $tran.Commit()
            } catch { $tran.Rollback(); throw }
        }
        Write-Host ("[完了] 戻した行 {0} / 中身が変わっていたので触らなかった行 {1}" -f $back, $kept) -ForegroundColor Green
    } finally { $conn.Close() }
    return
}

# ============================================================
# 直す金額
# ============================================================
if (-not $Rule) { $Rule = Join-Path $PSScriptRoot 'form\ryoukin_niijima_2026.csv' }
if (-not (Test-Path $Rule)) { throw "直す金額の表がありません: $Rule" }
$rules = @(Import-Csv -Path $Rule -Encoding UTF8 | Where-Object { ([string]$_.CourseCd).Trim() -ne '' -and -not ([string]$_.CourseCd).StartsWith('#') })
if ($rules.Count -eq 0) { throw "直す金額の表が空です: $Rule" }
foreach ($d in @($From, $To)) { if ($d -notmatch '^\d{4}/\d{2}/\d{2}$') { throw "日付は 2026/11/22 の形 (月日は 2 けた) で: $d" } }

Write-Host ''
Write-Host ('=' * 76) -ForegroundColor Cyan
Write-Host (" 新島健診の料金明細を直す ({0}〜{1})" -f $From, $To) -ForegroundColor Cyan
Write-Host ('=' * 76) -ForegroundColor Cyan
foreach ($ru in $rules) { Write-Host ("  {0} {1} → 健保 {2} / 団体 {3}{4}" -f $ru.CourseCd, $ru.CourseName, (Yen $ru.Kenpo), (Yen $ru.Dantai), $(if ($null -ne (RuleDaikou $ru)) { ' / 代行 ' + (Yen (RuleDaikou $ru)) } else { '' })) }

$WHO = "s.F_TORIKESI = 0 AND s.D_KENSIN BETWEEN @f AND @t AND ISNULL(s.UKE_NO_KENSA, 0) BETWEEN 1 AND $MaxUke"
$P = @{ f = $From; t = $To }
$conn = Open-Db
try {
    $people = @((Invoke-DbQuery $conn @"
SELECT s.PK_SEQ AS PK, s.UKE_NO_KENSA AS UKE, s.D_KENSIN AS KD, LTRIM(RTRIM(ISNULL(k.KANJI_SIMEI,''))) AS NAME,
       LTRIM(RTRIM(ISNULL(s.COURSE_CD,''))) AS CCD, LTRIM(RTRIM(ISNULL(c.MEISYO,''))) AS CNM
FROM T_KENSIN s
LEFT JOIN T_KOJIN1 k ON k.KOJIN_ID = s.KOJIN_ID
LEFT JOIN T_COURSE1 c ON c.COURSE_CD = s.COURSE_CD AND c.DANTAI_CD1 = s.DANTAI_CD1
WHERE $WHO
ORDER BY s.D_KENSIN, s.UKE_NO_KENSA
"@ $P).Rows)
    $targets = @()
    foreach ($pp in $people) {
        $ru = @($rules | Where-Object { ([string]$_.CourseCd).Trim() -eq [string]$pp.CCD -and (Norm ([string]$_.CourseName)) -eq (Norm ([string]$pp.CNM)) })
        if ($ru.Count -gt 0) { $targets += @{ P = $pp; R = $ru[0] } }
    }
    if ($targets.Count -eq 0) { Write-Host ' 直す対象の人がいません (コースの記号と名前が表と合う人がいない)。'; return }
    $pkLit = (@($targets | ForEach-Object { [string]$_.P.PK }) | Sort-Object -Unique) -join ','
    if (@($rules | Where-Object { $null -ne (RuleDaikou $_) }).Count -gt 0) {
        $gk = (Invoke-DbQuery $conn "SELECT COUNT(*) AS N, SUM(CASE WHEN ISNULL(GOUKEI,0) = ISNULL(KENPO_RYOUKIN,0) + ISNULL(DANTAI_RYOUKIN,0) + ISNULL(KOJIN_RYOUKIN,0) + ISNULL(DAIKOU_RYOUKIN,0) + ISNULL(SONOTA_RYOUKIN,0) THEN 1 ELSE 0 END) AS INC FROM T_RYOUKIN WHERE ISNULL(DAIKOU_RYOUKIN,0) <> 0").Rows[0]
        $gn = [int]$gk.N; $gi = $(if ($gk.INC -is [DBNull]) { 0 } else { [int]$gk.INC })
        if ($gn -gt 0 -and $gi -ne $gn) { throw ("今までの料金明細で、代行料金の入った {0} 行のうち {1} 行は、合計に代行料金が入っていません。合計の数え方が思っていたものと違うので止めます" -f $gn, ($gn - $gi)) }
        if ($gn -gt 0) { Write-Host ("  (今までの料金明細で代行料金の入った {0} 行は、どれも合計に代行料金が入っていました。同じ形で書きます)" -f $gn) -ForegroundColor DarkGray }
        else { Write-Host '  (今までの料金明細に代行料金の入った行がありません。合計には代行料金も入れます。書いたあと、健診ナビの画面で 1 人見て確かめてください)' -ForegroundColor Yellow }
    }

    # 料金明細 (連番ごと)
    $ry = @{}
    foreach ($r in (Invoke-DbQuery $conn "SELECT * FROM T_RYOUKIN WHERE PK_SEQ IN ($pkLit) ORDER BY PK_SEQ, REN").Rows) {
        $k = [string]$r.PK_SEQ
        if (-not $ry.ContainsKey($k)) { $ry[$k] = @() }
        $ry[$k] += $r
    }
    # 請求の表に、この人の行があるか (T_SEIKYU1 に PK_SEQ の欄があるときだけ)
    $billed = @{}
    $hasPk = @((Invoke-DbQuery $conn "SELECT COLUMN_NAME AS C FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'T_SEIKYU1' AND COLUMN_NAME = 'PK_SEQ'").Rows).Count -gt 0
    if ($hasPk) { foreach ($r in (Invoke-DbQuery $conn "SELECT PK_SEQ AS PK, COUNT(*) AS N FROM T_SEIKYU1 WHERE PK_SEQ IN ($pkLit) GROUP BY PK_SEQ").Rows) { $billed[[string]$r.PK] = [int]$r.N } }

    $plan = @()
    foreach ($t in $targets) {
        $pp = $t.P; $ru = $t.R; $k = [string]$pp.PK
        $row = New-Object PSObject -Property @{ 受付番号 = [int]$pp.UKE; 受診日 = ([string]$pp.KD).Trim(); 氏名 = [string]$pp.NAME; コース = ([string]$pp.CCD + ' ' + [string]$pp.CNM)
            前の健保 = ''; 前の団体 = ''; 前の代行 = ''; 前の合計 = ''; 新しい健保 = ''; 新しい団体 = ''; 新しい代行 = ''; 新しい合計 = ''; 状態 = ''; PK = $k; R1 = $null; R99 = $null; DK = 0; DD = 0; DA = 0 }
        $rows = $(if ($ry.ContainsKey($k)) { @($ry[$k]) } else { @() })
        $r1 = @($rows | Where-Object { [int]$_.REN -eq 1 }); $r99 = @($rows | Where-Object { [int]$_.REN -eq 99 })
        if ($r1.Count -ne 1 -or $r99.Count -ne 1) { $row.状態 = '書かない: 料金明細の連番 1 か 99 が無い'; $plan += $row; continue }
        $r1 = $r1[0]; $r99 = $r99[0]
        $row.前の健保 = Yen (D0 $r1.KENPO_RYOUKIN); $row.前の団体 = Yen (D0 $r1.DANTAI_RYOUKIN); $row.前の代行 = Yen (D0 $r1.DAIKOU_RYOUKIN); $row.前の合計 = Yen (D0 $r1.GOUKEI)
        # 連番 99 は、ほかの連番の合計か
        $bad = @()
        foreach ($c in $COLS) {
            $sum = [decimal]0; foreach ($x in ($rows | Where-Object { [int]$_.REN -ne 99 })) { $sum += (D0 $x.$c) }
            if ($sum -ne (D0 $r99.$c)) { $bad += $c }
        }
        if ($bad.Count -gt 0) { $row.状態 = ('書かない: 連番 99 がほかの連番の合計と合わない (' + ($bad -join ',') + ')'); $plan += $row; continue }
        $paid = @($rows | Where-Object { ([string]$_.DENPYOU_BANGO).Trim() -ne '' -or ([string]$_.D_RYOUSYUU).Trim() -ne '' })
        if ($paid.Count -gt 0) { $row.状態 = '書かない: 伝票番号か領収日が入っている'; $plan += $row; continue }
        if ($billed.ContainsKey($k)) { $row.状態 = '書かない: 請求の表 (T_SEIKYU1) に行がある'; $plan += $row; continue }
        $dk = [decimal]$ru.Kenpo - (D0 $r1.KENPO_RYOUKIN); $dd = [decimal]$ru.Dantai - (D0 $r1.DANTAI_RYOUKIN)
        $rdai = RuleDaikou $ru
        $da = $(if ($null -ne $rdai) { $rdai - (D0 $r1.DAIKOU_RYOUKIN) } else { [decimal]0 })
        $row.新しい健保 = Yen ([decimal]$ru.Kenpo); $row.新しい団体 = Yen ([decimal]$ru.Dantai); $row.新しい代行 = Yen ((D0 $r1.DAIKOU_RYOUKIN) + $da); $row.新しい合計 = Yen ((D0 $r1.GOUKEI) + $dk + $dd + $da)
        if ($dk -eq 0 -and $dd -eq 0 -and $da -eq 0) { $row.状態 = 'そのまま (もう同じ金額)'; $plan += $row; continue }
        $row.状態 = 'OK'; $row.R1 = $r1; $row.R99 = $r99; $row.DK = $dk; $row.DD = $dd; $row.DA = $da
        $plan += $row
    }

    $ok = @($plan | Where-Object { $_.状態 -eq 'OK' })
    $stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
    $listFile = Join-Path $OutDir ("料金明細の直し_{0}_確認.csv" -f $stamp)
    $plan | Select-Object 受診日, 受付番号, 氏名, コース, 前の健保, 前の団体, 前の代行, 前の合計, 新しい健保, 新しい団体, 新しい代行, 新しい合計, 状態 | Export-Csv -Path $listFile -NoTypeInformation -Encoding UTF8

    Write-Host ''
    Write-Host '=== コースごとのまとめ (氏名なし) ===' -ForegroundColor Cyan
    foreach ($g in ($plan | Group-Object コース | Sort-Object Name)) {
        $o = @($g.Group | Where-Object { $_.状態 -eq 'OK' })
        $before = @($g.Group | ForEach-Object { '{0}/{1}/{2}/{3}' -f $_.前の健保, $_.前の団体, $_.前の代行, $_.前の合計 } | Sort-Object -Unique) -join ', '
        $after = @($o | ForEach-Object { '{0}/{1}/{2}/{3}' -f $_.新しい健保, $_.新しい団体, $_.新しい代行, $_.新しい合計 } | Sort-Object -Unique) -join ', '
        Write-Host ("  {0}: {1} 人 → 直す {2} 人" -f $g.Name, $g.Count, $o.Count)
        Write-Host ("      今 (健保/団体/代行/合計): {0}" -f $before)
        if ($o.Count -gt 0) { Write-Host ("      直したあと:          {0}" -f $after) }
        foreach ($sg in ($g.Group | Where-Object { $_.状態 -ne 'OK' } | Group-Object 状態)) { Write-Host ("      {0}: {1} 人" -f $sg.Name, $sg.Count) -ForegroundColor Yellow }
    }
    Line
    $sumK = [decimal]0; $sumD = [decimal]0; $sumA = [decimal]0; foreach ($o in $ok) { $sumK += $o.DK; $sumD += $o.DD; $sumA += $o.DA }
    Write-Host ("  金額の動き: 健保料金 {0} 円 / 団体料金 {1} 円 / 代行料金 {2} 円 (＋は増、－は減)" -f $sumK.ToString('+#,0;-#,0;0'), $sumD.ToString('+#,0;-#,0;0'), $sumA.ToString('+#,0;-#,0;0')) -ForegroundColor Green
    Write-Host ("書く: {0} 人 (料金明細 {1} 行)" -f $ok.Count, ($ok.Count * 2)) -ForegroundColor Green
    Write-Host ("  一人ずつの一覧 (氏名あり。院内だけで使う): {0}" -f $listFile)
    Write-Host '  事業所ごとのコースの登録 (これからの予約の金額) は、この道具では変えません。健診ナビの画面で直してください。' -ForegroundColor Yellow
    Line
    if ($ok.Count -eq 0) { Write-Host '書くものがありません。'; return }
    if ($PreviewOnly) { Write-Host '※ 一覧を出しただけです。まだ何も書き込んでいません。' -ForegroundColor Yellow; return }
    Write-Host '※ まだ何も書き込んでいません。' -ForegroundColor Yellow
    $ans = Read-Host '料金明細を直しますか (y = 書き込む / それ以外 = やめる)'
    if (($ans -as [string]).Trim().ToLower() -ne 'y') { Write-Host 'やめました。何も変えていません。'; return }

    # 控え: 対象の人の料金明細を全部
    $okPk = (@($ok | ForEach-Object { $_.PK }) | Sort-Object -Unique) -join ','
    $bk = Invoke-DbQuery $conn "SELECT * FROM T_RYOUKIN WHERE PK_SEQ IN ($okPk) ORDER BY PK_SEQ, REN"
    $bkCols = @($bk.Columns | ForEach-Object { $_.ColumnName })
    $bk.Rows | Select-Object $bkCols | Export-Csv -Path (Join-Path $BackupDir ("T_RYOUKIN_{0}.csv" -f $stamp)) -NoTypeInformation -Encoding UTF8
    $undoFile = Join-Path $BackupDir ("ryoukin_fix_{0}.csv" -f $stamp)
    $undoRows = @(); $done = 0; $skipped = @()
    Write-Host ("  書き込み中です ({0} 人)。終わるまで画面を閉じないでください..." -f $ok.Count) -ForegroundColor DarkGray
    foreach ($o in $ok) {
        $lock = Test-Locked $conn $o.PK
        if ($lock) { Write-Host ("  [とばしました] 受付番号 {0} は健診ナビで開かれています ({1})" -f $o.受付番号, $lock) -ForegroundColor Yellow; $skipped += $o.受付番号; continue }
        $tran = $conn.BeginTransaction()
        try {
            Acquire-AppLock $conn $tran ('RYOUKIN_FIX:' + $o.PK)
            foreach ($rr in @($o.R1, $o.R99)) {
                $ok0 = D0 $rr.KENPO_RYOUKIN; $od0 = D0 $rr.DANTAI_RYOUKIN; $oa0 = D0 $rr.DAIKOU_RYOUKIN; $og0 = D0 $rr.GOUKEI
                $nk = $ok0 + $o.DK; $nd = $od0 + $o.DD; $na = $oa0 + $o.DA; $ng = $og0 + $o.DK + $o.DD + $o.DA
                # 一覧を出したときの金額のままの行だけ書く
                $n = Invoke-DbExec $conn $tran 'UPDATE T_RYOUKIN SET KENPO_RYOUKIN = @nk, DANTAI_RYOUKIN = @nd, DAIKOU_RYOUKIN = @na, GOUKEI = @ng WHERE PK_SEQ = @p AND REN = @r AND ISNULL(KENPO_RYOUKIN,0) = @ok AND ISNULL(DANTAI_RYOUKIN,0) = @od AND ISNULL(DAIKOU_RYOUKIN,0) = @oa AND ISNULL(GOUKEI,0) = @og' `
                    @{ nk = $nk; nd = $nd; na = $na; ng = $ng; p = [decimal]$o.PK; r = [int]$rr.REN; ok = $ok0; od = $od0; oa = $oa0; og = $og0 }
                if ($n -ne 1) { throw ("書込の影響行数が {0} でした (受付番号 {1} / 連番 {2})。この人の分を取り消します。" -f $n, $o.受付番号, $rr.REN) }
                $undoRows += New-Object PSObject -Property @{ PK_SEQ = $o.PK; REN = [int]$rr.REN; 受付番号 = $o.受付番号; 受診日 = $o.受診日; 氏名 = $o.氏名
                    前の健保料金 = $ok0; 前の団体料金 = $od0; 前の代行料金 = $oa0; 前の合計 = $og0; 新しい健保料金 = $nk; 新しい団体料金 = $nd; 新しい代行料金 = $na; 新しい合計 = $ng }
            }
            $tran.Commit()
            $done++
            if ($done % 20 -eq 0) { Write-Host ("  {0} / {1} 人 書きました..." -f $done, $ok.Count) -ForegroundColor DarkGray }
        } catch { $tran.Rollback(); throw }
    }
    if ($undoRows.Count -gt 0) { $undoRows | Select-Object PK_SEQ, REN, 受付番号, 受診日, 氏名, 前の健保料金, 前の団体料金, 前の代行料金, 前の合計, 新しい健保料金, 新しい団体料金, 新しい代行料金, 新しい合計 | Export-Csv -Path $undoFile -NoTypeInformation -Encoding UTF8 }
    Write-Host ''
    Write-Host ("[完了] {0} 人の料金明細を直しました。記録: {1}" -f $done, $undoFile) -ForegroundColor Green
    if ($skipped.Count -gt 0) { Write-Host ("  ★健診ナビで開かれていて直せなかった受付番号: {0}  → 画面を閉じてから、もう一度流してください" -f ($skipped -join ', ')) -ForegroundColor Red }
    Write-Host '   元に戻すときは 料金明細_元に戻す.bat。' -ForegroundColor Yellow
}
finally { $conn.Close() }
