<#
.SYNOPSIS
  指示の表に書いたとおりに、予約のコースの料金 (料金明細 T_RYOUKIN の連番 1) の 健保料金 と 団体料金 を直す (course_ryoukin_fix.ps1)

.DESCRIPTION
  2026/12/17 業務判断: 新島健診の協会けんぽのコース A で、便潜血を 1 本だけ出した人 (18 人) と出していない人 (16 人) は、
  協会けんぽの決まりどおり、協会への請求 (健保料金) と事業所の負担 (団体料金) を下げる。
    便 1 本のみ: 健保 6,718 / 団体 2,610      便 未実施: 健保 6,421 / 団体 2,500
  指示の表。1 行 = 1 人。
    受診日        2026/11/22 の形
    受付番号      その受診日の受付番号
    健保          直したあとの健保料金
    事業所負担    直したあとの団体料金
    メモ          覚え書き (読むだけ)
  氏名は書かない (受診日と受付番号で人を決める)。-Clip を付けると「コピーした内容」から読む。
  直すところ:
    ・連番 1 (コースの行) の 健保料金・団体料金・合計 (差の分だけ)
    ・連番 99 (合計の行) の 健保料金・団体料金・合計 (同じ差)
  触らないもの: 個人料金・代行料金・その他料金、オプションの行、検査の枠と結果、コースの料金の登録 (T_COURSE3)。
  書かない人 (一覧に理由を出す):
    ・受診日と受付番号に合う予約が 1 つに決まらない / 連番 1 か連番 99 が無い / 連番 99 がほかの連番の合計と合っていない
    ・伝票番号か領収日が入っている / 請求の表 (T_SEIKYU1) に行がある / 健診ナビの画面で開かれている
  プレビュー → y で書く。書く前に、対象の人の料金明細を backup\T_RYOUKIN_<日時>.csv に残し、変えた内容を backup\course_ryoukin_fix_<日時>.csv に残す。
  画面には氏名を出さない。氏名入りの一覧は out\コース料金の直し_<日時>_確認.csv (院内だけ)。
  元に戻すときは -Undo ask (コース料金_元に戻す.bat)。
#>
[CmdletBinding()]
param(
    [string]$File,
    [switch]$Clip,
    [switch]$PreviewOnly,
    [string]$Undo,
    [string]$ConnFile = '\\KNSV\KenshinNavi\SQLSV\SQLServerConnect.txt',
    [string]$ConnectionString
)
$ErrorActionPreference = 'Stop'
trap { Write-Host (" エラー: {0}`n   {1} 行目: {2}" -f $_.Exception.Message, $_.InvocationInfo.ScriptLineNumber, ([string]$_.InvocationInfo.Line).Trim()) -ForegroundColor Red; break }
$Here = $PSScriptRoot
if (-not $Here) { $Here = Split-Path -Parent $MyInvocation.MyCommand.Path }
$Core = Join-Path $Here 'form_import.ps1'
if (-not (Test-Path $Core)) { throw "form_import.ps1 が同じフォルダにありません: $Here" }
$src = Get-Content $Core -Raw
function Get-Part([string]$a, [string]$b) { $i = $src.IndexOf($a); $j = $src.IndexOf($b, $i); if ($i -lt 0 -or $j -lt 0) { throw "form_import.ps1 の構成が変わっています ($a)" }; return $src.Substring($i, $j - $i) }
Invoke-Expression (Get-Part 'function Normalize-Text' 'function Read-TextShared')
Invoke-Expression (Get-Part 'function Get-LocalConnFile' 'function Resolve-PkSeq')
Invoke-Expression (Get-Part 'function Test-Locked' 'function Commit-Plan')
$BackupDir = Join-Path $Here 'backup'
if (-not (Test-Path $BackupDir)) { [void](New-Item -ItemType Directory -Path $BackupDir) }
$OutDir = Join-Path $Here 'out'
if (-not (Test-Path $OutDir)) { [void](New-Item -ItemType Directory -Path $OutDir) }
function Line { Write-Host ('-' * 76) -ForegroundColor DarkGray }
function D0($v) { if ($null -eq $v -or $v -is [DBNull]) { return [decimal]0 } else { return [decimal]$v } }
function Yen($v) { return ('{0:N0}' -f [decimal]$v) }
function Signed($v) { return ([decimal]$v).ToString('+#,0;-#,0;0') }
function Zen([string]$s) { return $s.Normalize([System.Text.NormalizationForm]::FormKC).Trim() }
function NoZero([string]$s) { $t = $s.TrimStart('0'); if ($t -eq '') { return '0' } else { return $t } }
$COLS = @('KENPO_RYOUKIN', 'DANTAI_RYOUKIN', 'KOJIN_RYOUKIN', 'GOUKEI', 'DAIKOU_RYOUKIN', 'SONOTA_RYOUKIN')

$UPD = 'UPDATE T_RYOUKIN SET KENPO_RYOUKIN = @nk, DANTAI_RYOUKIN = @nd, GOUKEI = @ng WHERE PK_SEQ = @p AND REN = @r AND ISNULL(KENPO_RYOUKIN,0) = @ok AND ISNULL(DANTAI_RYOUKIN,0) = @od AND ISNULL(GOUKEI,0) = @og'

# ============================================================
# 元に戻す
# ============================================================
if ($Undo) {
    if ($Undo -eq 'ask') {
        $files = @(Get-ChildItem -Path $BackupDir -Filter 'course_ryoukin_fix_*.csv' -File | Sort-Object LastWriteTime -Descending)
        if ($files.Count -eq 0) { Write-Host '戻せる記録 (backup\course_ryoukin_fix_*.csv) がありません。'; return }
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
                    $n = Invoke-DbExec $conn $tran $UPD @{ nk = [decimal]$r.前の健保; nd = [decimal]$r.前の団体; ng = [decimal]$r.前の合計; p = [decimal]$r.PK_SEQ; r = [int]$r.REN; ok = [decimal]$r.新しい健保; od = [decimal]$r.新しい団体; og = [decimal]$r.新しい合計 }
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
# 指示の表を読む
# ============================================================
$text = $null
if ($Clip) {
    $text = [string](Get-Clipboard -Raw)
    if (-not $text -or $text -notmatch '受診日') { throw 'コピーした中に指示の表がありません。返事の中の指示の表を「コピー」してから、もう一度押してください。' }
    $srcName = 'コピーした内容'
}
else {
    if (-not $File) { $File = Join-Path $Here 'コース料金の指示.csv' }
    if (-not (Test-Path $File)) { throw "指示の表がありません: $File" }
    $bytes = [System.IO.File]::ReadAllBytes($File)
    if ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) { $text = [System.Text.Encoding]::UTF8.GetString($bytes, 3, $bytes.Length - 3) }
    else {
        try { $text = (New-Object System.Text.UTF8Encoding($false, $true)).GetString($bytes) }
        catch { $text = [System.Text.Encoding]::GetEncoding(932).GetString($bytes) }   # Excel で保存した表
    }
    $srcName = Split-Path -Leaf $File
}
$csvLines = @($text -split "`r?`n" | ForEach-Object { $_.Trim().TrimStart([char]0xFEFF) } | Where-Object { $_ -ne '' -and -not $_.StartsWith('#') -and -not $_.StartsWith('```') })
# 見出しの行 (受診日 で始まる行) より前は読まない
$headAt = -1
for ($i = 0; $i -lt $csvLines.Count; $i++) { if ($csvLines[$i].StartsWith('受診日')) { $headAt = $i; break } }
if ($headAt -lt 0) { throw '指示の表に見出しの行 (受診日,受付番号,健保,事業所負担,メモ) がありません。' }
$csvLines = @($csvLines[$headAt..($csvLines.Count - 1)])
if ($csvLines.Count -lt 2) { throw '指示の表に、見出しの下の行がありません。' }
# 表のままコピーするとタブ区切りになるので、どちらでも読む
$delim = $(if ($csvLines[0] -notmatch ',' -and $csvLines[0] -match "`t") { "`t" } else { ',' })
$csvLines[0] = ($csvLines[0] -replace ('\s*' + [regex]::Escape($delim) + '\s*'), $delim)
$raw = @($csvLines | ConvertFrom-Csv -Delimiter $delim)
foreach ($h in @('受診日', '受付番号', '健保', '事業所負担')) { if (-not ($raw[0].PSObject.Properties.Name -contains $h)) { throw "指示の表に「$h」の列がありません (1 行目の見出し: 受診日,受付番号,健保,事業所負担,メモ)" } }
$hasMemo = $raw[0].PSObject.Properties.Name -contains 'メモ'

$orders = @(); $lineNo = 0
foreach ($x in $raw) {
    $lineNo++
    $ymd = Zen ([string]$x.受診日); $uke = Zen ([string]$x.受付番号); $ak = (Zen ([string]$x.健保)) -replace '[,円\s]', ''; $ad = (Zen ([string]$x.事業所負担)) -replace '[,円\s]', ''
    if ($ymd -eq '' -and $uke -eq '' -and $ak -eq '' -and $ad -eq '') { continue }
    $o = New-Object PSObject -Property @{ 行 = $lineNo; 受診日 = $ymd; 受付番号 = $uke; 指示の健保 = $ak; 指示の団体 = $ad; メモ = $(if ($hasMemo) { [string]$x.メモ } else { '' })
        事業所名 = ''; 氏名 = ''; コース = ''; 前の健保 = ''; 前の団体 = ''; 状態 = ''; PK = ''; NK = [decimal]0; ND = [decimal]0; DK = [decimal]0; DD = [decimal]0 }
    if ($ymd -match '^(\d{4})[/\-.](\d{1,2})[/\-.](\d{1,2})$') { $o.受診日 = '{0}/{1:00}/{2:00}' -f $Matches[1], [int]$Matches[2], [int]$Matches[3] } else { $o.状態 = '書かない: 受診日が 2026/11/22 の形でない' }
    if ($o.状態 -eq '' -and $uke -notmatch '^\d+$') { $o.状態 = '書かない: 受付番号が数字でない' }
    if ($o.状態 -eq '' -and ($ak -notmatch '^\d+$' -or $ad -notmatch '^\d+$')) { $o.状態 = '書かない: 健保か事業所負担が 0 以上の数字でない' }
    if ($o.状態 -eq '') { $o.NK = [decimal]$ak; $o.ND = [decimal]$ad }
    $orders += $o
}
if ($orders.Count -eq 0) { throw '指示の表に行がありません。' }
$dup = @($orders | Where-Object { $_.状態 -eq '' } | Group-Object { '{0}|{1}' -f $_.受診日, $_.受付番号 } | Where-Object { $_.Count -gt 1 })
if ($dup.Count -gt 0) { throw ("指示の表に、同じ人が 2 行以上あります: {0}" -f (($dup | ForEach-Object { $_.Name -replace '\|', ' 受付 ' }) -join '、')) }

Write-Host ''
Write-Host ('=' * 76) -ForegroundColor Cyan
Write-Host (" コースの料金 (健保・事業所負担) を直す  (指示の表: {0} / {1} 行)" -f $srcName, $orders.Count) -ForegroundColor Cyan
Write-Host ('=' * 76) -ForegroundColor Cyan
Write-Host '  ★この画面には氏名を出していません。事業所名とコースで確かめてください。'

$conn = Open-Db
try {
    $person = @{}
    foreach ($o in ($orders | Where-Object { $_.状態 -eq '' })) {
        $key = '{0}|{1}' -f $o.受診日, $o.受付番号
        $person[$key] = @((Invoke-DbQuery $conn @"
SELECT s.PK_SEQ AS PK, LTRIM(RTRIM(ISNULL(k.KANJI_SIMEI,''))) AS NAME, LTRIM(RTRIM(ISNULL(d.MEISYO1,''))) AS DNM,
       LTRIM(RTRIM(ISNULL(s.COURSE_CD,''))) AS CCD, LTRIM(RTRIM(ISNULL(c.MEISYO,''))) AS CNM
FROM T_KENSIN s
LEFT JOIN T_KOJIN1 k ON k.KOJIN_ID = s.KOJIN_ID
LEFT JOIN M_DANTAI d ON d.DANTAI_CD1 = s.DANTAI_CD1
LEFT JOIN T_COURSE1 c ON c.COURSE_CD = s.COURSE_CD AND c.DANTAI_CD1 = s.DANTAI_CD1
WHERE s.F_TORIKESI = 0 AND s.D_KENSIN = @d AND s.UKE_NO_KENSA = @u
"@ @{ d = $o.受診日; u = [int]$o.受付番号 }).Rows)
        $hit = $person[$key]
        if ($hit.Count -eq 0) { $o.状態 = '書かない: その受診日・受付番号の予約がない'; continue }
        if ($hit.Count -gt 1) { $o.状態 = ('書かない: その受診日・受付番号の予約が {0} 件ある' -f $hit.Count); continue }
        $o.PK = [string]$hit[0].PK; $o.氏名 = [string]$hit[0].NAME; $o.事業所名 = [string]$hit[0].DNM; $o.コース = ([string]$hit[0].CCD + ' ' + [string]$hit[0].CNM)
    }
    $pkAll = @($orders | Where-Object { $_.PK -ne '' } | ForEach-Object { $_.PK } | Sort-Object -Unique)
    $ry = @{}; $billed = @{}
    if ($pkAll.Count -gt 0) {
        $pkLit = $pkAll -join ','
        foreach ($r in (Invoke-DbQuery $conn "SELECT * FROM T_RYOUKIN WHERE PK_SEQ IN ($pkLit) ORDER BY PK_SEQ, REN").Rows) {
            $k = [string]$r.PK_SEQ
            if (-not $ry.ContainsKey($k)) { $ry[$k] = @() }
            $ry[$k] += $r
        }
        $hasPk = @((Invoke-DbQuery $conn "SELECT COLUMN_NAME AS C FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'T_SEIKYU1' AND COLUMN_NAME = 'PK_SEQ'").Rows).Count -gt 0
        if ($hasPk) { foreach ($r in (Invoke-DbQuery $conn "SELECT PK_SEQ AS PK, COUNT(*) AS N FROM T_SEIKYU1 WHERE PK_SEQ IN ($pkLit) GROUP BY PK_SEQ").Rows) { $billed[[string]$r.PK] = [int]$r.N } }
    }
    foreach ($o in ($orders | Where-Object { $_.状態 -eq '' })) {
        $rows = $(if ($ry.ContainsKey($o.PK)) { @($ry[$o.PK]) } else { @() })
        $r1 = @($rows | Where-Object { [int]$_.REN -eq 1 }); $r99 = @($rows | Where-Object { [int]$_.REN -eq 99 })
        if ($r1.Count -ne 1) { $o.状態 = '書かない: 料金明細の連番 1 (コースの行) が無い'; continue }
        if ($r99.Count -ne 1) { $o.状態 = '書かない: 料金明細の連番 99 (合計の行) が無い'; continue }
        $o.前の健保 = Yen (D0 $r1[0].KENPO_RYOUKIN); $o.前の団体 = Yen (D0 $r1[0].DANTAI_RYOUKIN)
        $bad = @()
        foreach ($c in $COLS) {
            $sum = [decimal]0; foreach ($x in ($rows | Where-Object { [int]$_.REN -ne 99 })) { $sum += (D0 $x.$c) }
            if ($sum -ne (D0 $r99[0].$c)) { $bad += $c }
        }
        if ($bad.Count -gt 0) { $o.状態 = ('書かない: 連番 99 がほかの連番の合計と合わない (' + ($bad -join ',') + ')'); continue }
        if (@($rows | Where-Object { ([string]$_.DENPYOU_BANGO).Trim() -ne '' -or ([string]$_.D_RYOUSYUU).Trim() -ne '' }).Count -gt 0) { $o.状態 = '書かない: 伝票番号か領収日が入っている'; continue }
        if ($billed.ContainsKey($o.PK)) { $o.状態 = '書かない: 請求の表 (T_SEIKYU1) に行がある'; continue }
        $o.DK = $o.NK - (D0 $r1[0].KENPO_RYOUKIN); $o.DD = $o.ND - (D0 $r1[0].DANTAI_RYOUKIN)
        if ($o.DK -eq 0 -and $o.DD -eq 0) { $o.状態 = 'そのまま (もう同じ金額)'; continue }
        $o.状態 = 'OK'
    }

    $ok = @($orders | Where-Object { $_.状態 -eq 'OK' })
    $stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
    $listFile = Join-Path $OutDir ("コース料金の直し_{0}_確認.csv" -f $stamp)
    if ($Clip) { $csvLines | Set-Content -Path (Join-Path $BackupDir ("指示_コース料金_{0}.csv" -f $stamp)) -Encoding UTF8 }
    $orders | Select-Object 行, 受診日, 受付番号, 氏名, 事業所名, コース, 前の健保, 指示の健保, 前の団体, 指示の団体, 状態, メモ | Export-Csv -Path $listFile -NoTypeInformation -Encoding UTF8

    Write-Host ''
    Write-Host '=== 指示の表の 1 行ずつ (氏名なし) ===' -ForegroundColor Cyan
    foreach ($o in $orders) {
        $col = $(if ($o.状態 -eq 'OK') { 'Green' } elseif ($o.状態.StartsWith('そのまま')) { 'DarkGray' } else { 'Yellow' })
        Write-Host ("  {0,2} 行目  {1}  受付 {2,3}  {3}  {4}" -f $o.行, $o.受診日, $o.受付番号, $o.事業所名, $o.コース) -ForegroundColor $col
        Write-Host ("          健保 {0} → {1}   事業所負担 {2} → {3}   [{4}]" -f $(if ($o.前の健保 -eq '') { '?' } else { $o.前の健保 }), $o.指示の健保, $(if ($o.前の団体 -eq '') { '?' } else { $o.前の団体 }), $o.指示の団体, $o.状態) -ForegroundColor $col
    }
    Line
    $sumK = [decimal]0; $sumD = [decimal]0; foreach ($o in $ok) { $sumK += $o.DK; $sumD += $o.DD }
    Write-Host ("  金額の動き: 健保 {0} 円 / 事業所負担 {1} 円 (＋は増、－は減)" -f (Signed $sumK), (Signed $sumD)) -ForegroundColor Green
    Write-Host ("書く: {0} 人 (コースの行と合計の行で、料金明細 {1} 行)" -f $ok.Count, ($ok.Count * 2)) -ForegroundColor Green
    $ng = @($orders | Where-Object { $_.状態 -ne 'OK' -and -not $_.状態.StartsWith('そのまま') })
    if ($ng.Count -gt 0) { Write-Host ("書かない: {0} 行 (上の黄色い行)" -f $ng.Count) -ForegroundColor Yellow }
    Write-Host ("  一人ずつの一覧 (氏名あり。院内だけで使う): {0}" -f $listFile)
    Write-Host '  コースの料金の登録 (これからの予約の金額) は、この道具では変えません。' -ForegroundColor Yellow
    Line
    if ($ok.Count -eq 0) { Write-Host '書くものがありません。'; return }
    if ($PreviewOnly) { Write-Host '※ 一覧を出しただけです。まだ何も書き込んでいません。' -ForegroundColor Yellow; return }
    Write-Host '※ まだ何も書き込んでいません。' -ForegroundColor Yellow
    $ans = Read-Host 'コースの料金を直しますか (y = 書き込む / それ以外 = やめる)'
    if (($ans -as [string]).Trim().ToLower() -ne 'y') { Write-Host 'やめました。何も変えていません。'; return }

    $okPk = (@($ok | ForEach-Object { $_.PK }) | Sort-Object -Unique) -join ','
    $bk = Invoke-DbQuery $conn "SELECT * FROM T_RYOUKIN WHERE PK_SEQ IN ($okPk) ORDER BY PK_SEQ, REN"
    $bkCols = @($bk.Columns | ForEach-Object { $_.ColumnName })
    $bk.Rows | Select-Object $bkCols | Export-Csv -Path (Join-Path $BackupDir ("T_RYOUKIN_{0}.csv" -f $stamp)) -NoTypeInformation -Encoding UTF8
    $undoFile = Join-Path $BackupDir ("course_ryoukin_fix_{0}.csv" -f $stamp)
    $undoRows = @(); $done = 0; $skipped = @()
    foreach ($o in $ok) {
        $pk = [string]$o.PK
        $lock = Test-Locked $conn $pk
        if ($lock) { Write-Host ("  [とばしました] {0} 受付 {1} は健診ナビで開かれています ({2})" -f $o.受診日, $o.受付番号, $lock) -ForegroundColor Yellow; $skipped += ('{0} 受付 {1}' -f $o.受診日, $o.受付番号); continue }
        $mine = @()
        $tran = $conn.BeginTransaction()
        try {
            Acquire-AppLock $conn $tran ('RYOUKIN_FIX:' + $pk)
            foreach ($w in @($ry[$pk] | Where-Object { [int]$_.REN -eq 1 -or [int]$_.REN -eq 99 })) {
                $k0 = D0 $w.KENPO_RYOUKIN; $d0 = D0 $w.DANTAI_RYOUKIN; $g0 = D0 $w.GOUKEI
                $k1 = $k0 + $o.DK; $d1 = $d0 + $o.DD; $g1 = $g0 + $o.DK + $o.DD
                # 一覧を出したときの金額のままの行だけ書く
                $n = Invoke-DbExec $conn $tran $UPD @{ nk = $k1; nd = $d1; ng = $g1; p = [decimal]$pk; r = [int]$w.REN; ok = $k0; od = $d0; og = $g0 }
                if ($n -ne 1) { throw ("書込の影響行数が {0} でした ({1} 受付 {2} / 連番 {3})。この人の分を取り消します。" -f $n, $o.受診日, $o.受付番号, $w.REN) }
                $mine += New-Object PSObject -Property @{ PK_SEQ = $pk; REN = [int]$w.REN; 受診日 = $o.受診日; 受付番号 = $o.受付番号; 前の健保 = $k0; 前の団体 = $d0; 前の合計 = $g0; 新しい健保 = $k1; 新しい団体 = $d1; 新しい合計 = $g1 }
            }
            if ($mine.Count -ne 2) { throw ("直す行が 2 行ではありません ({0} 受付 {1})。この人の分を取り消します。" -f $o.受診日, $o.受付番号) }
            # 書いたあと、合計の行がほかの連番の合計と合っているかを同じトランザクションの中で確かめる
            $chk = (Invoke-DbQuery $conn 'SELECT SUM(CASE WHEN REN = 99 THEN 0 ELSE ISNULL(KENPO_RYOUKIN,0) END) AS K1, SUM(CASE WHEN REN = 99 THEN ISNULL(KENPO_RYOUKIN,0) ELSE 0 END) AS K2, SUM(CASE WHEN REN = 99 THEN 0 ELSE ISNULL(DANTAI_RYOUKIN,0) END) AS D1, SUM(CASE WHEN REN = 99 THEN ISNULL(DANTAI_RYOUKIN,0) ELSE 0 END) AS D2, SUM(CASE WHEN REN = 99 THEN 0 ELSE ISNULL(GOUKEI,0) END) AS G1, SUM(CASE WHEN REN = 99 THEN ISNULL(GOUKEI,0) ELSE 0 END) AS G2 FROM T_RYOUKIN WHERE PK_SEQ = @p' @{ p = [decimal]$pk } $tran).Rows[0]
            if ((D0 $chk.K1) -ne (D0 $chk.K2) -or (D0 $chk.D1) -ne (D0 $chk.D2) -or (D0 $chk.G1) -ne (D0 $chk.G2)) { throw ("書いたあとの合計の行が合いません ({0} 受付 {1})。この人の分を取り消します。" -f $o.受診日, $o.受付番号) }
            $tran.Commit()
            $done++
        } catch { $tran.Rollback(); throw }
        $undoRows += $mine
        $undoRows | Select-Object PK_SEQ, REN, 受診日, 受付番号, 前の健保, 前の団体, 前の合計, 新しい健保, 新しい団体, 新しい合計 | Export-Csv -Path $undoFile -NoTypeInformation -Encoding UTF8
    }
    Write-Host ''
    Write-Host ("[完了] {0} 人のコースの料金を直しました。記録: {1}" -f $done, $undoFile) -ForegroundColor Green
    if ($skipped.Count -gt 0) { Write-Host ("  ★健診ナビで開かれていて直せなかった人: {0}  → 画面を閉じてから、もう一度流してください" -f ($skipped -join '、')) -ForegroundColor Red }
    Write-Host '   元に戻すときは コース料金_元に戻す.bat。' -ForegroundColor Yellow
}
finally { $conn.Close() }
