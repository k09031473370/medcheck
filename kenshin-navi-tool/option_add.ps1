<#
.SYNOPSIS
  指示の表に書いたとおりに、予約の料金明細 (T_RYOUKIN) にオプションの行を足す (option_add.ps1)

.DESCRIPTION
  2026/12/17 業務判断: 新島健診で、便キットを送った人には便潜血 1,430 円を事業所に請求する。
  17 人は、便潜血の検査の枠と結果はあるのに、料金明細に便潜血 (OP0009) の行がない。
  健診ナビの画面で直すと「いまの便潜血を消す → オプションを付ける → 結果を入れ直す」になるので、
  料金明細に行だけを足す。検査の枠と結果 (T_KENSA) には一切触らない。
  指示の表 (オプション料金を直す道具と同じ形)。1 行 = 1 人の 1 オプション。
    受診日        2026/11/22 の形
    受付番号      その受診日の受付番号
    オプションCD  足すオプションの記号 (OP0009 など)
    事業所負担    足す行の事業所負担 (団体料金) の金額
    メモ          覚え書き (読むだけ)
  氏名は書かない (受診日と受付番号で人を決める)。-Clip を付けると「コピーした内容」から読む。
  足し方:
    ・同じオプションがもう付いている人の料金明細の行を「手本」にして、形 (追加削除の印・摘要・事業所とコースの欄の入れ方) をまねる。
      金額は、団体料金と合計 = 指示の金額、ほか (健保・個人・代行・その他) = 0。
    ・同じオプションの行がだれにも無いとき (2026/12/18 追加): ほかの OP オプションの行 (金額が入っているもの) の形を借りる。
      オプションの記号だけ指示のものにする。借りた行の形が 1 つに決まらなければ書かない。プレビューに「形を借ります」と出る。
    ・連番は、その人の 99 より前のいちばん大きい連番 + 1。
    ・連番 99 (合計の行) の 団体料金 と 合計 に、足した金額を足す。
  触らないもの: 検査の枠と結果 (T_KENSA)、コースの行 (連番 1)、ほかのオプションの行、オプションの登録 (M_OPTION)。
  書かない人 (一覧に理由を出す):
    ・受診日と受付番号に合う予約が 1 つに決まらない / そのオプションの行がもうある (金額を直すなら option_fix)
    ・連番 99 が無い / 連番 99 がほかの連番の合計と合っていない
    ・伝票番号か領収日が入っている / 請求の表 (T_SEIKYU1) に行がある / 健診ナビの画面で開かれている
    ・手本にできる行がない (借りられる OP オプションの行もない) / 手本の行の形が 1 つに決まらない
  プレビュー → y で書く。書く前に、対象の人の料金明細を backup\T_RYOUKIN_<日時>.csv に残し、足した行を backup\option_add_<日時>.csv に残す。
  画面には氏名を出さない。氏名入りの一覧は out\オプションの行を足す_<日時>_確認.csv (院内だけ)。
  元に戻すときは -Undo ask (オプションの行_元に戻す.bat)。足した行が足したときのままなら消して、合計の行から引く。
  例:
    option_add.ps1 -Clip           (コピーした表を読む。プレビュー → y)
    option_add.ps1 -Clip -PreviewOnly
    option_add.ps1 -Undo ask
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
function T0($v) { if ($null -eq $v -or $v -is [DBNull]) { return '' } else { return ([string]$v).Trim() } }
function Yen($v) { return ('{0:N0}' -f [decimal]$v) }
function Zen([string]$s) { return $s.Normalize([System.Text.NormalizationForm]::FormKC).Trim() }
function NoZero([string]$s) { $t = $s.TrimStart('0'); if ($t -eq '') { return '0' } else { return $t } }
$COLS = @('KENPO_RYOUKIN', 'DANTAI_RYOUKIN', 'KOJIN_RYOUKIN', 'GOUKEI', 'DAIKOU_RYOUKIN', 'SONOTA_RYOUKIN')
$KNOWN = @('PK_SEQ', 'REN', 'KOMOKU_CD', 'F_ADD_DEL', 'KENPO_RYOUKIN', 'DANTAI_RYOUKIN', 'KOJIN_RYOUKIN', 'GOUKEI', 'TEKIYOU', 'DAIKOU_RYOUKIN', 'SONOTA_RYOUKIN', 'DENPYOU_BANGO', 'D_RYOUSYUU', 'DANTAI_CD1', 'COURSE_CD')
$SUMCHK = 'SELECT SUM(CASE WHEN REN = 99 THEN 0 ELSE ISNULL(DANTAI_RYOUKIN,0) END) AS D1, SUM(CASE WHEN REN = 99 THEN ISNULL(DANTAI_RYOUKIN,0) ELSE 0 END) AS D2, SUM(CASE WHEN REN = 99 THEN 0 ELSE ISNULL(GOUKEI,0) END) AS G1, SUM(CASE WHEN REN = 99 THEN ISNULL(GOUKEI,0) ELSE 0 END) AS G2 FROM T_RYOUKIN WHERE PK_SEQ = @p'

# ============================================================
# 元に戻す
# ============================================================
if ($Undo) {
    if ($Undo -eq 'ask') {
        $files = @(Get-ChildItem -Path $BackupDir -Filter 'option_add_*.csv' -File | Sort-Object LastWriteTime -Descending)
        if ($files.Count -eq 0) { Write-Host '戻せる記録 (backup\option_add_*.csv) がありません。'; return }
        for ($i = 0; $i -lt $files.Count; $i++) { Write-Host ("  {0}: {1}  ({2})" -f ($i + 1), $files[$i].Name, $files[$i].LastWriteTime) }
        $ans = Read-Host '戻す記録の番号 (それ以外 = やめる)'
        if ($ans -notmatch '^\d+$' -or [int]$ans -lt 1 -or [int]$ans -gt $files.Count) { Write-Host 'やめました。'; return }
        $Undo = $files[[int]$ans - 1].FullName
    }
    $urows = @(Import-Csv -Path $Undo -Encoding UTF8)
    Write-Host ("この記録で足した料金明細 {0} 行 ({1} 人) を消して、合計の行から引きます: {2}" -f $urows.Count, @($urows | Group-Object PK_SEQ).Count, $Undo) -ForegroundColor Yellow
    Write-Host '  足したあとで人が書き換えた行、伝票番号や領収日が入った行には触りません。'
    $ans = Read-Host '戻しますか (y = 戻す / それ以外 = やめる)'
    if (($ans -as [string]).Trim().ToLower() -ne 'y') { Write-Host 'やめました。'; return }
    $conn = Open-Db
    try {
        $back = 0; $kept = 0
        foreach ($r in $urows) {
            $who = ('{0} 受付 {1}' -f $r.受診日, $r.受付番号)
            $lock = Test-Locked $conn ([string]$r.PK_SEQ)
            if ($lock) { Write-Host ("  [とばしました] {0} は健診ナビで開かれています ({1})" -f $who, $lock) -ForegroundColor Yellow; $kept++; continue }
            $amt = [decimal]$r.足した団体料金
            $tran = $conn.BeginTransaction()
            $okRow = $false
            try {
                Acquire-AppLock $conn $tran ('RYOUKIN_FIX:' + [string]$r.PK_SEQ)
                $n = Invoke-DbExec $conn $tran "DELETE FROM T_RYOUKIN WHERE PK_SEQ = @p AND REN = @r AND LTRIM(RTRIM(KOMOKU_CD)) = @kc AND ISNULL(DANTAI_RYOUKIN,0) = @a AND ISNULL(GOUKEI,0) = @a AND ISNULL(KENPO_RYOUKIN,0) = 0 AND ISNULL(KOJIN_RYOUKIN,0) = 0 AND ISNULL(DAIKOU_RYOUKIN,0) = 0 AND ISNULL(SONOTA_RYOUKIN,0) = 0 AND LTRIM(RTRIM(ISNULL(DENPYOU_BANGO,''))) = '' AND LTRIM(RTRIM(ISNULL(D_RYOUSYUU,''))) = ''" `
                    @{ p = [decimal]$r.PK_SEQ; r = [int]$r.REN; kc = [string]$r.オプションCD; a = $amt }
                if ($n -eq 1) {
                    $n2 = Invoke-DbExec $conn $tran 'UPDATE T_RYOUKIN SET DANTAI_RYOUKIN = ISNULL(DANTAI_RYOUKIN,0) - @a, GOUKEI = ISNULL(GOUKEI,0) - @a WHERE PK_SEQ = @p AND REN = 99' @{ p = [decimal]$r.PK_SEQ; a = $amt }
                    $chk = (Invoke-DbQuery $conn $SUMCHK @{ p = [decimal]$r.PK_SEQ } $tran).Rows[0]
                    if ($n2 -eq 1 -and (D0 $chk.D1) -eq (D0 $chk.D2) -and (D0 $chk.G1) -eq (D0 $chk.G2)) { $okRow = $true }
                }
                if ($okRow) { $tran.Commit(); $back++ }
                else { $tran.Rollback(); $kept++; Write-Host ("  [触りませんでした] {0} の {1} (足したときと中身が変わっている)" -f $who, $r.オプションCD) -ForegroundColor Yellow }
            } catch { $tran.Rollback(); throw }
        }
        Write-Host ("[完了] 消した行 {0} / 触らなかった行 {1}" -f $back, $kept) -ForegroundColor Green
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
    if (-not $File) { $File = Join-Path $Here 'オプションを足す指示.csv' }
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
if ($headAt -lt 0) { throw '指示の表に見出しの行 (受診日,受付番号,オプションCD,事業所負担,メモ) がありません。' }
$csvLines = @($csvLines[$headAt..($csvLines.Count - 1)])
if ($csvLines.Count -lt 2) { throw '指示の表に、見出しの下の行がありません。' }
# 表のままコピーするとタブ区切りになるので、どちらでも読む
$delim = $(if ($csvLines[0] -notmatch ',' -and $csvLines[0] -match "`t") { "`t" } else { ',' })
$csvLines[0] = ($csvLines[0] -replace ('\s*' + [regex]::Escape($delim) + '\s*'), $delim)
$raw = @($csvLines | ConvertFrom-Csv -Delimiter $delim)
foreach ($h in @('受診日', '受付番号', 'オプションCD', '事業所負担')) { if (-not ($raw[0].PSObject.Properties.Name -contains $h)) { throw "指示の表に「$h」の列がありません (1 行目の見出し: 受診日,受付番号,オプションCD,事業所負担,メモ)" } }
$hasMemo = $raw[0].PSObject.Properties.Name -contains 'メモ'

$orders = @(); $lineNo = 0
foreach ($x in $raw) {
    $lineNo++
    $ymd = Zen ([string]$x.受診日); $uke = Zen ([string]$x.受付番号); $ocd = (Zen ([string]$x.オプションCD)).ToUpper(); $amt = (Zen ([string]$x.事業所負担)) -replace '[,円\s]', ''
    if ($ymd -eq '' -and $uke -eq '' -and $ocd -eq '' -and $amt -eq '') { continue }
    $o = New-Object PSObject -Property @{ 行 = $lineNo; 受診日 = $ymd; 受付番号 = $uke; オプションCD = $ocd; 指示の金額 = $amt; メモ = $(if ($hasMemo) { [string]$x.メモ } else { '' })
        事業所名 = ''; 氏名 = ''; コース = ''; オプション名 = ''; 状態 = ''; PK = ''; CCD = ''; MODEL = $null; NEWREN = 0; NEWV = [decimal]0; いまの行 = ''; 親の行 = '' }
    if ($ymd -match '^(\d{4})[/\-.](\d{1,2})[/\-.](\d{1,2})$') { $o.受診日 = '{0}/{1:00}/{2:00}' -f $Matches[1], [int]$Matches[2], [int]$Matches[3] } else { $o.状態 = '書かない: 受診日が 2026/11/22 の形でない' }
    if ($o.状態 -eq '' -and $uke -notmatch '^\d+$') { $o.状態 = '書かない: 受付番号が数字でない' }
    if ($o.状態 -eq '' -and $ocd -eq '') { $o.状態 = '書かない: オプションCD が空' }
    if ($o.状態 -eq '' -and $amt -notmatch '^\d+$') { $o.状態 = '書かない: 事業所負担が 0 以上の数字でない' }
    if ($o.状態 -eq '') { $o.NEWV = [decimal]$amt }
    $orders += $o
}
if ($orders.Count -eq 0) { throw '指示の表に行がありません。' }
$dup = @($orders | Where-Object { $_.状態 -eq '' } | Group-Object { '{0}|{1}|{2}' -f $_.受診日, $_.受付番号, (NoZero $_.オプションCD) } | Where-Object { $_.Count -gt 1 })
if ($dup.Count -gt 0) { throw ("指示の表に、同じ人の同じオプションが 2 行以上あります: {0}" -f (($dup | ForEach-Object { $_.Name -replace '\|', ' / ' }) -join '、')) }

Write-Host ''
Write-Host ('=' * 76) -ForegroundColor Cyan
Write-Host (" 料金明細にオプションの行を足す  (指示の表: {0} / {1} 行)" -f $srcName, $orders.Count) -ForegroundColor Cyan
Write-Host ('=' * 76) -ForegroundColor Cyan
Write-Host '  ★この画面には氏名を出していません。事業所名とコースで確かめてください。'
Write-Host '  検査の枠と結果には触りません。料金明細に行を足すだけです。'

$conn = Open-Db
try {
    # 料金明細の表の作りが、この道具が知っているものと同じかを確かめる
    $tcols = @((Invoke-DbQuery $conn "SELECT COLUMN_NAME AS C FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'T_RYOUKIN' ORDER BY ORDINAL_POSITION").Rows | ForEach-Object { [string]$_.C })
    $extra = @($tcols | Where-Object { $KNOWN -notcontains $_ }); $lack = @($KNOWN | Where-Object { $tcols -notcontains $_ })
    if ($extra.Count -gt 0 -or $lack.Count -gt 0) { throw ("料金明細 (T_RYOUKIN) の欄が、この道具が知っているものと違います。知らない欄: {0} / 無い欄: {1}" -f ($extra -join ','), ($lack -join ',')) }

    # 人を決める (受診日 + 受付番号)
    $person = @{}
    foreach ($o in ($orders | Where-Object { $_.状態 -eq '' })) {
        $key = '{0}|{1}' -f $o.受診日, $o.受付番号
        if (-not $person.ContainsKey($key)) {
            $person[$key] = @((Invoke-DbQuery $conn @"
SELECT s.PK_SEQ AS PK, LTRIM(RTRIM(ISNULL(k.KANJI_SIMEI,''))) AS NAME, LTRIM(RTRIM(ISNULL(d.MEISYO1,''))) AS DNM,
       LTRIM(RTRIM(ISNULL(s.COURSE_CD,''))) AS CCD, LTRIM(RTRIM(ISNULL(c.MEISYO,''))) AS CNM
FROM T_KENSIN s
LEFT JOIN T_KOJIN1 k ON k.KOJIN_ID = s.KOJIN_ID
LEFT JOIN M_DANTAI d ON d.DANTAI_CD1 = s.DANTAI_CD1
LEFT JOIN T_COURSE1 c ON c.COURSE_CD = s.COURSE_CD AND c.DANTAI_CD1 = s.DANTAI_CD1
WHERE s.F_TORIKESI = 0 AND s.D_KENSIN = @d AND s.UKE_NO_KENSA = @u
"@ @{ d = $o.受診日; u = [int]$o.受付番号 }).Rows)
        }
        $hit = $person[$key]
        if ($hit.Count -eq 0) { $o.状態 = '書かない: その受診日・受付番号の予約がない'; continue }
        if ($hit.Count -gt 1) { $o.状態 = ('書かない: その受診日・受付番号の予約が {0} 件ある' -f $hit.Count); continue }
        $o.PK = [string]$hit[0].PK; $o.氏名 = [string]$hit[0].NAME; $o.事業所名 = [string]$hit[0].DNM; $o.CCD = [string]$hit[0].CCD; $o.コース = ([string]$hit[0].CCD + ' ' + [string]$hit[0].CNM)
    }
    $pkAll = @($orders | Where-Object { $_.PK -ne '' } | ForEach-Object { $_.PK } | Sort-Object -Unique)
    $ry = @{}; $billed = @{}; $kname = @{}
    foreach ($r in (Invoke-DbQuery $conn "SELECT LTRIM(RTRIM(KOMOKU_CD)) AS KC, MAX(LTRIM(RTRIM(ISNULL(MEISYO1,'')))) AS NM FROM T_KOMOKU GROUP BY LTRIM(RTRIM(KOMOKU_CD))").Rows) { $kname[([string]$r.KC).ToUpper()] = [string]$r.NM }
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

    # オプションCD を健診ナビの項目の記号に合わせる (頭の 0 が消えた記号も合わせる)
    foreach ($o in ($orders | Where-Object { $_.状態 -eq '' })) {
        if ($kname.ContainsKey($o.オプションCD)) { continue }
        $near = @($kname.Keys | Where-Object { (NoZero $_) -eq (NoZero $o.オプションCD) })
        if ($near.Count -eq 1) { $o.オプションCD = [string]$near[0] } else { $o.状態 = '書かない: その記号の項目が健診ナビにない' }
    }
    foreach ($o in ($orders | Where-Object { $_.状態 -eq '' })) { $o.オプション名 = $kname[$o.オプションCD] }

    # 人ごとに、書けるかを見る
    $badPk = @{}
    foreach ($k in $pkAll) {
        $rows = $(if ($ry.ContainsKey($k)) { @($ry[$k]) } else { @() })
        $r99 = @($rows | Where-Object { [int]$_.REN -eq 99 })
        if ($r99.Count -ne 1) { $badPk[$k] = '書かない: 料金明細の連番 99 (合計の行) が無い'; continue }
        if (@($rows | Where-Object { [int]$_.REN -eq 1 }).Count -ne 1) { $badPk[$k] = '書かない: 料金明細の連番 1 (コースの行) が無い'; continue }
        $bad = @()
        foreach ($c in $COLS) {
            $sum = [decimal]0; foreach ($x in ($rows | Where-Object { [int]$_.REN -ne 99 })) { $sum += (D0 $x.$c) }
            if ($sum -ne (D0 $r99[0].$c)) { $bad += $c }
        }
        if ($bad.Count -gt 0) { $badPk[$k] = ('書かない: 連番 99 がほかの連番の合計と合わない (' + ($bad -join ',') + ')'); continue }
        if (@($rows | Where-Object { (T0 $_.DENPYOU_BANGO) -ne '' -or (T0 $_.D_RYOUSYUU) -ne '' }).Count -gt 0) { $badPk[$k] = '書かない: 伝票番号か領収日が入っている'; continue }
        if ($billed.ContainsKey($k)) { $badPk[$k] = '書かない: 請求の表 (T_SEIKYU1) に行がある'; continue }
    }

    # 手本にする行: 同じ期間の予約で、同じオプションがもう付いている料金明細の行
    $live = @($orders | Where-Object { $_.状態 -eq '' })
    $cands = @{}; $shapeNote = @{}; $borrowed = @{}
    if ($live.Count -gt 0) {
        $dFrom = @($live | ForEach-Object { $_.受診日 } | Sort-Object)[0]; $dTo = @($live | ForEach-Object { $_.受診日 } | Sort-Object)[-1]
        foreach ($kc in @($live | ForEach-Object { $_.オプションCD } | Sort-Object -Unique)) {
            $list = @()
            $borrow = $false
            $cntSame = [int](Invoke-DbQuery $conn "SELECT COUNT(*) AS N FROM T_RYOUKIN r JOIN T_KENSIN s ON s.PK_SEQ = r.PK_SEQ WHERE s.F_TORIKESI = 0 AND s.D_KENSIN BETWEEN @f AND @t AND r.REN BETWEEN 2 AND 98 AND UPPER(LTRIM(RTRIM(r.KOMOKU_CD))) = @kc AND LTRIM(RTRIM(ISNULL(r.DENPYOU_BANGO,''))) = '' AND LTRIM(RTRIM(ISNULL(r.D_RYOUSYUU,''))) = ''" @{ f = $dFrom; t = $dTo; kc = $kc }).Rows[0].N
            # 同じオプションの行がだれにも無いときは、ほかの OP オプションの行 (金額が入っているもの) の形を借りる
            if ($cntSame -eq 0) { $borrow = $true }
            $pick = $(if ($borrow) { "UPPER(LTRIM(RTRIM(r.KOMOKU_CD))) LIKE 'OP%' AND ISNULL(r.GOUKEI,0) > 0 AND @kc = @kc" } else { 'UPPER(LTRIM(RTRIM(r.KOMOKU_CD))) = @kc' })
            $borrowed[$kc] = $borrow
            foreach ($m in (Invoke-DbQuery $conn @"
SELECT r.PK_SEQ AS MPK, r.REN AS MREN, r.F_ADD_DEL AS FAD, r.TEKIYOU AS TEK, UPPER(LTRIM(RTRIM(r.KOMOKU_CD))) AS MKC,
       r.KENPO_RYOUKIN AS A1, r.KOJIN_RYOUKIN AS A2, r.DAIKOU_RYOUKIN AS A3, r.SONOTA_RYOUKIN AS A4,
       LTRIM(RTRIM(ISNULL(r.DANTAI_CD1,''))) AS OD, LTRIM(RTRIM(ISNULL(r.COURSE_CD,''))) AS OC,
       LTRIM(RTRIM(ISNULL(r1.DANTAI_CD1,''))) AS RD, LTRIM(RTRIM(ISNULL(r1.COURSE_CD,''))) AS RC,
       LTRIM(RTRIM(ISNULL(s.COURSE_CD,''))) AS SC
FROM T_RYOUKIN r
JOIN T_KENSIN s ON s.PK_SEQ = r.PK_SEQ
LEFT JOIN T_RYOUKIN r1 ON r1.PK_SEQ = r.PK_SEQ AND r1.REN = 1
WHERE s.F_TORIKESI = 0 AND s.D_KENSIN BETWEEN @f AND @t AND r.REN BETWEEN 2 AND 98
  AND $pick
  AND LTRIM(RTRIM(ISNULL(r.DENPYOU_BANGO,''))) = '' AND LTRIM(RTRIM(ISNULL(r.D_RYOUSYUU,''))) = ''
ORDER BY s.D_KENSIN, s.UKE_NO_KENSA
"@ @{ f = $dFrom; t = $dTo; kc = $kc }).Rows) {
                $md = $(if ((T0 $m.OD) -eq '') { 'blank' } elseif ((T0 $m.OD) -eq (T0 $m.RD)) { 'own' } else { 'other' })
                $mc = $(if ((T0 $m.OC) -eq '') { 'blank' } elseif ((T0 $m.OC) -eq (T0 $m.RC)) { 'own' } else { 'other' })
                $nulls = (@($m.A1, $m.A2, $m.A3, $m.A4) | ForEach-Object { if ($_ -is [DBNull]) { 'N' } else { 'V' } }) -join ''
                $list += New-Object PSObject -Property @{ MPK = [string]$m.MPK; MREN = [int]$m.MREN; MKC = (T0 $m.MKC); BW = $borrow; SC = (T0 $m.SC); MD = $md; MC = $mc
                    SHAPE = ('追加削除 {0} / 摘要 {1} / 事業所の欄 = {2} / コースの欄 = {3} / 空の金額欄 {4}' -f (T0 $m.FAD), $(if ((T0 $m.TEK) -eq '') { '(空)' } else { '「' + (T0 $m.TEK) + '」' }), $md, $mc, $nulls) }
            }
            $cands[$kc] = $list
        }
    }

    # 1 行ずつ、足せるかを決める
    $nextRen = @{}
    foreach ($o in $live) {
        $rows = $(if ($ry.ContainsKey($o.PK)) { @($ry[$o.PK]) } else { @() })
        $opt = @($rows | Where-Object { [int]$_.REN -ge 2 -and [int]$_.REN -le 98 })
        $o.いまの行 = $(if ($opt.Count -eq 0) { 'なし' } else { (@($opt | ForEach-Object { '{0} {1}円' -f (T0 $_.KOMOKU_CD), (Yen (D0 $_.GOUKEI)) }) -join '、') })
        if (@($opt | Where-Object { (T0 $_.KOMOKU_CD).ToUpper() -eq $o.オプションCD }).Count -gt 0) { $o.状態 = '書かない: もうそのオプションの行がある (金額を直すなら「オプション料金を直す」)'; continue }
        if ($badPk.ContainsKey($o.PK)) { $o.状態 = $badPk[$o.PK]; continue }
        $all = @($cands[$o.オプションCD] | Where-Object { $_.MD -ne 'other' -and $_.MC -ne 'other' })
        if ($all.Count -eq 0) { $o.状態 = '書かない: 手本にできる行 (同じオプションが付いた人) がない'; continue }
        $same = @($all | Where-Object { $_.SC -eq $o.CCD })
        $pool = @($(if ($same.Count -gt 0) { $same } else { $all }))
        $shapes = @($pool | Group-Object SHAPE)
        if ($shapes.Count -ne 1) { $o.状態 = ('書かない: 手本の行の形が {0} 通りある' -f $shapes.Count); $shapeNote[$o.オプションCD] = $true; continue }
        $model = $pool[0]
        $own1 = @($rows | Where-Object { [int]$_.REN -eq 1 })[0]
        if ($model.MD -eq 'own' -and (T0 $own1.DANTAI_CD1) -eq '') { $o.状態 = '書かない: 本人のコースの行に事業所の記号がない'; continue }
        if ($model.MC -eq 'own' -and (T0 $own1.COURSE_CD) -eq '') { $o.状態 = '書かない: 本人のコースの行にコースの記号がない'; continue }
        if (-not $nextRen.ContainsKey($o.PK)) {
            $mx = 1; foreach ($x in ($rows | Where-Object { [int]$_.REN -lt 99 })) { if ([int]$x.REN -gt $mx) { $mx = [int]$x.REN } }
            $nextRen[$o.PK] = $mx + 1
        }
        $o.NEWREN = [int]$nextRen[$o.PK]; $nextRen[$o.PK] = $o.NEWREN + 1
        if ($o.NEWREN -gt 98) { $o.状態 = '書かない: 連番の空きがない'; continue }
        $o.MODEL = $model; $o.状態 = 'OK'
    }

    # 検査の表 (T_KENSA) に、オプションの親の行があるか (見るだけ。足さない)
    $parent = @{}
    $seePk = @(@($pkAll) + @($cands.Values | ForEach-Object { $_ } | ForEach-Object { $_.MPK }) | Sort-Object -Unique)
    $kcAll = @($live | ForEach-Object { $_.オプションCD } | Sort-Object -Unique)
    if ($seePk.Count -gt 0 -and $kcAll.Count -gt 0) {
        $kcLit = "'" + (($kcAll | ForEach-Object { $_ -replace "'", "''" }) -join "','") + "'"
        foreach ($r in (Invoke-DbQuery $conn ("SELECT DISTINCT PK_SEQ AS PK, UPPER(LTRIM(RTRIM(KOMOKU_CD))) AS KC FROM T_KENSA WHERE PK_SEQ IN ({0}) AND UPPER(LTRIM(RTRIM(KOMOKU_CD))) IN ({1})" -f ($seePk -join ','), $kcLit)).Rows) { $parent[('{0}|{1}' -f [string]$r.PK, [string]$r.KC)] = $true }
    }
    foreach ($o in $live) { $o.親の行 = $(if ($parent.ContainsKey(('{0}|{1}' -f $o.PK, $o.オプションCD))) { 'あり' } else { 'なし' }) }

    $ok = @($orders | Where-Object { $_.状態 -eq 'OK' })
    $stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
    $listFile = Join-Path $OutDir ("オプションの行を足す_{0}_確認.csv" -f $stamp)
    if ($Clip) { $csvLines | Set-Content -Path (Join-Path $BackupDir ("指示_足す_{0}.csv" -f $stamp)) -Encoding UTF8 }
    $orders | Select-Object 行, 受診日, 受付番号, 氏名, 事業所名, コース, オプションCD, オプション名, 指示の金額, いまの行, 親の行, 状態, メモ | Export-Csv -Path $listFile -NoTypeInformation -Encoding UTF8

    Write-Host ''
    Write-Host '=== 手本にする行 (同じオプションがもう付いている人の料金明細の行。氏名なし) ===' -ForegroundColor Cyan
    foreach ($kc in $kcAll) {
        $list = @($cands[$kc])
        Write-Host ("  {0} {1}: 手本にできる行 {2} 行{3}" -f $kc, $kname[$kc], $list.Count, $(if ($borrowed[$kc]) { '  ★同じオプションの行がだれにも無いので、ほかの OP オプションの行の形を借ります (' + ((@($list | ForEach-Object { $_.MKC } | Sort-Object -Unique)) -join '・') + ')' } else { '' })) -ForegroundColor $(if ($borrowed[$kc]) { 'Yellow' } else { 'Gray' })
        foreach ($g in ($list | Group-Object SHAPE | Sort-Object Count -Descending)) {
            $withP = @($g.Group | Where-Object { $parent.ContainsKey(('{0}|{1}' -f $_.MPK, $kc)) }).Count
            Write-Host ("      {0}  × {1} 行 (コース {2})  検査の表に親の行: {3} 人あり" -f $g.Name, $g.Count, ((@($g.Group | ForEach-Object { $_.SC } | Sort-Object -Unique)) -join '・'), $withP)
        }
    }
    Write-Host '      (own = 本人の事業所・コースの記号を入れる / blank = 空のまま)' -ForegroundColor DarkGray
    Write-Host ''
    Write-Host '=== 指示の表の 1 行ずつ (氏名なし) ===' -ForegroundColor Cyan
    foreach ($o in $orders) {
        $col = $(if ($o.状態 -eq 'OK') { 'Green' } else { 'Yellow' })
        Write-Host ("  {0,2} 行目  {1}  受付 {2,3}  {3}  {4}" -f $o.行, $o.受診日, $o.受付番号, $o.事業所名, $o.コース) -ForegroundColor $col
        Write-Host ("          足す: {0} {1}  事業所負担 {2} 円{3}   [{4}]" -f $o.オプションCD, $o.オプション名, $o.指示の金額, $(if ($o.NEWREN -gt 0) { '  (連番 ' + $o.NEWREN + ')' } else { '' }), $o.状態) -ForegroundColor $col
        if ($o.PK -ne '') { Write-Host ("          いまのオプションの行: {0} / 検査の表に親の行: {1}" -f $o.いまの行, $o.親の行) -ForegroundColor DarkGray }
    }
    Line
    $sumD = [decimal]0; foreach ($o in $ok) { $sumD += $o.NEWV }
    $okPeople = @($ok | Group-Object PK)
    Write-Host ("  金額の動き: 事業所負担 +{0} 円" -f (Yen $sumD)) -ForegroundColor Green
    Write-Host ("足す: {0} 行 ({1} 人。合計の行も {1} 行直す)" -f $ok.Count, $okPeople.Count) -ForegroundColor Green
    $ng = @($orders | Where-Object { $_.状態 -ne 'OK' })
    if ($ng.Count -gt 0) { Write-Host ("書かない: {0} 行 (上の黄色い行)" -f $ng.Count) -ForegroundColor Yellow }
    Write-Host ("  一人ずつの一覧 (氏名あり。院内だけで使う): {0}" -f $listFile)
    Write-Host '  検査の枠と結果、オプションの登録 (これからの予約の金額) は、この道具では変えません。' -ForegroundColor Yellow
    Line
    if ($ok.Count -eq 0) { Write-Host '書くものがありません。'; return }
    if ($PreviewOnly) { Write-Host '※ 一覧を出しただけです。まだ何も書き込んでいません。' -ForegroundColor Yellow; return }
    Write-Host '※ まだ何も書き込んでいません。' -ForegroundColor Yellow
    $ans = Read-Host '料金明細にオプションの行を足しますか (y = 書き込む / それ以外 = やめる)'
    if (($ans -as [string]).Trim().ToLower() -ne 'y') { Write-Host 'やめました。何も変えていません。'; return }

    # 控え: 対象の人の料金明細を全部
    $okPk = (@($ok | ForEach-Object { $_.PK }) | Sort-Object -Unique) -join ','
    $bk = Invoke-DbQuery $conn "SELECT * FROM T_RYOUKIN WHERE PK_SEQ IN ($okPk) ORDER BY PK_SEQ, REN"
    $bkCols = @($bk.Columns | ForEach-Object { $_.ColumnName })
    $bk.Rows | Select-Object $bkCols | Export-Csv -Path (Join-Path $BackupDir ("T_RYOUKIN_{0}.csv" -f $stamp)) -NoTypeInformation -Encoding UTF8
    $undoFile = Join-Path $BackupDir ("option_add_{0}.csv" -f $stamp)
    $undoRows = @(); $done = 0; $skipped = @()
    foreach ($pg in $okPeople) {
        $pk = [string]$pg.Name; $first = $pg.Group[0]
        $lock = Test-Locked $conn $pk
        if ($lock) { Write-Host ("  [とばしました] {0} 受付 {1} は健診ナビで開かれています ({2})" -f $first.受診日, $first.受付番号, $lock) -ForegroundColor Yellow; $skipped += ('{0} 受付 {1}' -f $first.受診日, $first.受付番号); continue }
        $r99 = @($ry[$pk] | Where-Object { [int]$_.REN -eq 99 })[0]
        $od0 = D0 $r99.DANTAI_RYOUKIN; $og0 = D0 $r99.GOUKEI
        $total = [decimal]0; foreach ($o in $pg.Group) { $total += $o.NEWV }
        $mine = @()
        $tran = $conn.BeginTransaction()
        try {
            Acquire-AppLock $conn $tran ('RYOUKIN_FIX:' + $pk)
            foreach ($o in $pg.Group) {
                # 事業所・コースの欄: 手本が本人の記号を入れていれば、足す人のコースの行 (連番 1) の記号を入れる。手本が空なら空のまま
                $dExpr = $(if ($o.MODEL.MD -eq 'own') { '(SELECT t.DANTAI_CD1 FROM T_RYOUKIN t WHERE t.PK_SEQ = @p AND t.REN = 1)' } else { 'm.DANTAI_CD1' })
                $cExpr = $(if ($o.MODEL.MC -eq 'own') { '(SELECT t.COURSE_CD FROM T_RYOUKIN t WHERE t.PK_SEQ = @p AND t.REN = 1)' } else { 'm.COURSE_CD' })
                $sql = @"
INSERT INTO T_RYOUKIN (PK_SEQ, REN, KOMOKU_CD, F_ADD_DEL, KENPO_RYOUKIN, DANTAI_RYOUKIN, KOJIN_RYOUKIN, GOUKEI, TEKIYOU, DAIKOU_RYOUKIN, SONOTA_RYOUKIN, DENPYOU_BANGO, D_RYOUSYUU, DANTAI_CD1, COURSE_CD)
SELECT @p, @r, CASE WHEN @bw = 1 THEN @kc ELSE m.KOMOKU_CD END, m.F_ADD_DEL,
       CASE WHEN m.KENPO_RYOUKIN IS NULL THEN NULL ELSE 0 END, @a,
       CASE WHEN m.KOJIN_RYOUKIN IS NULL THEN NULL ELSE 0 END, @a, m.TEKIYOU,
       CASE WHEN m.DAIKOU_RYOUKIN IS NULL THEN NULL ELSE 0 END,
       CASE WHEN m.SONOTA_RYOUKIN IS NULL THEN NULL ELSE 0 END,
       m.DENPYOU_BANGO, m.D_RYOUSYUU, $dExpr, $cExpr
FROM T_RYOUKIN m
WHERE m.PK_SEQ = @mp AND m.REN = @mr AND UPPER(LTRIM(RTRIM(m.KOMOKU_CD))) = @mkc
  AND LTRIM(RTRIM(ISNULL(m.DENPYOU_BANGO,''))) = '' AND LTRIM(RTRIM(ISNULL(m.D_RYOUSYUU,''))) = ''
  AND NOT EXISTS (SELECT 1 FROM T_RYOUKIN x WHERE x.PK_SEQ = @p AND (x.REN = @r OR (x.REN BETWEEN 2 AND 98 AND UPPER(LTRIM(RTRIM(x.KOMOKU_CD))) = @kc)))
"@
                $n = Invoke-DbExec $conn $tran $sql @{ p = [decimal]$pk; r = [int]$o.NEWREN; a = [decimal]$o.NEWV; mp = [decimal]$o.MODEL.MPK; mr = [int]$o.MODEL.MREN; kc = [string]$o.オプションCD; mkc = [string]$o.MODEL.MKC; bw = $(if ($o.MODEL.BW) { 1 } else { 0 }) }
                if ($n -ne 1) { throw ("行を足せませんでした (影響行数 {0}。{1} 受付 {2} / {3})。この人の分を取り消します。" -f $n, $first.受診日, $first.受付番号, $o.オプションCD) }
                $mine += New-Object PSObject -Property @{ PK_SEQ = $pk; REN = [int]$o.NEWREN; 受診日 = $first.受診日; 受付番号 = $first.受付番号; オプションCD = $o.オプションCD; 足した団体料金 = $o.NEWV }
            }
            # 合計の行: 一覧を出したときの金額のままのときだけ直す
            $n = Invoke-DbExec $conn $tran 'UPDATE T_RYOUKIN SET DANTAI_RYOUKIN = @nd, GOUKEI = @ng WHERE PK_SEQ = @p AND REN = 99 AND ISNULL(DANTAI_RYOUKIN,0) = @od AND ISNULL(GOUKEI,0) = @og' `
                @{ nd = ($od0 + $total); ng = ($og0 + $total); p = [decimal]$pk; od = $od0; og = $og0 }
            if ($n -ne 1) { throw ("合計の行を直せませんでした (影響行数 {0}。{1} 受付 {2})。この人の分を取り消します。" -f $n, $first.受診日, $first.受付番号) }
            # 書いたあと、合計の行がほかの連番の合計と合っているかを同じトランザクションの中で確かめる
            $chk = (Invoke-DbQuery $conn $SUMCHK @{ p = [decimal]$pk } $tran).Rows[0]
            if ((D0 $chk.D1) -ne (D0 $chk.D2) -or (D0 $chk.G1) -ne (D0 $chk.G2)) { throw ("書いたあとの合計の行が合いません ({0} 受付 {1})。この人の分を取り消します。" -f $first.受診日, $first.受付番号) }
            $tran.Commit()
            $done++
        } catch { $tran.Rollback(); throw }
        # 書き終えた人の分だけを記録に足す (1 人終わるごとに記録を書き直すので、途中で止まっても戻せる)
        $undoRows += $mine
        $undoRows | Select-Object PK_SEQ, REN, 受診日, 受付番号, オプションCD, 足した団体料金 | Export-Csv -Path $undoFile -NoTypeInformation -Encoding UTF8
    }
    Write-Host ''
    Write-Host ("[完了] {0} 人の料金明細にオプションの行を足しました。記録: {1}" -f $done, $undoFile) -ForegroundColor Green
    if ($skipped.Count -gt 0) { Write-Host ("  ★健診ナビで開かれていて足せなかった人: {0}  → 画面を閉じてから、もう一度流してください" -f ($skipped -join '、')) -ForegroundColor Red }
    Write-Host '   元に戻すときは オプションの行_元に戻す.bat。' -ForegroundColor Yellow
}
finally { $conn.Close() }
