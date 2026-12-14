<#
.SYNOPSIS
  新島の事業所のコースの登録 (名前・健診種別・料金) を、正しく登録されている事業所に合わせてそろえる (course_fix.ps1)

.DESCRIPTION
  2026/12/14 業務判断: コース名は（）付きが正しい。来年度以降の結果の引き継ぎのため、今のうちにそろえる。
  予約とコースは記号 (A・C・D) だけで結び付いているので (check126)、名前を変えても過去の予約・結果はそのまま引き継がれる。
  ★健診ナビのマスタ (T_COURSE1・T_COURSE3) を書き換える。ふだんは道具で書かない表なので、この道具に限った例外 (2026/12/14 了承)。
  そろえる手本: -Model の事業所 (既定 0000000468 八丈万有 新島ストア)。ほかの正しく登録された事業所 (-Check) と食い違えば止まる。
  ただし料金は form\course_niijima_2026.csv の「上書き」を手本より優先する (2026/12/14 業務判断:
  C・D (家族の特定健診) の 7,150 円は支払基金への請求なので、健保料金 0・代行料金 7,150)。上書きは手本の事業所自身にも当てる。
  健診種別は手本どおり (A 10 = 定期健診(巡回)、C・D 12 = 特定健診(巡回))。
  そろえる欄:
    T_COURSE1 (事業所ごとのコース): MEISYO (コース名)・KENSIN_SYUBETU (健診種別)・MEISYO_RYAKUSYO (略称)・TYOHYO (結果票の帳票)
    T_COURSE3 (事業所ごとのコースの料金): 記号と事業所の欄を除く全部 (健保・団体・個人・代行・その他の料金と上限)
  T_COURSE1 のほかの欄が手本と違っても、書き換えない (一覧に「参考」として出すだけ)。検査の中身 (T_COURSE2 など) には触らない。
  対象: -Dantai に書いた事業所 (カンマ区切り)、または -AllNiijima (期間に新島の受診者がいる事業所全部。手本と同じ登録のところは何もしない)。
  プレビュー → y で書く。書く前に対象の行を backup\ に控え、変えた欄を backup\course_fix_<日時>.csv に残す。-Undo で戻せる。
  例:
    course_fix.ps1 -Dantai 0000000016          (1 事業所で試す)
    course_fix.ps1 -AllNiijima
    course_fix.ps1 -Undo ask
#>
[CmdletBinding()]
param(
    [string]$Dantai,
    [switch]$AllNiijima,
    [string]$Codes = 'A,C,D',
    [string]$Model = '0000000468',
    [string]$Check = '0000000508,0000000515',
    [string]$Override,
    [string]$AlsoCols = 'MEISYO_RYAKUSYO,TYOHYO',   # T_COURSE1 で、名前・種別のほかに手本にそろえる欄 (略称・結果票の帳票。2026/12/14 試しで違いが見つかった)
    [string]$From = '2026/11/22',
    [string]$To = '2026/11/24',
    [int]$MaxUke = 999,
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
function Line { Write-Host ('-' * 76) -ForegroundColor DarkGray }
function Split-List([string]$s) { return @(($s -split '[,、\s]+') | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' }) }
# 値を文字にする (NULL は <NULL>)。数字は 7005.00 と 7005 を同じに扱う
function RawV($v) {
    if ($null -eq $v -or $v -is [DBNull]) { return '<NULL>' }
    if ($v -is [decimal] -or $v -is [double] -or $v -is [int] -or $v -is [long] -or $v -is [int16] -or $v -is [single]) { return ([decimal]$v).ToString('0.############', [Globalization.CultureInfo]::InvariantCulture) }
    return [string]$v
}
function Norm([string]$s) { return ($s -replace '[\s　]', '').Normalize([System.Text.NormalizationForm]::FormKC) }
function UnRaw([string]$v) { if ($v -eq '<NULL>') { return [DBNull]::Value } else { return $v } }
function Show([string]$v) { if ($v -eq '<NULL>') { return '(空)' } else { return $v } }
$KEYS = @('DANTAI_CD1', 'COURSE_CD')
$T1COLS = @('MEISYO', 'KENSIN_SYUBETU')
$GOOD = @{ 'A' = '協会生活習慣病予防健診(加入者35歳以上)'; 'C' = '特定健診(家族40歳以上)'; 'D' = '特定健診Plus(家族40歳以上)' }

# 1 行を、ほかの人が書き換えていないことを確かめてから書く (同じトランザクションの中で読む)
function Update-Row($conn, $tran, [string]$table, [string]$dcd, [string]$ccd, [hashtable]$expect, [hashtable]$newVals) {
    $cols = @($expect.Keys)
    $sel = ($cols | ForEach-Object { "[$_]" }) -join ', '
    $cur = Invoke-DbQuery $conn "SELECT $sel FROM [$table] WITH (UPDLOCK, HOLDLOCK) WHERE DANTAI_CD1 = @d AND COURSE_CD = @c" @{ d = $dcd; c = $ccd } $tran
    if ($cur.Rows.Count -ne 1) { throw ("{0} の {1} / {2} の行が {3} 行あります。止めます。" -f $table, $dcd, $ccd, $cur.Rows.Count) }
    foreach ($c in $cols) {
        if ((RawV $cur.Rows[0].$c) -ne $expect[$c]) { throw ("{0} の {1} / {2} の {3} が、一覧を出したあとで変わっています ({4} → {5})。止めます。" -f $table, $dcd, $ccd, $c, (Show $expect[$c]), (Show (RawV $cur.Rows[0].$c))) }
    }
    $setCols = @($newVals.Keys)
    $set = ($setCols | ForEach-Object { "[$_] = @v_$_" }) -join ', '
    $prm = @{ d = $dcd; c = $ccd }
    foreach ($c in $setCols) { $prm["v_$c"] = (UnRaw $newVals[$c]) }
    $n = Invoke-DbExec $conn $tran "UPDATE [$table] SET $set WHERE DANTAI_CD1 = @d AND COURSE_CD = @c" $prm
    if ($n -ne 1) { throw ("{0} の {1} / {2} を書いた行数が {3} でした。止めます。" -f $table, $dcd, $ccd, $n) }
}

# ============================================================
# 元に戻す
# ============================================================
if ($Undo) {
    if ($Undo -eq 'ask') {
        $files = @(Get-ChildItem -Path $BackupDir -Filter 'course_fix_*.csv' -File | Sort-Object LastWriteTime -Descending)
        if ($files.Count -eq 0) { Write-Host '戻せる記録 (backup\course_fix_*.csv) がありません。'; return }
        for ($i = 0; $i -lt $files.Count; $i++) { Write-Host ("  {0}: {1}  ({2})" -f ($i + 1), $files[$i].Name, $files[$i].LastWriteTime) }
        $ans = Read-Host '戻す記録の番号 (それ以外 = やめる)'
        if ($ans -notmatch '^\d+$' -or [int]$ans -lt 1 -or [int]$ans -gt $files.Count) { Write-Host 'やめました。'; return }
        $Undo = $files[[int]$ans - 1].FullName
    }
    $urows = @(Import-Csv -Path $Undo -Encoding UTF8)
    $grp = @($urows | Group-Object TABLE, DANTAI_CD1, COURSE_CD)
    Write-Host ("この記録で変えたコースの登録 {0} 件 ({1} 欄) を、変える前に戻します: {2}" -f $grp.Count, $urows.Count, $Undo) -ForegroundColor Yellow
    $ans = Read-Host '戻しますか (y = 戻す / それ以外 = やめる)'
    if (($ans -as [string]).Trim().ToLower() -ne 'y') { Write-Host 'やめました。'; return }
    $conn = Open-Db
    try {
        $tran = $conn.BeginTransaction()
        try {
            Acquire-AppLock $conn $tran 'COURSE_FIX'
            foreach ($g in $grp) {
                $r0 = $g.Group[0]; $exp = @{}; $old = @{}
                foreach ($r in $g.Group) { $exp[[string]$r.COLUMN] = [string]$r.NEW; $old[[string]$r.COLUMN] = [string]$r.OLD }
                Update-Row $conn $tran ([string]$r0.TABLE) ([string]$r0.DANTAI_CD1) ([string]$r0.COURSE_CD) $exp $old
            }
            $tran.Commit()
        } catch { $tran.Rollback(); Write-Host ' ★戻すのをやめました。何も変わっていません。' -ForegroundColor Red; throw }
        Write-Host ("[完了] {0} 件のコースの登録を戻しました。" -f $grp.Count) -ForegroundColor Green
    } finally { $conn.Close() }
    return
}

# ============================================================
# そろえる
# ============================================================
if (-not $Dantai -and -not $AllNiijima) {
    $Dantai = Read-Host '直す事業所コード (例 0000000016。カンマ区切りで複数。全部なら ALL)'
    if (([string]$Dantai).Trim().ToUpper() -eq 'ALL') { $AllNiijima = $true; $Dantai = '' }
}
$codeList = @(Split-List $Codes | ForEach-Object { $_.ToUpper() })
foreach ($c in $codeList) { if (-not $GOOD.ContainsKey($c)) { throw "コース $c の正しい名前が決まっていません" } }
$codeLit = "'" + ($codeList -join "','") + "'"

$conn = Open-Db
try {
    $c1cols = @((Invoke-DbQuery $conn "SELECT COLUMN_NAME AS C FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'T_COURSE1' ORDER BY ORDINAL_POSITION").Rows | ForEach-Object { [string]$_.C })
    $c3cols = @((Invoke-DbQuery $conn "SELECT COLUMN_NAME AS C FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'T_COURSE3' ORDER BY ORDINAL_POSITION").Rows | ForEach-Object { [string]$_.C })
    foreach ($c in ($T1COLS + $KEYS)) { if ($c1cols -notcontains $c) { throw "T_COURSE1 に $c の欄がありません" } }
    foreach ($c in $KEYS) { if ($c3cols -notcontains $c) { throw "T_COURSE3 に $c の欄がありません" } }
    $T3COLS = @($c3cols | Where-Object { $KEYS -notcontains $_ })
    $T1COLS = @($T1COLS + @(Split-List $AlsoCols | Where-Object { $c1cols -contains $_ -and $T1COLS -notcontains $_ }))
    Write-Host ('  コースの登録でそろえる欄: ' + ($T1COLS -join ', ')) -ForegroundColor DarkGray

    function Get-Reg([string]$dcd) {
        $res = @{}
        foreach ($r in (Invoke-DbQuery $conn "SELECT * FROM T_COURSE1 WHERE DANTAI_CD1 = @d AND LTRIM(RTRIM(COURSE_CD)) IN ($codeLit)" @{ d = $dcd }).Rows) {
            $k = ([string]$r.COURSE_CD).Trim(); if (-not $res.ContainsKey($k)) { $res[$k] = @{ C1 = @(); C3 = @() } }; $res[$k].C1 += $r
        }
        foreach ($r in (Invoke-DbQuery $conn "SELECT * FROM T_COURSE3 WHERE DANTAI_CD1 = @d AND LTRIM(RTRIM(COURSE_CD)) IN ($codeLit)" @{ d = $dcd }).Rows) {
            $k = ([string]$r.COURSE_CD).Trim(); if (-not $res.ContainsKey($k)) { $res[$k] = @{ C1 = @(); C3 = @() } }; $res[$k].C3 += $r
        }
        return $res
    }

    # ---- 手本 ----
    $mReg = Get-Reg $Model
    foreach ($c in $codeList) {
        if (-not $mReg.ContainsKey($c) -or $mReg[$c].C1.Count -ne 1 -or $mReg[$c].C3.Count -ne 1) { throw "手本の事業所 $Model に、コース $c の登録 (T_COURSE1 と T_COURSE3 を 1 行ずつ) がありません" }
        if ((Norm ([string]$mReg[$c].C1[0].MEISYO)) -ne (Norm $GOOD[$c])) { throw ("手本の事業所 {0} のコース {1} の名前が「{2}」で、正しい名前「{3}」と違います" -f $Model, $c, $mReg[$c].C1[0].MEISYO, $GOOD[$c]) }
    }
    foreach ($ck in (Split-List $Check)) {
        $cReg = Get-Reg $ck
        foreach ($c in $codeList) {
            if (-not $cReg.ContainsKey($c)) { continue }
            foreach ($col in $T1COLS) { if ((RawV $cReg[$c].C1[0].$col) -ne (RawV $mReg[$c].C1[0].$col)) { throw ("正しく登録されているはずの {0} と手本 {1} で、コース {2} の {3} が違います ({4} / {5})。どちらが正しいか決めてから流してください" -f $ck, $Model, $c, $col, (Show (RawV $cReg[$c].C1[0].$col)), (Show (RawV $mReg[$c].C1[0].$col))) } }
            foreach ($col in $T3COLS) { if ($cReg[$c].C3.Count -eq 1 -and (RawV $cReg[$c].C3[0].$col) -ne (RawV $mReg[$c].C3[0].$col)) { throw ("正しく登録されているはずの {0} と手本 {1} で、コース {2} の料金 {3} が違います ({4} / {5})。どちらが正しいか決めてから流してください" -f $ck, $Model, $c, $col, (Show (RawV $cReg[$c].C3[0].$col)), (Show (RawV $mReg[$c].C3[0].$col))) } }
        }
    }

    # ---- 料金の上書き ----
    if (-not $Override) { $Override = Join-Path $PSScriptRoot 'form\course_niijima_2026.csv' }
    $target3 = @{}
    foreach ($c in $codeList) { $target3[$c] = @{}; foreach ($col in $T3COLS) { $target3[$c][$col] = RawV $mReg[$c].C3[0].$col } }
    if (Test-Path $Override) {
        foreach ($o in (Import-Csv -Path $Override -Encoding UTF8 | Where-Object { ([string]$_.Code).Trim() -ne '' -and -not ([string]$_.Code).StartsWith('#') })) {
            $oc = ([string]$o.Code).Trim().ToUpper(); $ocol = ([string]$o.Column).Trim(); $ov = ([string]$o.Value).Trim()
            if (-not $target3.ContainsKey($oc)) { continue }
            if ($T3COLS -notcontains $ocol) { throw "上書きの表の欄 $ocol は T_COURSE3 にありません: $Override" }
            if ($ov -notmatch '^-?\d+(\.\d+)?$' -and $ov -ne '<NULL>') { throw "上書きの表の値 $ov は数字ではありません: $Override" }
            $target3[$oc][$ocol] = $ov
        }
        Write-Host ("  料金の上書き: {0}" -f $Override) -ForegroundColor DarkGray
    } else { Write-Host ("  料金の上書きの表がありません (手本の料金をそのまま使います): {0}" -f $Override) -ForegroundColor Yellow }
    foreach ($c in $codeList) {
        Write-Host ("  {0} の料金 (そろえる先): {1}" -f $c, (($T3COLS | Where-Object { $target3[$c][$_] -ne '0' -and $target3[$c][$_] -ne '<NULL>' } | ForEach-Object { '{0}={1}' -f $_, $target3[$c][$_] }) -join ', ')) -ForegroundColor DarkGray
    }

    # ---- 対象の事業所 ----
    if ($AllNiijima) {
        $dList = @((Invoke-DbQuery $conn "SELECT DISTINCT LTRIM(RTRIM(s.DANTAI_CD1)) AS D FROM T_KENSIN s WHERE s.F_TORIKESI = 0 AND s.D_KENSIN BETWEEN @f AND @t AND ISNULL(s.UKE_NO_KENSA, 0) BETWEEN 1 AND $MaxUke ORDER BY 1" @{ f = $From; t = $To }).Rows | ForEach-Object { [string]$_.D })
    } else { $dList = @(Split-List $Dantai) }
    # 手本の事業所も対象にする (上書きの料金を当てるため。名前・種別は手本そのものなので変わらない)
    if ($dList.Count -eq 0) { throw '直す事業所がありません' }
    $dName = @{}
    foreach ($r in (Invoke-DbQuery $conn ("SELECT LTRIM(RTRIM(DANTAI_CD1)) AS D, LTRIM(RTRIM(ISNULL(MEISYO1,''))) AS N FROM M_DANTAI WHERE DANTAI_CD1 IN ('" + (($dList | ForEach-Object { $_ -replace "'", "''" }) -join "','") + "')")).Rows) { $dName[[string]$r.D] = [string]$r.N }

    Write-Host ''
    Write-Host ('=' * 76) -ForegroundColor Cyan
    Write-Host (" コースの登録をそろえる (手本: {0} {1}) 対象 {2} 事業所 / コース {3}" -f $Model, $(if ($dName.ContainsKey($Model)) { $dName[$Model] } else { '' }), $dList.Count, ($codeList -join '・')) -ForegroundColor Cyan
    Write-Host '  ★健診ナビのマスタ (T_COURSE1・T_COURSE3) を書き換えます。' -ForegroundColor Yellow
    Write-Host ('=' * 76) -ForegroundColor Cyan

    $plan = @(); $notes = @(); $nSkip = 0
    foreach ($dcd in $dList) {
        $reg = Get-Reg $dcd
        $dn = $(if ($dName.ContainsKey($dcd)) { $dName[$dcd] } else { '(事業所名なし)' })
        Write-Host ''
        Write-Host (" [{0}] {1}" -f $dcd, $dn) -ForegroundColor Cyan
        foreach ($c in $codeList) {
            if (-not $reg.ContainsKey($c) -or $reg[$c].C1.Count -eq 0) { Write-Host ("   {0}: 登録がありません (何もしない)" -f $c) -ForegroundColor DarkGray; continue }
            if ($reg[$c].C1.Count -ne 1 -or $reg[$c].C3.Count -gt 1) { Write-Host ("   {0}: 登録が 2 行以上あるので書きません" -f $c) -ForegroundColor Yellow; $nSkip++; continue }
            $r1 = $reg[$c].C1[0]; $m1 = $mReg[$c].C1[0]
            $ch1 = @{}; $ex1 = @{}
            foreach ($col in $T1COLS) { $ex1[$col] = RawV $r1.$col; if ((RawV $r1.$col) -ne (RawV $m1.$col)) { $ch1[$col] = RawV $m1.$col } }
            $ch3 = @{}; $ex3 = @{}
            if ($reg[$c].C3.Count -eq 1) {
                $r3 = $reg[$c].C3[0]
                foreach ($col in $T3COLS) { $ex3[$col] = RawV $r3.$col; if ((RawV $r3.$col) -ne $target3[$c][$col]) { $ch3[$col] = $target3[$c][$col] } }
            } else { Write-Host ("   {0}: 料金の登録 (T_COURSE3) がありません。料金はそろえません" -f $c) -ForegroundColor Yellow }
            # 参考: T_COURSE1 のほかの欄で手本と違うもの (書き換えない)
            $other = @($c1cols | Where-Object { ($T1COLS + $KEYS) -notcontains $_ -and (RawV $r1.$_) -ne (RawV $m1.$_) })
            if ($ch1.Count -eq 0 -and $ch3.Count -eq 0) { Write-Host ("   {0}: 手本と同じです (何もしない)" -f $c) -ForegroundColor DarkGray }
            else {
                foreach ($col in $ch1.Keys) { Write-Host ("   {0}: {1,-16} {2}  →  {3}" -f $c, $col, (Show $ex1[$col]), (Show $ch1[$col])) }
                foreach ($col in ($T3COLS | Where-Object { $ch3.ContainsKey($_) })) { Write-Host ("   {0}: {1,-16} {2}  →  {3}" -f $c, $col, (Show $ex3[$col]), (Show $ch3[$col])) }
                $plan += @{ D = $dcd; N = $dn; C = $c; Ch1 = $ch1; Ex1 = $ex1; Ch3 = $ch3; Ex3 = $ex3 }
            }
            if ($other.Count -gt 0) { $notes += ("{0} {1}: {2}" -f $dcd, $c, (($other | ForEach-Object { '{0}={1}(手本 {2})' -f $_, (Show (RawV $r1.$_)), (Show (RawV $m1.$_)) }) -join ', ')) }
        }
    }
    Line
    Write-Host ("そろえる: {0} 件 (事業所 × コース) / 書かない: {1} 件" -f $plan.Count, $nSkip) -ForegroundColor Green
    if ($notes.Count -gt 0) {
        Write-Host '  参考: コースの登録のほかの欄で、手本と違うもの (今回は書き換えません):' -ForegroundColor DarkGray
        foreach ($nt in $notes) { Write-Host ('    ' + $nt) -ForegroundColor DarkGray }
    }
    Write-Host '  予約とコースは記号で結び付いているので、名前を変えても過去の予約・結果はそのまま引き継がれます。'
    Write-Host '  もう取った予約の料金明細は変わりません (新島の分は料金明細を直す.bat で直し済み)。'
    Line
    if ($plan.Count -eq 0) { Write-Host 'そろえるものがありません。'; return }
    Write-Host '※ まだ何も書き込んでいません。' -ForegroundColor Yellow
    $ans = Read-Host 'コースの登録をそろえますか (y = 書き込む / それ以外 = やめる)'
    if (($ans -as [string]).Trim().ToLower() -ne 'y') { Write-Host 'やめました。何も変えていません。'; return }

    $stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
    $dLit = "'" + ((@($plan | ForEach-Object { $_.D }) | Sort-Object -Unique) -join "','") + "'"
    foreach ($t in @('T_COURSE1', 'T_COURSE3')) {
        $bk = Invoke-DbQuery $conn "SELECT * FROM [$t] WHERE DANTAI_CD1 IN ($dLit) AND LTRIM(RTRIM(COURSE_CD)) IN ($codeLit)"
        $bkCols = @($bk.Columns | ForEach-Object { $_.ColumnName })
        $bk.Rows | Select-Object $bkCols | Export-Csv -Path (Join-Path $BackupDir ("{0}_{1}.csv" -f $t, $stamp)) -NoTypeInformation -Encoding UTF8
    }
    $undoRows = @()
    $tran = $conn.BeginTransaction()
    try {
        Acquire-AppLock $conn $tran 'COURSE_FIX'
        foreach ($p in $plan) {
            # 記号の前後に空白が入っている登録もあるので、今の値そのもので書く
            $ccdRaw = [string]((Invoke-DbQuery $conn "SELECT COURSE_CD FROM T_COURSE1 WHERE DANTAI_CD1 = @d AND LTRIM(RTRIM(COURSE_CD)) = @c" @{ d = $p.D; c = $p.C } $tran).Rows[0].COURSE_CD)
            if ($p.Ch1.Count -gt 0) {
                Update-Row $conn $tran 'T_COURSE1' $p.D $ccdRaw $p.Ex1 $p.Ch1
                foreach ($col in $p.Ch1.Keys) { $undoRows += New-Object PSObject -Property @{ TABLE = 'T_COURSE1'; DANTAI_CD1 = $p.D; COURSE_CD = $ccdRaw; COLUMN = $col; OLD = $p.Ex1[$col]; NEW = $p.Ch1[$col]; 事業所名 = $p.N } }
            }
            if ($p.Ch3.Count -gt 0) {
                $ccd3 = [string]((Invoke-DbQuery $conn "SELECT COURSE_CD FROM T_COURSE3 WHERE DANTAI_CD1 = @d AND LTRIM(RTRIM(COURSE_CD)) = @c" @{ d = $p.D; c = $p.C } $tran).Rows[0].COURSE_CD)
                Update-Row $conn $tran 'T_COURSE3' $p.D $ccd3 $p.Ex3 $p.Ch3
                foreach ($col in $p.Ch3.Keys) { $undoRows += New-Object PSObject -Property @{ TABLE = 'T_COURSE3'; DANTAI_CD1 = $p.D; COURSE_CD = $ccd3; COLUMN = $col; OLD = $p.Ex3[$col]; NEW = $p.Ch3[$col]; 事業所名 = $p.N } }
            }
        }
        $tran.Commit()
    } catch { $tran.Rollback(); Write-Host ' ★書き込みを全部取り消しました。何も変わっていません。' -ForegroundColor Red; throw }
    $undoFile = Join-Path $BackupDir ("course_fix_{0}.csv" -f $stamp)
    $undoRows | Select-Object TABLE, DANTAI_CD1, COURSE_CD, COLUMN, OLD, NEW, 事業所名 | Export-Csv -Path $undoFile -NoTypeInformation -Encoding UTF8
    Write-Host ''
    Write-Host ("[完了] {0} 件のコースの登録をそろえました ({1} 欄)。記録: {2}" -f $plan.Count, $undoRows.Count, $undoFile) -ForegroundColor Green
    Write-Host '   健診ナビの事業所のコースの画面を開き直して、名前・種別・料金が手本と同じか見てください。'
    Write-Host '   元に戻すときは コースの登録_元に戻す.bat。' -ForegroundColor Yellow
}
finally { $conn.Close() }
