<#
  受診票の取込 (表面 = 問診・計測・尿・自覚症状 / 裏面 = 既往歴・家族歴) が、健診ナビに入っているかを調べる (check130.ps1)
  check130.bat をダブルクリックすると実行され、結果 r_check130.txt がメモ帳で開きます。
  DBは読むだけ (SELECT のみ)。氏名は出さない (受診日・受付番号・事業所名・コースだけ)。

  持ち越しの 3 件を確かめるためのもの:
    ・新島 (2026/11/22〜24) で、表面を取り込めなかった 16 人 (-Watch の受付番号) に、その後 結果が入ったか
    ・11/22 の既往歴が入っているか
    ・11/26 の分 (93 人) を書き込んだか
  見るもの (受診日ごと):
    1. 表面の入り方: 問診 22 項目・身長と体重・血圧・尿 (蛋白・糖・潜血)・自覚症状 1 が、入っている人 / 空の人 / 枠がない人
    2. 既往歴 (T_KIOU。人ごとの表で、受診日ごとではない): 病名が入っている人 / 「特記事項なし」だけの人 / 行がない人
    3. 空のところがある人の一覧 (氏名なし)
    4. -Watch の受付番号の人の今の状態
    5. 道具が書いたときに残る控え (backup フォルダ) の日付ごとの数
  受診者: -NiijimaDates の日は受付番号 1〜-MaxUke の人 (新島の巡回)。-OtherDates の日は、取消でなく受付番号が入っている人 全員。
#>
[CmdletBinding()]
param(
    [string]$NiijimaDates = '2026/11/22,2026/11/23,2026/11/24',
    [string]$OtherDates = '2026/11/26',
    [int]$MaxUke = 999,
    [string]$Watch = '26,83,113,132,170,237,246,253,277,296,325,67,150,159,36,106',
    [int]$MaxList = 60,
    [string]$ConnFile = '\\KNSV\KenshinNavi\SQLSV\SQLServerConnect.txt',
    [string]$ConnectionString
)
$ErrorActionPreference = 'Stop'
$Here = $PSScriptRoot
if (-not $Here) { $Here = Split-Path -Parent $MyInvocation.MyCommand.Path }
$out = Join-Path $Here 'r_check130.txt'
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
function Split-List([string]$s) { return @(($s -split '[,、\s]+') | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' }) }
$njDates = Split-List $NiijimaDates
$otDates = Split-List $OtherDates
foreach ($d in @($njDates + $otDates)) { if ($d -notmatch '^\d{4}/\d{2}/\d{2}$') { throw "日付は 2026/11/22 の形 (月日は 2 けた) で: $d" } }
$watchNo = @(Split-List $Watch | Where-Object { $_ -match '^\d+$' } | ForEach-Object { [int]$_ })

# 受診票の表面で入れる項目 (form\mapping_shibaura_ai_v53.csv と同じ記号)
$GRP = [ordered]@{
    M = @('084001', '084002', '084003', '084004', '084005', '084006', '084007', '084008', '084009', '084010', '084011', '084012', 'H30-0061', '084014', '084015', 'H30-0062', '084017', '084018', '084019', '084020', '084021', 'R06-0004')
    H = @('001211', '001212')
    B = @('001253', '001254')
    U = @('069206', '069207', '069211')
    J = @('017107A')
}
$GJ = @{ M = '問診'; H = '身長体重'; B = '血圧'; U = '尿'; J = '自覚症状' }
function Lit($arr) { return "'" + ($arr -join "','") + "'" }
$allLit = Lit @($GRP.Values | ForEach-Object { $_ })
$FILLED = "LTRIM(RTRIM(ISNULL(k.KEKKA,''))) <> ''"
$sumCols = ''
foreach ($gk in $GRP.Keys) {
    $sumCols += (", SUM(CASE WHEN LTRIM(RTRIM(k.KOMOKU_CD)) IN ({0}) THEN 1 ELSE 0 END) AS {1}F, SUM(CASE WHEN LTRIM(RTRIM(k.KOMOKU_CD)) IN ({0}) AND {2} THEN 1 ELSE 0 END) AS {1}V" -f (Lit $GRP[$gk]), $gk, $FILLED)
}
# 状態: 枠なし / 空 / 一部 / 入り
function St($f, $v) {
    $ff = [int]$f; $vv = [int]$v
    if ($ff -eq 0) { return '枠なし' }
    if ($vv -eq 0) { return '空' }
    if ($vv -lt $ff) { return ('一部 {0}/{1}' -f $vv, $ff) }
    return '入り'
}
function Kind([string]$s) { if ($s.StartsWith('一部')) { return '一部' } else { return $s } }

W ("=== 受診票の取込が健診ナビに入っているかの調べ  {0} ===" -f (Get-Date -Format 'yyyy/MM/dd HH:mm'))
W '  ★氏名は出していません。DBは読むだけ。'
W ("  新島の日 (受付番号 1〜{0}): {1} / そのほかの日 (受付番号のある人 全員): {2}" -f $MaxUke, ($njDates -join '・'), ($otDates -join '・'))

$conn = Open-Db
try {
    $all = @()
    foreach ($d in @($njDates + $otDates)) {
        $isNj = $njDates -contains $d
        $who = $(if ($isNj) { "ISNULL(s.UKE_NO_KENSA, 0) BETWEEN 1 AND $MaxUke" } else { 'ISNULL(s.UKE_NO_KENSA, 0) >= 1' })
        $rows = @((Invoke-DbQuery $conn @"
SELECT s.PK_SEQ AS PK, s.UKE_NO_KENSA AS UK, LTRIM(RTRIM(ISNULL(s.COURSE_CD,''))) AS CCD, LTRIM(RTRIM(ISNULL(d.MEISYO1,''))) AS DNM,
       (SELECT COUNT(*) FROM T_KENSA a WHERE a.PK_SEQ = s.PK_SEQ) AS ALLF,
       (SELECT COUNT(*) FROM T_KIOU q WHERE q.KOJIN_ID = s.KOJIN_ID) AS KN,
       (SELECT COUNT(*) FROM T_KIOU q WHERE q.KOJIN_ID = s.KOJIN_ID AND REPLACE(REPLACE(LTRIM(RTRIM(ISNULL(q.BYOMEI,''))), N'　', ''), ' ', '') NOT IN ('', N'特記事項なし', N'特記事項無し', N'特になし', N'特に無し', N'なし', N'無し')) AS KR
       $sumCols
FROM T_KENSIN s
     LEFT JOIN M_DANTAI d ON d.DANTAI_CD1 = s.DANTAI_CD1
     LEFT JOIN T_KENSA k ON k.PK_SEQ = s.PK_SEQ AND LTRIM(RTRIM(k.KOMOKU_CD)) IN ($allLit)
WHERE s.F_TORIKESI = 0 AND s.D_KENSIN = @d AND $who
GROUP BY s.PK_SEQ, s.UKE_NO_KENSA, s.COURSE_CD, d.MEISYO1, s.KOJIN_ID
ORDER BY s.UKE_NO_KENSA
"@ @{ d = $d }).Rows)
        foreach ($r in $rows) {
            $p = New-Object PSObject -Property @{ D = $d; NJ = $isNj; PK = [string]$r.PK; UK = [int]$r.UK; CCD = [string]$r.CCD; DNM = [string]$r.DNM; ALLF = [int]$r.ALLF; KN = [int]$r.KN; KR = [int]$r.KR
                M = (St $r.MF $r.MV); H = (St $r.HF $r.HV); B = (St $r.BF $r.BV); U = (St $r.UF $r.UV); J = (St $r.JF $r.JV) }
            $all += $p
        }
    }

    # ---- 1. 表面の入り方 ----
    W ''
    W '--- 1. 表面 (問診・計測・尿・自覚症状) の入り方: 受診日ごとの人数 ---'
    W '  入り = その組の項目が全部入っている / 一部 = 入っている項目と空の項目がある / 空 = 全部空 / 枠なし = その検査が予約に付いていない'
    foreach ($d in @($njDates + $otDates)) {
        $mine = @($all | Where-Object { $_.D -eq $d })
        W ("  [{0}] {1} 人{2}" -f $d, $mine.Count, $(if ($mine.Count -gt 0) { '  (受付番号 {0}〜{1})' -f ($mine | Measure-Object UK -Minimum).Minimum, ($mine | Measure-Object UK -Maximum).Maximum } else { '' }))
        if ($mine.Count -eq 0) { continue }
        foreach ($gk in $GRP.Keys) {
            $parts = @()
            foreach ($k in @('入り', '一部', '空', '枠なし')) { $n = @($mine | Where-Object { (Kind $_.$gk) -eq $k }).Count; $parts += ('{0} {1,3} 人' -f $k, $n) }
            W ("      {0,-6} {1}" -f $GJ[$gk], ($parts -join ' / '))
        }
        $noFrame = @($mine | Where-Object { $_.ALLF -eq 0 }).Count
        if ($noFrame -gt 0) { W ("      ★検査の枠が 1 つもない人: {0} 人" -f $noFrame) }
    }

    # ---- 2. 既往歴 ----
    W ''
    W '--- 2. 既往歴・家族歴 (T_KIOU): 受診日ごとの人数 ---'
    W '  ※この表は人ごとで、受診日ごとではありません。前の年に入れた病名も数に入ります。'
    foreach ($d in @($njDates + $otDates)) {
        $mine = @($all | Where-Object { $_.D -eq $d })
        if ($mine.Count -eq 0) { W ("  [{0}] 0 人" -f $d); continue }
        W ("  [{0}] 病名が入っている {1} 人 / 「特記事項なし」だけ {2} 人 / 行がない {3} 人" -f $d, @($mine | Where-Object { $_.KR -gt 0 }).Count, @($mine | Where-Object { $_.KR -eq 0 -and $_.KN -gt 0 }).Count, @($mine | Where-Object { $_.KN -eq 0 }).Count)
    }

    # ---- 3. 空のところがある人 ----
    W ''
    W '--- 3. 表面に空のところがある人 (氏名なし)。問診・身長体重・血圧・尿・自覚症状のどれかが「空」か「一部」の人 ---'
    foreach ($d in @($njDates + $otDates)) {
        $bad = @($all | Where-Object { $_.D -eq $d -and (@('空', '一部') -contains (Kind $_.M) -or @('空', '一部') -contains (Kind $_.H) -or @('空', '一部') -contains (Kind $_.B) -or @('空', '一部') -contains (Kind $_.U) -or @('空', '一部') -contains (Kind $_.J)) })
        W ("  [{0}] {1} 人" -f $d, $bad.Count)
        foreach ($p in ($bad | Select-Object -First $MaxList)) {
            W ("      受付 {0,4}  {1,-4} 問診 {2} / 身長体重 {3} / 血圧 {4} / 尿 {5} / 自覚症状 {6} / 既往歴 {7}  {8}" -f $p.UK, $p.CCD, $p.M, $p.H, $p.B, $p.U, $p.J, $(if ($p.KR -gt 0) { '病名あり' } elseif ($p.KN -gt 0) { 'なしだけ' } else { '行なし' }), $p.DNM)
        }
        if ($bad.Count -gt $MaxList) { W ("      … ほか {0} 人 (多いので出していません)" -f ($bad.Count - $MaxList)) }
    }

    # ---- 4. 気にしていた受付番号 ----
    W ''
    W ("--- 4. 表面を取り込めなかった 16 人 (新島の日の受付番号 {0}) の今の状態 ---" -f ($watchNo -join '、'))
    foreach ($n in $watchNo) {
        $hit = @($all | Where-Object { $_.NJ -and $_.UK -eq $n })
        if ($hit.Count -eq 0) { W ("      受付 {0,4}  新島の日に、この受付番号の人がいません" -f $n); continue }
        foreach ($p in $hit) {
            W ("      {0} 受付 {1,4}  {2,-4} 問診 {3} / 身長体重 {4} / 血圧 {5} / 尿 {6} / 自覚症状 {7} / 既往歴 {8} / 枠 {9} 行  {10}" -f $p.D, $p.UK, $p.CCD, $p.M, $p.H, $p.B, $p.U, $p.J, $(if ($p.KR -gt 0) { '病名あり' } elseif ($p.KN -gt 0) { 'なしだけ' } else { '行なし' }), $p.ALLF, $p.DNM)
        }
    }
}
finally { $conn.Close() }

# ---- 5. 道具の控え ----
W ''
W '--- 5. 道具が書いたときに残る控え (backup フォルダ): 2026/11/20 からの、日ごとの数 ---'
$bdir = Join-Path $Here 'backup'
if (-not (Test-Path $bdir)) { W '  backup フォルダがありません。' }
else {
    $since = [datetime]'2026-11-20'
    $kinds = [ordered]@{ '表面の書込 (T_KENSA_*.csv。1 人 1 つ)' = 'T_KENSA_*.csv'; '既往歴の書込 (kiou_v5_*.csv。1 回 1 つ)' = 'kiou_v5_*.csv'; '住所の書込 (jusho_*.csv)' = 'jusho*.csv' }
    foreach ($kn in $kinds.Keys) {
        $fs = @(Get-ChildItem -Path $bdir -Filter $kinds[$kn] -File -ErrorAction SilentlyContinue | Where-Object { $_.LastWriteTime -ge $since -and $_.Name -notmatch 'before_restore' })
        W ("  {0}: {1} 個" -f $kn, $fs.Count)
        foreach ($fg in ($fs | Group-Object { $_.LastWriteTime.ToString('yyyy/MM/dd') } | Sort-Object Name)) {
            $t1 = ($fg.Group | Sort-Object LastWriteTime | Select-Object -First 1).LastWriteTime.ToString('HH:mm'); $t2 = ($fg.Group | Sort-Object LastWriteTime | Select-Object -Last 1).LastWriteTime.ToString('HH:mm')
            W ("        {0}  {1,4} 個  ({2}〜{3})" -f $fg.Name, $fg.Count, $t1, $t2)
        }
    }
}

W ''
W '=== 読み方 ==='
W '  1 で「空」の人が多い日は、その日の表面がまだ取り込まれていない見込みです。「枠なし」は、そのコースにその検査がない人です。'
W '  2 の既往歴は、受診票に「なし」と書いた人も「特記事項なし」だけになるので、これだけでは取込の済み・未済は決まりません。5 と合わせて見ます。'
W '  4 は、取込のときにエラーで飛ばされた人です。「入り」になっていれば、その後に入っています。'
W '  5 は、道具が書き込んだ日と数です。11/26 の分を書き込んでいれば、その日以降に T_KENSA の控えがまとまって残っています。'
W '  ★氏名は出していません。このまま貼って大丈夫です。'
Save-Out
