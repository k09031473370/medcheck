<#
  協会けんぽ 令和9年度対応のための、健診ナビ 現行環境の調査 (check144.ps1)
  check144.bat をダブルクリックすると実行され、結果 r_check144.txt がメモ帳で開きます。
  DBは読むだけ (SELECT と INFORMATION_SCHEMA / sys の参照のみ)。健診ナビのファイルは一覧を見るだけ (開かない・書かない)。
  氏名・生年月日・住所・電話・記号番号の中身は出さない。出すのは 件数・列名・コード値の種類 だけ。
  接続文字列は結果に書かない。

  見るもの:
    1. SQL Server の版、健診ナビの exe の一覧 (名前・更新日・版)
    2. テーブルの一覧と行数、ビュー・プロシージャ・トリガーの名前。列の一覧は out\ に CSV で保存
    3. 住所・郵便番号・電話・保険・被扶養者らしい列の場所と、値が入っている割合
    4. 本人／被扶養者らしい列の、値の種類と件数 (種類が 20 以下の列だけ)
    5. 便潜血の項目、協会けんぽ項目番号との対応、直近 1 年の 1 日目・2 日目の入り方 (人数)
    6. 協会けんぽのコースの一覧と、喀痰・肥満度・便潜血の枠を持つ人の割合。変換の対応表は out\ に CSV で保存
#>
[CmdletBinding()]
param(
    [string]$ConnFile = '\\KNSV\KenshinNavi\SQLSV\SQLServerConnect.txt',
    [string]$ConnectionString,
    [string]$ExeDirs = 'C:\KenshinNavi,\\KNSV\KenshinNavi',
    [string]$KyokaiWord = '協会',
    [int]$MaxTables = 400
)
$ErrorActionPreference = 'Stop'
$Here = $PSScriptRoot
if (-not $Here) { $Here = Split-Path -Parent $MyInvocation.MyCommand.Path }
$out = Join-Path $Here 'r_check144.txt'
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
$OutDir = Join-Path $Here 'out'
if (-not (Test-Path $OutDir)) { [void](New-Item -ItemType Directory -Path $OutDir) }
$stamp = Get-Date -Format 'yyyyMMdd_HHmm'
function Sec([string]$title, [scriptblock]$block) {
    W ''; W $title
    try { & $block } catch { W ("  ★この部分は読めませんでした: {0}" -f $_.Exception.Message) }
}
function Q([string]$sql, $prm) { $arr = @((Invoke-DbQuery $conn $sql $prm).Rows); return ,$arr }
function Safe([string]$name) { return ($name -match '^[A-Za-z0-9_]+$') }
$BigRows = 300000
function RowsOf([string]$name) { $x = @($script:tables | Where-Object { (T0 $_.T) -eq $name }); if ($x.Count -gt 0) { return [long](N0 $x[0].N) } else { return [long]0 } }
$today = Get-Date -Format 'yyyy/MM/dd'
$yearAgo = (Get-Date).AddYears(-1).ToString('yyyy/MM/dd')

W ("=== 協会けんぽ 令和9年度対応: 健診ナビ 現行環境の調査  {0} ===" -f (Get-Date -Format 'yyyy/MM/dd HH:mm'))
W '  ★氏名・住所・番号の中身は出していません (件数・列名・コード値の種類だけ)。DBは読むだけ。'

$conn = Open-Db
try {
    Sec '--- 1. SQL Server と健診ナビのプログラム ---' {
        $r = Q "SELECT @@VERSION AS V, DB_NAME() AS D" $null
        W ("  DB 名: {0}" -f (T0 $r[0].D))
        W ("  SQL Server: {0}" -f ((T0 $r[0].V) -split "`n")[0].Trim())
        foreach ($dir in ($ExeDirs -split ',')) {
            $d = $dir.Trim()
            if (-not (Test-Path $d)) { W ("  {0}: 見えません" -f $d); continue }
            $exes = @(Get-ChildItem -Path $d -Filter *.exe -Recurse -ErrorAction SilentlyContinue | Sort-Object Name)
            W ("  {0}: exe {1} 個{2}" -f $d, $exes.Count, $(if ($d -ne (($ExeDirs -split ',')[0]).Trim()) { ' (★だけ表示)' } else { '' }))
            $first = ($d -eq (($ExeDirs -split ',')[0]).Trim())
            foreach ($e in $exes) {
                $mark = $(if ($e.Name -match '協会|けんぽ|変換|R7|R8|R9|請求|資格') { '★' } else { '  ' })
                if (-not $first -and $mark -ne '★') { continue }
                W ("    {0} {1,-44} {2}  版 {3}" -f $mark, $e.Name, $e.LastWriteTime.ToString('yyyy/MM/dd'), $e.VersionInfo.FileVersion)
            }
        }
    }

    $tables = @()
    Sec '--- 2. テーブル・ビュー・プロシージャ・トリガー ---' {
        $script:tables = Q "SELECT t.name AS T, SUM(CASE WHEN p.index_id IN (0,1) THEN p.rows ELSE 0 END) AS N FROM sys.tables t JOIN sys.partitions p ON p.object_id = t.object_id GROUP BY t.name ORDER BY t.name" $null
        W ("  テーブル {0} 個 (名前 / 行数)" -f $script:tables.Count)
        $k = 0
        foreach ($t in $script:tables) { if ($k -ge $MaxTables) { W '    …(以下略)'; break }; W ("    {0,-36} {1,10}" -f (T0 $t.T), [long](N0 $t.N)); $k++ }
        $cols = Q "SELECT TABLE_NAME, ORDINAL_POSITION, COLUMN_NAME, DATA_TYPE, CHARACTER_MAXIMUM_LENGTH FROM INFORMATION_SCHEMA.COLUMNS ORDER BY TABLE_NAME, ORDINAL_POSITION" $null
        $csv = Join-Path $OutDir ("健診ナビ_列の一覧_" + $stamp + ".csv")
        $cols | Select-Object TABLE_NAME, ORDINAL_POSITION, COLUMN_NAME, DATA_TYPE, CHARACTER_MAXIMUM_LENGTH | Export-Csv -Path $csv -NoTypeInformation -Encoding UTF8
        W ("  列の一覧 {0} 行を保存: out\{1} (個人情報なし)" -f $cols.Count, (Split-Path -Leaf $csv))
        $objs = Q "SELECT type_desc AS K, name AS N FROM sys.objects WHERE type IN ('V','P','TR','FN','IF','TF') AND is_ms_shipped = 0 ORDER BY type_desc, name" $null
        W ("  ビュー・プロシージャ・トリガー・関数: {0} 個" -f $objs.Count)
        foreach ($o in $objs) { W ("    {0,-28} {1}" -f (T0 $o.K), (T0 $o.N)) }
    }

    $hit = @()
    Sec '--- 3. 住所・郵便番号・電話・保険・被扶養者らしい列 (場所と、値が入っている割合) ---' {
        $pat = 'YUBIN|YUUBIN|ZIP|POST|JUSYO|JYUSYO|JUSHO|ADDR|TEL|DENWA|HOKEN|KIGO|BANGO|FUYO|HONNIN|ZOKU|HIHO|KENPO|KUBUN_K|K_KUBUN|KENSIN_KUBUN|KENSIN_SYUBETU'
        $all = Q "SELECT c.TABLE_NAME AS T, c.COLUMN_NAME AS C, c.DATA_TYPE AS DT FROM INFORMATION_SCHEMA.COLUMNS c JOIN INFORMATION_SCHEMA.TABLES t ON t.TABLE_NAME = c.TABLE_NAME AND t.TABLE_TYPE = 'BASE TABLE' ORDER BY c.TABLE_NAME, c.ORDINAL_POSITION" $null
        $script:hit = @($all | Where-Object { (T0 $_.C) -match $pat -and (Safe (T0 $_.T)) -and (Safe (T0 $_.C)) })
        W ("  当てはまる列 {0} 個。値あり = 空でない行の数 / 全行" -f $script:hit.Count)
        W '    テーブル                     列                           型          値あり / 全行'
        $n = 0
        foreach ($h in $script:hit) {
            $n++; if ($n -gt 250) { W '    …(以下略)'; break }
            $t = T0 $h.T; $c = T0 $h.C
            if ((RowsOf $t) -gt $BigRows) { W ("    {0,-28} {1,-28} {2,-10} (行が多いので数えません)" -f $t, $c, (T0 $h.DT)); continue }
            try {
                $r = Q ("SELECT COUNT(*) AS A, SUM(CASE WHEN [" + $c + "] IS NULL OR LTRIM(RTRIM(CONVERT(nvarchar(200), [" + $c + "]))) = '' THEN 0 ELSE 1 END) AS F FROM [" + $t + "]") $null
                W ("    {0,-28} {1,-28} {2,-10} {3,9} / {4,9}" -f $t, $c, (T0 $h.DT), [long](N0 $r[0].F), [long](N0 $r[0].A))
            } catch { W ("    {0,-28} {1,-28} {2,-10} (数えられず)" -f $t, $c, (T0 $h.DT)) }
        }
    }

    Sec '--- 4. 本人／被扶養者らしい列の、値の種類 (種類が 20 以下の列だけ。番号そのものは出さない) ---' {
        $cand = @($script:hit | Where-Object { (T0 $_.C) -match 'FUYO|HONNIN|ZOKU|HIHO|KUBUN|SYUBETU' })
        foreach ($h in $cand) {
            $t = T0 $h.T; $c = T0 $h.C
            if ((RowsOf $t) -gt $BigRows) { continue }
            try {
                $r = Q ("SELECT COUNT(DISTINCT CONVERT(nvarchar(100), [" + $c + "])) AS D FROM [" + $t + "]") $null
                $dn = [long](N0 $r[0].D)
                if ($dn -gt 20) { W ("    {0}.{1}: 値の種類 {2} (多いので中身は出しません)" -f $t, $c, $dn); continue }
                $v = Q ("SELECT LTRIM(RTRIM(ISNULL(CONVERT(nvarchar(100), [" + $c + "]), N'(NULL)'))) AS V, COUNT(*) AS N FROM [" + $t + "] GROUP BY LTRIM(RTRIM(ISNULL(CONVERT(nvarchar(100), [" + $c + "]), N'(NULL)'))) ORDER BY 2 DESC") $null
                W ("    {0}.{1}: {2}" -f $t, $c, ((@($v | ForEach-Object { ('「' + (T0 $_.V) + '」' + [long](N0 $_.N)) })) -join ' / '))
            } catch { W ("    {0}.{1}: (読めず)" -f $t, $c) }
        }
        if ($cand.Count -eq 0) { W '  それらしい列は見つかりませんでした。' }
    }

    Sec '--- 5. 便潜血 ---' {
        $it = Q "SELECT UPPER(LTRIM(RTRIM(KOMOKU_CD))) AS KC, LTRIM(RTRIM(ISNULL(MEISYO1,''))) AS NM FROM T_KOMOKU WHERE MEISYO1 LIKE N'%便%潜血%' OR MEISYO1 LIKE N'%便ヘモ%' ORDER BY 1" $null
        W ("  項目マスタの便潜血らしい項目 {0} 個" -f $it.Count)
        $codes = @($it | ForEach-Object { T0 $_.KC } | Where-Object { $_ -match '^[A-Z0-9_\-]+$' })
        if ($codes.Count -gt 0) {
            $lit = "'" + ($codes -join "','") + "'"
            $cnt = Q ("SELECT UPPER(LTRIM(RTRIM(k.KOMOKU_CD))) AS KC, COUNT(*) AS A, SUM(CASE WHEN LTRIM(RTRIM(ISNULL(k.KEKKA,''))) <> '' THEN 1 ELSE 0 END) AS F FROM T_KENSIN s JOIN T_KENSA k ON k.PK_SEQ = s.PK_SEQ WHERE s.F_TORIKESI = 0 AND s.D_KENSIN BETWEEN @f AND @t AND UPPER(LTRIM(RTRIM(k.KOMOKU_CD))) IN (" + $lit + ") GROUP BY UPPER(LTRIM(RTRIM(k.KOMOKU_CD)))") @{ f = $yearAgo; t = $today }
            foreach ($x in $it) { $c = @($cnt | Where-Object { (T0 $_.KC) -eq (T0 $x.KC) }); W ("    {0,-12} 枠 {1,6} 人 / 値あり {2,6} 人   {3}" -f (T0 $x.KC), $(if ($c.Count) { [long](N0 $c[0].A) } else { 0 }), $(if ($c.Count) { [long](N0 $c[0].F) } else { 0 }), (T0 $x.NM)) }
            $pp = Q ("SELECT s.PK_SEQ AS P, UPPER(LTRIM(RTRIM(k.KOMOKU_CD))) AS KC FROM T_KENSIN s JOIN T_KENSA k ON k.PK_SEQ = s.PK_SEQ WHERE s.F_TORIKESI = 0 AND s.D_KENSIN BETWEEN @f AND @t AND UPPER(LTRIM(RTRIM(k.KOMOKU_CD))) IN (" + $lit + ") AND LTRIM(RTRIM(ISNULL(k.KEKKA,''))) <> ''") @{ f = $yearAgo; t = $today }
            $byP = @{}
            foreach ($x in $pp) { $p = T0 $x.P; if (-not $byP.ContainsKey($p)) { $byP[$p] = New-Object System.Collections.Generic.List[string] }; $byP[$p].Add((T0 $x.KC)) }
            $comb = @{}
            foreach ($p in $byP.Keys) { $key = ((@($byP[$p] | Sort-Object -Unique)) -join '+'); if ($comb.ContainsKey($key)) { $comb[$key]++ } else { $comb[$key] = 1 } }
            W ("  直近 1 年 ({0}〜{1}) で、値が入っている項目の組み合わせごとの人数:" -f $yearAgo, $today)
            foreach ($key in ($comb.Keys | Sort-Object { -$comb[$_] })) { W ("    {0,7} 人   {1}" -f $comb[$key], $key) }
        }
        foreach ($tn in @('M_KOMOKU_HENKAN_R8', 'M_HENKAN_TORIKOMI', 'M_HENKAN_IRAI')) {
            try {
                $rows = Q ("SELECT TOP 20000 * FROM [" + $tn + "]") $null
                if ($rows.Count -eq 0) { W ("  {0}: 0 行" -f $tn); continue }
                $cn = @($rows[0].Table.Columns | ForEach-Object { $_.ColumnName })
                $keys = @($codes + @('4353', '4365'))
                $m = @($rows | Where-Object { $rr = $_; @($cn | Where-Object { $keys -contains (T0 $rr[$_]).ToUpper() }).Count -gt 0 })
                W ("  {0}: 全 {1} 行のうち、便潜血の項目記号か 4353・4365 を含む行 {2}" -f $tn, $rows.Count, $m.Count)
                W ("      列: {0}" -f ($cn -join ', '))
                foreach ($rr in ($m | Select-Object -First 20)) { W ("      " + ((@($cn | ForEach-Object { T0 $rr[$_] })) -join ' | ')) }
            } catch { W ("  {0}: 読めません ({1})" -f $tn, $_.Exception.Message) }
        }
    }

    Sec '--- 6. 協会けんぽのコースと、喀痰・肥満度・便潜血の枠 ---' {
        $cs = Q "SELECT LTRIM(RTRIM(ISNULL(c.COURSE_CD,''))) AS CC, MAX(LTRIM(RTRIM(ISNULL(c.MEISYO,'')))) AS NM, MAX(LTRIM(RTRIM(ISNULL(CONVERT(nvarchar(20), c.KENSIN_SYUBETU),'')))) AS SB, COUNT(*) AS DN FROM T_COURSE1 c WHERE c.MEISYO LIKE @w GROUP BY LTRIM(RTRIM(ISNULL(c.COURSE_CD,''))) ORDER BY 1" @{ w = ('%' + $KyokaiWord + '%') }
        function CodesLike([string]$w) { $q0 = Q "SELECT UPPER(LTRIM(RTRIM(KOMOKU_CD))) AS KC FROM T_KOMOKU WHERE MEISYO1 LIKE @w" @{ w = $w }; $x = @($q0 | ForEach-Object { T0 $_.KC } | Where-Object { $_ -match '^[A-Z0-9_\-]+$' }); if ($x.Count -eq 0) { return "'__NONE__'" } else { return ("'" + ($x -join "','") + "'") } }
        $inKT = CodesLike '%喀痰%'; $inHM = CodesLike '%肥満度%'; $inBN = CodesLike '%便%潜血%'
        $use = Q ("SELECT x.CC, COUNT(*) AS N, SUM(x.KT) AS KT, SUM(x.HM) AS HM, SUM(x.BN) AS BN FROM (SELECT LTRIM(RTRIM(ISNULL(s.COURSE_CD,''))) AS CC, CASE WHEN EXISTS (SELECT 1 FROM T_KENSA k WHERE k.PK_SEQ = s.PK_SEQ AND UPPER(LTRIM(RTRIM(k.KOMOKU_CD))) IN (" + $inKT + ")) THEN 1 ELSE 0 END AS KT, CASE WHEN EXISTS (SELECT 1 FROM T_KENSA k WHERE k.PK_SEQ = s.PK_SEQ AND UPPER(LTRIM(RTRIM(k.KOMOKU_CD))) IN (" + $inHM + ")) THEN 1 ELSE 0 END AS HM, CASE WHEN EXISTS (SELECT 1 FROM T_KENSA k WHERE k.PK_SEQ = s.PK_SEQ AND UPPER(LTRIM(RTRIM(k.KOMOKU_CD))) IN (" + $inBN + ")) THEN 1 ELSE 0 END AS BN FROM T_KENSIN s WHERE s.F_TORIKESI = 0 AND s.D_KENSIN BETWEEN @f AND @t AND EXISTS (SELECT 1 FROM T_COURSE1 c WHERE c.COURSE_CD = s.COURSE_CD AND c.DANTAI_CD1 = s.DANTAI_CD1 AND c.MEISYO LIKE @w)) x GROUP BY x.CC") @{ f = $yearAgo; t = $today; w = ('%' + $KyokaiWord + '%') }
        W ("  名前に「{0}」を含むコース {1} 種類 (直近 1 年の受診者数と、その中で枠を持つ人数)" -f $KyokaiWord, $cs.Count)
        W '    コース      種別  登録団体数  受診者   喀痰の枠  肥満度の枠  便潜血の枠   名前'
        foreach ($c in $cs) {
            $u = @($use | Where-Object { (T0 $_.CC) -eq (T0 $c.CC) })
            if ($u.Count -eq 0) { continue }
            W ("    {0,-10} {1,-4} {2,8} {3,8} {4,9} {5,10} {6,10}   {7}" -f (T0 $c.CC), (T0 $c.SB), [long](N0 $c.DN), [long](N0 $u[0].N), [long](N0 $u[0].KT), [long](N0 $u[0].HM), [long](N0 $u[0].BN), (T0 $c.NM))
        }
        W ("  (直近 1 年に受診者がいないコース {0} 種類は省きました)" -f @($cs | Where-Object { $cc = T0 $_.CC; @($use | Where-Object { (T0 $_.CC) -eq $cc }).Count -eq 0 }).Count)
        foreach ($tn in @('M_HENKAN_KOMOKU', 'M_KYOKAI_KOMOKU', 'M_JLAC10', 'M_XML_KOMOKU_R6', 'M_XML_CD_R6', 'M_KENPO_SYUBETU', 'T_KEN_SYUBETU')) {
            try {
                $hk = Q ("SELECT * FROM [" + $tn + "]") $null
                if ($hk.Count -eq 0) { W ("  {0}: 0 行" -f $tn); continue }
                $cn2 = @($hk[0].Table.Columns | ForEach-Object { $_.ColumnName })
                $csv2 = Join-Path $OutDir ($tn + "_" + $stamp + ".csv")
                $hk | Select-Object $cn2 | Export-Csv -Path $csv2 -NoTypeInformation -Encoding UTF8
                W ("  {0}: {1} 行を保存: out\{2} (マスタ。個人情報なし)  列: {3}" -f $tn, $hk.Count, (Split-Path -Leaf $csv2), ($cn2 -join ', '))
            } catch { W ("  {0}: 読めません" -f $tn) }
        }
        $like = @($script:tables | Where-Object { (T0 $_.T) -match 'HENKAN|KYOKAI|KENPO|T_KEKKA|T_KANJA|M_KOJIN|SEIKYU|SIKAKU|XML|R6|R7|R8' })
        W ("  協会けんぽの出力に関係しそうなテーブル: {0}" -f ((@($like | ForEach-Object { ((T0 $_.T) + '(' + [long](N0 $_.N) + ')') })) -join ', '))
    }

    Sec '--- 7. 協会けんぽ用の入力の表 (T_KANJA_G・T_KEKKA_G) と請求の表の形 ---' {
        foreach ($tn in @('T_KANJA_G', 'T_KEKKA_G', 'T_SEIKYU1', 'T_SEIKYU2', 'T_SEIKYU3', 'T_RYOUKIN_XML', 'M_HENKAN_KOMOKU', 'M_KYOKAI_KOMOKU')) {
            $cl = Q "SELECT COLUMN_NAME AS C, DATA_TYPE AS DT FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = @t ORDER BY ORDINAL_POSITION" @{ t = $tn }
            W ("  {0} ({1} 行, {2} 列): {3}" -f $tn, (RowsOf $tn), $cl.Count, ((@($cl | ForEach-Object { T0 $_.C })) -join ', '))
        }
        try {
            $kg = Q "SELECT COUNT(*) AS N, MIN(CONVERT(nvarchar(30), KEN_YMD)) AS A, MAX(CONVERT(nvarchar(30), KEN_YMD)) AS B FROM T_KANJA_G" $null
            W ("  T_KANJA_G の受診日 (KEN_YMD): {0} 〜 {1}  ({2} 行)" -f (T0 $kg[0].A), (T0 $kg[0].B), [long](N0 $kg[0].N))
        } catch { W '  T_KANJA_G の受診日の幅: 読めません (列名が違うようです)' }
        try {
            $kn = Q "SELECT TOP 40 CONVERT(nvarchar(30), KOMOKU_NO) AS K, COUNT(*) AS N FROM T_KEKKA_G GROUP BY CONVERT(nvarchar(30), KOMOKU_NO) ORDER BY 2 DESC" $null
            $kd = Q "SELECT COUNT(DISTINCT CONVERT(nvarchar(30), KOMOKU_NO)) AS D FROM T_KEKKA_G" $null
            W ("  T_KEKKA_G の項目番号 (KOMOKU_NO) の種類: {0}。多い順 40: {1}" -f [long](N0 $kd[0].D), ((@($kn | ForEach-Object { (T0 $_.K) })) -join ' '))
        } catch { W '  T_KEKKA_G の項目番号: 読めません (列名が違うようです)' }
    }
    Sec '--- 8. 健診ナビのフォルダで、名前に 協会・変換・R8・KYOKAI・HENKAN を含むファイル (名前だけ。開きません) ---' {
        foreach ($dir in ($ExeDirs -split ',')) {
            $d = $dir.Trim()
            if (-not (Test-Path $d)) { continue }
            $fs = @(Get-ChildItem -Path $d -Recurse -File -ErrorAction SilentlyContinue | Where-Object { $_.Extension -notmatch '^\.(exe|dll|pdb|xml|config|manifest)$' -and $_.Name -match '協会|けんぽ|変換|R8|R9|KYOKAI|HENKAN|KPNC|MPNC|HLE-' } | Sort-Object FullName | Select-Object -First 80)
            W ("  {0}: {1} 個 (多いときは 80 個まで)" -f $d, $fs.Count)
            foreach ($f in $fs) { W ("    {0}  {1}  {2:N0} バイト" -f $f.LastWriteTime.ToString('yyyy/MM/dd'), $f.FullName.Substring($d.Length), $f.Length) }
        }
    }
}
finally { $conn.Close() }

W ''
W '=== この道具で分からないこと (画面と事務の方に聞くこと) ==='
W '  ・今の提出の手順 (どの画面・どの exe で、どんな名前のファイルが出るか。公式の健診ソフトを通しているか)'
W '  ・受付画面で被扶養者として登録できるか / コースマスタの画面で検査の出し入れができるか / 結果報告書に肥満度の出す・出さないの設定があるか'
W '  ★氏名・住所・番号の中身は出していません。このまま貼って大丈夫です。out\ の CSV 2 つも個人情報は入っていません。'
Save-Out
