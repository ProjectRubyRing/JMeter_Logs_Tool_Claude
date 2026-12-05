# CLI の解析対象と GUI の件数表示・出力カテゴリ選択で共用する定義。
$KnownContainers = @('front', 'back')
$ContainerLabel = @{ front = 'フロントコンテナ (front)'; back = 'バックコンテナ (back)' }

# 1 つの Excel ブックに含める出力内容のカテゴリ定義 (CLI の -Section と GUI の選択画面で共用)
$OutputSections = @(
    [pscustomobject]@{
        Id          = 'core'
        Label       = '基本レポート (エラー・警告)'
        Sheets      = 'サマリー / グラフ / AP・MW エラー・警告 (分析・一覧・マージ前) / 対象ファイル'
        Description = '総合評価・データ品質、期間・集計単位切替グラフ、AP/MW エラー・警告の分析と一覧、対象ファイル一覧を出力します。'
        DefaultCli  = $true
        DefaultGui  = $true
    },
    [pscustomobject]@{
        Id          = 'gc'
        Label       = 'GC 分析'
        Sheets      = 'GC分析 / GC所見 / GCグラフ / GC時系列 / GC一覧 / GC原因別 / GC解説'
        Description = 'mid 配下の gc.log* から JVM 別の評価・所見、停止時間・ヒープ推移の 8 グラフと詳細を出力します (多ファイル時は所要時間増)。'
        DefaultCli  = $false
        DefaultGui  = $true
    },
    [pscustomobject]@{
        Id          = 'task'
        Label       = 'タスク負荷分散'
        Sheets      = 'タスク負荷分散 / タスク負荷グラフ / タスク負荷時間帯 / ECS突合せ / タスク負荷データ'
        Description = 'tracelog・MW access_log から ECS タスク別のリクエスト分散・偏り、1 タスク集中時比較グラフ、ECS 突合せ情報を出力します。'
        DefaultCli  = $true
        DefaultGui  = $true
    },
    [pscustomobject]@{
        Id          = 'mwaccess'
        Label       = 'MW アクセス集計'
        Sheets      = 'MWアクセス集計 / MWアクセス_IP別 / MWアクセス_時間帯別 / MWアクセス_詳細集計'
        Description = 'MW の access_log* を JMeter / ヘルスチェック / 通常リクエストに分類し、区分・IP・時間帯・ステータス別の集計を出力します。'
        DefaultCli  = $true
        DefaultGui  = $true
    },
    [pscustomobject]@{
        Id          = 'sql'
        Label       = 'SQL クエリ'
        Sheets      = 'SQL一覧 / SQL集計'
        Description = 'AP/MW ログから SQL を抽出し、パラメーター (?) を実値置換した実行可能形式の一覧と、同一 SQL ごとの回数集計を出力します。'
        DefaultCli  = $true
        DefaultGui  = $true
    },
    [pscustomobject]@{
        Id          = 'trace'
        Label       = 'tracelog 抽出・XML'
        Sheets      = 'tracelog抽出 / tracelog_XML一覧 / tracelog_XML概要'
        Description = 'tracelog の ApiAuthInterceptor 抽出行と、AP tracelog 内 XML (CA Dump!! 等・<ErrorFlag> 強調) の一覧を出力します。'
        DefaultCli  = $true
        DefaultGui  = $true
    },
    [pscustomobject]@{
        Id          = 'access'
        Label       = 'accesslog 一覧'
        Sheets      = 'accesslog一覧 / accesslog概要 (HTTP 応答状況を含む)'
        Description = 'AP accesslog 内 XML を 1 件 1 行で出力し、<CA_ERRORFLG> 異常を強調表示します。HTTP 4xx/5xx 集計は accesslog概要 (基本レポート選択時はサマリーにも) に出力します。'
        DefaultCli  = $true
        DefaultGui  = $true
    }
)
$KnownSections = @($OutputSections | ForEach-Object { $_.Id })
$SectionById = @{}
foreach ($sec in $OutputSections) { $SectionById[$sec.Id] = $sec }
$archiveRegexOptions = [System.Text.RegularExpressions.RegexOptions]'IgnoreCase, CultureInvariant, Compiled'
$ReZipPath = [regex]::new('(?:^|/)(?<c>front|back)/logs/(?<s>[^/]+)/(?<rest>.+)$', $archiveRegexOptions)
$ReExcludePath = [regex]::new('(?:^|/)mid/(?:[^/]+/)*?perf/', $archiveRegexOptions)
$ReSkipExt = [regex]::new('\.(?:zip|jar|war|ear|class|hprof|png|jpe?g|gif|pdf|bin|exe|dll|so|7z|tar|tgz|bz2|xz|jfr)$', $archiveRegexOptions)

function Get-LogArchiveEntry {
    param([System.IO.Compression.ZipArchiveEntry]$Entry)
    $path = $Entry.FullName.Replace('\', '/')
    $leaf = $path.Substring($path.LastIndexOf('/') + 1)
    if ($leaf.Length -eq 0) { return }
    $excluded = $ReExcludePath.IsMatch($path)
    if (-not $excluded -and $ReSkipExt.IsMatch($path)) { return }

    $container = '-'
    $service = '-'
    $task = '-'
    $kind = 'OT'
    $rest = $path
    $match = $ReZipPath.Match($path)
    if ($match.Success) {
        $container = $match.Groups['c'].Value.ToLowerInvariant()
        $service = $match.Groups['s'].Value
        $rest = $match.Groups['rest'].Value
        $parts = $rest.Split('/')
        if ($parts.Length -eq 1) { $kind = 'AP' }
        elseif ($parts[0] -eq 'mid') {
            $kind = 'MW'
            if ($parts.Length -ge 3) { $task = $parts[1] }
        }
    }
    return [pscustomobject]@{
        ZipPath = $path; Name = $leaf; RelPath = $rest; Container = $container; Service = $service
        Task = $task; Kind = $kind; Size = $Entry.Length; Excluded = $excluded
        Gc = ($kind -eq 'MW' -and $leaf.StartsWith('gc.log', [StringComparison]::OrdinalIgnoreCase))
        TraceAny = ($kind -ne 'OT' -and $leaf.IndexOf('tracelog', [StringComparison]::OrdinalIgnoreCase) -ge 0)
        TraceXml = ($kind -eq 'AP' -and $leaf.IndexOf('tracelog', [StringComparison]::OrdinalIgnoreCase) -ge 0)
        AccessXml = ($kind -eq 'AP' -and $leaf.IndexOf('accesslog', [StringComparison]::OrdinalIgnoreCase) -ge 0)
        MwAccess = ($kind -eq 'MW' -and $leaf.StartsWith('access_log', [StringComparison]::OrdinalIgnoreCase))
    }
}

function Get-ZipLogInventory {
    # GUI の対象選択で表示する、コンテナ・ECS サービスごとのファイル数。
    param([string]$Path)
    $byService = New-Object 'System.Collections.Generic.SortedDictionary[string,object]' ([System.StringComparer]::OrdinalIgnoreCase)
    $perContainer = @{ front = 0; back = 0 }
    $excluded = 0
    $zip = [System.IO.Compression.ZipFile]::OpenRead($Path)
    try {
        foreach ($entry in $zip.Entries) {
            $logEntry = Get-LogArchiveEntry $entry
            if ($null -eq $logEntry) { continue }
            if ($logEntry.Excluded) { $excluded++; continue }
            if ($logEntry.Kind -eq 'OT') { continue }
            $c = $logEntry.Container
            $s = $logEntry.Service
            if (-not $byService.ContainsKey($s)) {
                $byService[$s] = @{
                    Name = $s; front = 0; back = 0; gc_front = 0; gc_back = 0
                    trace_front = 0; trace_back = 0; trace_any_front = 0; trace_any_back = 0
                    access_front = 0; access_back = 0; mwaccess_front = 0; mwaccess_back = 0
                }
            }
            $byService[$s][$c] += 1
            $perContainer[$c] += 1
            if ($logEntry.Gc) { $byService[$s]['gc_' + $c] += 1 }
            if ($logEntry.TraceAny) { $byService[$s]['trace_any_' + $c] += 1 }
            if ($logEntry.TraceXml) { $byService[$s]['trace_' + $c] += 1 }
            if ($logEntry.AccessXml) { $byService[$s]['access_' + $c] += 1 }
            if ($logEntry.MwAccess) { $byService[$s]['mwaccess_' + $c] += 1 }
        }
    }
    finally {
        $zip.Dispose()
    }
    $fi = New-Object System.IO.FileInfo($Path)
    return [pscustomobject]@{
        Path = $fi.FullName; Length = $fi.Length; Stamp = $fi.LastWriteTimeUtc.Ticks
        Services = @($byService.Values); Containers = $perContainer; Excluded = $excluded
    }
}

#region ---------- 一覧 (tracelog_XML一覧 / accesslog一覧) の行数と処理時間の目安 (CLI の -EstimateListTime と GUI で共用) ----------
# 推定のしかた:
#   1. 行数: 対象ファイル (zip 内の tracelog / accesslog) の先頭を最大 $ListSamplePerFile バイト (合計 $ListSampleBudget バイトまで) 読み、
#      「行頭が日時で、XML のタグを含む行」(= 一覧の 1 行になる XML の始まり) の数を数える。
#      読んだバイト数あたりの行数を、ファイル全体の大きさ (zip エントリの展開後のサイズ。.gz は圧縮後のサイズ × $ListGzRatio) に掛けて推定する。
#      ファイルを最後まで読めた場合は実数。
#   2. 時間: 一覧に関する処理時間 = 全行数 × 1 行あたりの解析時間 (対象ファイルの読み込み・XML の読み取り) + 出力行数 × 1 行あたりの出力時間 (一覧への登録・シートへの書き込み)。
#      出力行数 = min(出力上限, 全行数, Excel の上限 $ListExcelMaxRows)。1 行あたりの時間は、前回までの実行で測った値
#      (Invoke-LogAnalysis.ps1 が 1,000 行以上を出力したときに $ListCalibrationFile に保存) を使い、なければ既定値 ($ListDefaultCost) を使う。
#      既定値は PowerShell 7 で測った値。Windows PowerShell 5.1 で実測値がない場合は $ListPs51Factor 倍する (目安。1 の場合は補正しない)。
#   その他のログ (エラー・警告・GC など) の解析時間は含まない。出力上限で変わるのは「出力行数 × 出力時間」の部分のみ。
$ListExcelMaxRows = 1048572          # 一覧シートに出力できる最大行数 (Excel の 1,048,576 行 - タイトル・注記・見出しの 4 行)
$ListLimitCandidates = @(0, 1000000, 500000, 200000, 100000, 50000, 10000)    # 画面で選べる出力上限 (0 = 全件)
$ListSamplePerFile = 524288          # 1 ファイルあたりに読む最大バイト数 (UTF-8 換算)
$ListSampleBudget = 8388608          # 推定のために読む合計の最大バイト数
$ListGzRatio = 8.0                   # .gz の展開後のサイズの目安 (圧縮後のサイズの倍数)
$ListPs51Factor = 1.0                # 実測値がない場合の Windows PowerShell 5.1 の補正 (既定値は PowerShell 7 での測定値。高速化の処理 (C#) を使用する場合、5.1 も同程度)
$ListCalibrationFile = '.list-time-calibration.json'    # 実測値の保存先 (output フォルダー内)
# 既定値 (ミリ秒 / 行。Parse = 全行に掛かる時間、Out = 出力する行に掛かる時間)
#   PowerShell 7.7 (Windows 11) で、高速化の処理 (C#) を使用して、tracelog・accesslog 各 100,000 行 (4 ファイルずつ、XML の項目 9 列 / 6 列) を解析して測った値
#   (同じ条件の Windows PowerShell 5.1 は 0.85～1 倍程度。高速化の処理を使用できない環境では、1 回実行して実測値ができると正確になる)
$ListDefaultCost = @{
    'trace|Expand'  = @{ Parse = 0.36; Out = 0.07 }
    'trace|Raw'     = @{ Parse = 0.33; Out = 0.06 }
    'access|Expand' = @{ Parse = 0.31; Out = 0.06 }
    'access|Raw'    = @{ Parse = 0.31; Out = 0.05 }
}
# 行頭の日時 (Invoke-LogAnalysis.ps1 の $ReTs と同じ形式: 先頭のレベル表記・日付なしの時刻のみも含む)
$ReListLineTime = [regex]::new('^[\s\[]{0,3}(?:[A-Za-z]{3,8}\s*\]?:?\s+\[?)?(?:\d{4}[-/]\d{1,2}[-/]\d{1,2}[T\s]\d{1,2}:\d{2}:\d{2}|\d{1,2}[-\s][A-Za-z]{3}[-\s]\d{4}\s\d{1,2}:\d{2}:\d{2}|\d{2}:\d{2}:\d{2}(?=[\s\].,]))', $archiveRegexOptions)
# XML の開始タグ (直前が英数字・. の < は List<String> などの型引数として数えない)
$ReListXmlTag = [regex]::new('(?<![\w.$])<(?:[A-Za-z_][\w.:-]*[\s/>]|\?xml\s)', $archiveRegexOptions)

function Get-ListFileSamples {
    # 対象ファイル (ZipArchiveEntry の配列) の先頭を読み、ファイルごとに 読んだバイト数・一覧の行数 を数える
    #   戻り値 (ファイルごと): FullName / Size (展開後の大きさの目安) / ReadBytes (読んだバイト数) / Rows (読んだ範囲の行数) / Eof (最後まで読めたか)
    #   バイト数はファイルから実際に読んだ数 (行の区切りまで。CRLF・UTF-8 以外の文字コード (shift_jis など) のログでも、ファイルの大きさと同じ単位で数える)。
    #   行は UTF-8 として読む (判定に使う日時・タグは ASCII のため、文字コードが異なっても行の数え方は変わらない)
    param([object[]]$Entries)
    $budget = [long]$ListSampleBudget
    $utf8 = New-Object System.Text.UTF8Encoding($false)
    $result = New-Object System.Collections.Generic.List[object]
    foreach ($e in $Entries) {
        $size = [double]$e.Length
        $isGz = $e.FullName.EndsWith('.gz', [StringComparison]::OrdinalIgnoreCase)
        if ($isGz) { $size = $size * $ListGzRatio }
        $readBytes = [long]0; $rows = [long]0; $eof = $false
        if ($budget -gt 0) {
            $limit = [int][Math]::Min([long]$ListSamplePerFile, $budget)
            $stream = $null
            try {
                $stream = $e.Open()
                if ($isGz) { $stream = New-Object System.IO.Compression.GZipStream($stream, [System.IO.Compression.CompressionMode]::Decompress) }
                $buf = [byte[]]::new($limit)
                $total = 0
                while ($total -lt $limit) {
                    $n = $stream.Read($buf, $total, $limit - $total)
                    if ($n -le 0) { $eof = $true; break }
                    $total += $n
                }
                if (-not $eof -and $stream.ReadByte() -lt 0) { $eof = $true }      # ちょうど上限の大きさのファイル
                $used = $total
                if (-not $eof) {
                    # 途中まで読んだ場合は、最後の改行までを数える (改行のない長い行は、読んだ範囲を 1 行として数える)
                    $lf = [Array]::LastIndexOf($buf, [byte]10, $total - 1)
                    if ($lf -ge 0) { $used = $lf + 1 }
                }
                $text = $utf8.GetString($buf, 0, $used)
                if ($text.Length -gt 0 -and $text[0] -eq [char]0xFEFF) { $text = $text.Substring(1) }     # BOM
                foreach ($line in $text.Split([char]10)) {
                    if ($line.IndexOf([char]'<') -ge 0 -and $ReListLineTime.IsMatch($line) -and $ReListXmlTag.IsMatch($line)) { $rows++ }
                }
                $readBytes = $used
            }
            catch { $eof = $false }
            finally { if ($null -ne $stream) { $stream.Dispose() } }
            $budget -= $readBytes
        }
        $result.Add([pscustomobject]@{ FullName = $e.FullName; Size = $size; ReadBytes = $readBytes; Rows = $rows; Eof = $eof })
    }
    return $result.ToArray()
}

function Measure-ListRows {
    # ファイルごとの読み取り結果 (Get-ListFileSamples) から、一覧の全行数を推定する
    #   最後まで読めたファイルは実数、途中まで・読めなかったファイルは読んだ部分の行の密度 (行数 / バイト数) × ファイルの大きさ
    #   (対象のファイルをどれも途中までしか読めなかった場合は $FallbackDensity を使う)
    #   戻り値: Rows (推定行数) / Files / Bytes / Exact (すべて最後まで読めたか) / Density
    param([object[]]$Samples, [double]$FallbackDensity = -1)
    $exactRows = [long]0; $sampledChars = [long]0; $sampledRows = [long]0; $restSize = [double]0; $totalSize = [double]0; $allExact = $true
    foreach ($s in $Samples) {
        $totalSize += $s.Size
        if ($s.Eof) { $exactRows += $s.Rows; continue }
        $allExact = $false
        $sampledChars += $s.ReadBytes; $sampledRows += $s.Rows
        $restSize += $s.Size
    }
    $density = 0.0
    if ($sampledChars -gt 0) { $density = $sampledRows / [double]$sampledChars }
    elseif ($FallbackDensity -ge 0) { $density = $FallbackDensity }
    $est = [double]$exactRows + $density * $restSize
    return [pscustomobject]@{ Rows = [long][Math]::Round($est); Files = @($Samples).Length; Bytes = [long]$totalSize; Exact = $allExact; Density = $density }
}

function Get-ListSampleStats {
    # 対象ファイル (ZipArchiveEntry の配列) の一覧の行数を推定する (Get-ListFileSamples + Measure-ListRows)
    param([object[]]$Entries)
    return (Measure-ListRows (Get-ListFileSamples $Entries))
}

function Get-ZipListSamples {
    # zip ファイル内の AP の tracelog / accesslog を読み取り、コンテナ・ECS サービス別に集計できる形で返す (GUI 用)
    #   戻り値: Kind (trace / access) / Container / Service / Sample (Get-ListFileSamples の 1 件) の配列
    param([string]$Path)
    $zipFile = [System.IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $targets = New-Object System.Collections.Generic.List[object]
        foreach ($entry in $zipFile.Entries) {
            $le = Get-LogArchiveEntry $entry
            if ($null -eq $le -or $le.Excluded) { continue }
            if ($le.TraceXml) { $targets.Add(@('trace', $le, $entry)) }
            elseif ($le.AccessXml) { $targets.Add(@('access', $le, $entry)) }
        }
        $samples = Get-ListFileSamples @($targets | ForEach-Object { $_[2] })
        $result = New-Object System.Collections.Generic.List[object]
        for ($i = 0; $i -lt $targets.Count; $i++) {
            $result.Add([pscustomobject]@{ Kind = $targets[$i][0]; Container = $targets[$i][1].Container; Service = $targets[$i][1].Service; Sample = $samples[$i] })
        }
        return $result.ToArray()
    }
    finally { $zipFile.Dispose() }
}

function Get-ListCalibrationPath {
    # 実測値の保存先 (既定: スクリプトと同じフォルダーの output フォルダー)
    param([string]$ToolRoot, [string]$Path = '')
    if ($Path) { return $Path }
    return (Join-Path (Join-Path $ToolRoot 'output') $ListCalibrationFile)
}

function Read-ListCalibration {
    # 実測値を読む (ない・読めない場合は空の表)。キー: 'trace|Expand' など → @{ Parse; Out; Rows; Measured; PsVersion }
    param([string]$Path)
    $result = @{}
    if (-not $Path -or -not [IO.File]::Exists($Path)) { return $result }
    try {
        $obj = [IO.File]::ReadAllText($Path, [Text.Encoding]::UTF8) | ConvertFrom-Json
        foreach ($p in $obj.PSObject.Properties) {
            $v = $p.Value
            $result[$p.Name] = @{ Parse = [double]$v.Parse; Out = [double]$v.Out; Rows = [long]$v.Rows; Measured = [string]$v.Measured; PsVersion = [string]$v.PsVersion }
        }
    }
    catch { return @{} }
    return $result
}

function Save-ListCalibration {
    # 実測値を保存する (同じキーは上書き)。保存できない場合は何もしない
    param([string]$Path, [string]$Key, [double]$ParseMs, [double]$OutMs, [long]$Rows)
    if (-not $Path) { return }
    try {
        $all = Read-ListCalibration $Path
        $all[$Key] = @{ Parse = [Math]::Round($ParseMs, 4); Out = [Math]::Round($OutMs, 4); Rows = $Rows; Measured = (Get-Date).ToString('yyyy/MM/dd HH:mm'); PsVersion = $PSVersionTable.PSVersion.ToString() }
        $ordered = [ordered]@{}
        foreach ($k in @($all.Keys | Sort-Object)) { $ordered[$k] = [pscustomobject]$all[$k] }
        $dir = [IO.Path]::GetDirectoryName($Path)
        if ($dir -and -not [IO.Directory]::Exists($dir)) { [void][IO.Directory]::CreateDirectory($dir) }
        [IO.File]::WriteAllText($Path, ([pscustomobject]$ordered | ConvertTo-Json -Depth 3), (New-Object System.Text.UTF8Encoding($false)))
    }
    catch { }
}

function Format-ListSeconds {
    # 秒数の表示 (例: 約 45 秒 / 約 3 分 10 秒 / 約 12 分 / 約 1 時間 5 分)
    #   分・時間は丸めた後の値で桁を繰り上げる (3,590 秒 → 約 1 時間 0 分。「約 60 分」「約 1 時間 60 分」にしない)
    param([double]$Seconds)
    if ($Seconds -lt 1) { return '1 秒未満' }
    $s = [long][Math]::Round($Seconds)
    if ($s -lt 60) { return ('約 {0} 秒' -f $s) }
    if ($s -lt 600) {
        $m = [long][Math]::Floor($s / 60); $r = $s - $m * 60
        if ($r -eq 0) { return ('約 {0} 分' -f $m) }
        return ('約 {0} 分 {1} 秒' -f $m, $r)
    }
    $totalMin = [long][Math]::Round($s / 60.0)
    if ($totalMin -lt 60) { return ('約 {0} 分' -f $totalMin) }
    $h = [long][Math]::Floor($totalMin / 60); $m = $totalMin - $h * 60
    return ('約 {0} 時間 {1} 分' -f $h, $m)
}

function Get-ListTimeEstimate {
    # 出力上限の候補ごとの、出力行数と処理時間の目安
    #   Kind: trace / access ／ Mode: Expand / Raw ／ Rows: 推定の全行数 ／ Calibration: Read-ListCalibration の結果
    #   戻り値: Basis (時間の根拠の説明) と Items (Limit / OutRows / Seconds / OverExcel / Text の配列)
    param([string]$Kind, [string]$Mode, [long]$Rows, $Calibration, [long[]]$Candidates = $ListLimitCandidates)
    $key = $Kind + '|' + $Mode
    $cost = $null
    if ($null -ne $Calibration -and $Calibration.ContainsKey($key)) {
        $c = $Calibration[$key]
        $cost = @{ Parse = $c.Parse; Out = $c.Out }
        $basis = ('{0} に実測した 1 行あたりの時間 (解析 {1:N3} ms + 出力 {2:N3} ms、{3:N0} 行、PowerShell {4})' -f $c.Measured, $c.Parse, $c.Out, $c.Rows, $c.PsVersion)
    }
    else {
        $d = $ListDefaultCost[$key]
        $f = 1.0
        $basis = ('既定値 (1 行あたり 解析 {0:N3} ms + 出力 {1:N3} ms。PowerShell 7 での測定値。まだこの PC で実測していません)' -f $d.Parse, $d.Out)
        if ($PSVersionTable.PSVersion.Major -lt 6 -and $ListPs51Factor -ne 1.0) {
            $f = $ListPs51Factor
            $basis = ('既定値 (1 行あたり 解析 {0:N3} ms + 出力 {1:N3} ms を、Windows PowerShell 5.1 向けに {2} 倍。まだこの PC で実測していません)' -f $d.Parse, $d.Out, $f)
        }
        $cost = @{ Parse = $d.Parse * $f; Out = $d.Out * $f }
    }
    $items = New-Object System.Collections.Generic.List[object]
    foreach ($lim in $Candidates) {
        if ($lim -gt 0 -and $lim -ge $Rows -and $items.Count -gt 0) { continue }    # 全行数以上の上限は「全件」と同じため省く
        $cap = [long]$ListExcelMaxRows
        if ($lim -gt 0) { $cap = [Math]::Min($cap, [long]$lim) }
        $out = [Math]::Min($Rows, $cap)
        $sec = ($Rows * $cost.Parse + $out * $cost.Out) / 1000.0
        $over = ($lim -eq 0 -and $Rows -gt $ListExcelMaxRows)
        if ($lim -eq 0) {
            $label = ('全件 (約 {0:N0} 行)' -f $Rows)
            if ($over) { $label = ('全件 (約 {0:N0} 行 → Excel の上限 {1:N0} 行で打ち切り)' -f $Rows, $ListExcelMaxRows) }
        }
        else { $label = ('{0:N0} 行まで' -f $lim) }
        $items.Add([pscustomobject]@{ Limit = [long]$lim; OutRows = [long]$out; Seconds = $sec; OverExcel = $over; Text = ('{0} … {1}' -f $label, (Format-ListSeconds $sec)) })
    }
    return [pscustomobject]@{ Basis = $basis; Items = $items.ToArray(); Rows = $Rows }
}

#endregion
