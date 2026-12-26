# CLI の解析対象と GUI の件数表示・出力カテゴリ選択で共用する定義。
$KnownContainers = @('front', 'back')
$ContainerLabel = @{ front = 'フロントコンテナ (front)'; back = 'バックコンテナ (back)' }

# 画面の列順と、ログ内のサービス名に対応する構成の既定値。実行ごとに独立した辞書を作る。
$ReportServiceLabels = [ordered]@{
    'intra-api' = 'イントラAPI'; 'sf-api' = 'Salesforce API'
    'inter-api' = 'インターネットAPI'; 'intra-web' = 'イントラWEB'
}
$ReportFieldLabels = [ordered]@{
    Placement = 'ECS タスク配置戦略'; Algorithm = 'ALB ターゲットグループ'
    Java = 'Java'; HeapOptions = 'ヒープの指定方法'
    Proxy = 'RDS Proxy'; Engine = 'DB エンジン'; GlobalDatabase = 'グローバルデータベース'
    Primary = 'プライマリ (リージョン・構成)'; Secondary = 'セカンダリ (リージョン・構成)'
}

function New-ReportConfiguration {
    $config = [ordered]@{
        Placement = 'AZ タスクバランシング'; Algorithm = 'ラウンドロビン'
        Java = 'Red Hat build of OpenJDK 21'; HeapOptions = '-Xms / -Xmx を指定、-XX:MaxRAMPercentage は使用しない'
        Proxy = 'アプリDB・インフラDBで同じ Proxy エンドポイントを使用'
        Engine = 'Aurora Serverless v2 (MySQL 8.4.7 互換)'; GlobalDatabase = '利用する'
        Primary = 'ap-northeast-1  リーダー (AZ1)、ライター (AZ3)、リーダー (AZ4)'
        Secondary = 'ap-northeast-3  リーダー'
        Services = [ordered]@{}
    }
    foreach ($id in $ReportServiceLabels.Keys) {
        if ($id -in 'intra-api', 'sf-api') {
            $units = 8192; $mib = 20480; $cpu = 3.711; $gib = 8; $heap = 5460
        }
        else {
            $units = 4096; $mib = 16384; $cpu = 0.996; $gib = 6; $heap = 4096
        }
        $svc = [ordered]@{ Name = $id; CpuUnits = $units; MemoryMiB = $mib }
        foreach ($side in $KnownContainers) {
            $svc[$side] = [ordered]@{ VCpu = $cpu; MemoryGiB = $gib; InitMiB = $heap; MaxMiB = $heap }
        }
        $config.Services[$id] = $svc
    }
    return $config
}

function ConvertTo-ReportNumber {
    param($Value, [string]$Label, [switch]$Fraction)
    $text = ([string]$Value).Trim()
    if ($Fraction) {
        $n = 0.0
        if ([double]::TryParse($text, [Globalization.NumberStyles]::AllowDecimalPoint, [Globalization.CultureInfo]::InvariantCulture, [ref]$n) -and
            $n -gt 0 -and $n -le [int]::MaxValue) { return $n }
        throw "$Label は正の数値で入力してください (小数点は .)。"
    }
    $n = 0
    if ([int]::TryParse($text, [Globalization.NumberStyles]::None, [Globalization.CultureInfo]::InvariantCulture, [ref]$n) -and $n -gt 0) { return $n }
    throw "$Label は正の整数で入力してください。"
}

function Resolve-ReportConfiguration {
    # GUI・CLI とも同じ検証を通す。呼び出し元の辞書は変更しない。
    param([System.Collections.IDictionary]$Config)
    $result = New-ReportConfiguration
    if ($null -eq $Config) { return $result }
    foreach ($key in $ReportFieldLabels.Keys) {
        if (-not $Config.Contains($key)) { continue }
        $text = ([string]$Config[$key]).Trim()
        if (-not $text -or $text.Length -gt 256 -or $text -match '[\x00-\x1F]') {
            throw "$($ReportFieldLabels[$key]) は 1 ～ 256 文字の 1 行で入力してください。"
        }
        $result[$key] = $text
    }
    $inServices = if ($Config.Contains('Services')) { $Config['Services'] } else { $null }
    $names = @{}
    foreach ($id in $ReportServiceLabels.Keys) {
        $svc = $result.Services[$id]
        $inputSvc = if ($inServices -is [System.Collections.IDictionary] -and $inServices.Contains($id)) { $inServices[$id] } else { $null }
        if ($null -eq $inputSvc) {
            $names[$svc.Name] = $true
            continue
        }
        if ($inputSvc -isnot [System.Collections.IDictionary]) {
            throw "$($ReportServiceLabels[$id]) のサービス設定が辞書形式ではありません。"
        }
        $rawName = if ($inputSvc.Contains('Name')) { [string]$inputSvc['Name'] } else { $svc.Name }
        $name = $rawName.Trim()
        if (-not $name -or $name.Length -gt 255 -or $name -match '[/\\|\x00-\x1F]' -or $names.ContainsKey($name)) {
            throw "$($ReportServiceLabels[$id]) のログ内サービス名を確認してください。空欄・重複・記号 (/ \ |)・制御文字・255 文字超は指定できません。"
        }
        $names[$name] = $true
        $svc.Name = $name
        if ($inputSvc.Contains('CpuUnits')) { $svc.CpuUnits = ConvertTo-ReportNumber $inputSvc['CpuUnits'] "$name のタスク CPU (ユニット)" }
        if ($inputSvc.Contains('MemoryMiB')) { $svc.MemoryMiB = ConvertTo-ReportNumber $inputSvc['MemoryMiB'] "$name のタスクメモリ (MiB)" }
        foreach ($side in $KnownContainers) {
            if (-not $inputSvc.Contains($side)) { continue }
            $label = "$name / $side"
            $src = $inputSvc[$side]
            if ($src -isnot [System.Collections.IDictionary]) { throw "$label のコンテナ設定が辞書形式ではありません。" }
            $dst = $svc[$side]
            if ($src.Contains('VCpu')) { $dst.VCpu = ConvertTo-ReportNumber $src['VCpu'] "$label の vCPU" -Fraction }
            if ($src.Contains('MemoryGiB')) { $dst.MemoryGiB = ConvertTo-ReportNumber $src['MemoryGiB'] "$label のメモリ (GiB)" -Fraction }
            if ($src.Contains('InitMiB')) { $dst.InitMiB = ConvertTo-ReportNumber $src['InitMiB'] "$label の INIT (MiB)" }
            if ($src.Contains('MaxMiB')) { $dst.MaxMiB = ConvertTo-ReportNumber $src['MaxMiB'] "$label の MAX (MiB)" }
            if ($dst.InitMiB -gt $dst.MaxMiB) { throw "$label の INIT は MAX 以下にしてください。" }
            if ($dst.MaxMiB -gt $dst.MemoryGiB * 1024) { throw "$label の MAX がコンテナメモリを超えています。" }
        }
    }
    return $result
}

# 1 つの Excel ブックに含める出力内容のカテゴリ定義 (CLI の -Section と GUI の選択画面で共用)
$OutputSections = @(
    [pscustomobject]@{
        Id          = 'core'
        Label       = '基本レポート (エラー・警告)'
        Sheets      = 'サマリー / グラフ / AP・MW エラー・警告 (分析・一覧・マージ前) / 対象ファイル'
        Description = '総合評価・データ品質、発生件数のグラフ (集計単位を切り替え可)、AP/MW エラー・警告の分析と一覧、対象ファイル一覧を出力します。'
        DefaultCli  = $true
        DefaultGui  = $true
    },
    [pscustomobject]@{
        Id          = 'gc'
        Label       = 'GC 分析'
        Sheets      = 'GC分析 / GC所見 / GC考察 / GCグラフ / GC時系列 / GC停止分析 / GC停止上位 / GC一覧 / GC原因別 / GC解説'
        Description = 'mid 配下の gc.log* から JVM 別の評価・所見、停止時間・ヒープ推移などの 10 グラフと詳細 (GC考察) を出力します (ファイルが多いと時間がかかります)。'
        DefaultCli  = $false
        DefaultGui  = $true
    },
    [pscustomobject]@{
        Id          = 'task'
        Label       = 'タスク負荷分散'
        Sheets      = 'タスク負荷分散 / タスク負荷グラフ / タスク負荷時間帯 / ECS突合せ / タスク負荷データ'
        Description = 'tracelog・MW access_log から、ECS タスク別のリクエストの分散・偏りと、1 タスクに集中した場合との比較グラフ、ECS メトリクスとの突合せ情報を出力します。'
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
        Description = 'AP/MW ログの SQL 一覧と同一 SQL ごとの回数を出力します。置換済の行は実値を表示します。未置換の行は ? が残るため、そのまま実行できません。'
        DefaultCli  = $true
        DefaultGui  = $true
    },
    [pscustomobject]@{
        Id          = 'trace'
        Label       = 'tracelog 抽出・XML'
        Sheets      = 'tracelog抽出 / tracelog_XML一覧 / tracelog_XML概要'
        Description = 'ApiAuthInterceptor の抽出行と、ErrorFlag が異常な XML の一覧を出力します。概要は正常な行を含む全件を集計します。'
        DefaultCli  = $true
        DefaultGui  = $true
    },
    [pscustomobject]@{
        Id          = 'access'
        Label       = 'accesslog 一覧'
        Sheets      = 'accesslog一覧 / accesslog概要 (HTTP 応答状況を含む)'
        Description = 'CA_ERRORFLG が異常な XML を一覧に出力します。HTTP 応答は正常な行も含めて集計し、accesslog概要に表示します。'
        DefaultCli  = $true
        DefaultGui  = $true
    },
    [pscustomobject]@{
        Id          = 'heapleak'
        Label       = 'メモリリーク調査'
        Sheets      = 'メモリリーク調査'
        Description = 'perf の jcmd ヒストグラム・HPROF を、同じサービス・コンテナ・タスクごとに前後で比較します (既定では実行しません)。前後の採取条件が同じかは、手動で確認してください。'
        DefaultCli  = $false
        DefaultGui  = $false
    }
)
$KnownSections = @($OutputSections | ForEach-Object { $_.Id })
$SectionById = @{}
foreach ($sec in $OutputSections) { $SectionById[$sec.Id] = $sec }
$archiveRegexOptions = [System.Text.RegularExpressions.RegexOptions]'IgnoreCase, CultureInvariant, Compiled'
$ReZipPath = [regex]::new('(?:^|/)(?<c>front|back)/logs/(?<s>[^/]+)/(?<rest>.+)$', $archiveRegexOptions)
$ReExcludePath = [regex]::new('(?:^|/)mid/(?:[^/]+/)*?perf/', $archiveRegexOptions)
$ReSkipExt = [regex]::new('\.(?:zip|jar|war|ear|class|hprof(?:\.gz)?|png|jpe?g|gif|pdf|bin|exe|dll|so|7z|tar|tgz|bz2|xz|jfr)$', $archiveRegexOptions)
$ReHeapLeaf = [regex]::new('\.hprof(?:\.gz)?$|^(?=.*(?:^|[^a-z])(?:heap|class_histogram|histogram|histo)(?:$|[^a-z])).+\.txt$', $archiveRegexOptions)
$ReUnsafeZipPath = [regex]::new('(?:^|/)(?:\.{1,2})(?:/|$)|//|[\x00-\x1F\x7F]', $archiveRegexOptions)
$ReHeapRelPath = [regex]::new('^mid/(?!current/)[^/]+/perf/(?:leak/)?[^/]+$', $archiveRegexOptions)

function Get-LogArchiveEntry {
    param([System.IO.Compression.ZipArchiveEntry]$Entry)
    $path = $Entry.FullName.Replace('\', '/')
    $leaf = $path.Substring($path.LastIndexOf('/') + 1)
    if ($leaf.Length -eq 0) { return }
    $excluded = $ReExcludePath.IsMatch($path)
    $match = $ReZipPath.Match($path)
    $heapLeak = $false
    if ($excluded -and $ReHeapLeaf.IsMatch($leaf)) {
        # No traversal or empty segments. ZIP names are interpreted as logical paths only.
        if (-not $ReUnsafeZipPath.IsMatch($path) -and
                $match.Success -and $ReHeapRelPath.IsMatch($match.Groups['rest'].Value)) {
            $heapLeak = $true
        }
    }
    if (-not $excluded -and $ReSkipExt.IsMatch($path)) { return }

    $container = '-'
    $service = '-'
    $task = '-'
    $kind = 'OT'
    $rest = $path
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
        Task = $task; Kind = $kind; Size = $Entry.Length; Excluded = $excluded; HeapLeak = $heapLeak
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
    $heapPerContainer = @{ front = 0; back = 0 }
    $excluded = 0
    $zip = [System.IO.Compression.ZipFile]::OpenRead($Path)
    try {
        foreach ($entry in $zip.Entries) {
            $logEntry = Get-LogArchiveEntry $entry
            if ($null -eq $logEntry) { continue }
            if ($logEntry.Excluded) {
                $excluded++
                if (-not $logEntry.HeapLeak) { continue }
            }
            if ($logEntry.Kind -eq 'OT') { continue }
            $c = $logEntry.Container
            $s = $logEntry.Service
            if (-not $byService.ContainsKey($s)) {
                $byService[$s] = @{
                    Name = $s; front = 0; back = 0; gc_front = 0; gc_back = 0
                    trace_front = 0; trace_back = 0; trace_any_front = 0; trace_any_back = 0
                    access_front = 0; access_back = 0; mwaccess_front = 0; mwaccess_back = 0
                    heapleak_front = 0; heapleak_back = 0
                }
            }
            if ($logEntry.HeapLeak) {
                $byService[$s]['heapleak_' + $c] += 1
                $heapPerContainer[$c] += 1
                continue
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
        Services = @($byService.Values); Containers = $perContainer; HeapContainers = $heapPerContainer; Excluded = $excluded
    }
}

#region ---------- パス正規化 (衝突検査・共用) ----------

$script:PathCmp = [System.StringComparison]::OrdinalIgnoreCase
if ($PSVersionTable.PSVersion.Major -ge 6 -and -not $IsWindows) { $script:PathCmp = [System.StringComparison]::Ordinal }

function Resolve-PsFullPath {
    # 相対パスは [Environment]::CurrentDirectory ではなく PowerShell の現在位置 ($PWD) を基準に解決する
    param([string]$Path)
    if ([string]::IsNullOrEmpty($Path)) { return $Path }
    try {
        if (-not [System.IO.Path]::IsPathRooted($Path) -and $null -ne $ExecutionContext) {
            return $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
        }
    } catch { }
    return [System.IO.Path]::GetFullPath($Path)
}

function Get-NormalizedFilePath {
    # パスをフルパスへ正規化し、比較用に末尾の区切り記号を除く (ルート C:\ 等は維持する)
    param([string]$Path)
    $full = Resolve-PsFullPath $Path
    $root = [System.IO.Path]::GetPathRoot($full)
    if ($null -ne $root -and $full.Length -gt $root.Length) {
        return $full.TrimEnd('\', '/')
    }
    return $full
}

function Test-SameFilePath {
    param([string]$PathA, [string]$PathB)
    if ([string]::IsNullOrEmpty($PathA) -or [string]::IsNullOrEmpty($PathB)) { return $false }
    return [string]::Equals((Get-NormalizedFilePath $PathA), (Get-NormalizedFilePath $PathB), $script:PathCmp)
}

function Resolve-XmlModeName {
    # XML 出力形式の表記を正準形 (Expand / Raw) にそろえる
    param([string]$Mode)
    if ($Mode -ieq 'Expand') { return 'Expand' }
    if ($Mode -ieq 'Raw') { return 'Raw' }
    return $Mode
}

#endregion

#region ---------- 一覧 (tracelog_XML一覧 / accesslog一覧) の行数と処理時間の目安 (CLI の -EstimateListTime と GUI で共用) ----------
# 推定のしかた:
#   1. 候補行数: 対象ファイル (zip 内の tracelog / accesslog) の先頭を 1 ファイルあたり最大 $ListSamplePerFile バイト
#      (合計 $ListSampleBudget バイトまで。ストリームから実際に読んだバイト数 (展開後、.gz の EOF 確認 1 バイトを含む) で管理し、予算を超えない) 読み、
#      「行頭が日時で、同じ行に XML の開始タグを含む行」(= 一覧の候補行) の数を数える。
#      最後まで読めたファイル (Eof) はその候補行数をそのまま足し、途中まで・未読のファイルは読んだ範囲の展開後バイトあたりの密度 × ファイルの大きさ
#      (zip エントリの展開後のサイズ。.gz の未読・途中ファイルは圧縮後のサイズ × $ListGzRatio を仮定) で推定する。
#      ※ 先頭に日時がない XML、開始タグが継続行にある XML、対象期間 (開始時刻 ～ 終了時刻) による絞り込みは反映しないため、
#         全ファイルを末尾まで走査できた場合も、本解析後の最終出力行数とは異なり得る。
#   2. 時間: 一覧に関する処理時間 = 全候補行数 × 1 行あたりの解析時間 (対象ファイルの読み込み・XML の読み取り) + 出力行数 × 1 行あたりの出力時間 (一覧への登録・シートへの書き込み)。
#      出力行数 = min(出力上限, 全候補行数, Excel の上限 $ListExcelMaxRows)。1 行あたりの時間は、前回までの実行で測った値
#      (Invoke-LogAnalysis.ps1 が 1,000 行以上を出力したときに $ListCalibrationFile に保存) を使い、なければ既定値 ($ListDefaultCost) を使う。
#      既定値は PowerShell 7 と Windows PowerShell 5.1 で測った値。5.1 で実測値がない場合は $ListPs51Factor 倍する (目安。1 の場合は補正しない)。
#   その他のログ (エラー・警告・GC など) の解析時間は含まない。出力上限で変わるのは「出力行数 × 出力時間」の部分のみ。
$ListExcelMaxRows = 1048572          # 一覧シートに出力できる最大行数 (Excel の 1,048,576 行 - タイトル・注記・見出しの 4 行)
$ListLimitCandidates = @(0, 1000000, 500000, 200000, 100000, 50000, 10000)    # 画面で選べる出力上限 (0 = 全件)
$ListSamplePerFile = 524288          # 1 ファイルあたりにストリームから読む最大バイト数 (展開後)
$ListSampleBudget = 8388608          # 推定のためにストリームから読む合計の最大バイト数 (展開後、EOF 確認の 1 バイトを含む)
$ListGzRatio = 8.0                   # .gz の展開後のサイズの目安 (圧縮後のサイズの倍数)
$ListPs51Factor = 1.0                # 実測値がない場合の Windows PowerShell 5.1 の補正 (高速化の処理 (C#) を使用する場合は PowerShell 7 と同程度のため補正しない)
$ListCalibrationFile = '.list-time-calibration.json'    # 実測値の保存先 (output フォルダー内)
$ListCalibrationLockTimeoutMs = 5000 # 校正ファイル保存時のロック待機上限 (ミリ秒)
# 既定値 (ミリ秒 / 行。Parse = 全行に掛かる時間、Out = 出力する行に掛かる時間)
#   高速化の処理 (C#) を使用して、tracelog・accesslog 各 100,000 行 (4 ファイルずつ、XML の項目 9 個 / 6 個、うち 2 割がフラグ異常) を解析し、
#   PowerShell 7.7 と Windows PowerShell 5.1 (Windows 11) で測った値の大きいほうを切り上げたもの
#   (高速化の処理を使用できない環境では 10 倍以上かかる。1 回実行して実測値ができると正確になる)
$ListDefaultCost = @{
    'trace|Expand'  = @{ Parse = 0.03; Out = 0.07 }
    'trace|Raw'     = @{ Parse = 0.03; Out = 0.05 }
    'access|Expand' = @{ Parse = 0.02; Out = 0.04 }
    'access|Raw'    = @{ Parse = 0.02; Out = 0.04 }
}
# 行頭の日時 (Invoke-LogAnalysis.ps1 の $ReTs と同じ形式: 先頭のレベル表記・日付なしの時刻のみも含む)
$ReListLineTime = [regex]::new('^[\s\[]{0,3}(?:[A-Za-z]{3,8}\s*\]?:?\s+\[?)?(?:[0-9]{4}[-/][0-9]{1,2}[-/][0-9]{1,2}[T\s][0-9]{1,2}:[0-9]{2}:[0-9]{2}|[0-9]{1,2}[-\s][A-Za-z]{3}[-\s][0-9]{4}\s[0-9]{1,2}:[0-9]{2}:[0-9]{2}|[0-9]{2}:[0-9]{2}:[0-9]{2}(?=[\s\].,]))', $archiveRegexOptions)
# XML の開始タグ (直前が英数字・. の < は List<String> などの型引数として数えない)
$ReListXmlTag = [regex]::new('(?<![\w.$])<(?:[A-Za-z_][\w.:-]*[\s/>]|\?xml\s)', $archiveRegexOptions)

# 一覧に出力する行 (ErrorFlag / CA_ERRORFLG が 0 ではない行) の判定。Invoke-LogAnalysis.ps1 の $ReFlagZero / $FlagNormalWords (Test-IsFlagError) と同じ定義
#   (空・0 を表す十進数・false / none / normal / ok / - は正常、それ以外は異常。改行区切りではなく 1 行内に複数回現れる場合は、どれか 1 つでも異常なら異常)
$ListFlagNormalWords = @('false', 'none', 'normal', 'ok', '-')
$ReListFlagZero = [regex]::new('^[+-]?0+(?:\.0+)?\z', [System.Text.RegularExpressions.RegexOptions]::CultureInvariant)
$ListFlagTags = @{ trace = 'ErrorFlag'; access = 'CA_ERRORFLG' }    # 種類ごとの、一覧の出力条件に使うタグ
$ReListFlagCache = @{}

function Get-ListFlagRegex {
    # 指定したタグ (ErrorFlag / CA_ERRORFLG。空の場合は両方) の値を取り出す正規表現 (値は v / cd のグループ。XML コメントはスキップ)
    param([string]$Tag)
    $key = $Tag
    if ($ReListFlagCache.ContainsKey($key)) { return $ReListFlagCache[$key] }
    $names = 'ErrorFlag|CA_ERRORFLG'
    if ($Tag) { $names = [regex]::Escape($Tag) }
    $re = [regex]::new(('<!--.*?-->|<(?<tn>(?:[A-Za-z_][\w.-]*:)?(?:{0}))(?:\s[^<>]*)?>(?:\s*<!\[CDATA\[(?<cd>.*?)\]\]>\s*|(?<v>[^<>]*))</\k<tn>\s*>' -f $names), $archiveRegexOptions)
    $ReListFlagCache[$key] = $re
    return $re
}

function Test-ListLineFlagError {
    # 候補行 (1 行) の ErrorFlag / CA_ERRORFLG が正常値以外 (一覧に出力する行) か。タグがない・値が空の行は 0 と同じ扱い (出力しない)
    param([string]$Line, [regex]$Regex)
    foreach ($m in $Regex.Matches($Line)) {
        if (-not $m.Groups['tn'].Success) { continue }
        if ($m.Groups['cd'].Success) {
            $v = $m.Groups['cd'].Value
        } else {
            $v = $m.Groups['v'].Value
            if ($v.IndexOf('&') -ge 0) { $v = [System.Net.WebUtility]::HtmlDecode($v) }
        }
        $p = $v.Trim()
        if ($p.Length -eq 0) { continue }
        if ($ReListFlagZero.IsMatch($p)) { continue }
        if ($ListFlagNormalWords -icontains $p) { continue }
        return $true
    }
    return $false
}

function Get-ListFileSamples {
    # 対象ファイル (ZipArchiveEntry の配列) の先頭を読み、ファイルごとに 読んだバイト数・候補行数を数える。
    # 読取予算の契約:
    #   - StreamBytes: ストリームから実際に取り出したバイト数 (展開後。.gz の EOF 確認 1 バイトを含む)。
    #   - ReadBytes  : 密度推定に採用した完全な行のバイト数 (途中終了時は最後の LF まで。改行がない場合は読んだ範囲全体)。
    #   - 1 ファイルあたりの StreamBytes は最大 SamplePerFile (.gz で残予算に余裕がある場合のみ EOF 確認で +1 バイト可)。
    #   - 全ファイルの StreamBytes 合計は常に SampleBudget 以下 (読み込み途中で例外が出た場合も実読分を予算から引く)。
    #   行は UTF-8 として読む (判定に使う日時・タグは ASCII のため、shift_jis 等でも数え方は変わらない)。
    param(
        [object[]]$Entries,
        [long]$SamplePerFile = $ListSamplePerFile,
        [long]$SampleBudget = $ListSampleBudget,
        [string[]]$FlagTags = @()      # Entries と同じ順の、一覧の出力条件に使うタグ (ErrorFlag / CA_ERRORFLG。省略時は両方のタグ)
    )
    $budget = [Math]::Max([long]0, [long]$SampleBudget)
    $perFile = [Math]::Max([long]0, [long]$SamplePerFile)
    $utf8 = New-Object System.Text.UTF8Encoding($false)
    $result = New-Object System.Collections.Generic.List[object]
    $buf = $null
    $entryNo = -1
    foreach ($e in $Entries) {
        $entryNo++
        $flagTag = ''
        if ($entryNo -lt $FlagTags.Length) { $flagTag = [string]$FlagTags[$entryNo] }
        $flagRe = Get-ListFlagRegex $flagTag
        $size = [double]$e.Length
        $isGz = $e.FullName.EndsWith('.gz', [StringComparison]::OrdinalIgnoreCase)
        if ($isGz) { $size = $size * $ListGzRatio }
        $readBytes = [long]0; $streamBytes = [long]0; $rows = [long]0; $flagRows = [long]0; $eof = (-not $isGz -and $e.Length -eq 0)
        if (-not $eof -and $budget -gt 0 -and $perFile -gt 0) {
            $limit = [int][Math]::Min([long][int]::MaxValue, [Math]::Min($perFile, $budget))
            if (-not $isGz -and $e.Length -lt $limit) { $limit = [int]$e.Length }
            $stream = $null
            $total = 0
            try {
                $stream = $e.Open()
                if ($isGz) { $stream = New-Object System.IO.Compression.GZipStream($stream, [System.IO.Compression.CompressionMode]::Decompress) }
                if ($null -eq $buf -or $buf.Length -lt $limit) { $buf = [byte[]]::new($limit) }
                while ($total -lt $limit) {
                    $n = $stream.Read($buf, $total, $limit - $total)
                    if ($n -le 0) { $eof = $true; break }
                    $total += $n
                }
                $streamBytes = [long]$total
                if (-not $eof) {
                    if (-not $isGz -and $total -eq $e.Length) {
                        # 非 .gz は ZIP エントリの展開後長と一致した時点で末尾到達 (追加読取なし)
                        $eof = $true
                    }
                    elseif ($isGz -and $streamBytes -lt $budget) {
                        # .gz で残予算が 1 バイト以上ある場合のみ EOF を 1 バイト確認し、読めた分も予算に計上する
                        $probe = $stream.ReadByte()
                        if ($probe -lt 0) { $eof = $true }
                        else { $streamBytes++ }
                    }
                }
                $used = $total
                if (-not $eof -and $total -gt 0) {
                    # 途中まで読んだ場合は、最後の改行までを密度推定に使う (改行のない長い行は、読んだ範囲を 1 行として数える)
                    $lf = [Array]::LastIndexOf($buf, [byte]10, $total - 1)
                    if ($lf -ge 0) { $used = $lf + 1 }
                }
                if ($used -gt 0) {
                    $text = $utf8.GetString($buf, 0, $used)
                    if ($text.Length -gt 0 -and $text[0] -eq [char]0xFEFF) { $text = $text.Substring(1) }     # BOM
                    foreach ($line in $text.Split([char]10)) {
                        if ($line.IndexOf([char]'<') -ge 0 -and $ReListLineTime.IsMatch($line) -and $ReListXmlTag.IsMatch($line)) {
                            $rows++
                            if (Test-ListLineFlagError $line $flagRe) { $flagRows++ }
                        }
                    }
                }
                $readBytes = [long]$used
            }
            catch {
                $eof = $false
                if ($total -gt $streamBytes) { $streamBytes = [long]$total }
                $readBytes = [long]0
                $rows = [long]0
                $flagRows = [long]0
            }
            finally {
                if ($null -ne $stream) { $stream.Dispose() }
                $budget = [Math]::Max([long]0, $budget - $streamBytes)
            }
        }
        $result.Add([pscustomobject]@{ FullName = $e.FullName; Size = $size; ReadBytes = $readBytes; StreamBytes = $streamBytes; Rows = $rows; FlagRows = $flagRows; Eof = $eof; IsGz = $isGz })
    }
    return $result.ToArray()
}

function Measure-ListRows {
    # ファイルごとの読み取り結果 (Get-ListFileSamples) から、一覧の候補行数を推定する。
    #   - 末尾まで読めたファイル (Eof) は候補行数を一度だけ加算し、その展開後バイト数と候補行数も密度の根拠として保持する。
    #   - 途中まで読めたファイル・未読ファイル (not Eof) の外挿に使う密度 (候補行数 / 展開後 ReadBytes) の優先順:
    #       1. 途中まで読めたファイル (partial) の展開後バイト密度
    #       2. 末尾まで読めたファイル (Eof) の展開後バイト密度 (全読ファイル + 予算切れ未読ファイルの混在時)
    #       3. 呼び出し元から渡された FallbackDensity (GUI で選択サービスが全未読のときに ZIP 全体の密度を使用)
    #   - 1 バイトも読めておらず FallbackDensity もない場合は HasDensity = $false とし、実際に 0 行だった場合 (HasDensity = $true, Density = 0.0) と区別する。
    #   戻り値: Rows / Files / Bytes / Exact (全ファイル末尾まで走査できたか) / Density / HasDensity / SampledBytes / UnreadFiles / HasGzEstimate
    #   Rows = 候補行数 (全行の解析時間の根拠) / FlagRows = そのうち一覧に出力する行数 (ErrorFlag / CA_ERRORFLG が 0 以外。出力時間・出力上限の根拠)
    #   FallbackFlagRatio: FallbackDensity を使う場合の、候補行に占める出力対象 (異常) の行の割合
    param([object[]]$Samples, [double]$FallbackDensity = -1, [double]$FallbackFlagRatio = 1.0)
    $exactRows = [long]0; $exactBytes = [long]0
    $exactFlag = [long]0; $partialFlag = [long]0      # 一覧に出力する行 (ErrorFlag / CA_ERRORFLG が 0 以外) の候補行数
    $partialBytes = [long]0; $partialRows = [long]0
    $restSize = [double]0; $totalSize = [double]0
    $allExact = $true; $unreadFiles = 0; $hasGzEst = $false
    foreach ($s in $Samples) {
        $isGzProp = $s.PSObject.Properties['IsGz']
        $isGz = ($null -ne $isGzProp -and [bool]$isGzProp.Value)
        $fr = [long]$s.Rows      # FlagRows がない読み取り結果は、候補行すべてが出力対象とみなす
        if ($null -ne $s.PSObject.Properties['FlagRows']) { $fr = [long]$s.FlagRows }
        if ($s.Eof) {
            $exactRows += [long]$s.Rows
            $exactFlag += $fr
            $exactBytes += [long]$s.ReadBytes
            # .gz を末尾まで読めた場合は仮定倍率ではなく実際の展開後サイズを合計サイズに反映する
            if ($isGz) { $totalSize += [double]$s.ReadBytes } else { $totalSize += [double]$s.Size }
            continue
        }
        $rb = [long]$s.ReadBytes
        $size = [double]$s.Size
        if ($isGz) {
            # 高圧縮のログでは仮定倍率によるサイズが、既に展開したサンプルより小さいことがある。
            $hasGzEst = $true
            $size = [Math]::Max($size, [double]$rb)
            if ($null -ne $s.PSObject.Properties['StreamBytes']) { $size = [Math]::Max($size, [double]$s.StreamBytes) }
        }
        $totalSize += $size
        $allExact = $false
        if ($rb -gt 0) {
            $partialBytes += $rb
            $partialRows += [long]$s.Rows
            $partialFlag += $fr
        }
        else {
            $unreadFiles++
        }
        $restSize += $size
    }
    $density = 0.0
    $flagDensity = 0.0
    $hasDensity = $false
    if ($partialBytes -gt 0) {
        $density = $partialRows / [double]$partialBytes
        $flagDensity = $partialFlag / [double]$partialBytes
        $hasDensity = $true
    }
    elseif ($exactBytes -gt 0) {
        $density = $exactRows / [double]$exactBytes
        $flagDensity = $exactFlag / [double]$exactBytes
        $hasDensity = $true
    }
    elseif ($FallbackDensity -ge 0) {
        $density = $FallbackDensity
        $flagDensity = $FallbackDensity * $FallbackFlagRatio
        $hasDensity = $true
    }
    $est = [double]$exactRows
    $estFlag = [double]$exactFlag
    if (-not $allExact -and $hasDensity) { $est += $density * $restSize; $estFlag += $flagDensity * $restSize }
    $sampledBytes = $partialBytes + $exactBytes
    return [pscustomobject]@{
        Rows = [long][Math]::Round($est)
        FlagRows = [long][Math]::Min([Math]::Round($estFlag), [Math]::Round($est))
        Files = @($Samples).Length
        Bytes = [long][Math]::Round($totalSize)
        Exact = $allExact
        Density = $density
        FlagDensity = $flagDensity
        HasDensity = $hasDensity
        SampledBytes = $sampledBytes
        UnreadFiles = $unreadFiles
        HasGzEstimate = $hasGzEst
    }
}

function Format-ListRowBasis {
    # CLI (-EstimateListTime) と GUI で共用する、候補行数のラベルと、数え方の説明 (文)
    # (末尾まで読んだ場合も簡易カウントの「候補行数」であり、本解析の最終出力行数「実数」とは区別する)
    param($Stats)
    $scope = '候補は、行頭に日時があり、同じ行に XML の開始タグがある行です。一覧に出力するのは、そのうち ErrorFlag / CA_ERRORFLG が異常な行です (同じ行にフラグのタグがない XML は、正常とみなします)。' +
        '時刻のない行から始まる XML と、対象期間 (開始時刻 ～ 終了時刻) による絞り込みは、この件数に反映していません。'
    if ($Stats.Exact) {
        return [pscustomobject]@{
            Label  = '全ファイル走査済みの候補行数'
            Detail = '全ファイルを末尾まで読んで数えた件数です。' + $scope
        }
    }
    if ($Stats.HasDensity) {
        $gzNote = ''
        if ($Stats.HasGzEstimate) { $gzNote = ('末尾まで読んでいない .gz ファイルは、圧縮後のサイズの {0:0.#} 倍を展開後のサイズとみなしています (展開済みのサイズがそれより大きい場合は、展開済みのサイズ)。' -f $ListGzRatio) }
        return [pscustomobject]@{
            Label  = '推定候補行数'
            Detail = '読んだ範囲の件数と、ファイルサイズから推定した件数です。' + $gzNote + $scope
        }
    }
    return [pscustomobject]@{
        Label  = '根拠不足 (未読あり)'
        Detail = ('読んでいないファイルが {0:N0} 件あり、推定に使えるデータがないため、件数を推定できません。' -f $Stats.UnreadFiles) + $scope
    }
}

function Get-ListSampleStats {
    # 対象ファイル (ZipArchiveEntry の配列) の一覧の候補行数を推定する (Get-ListFileSamples + Measure-ListRows)
    param(
        [object[]]$Entries,
        [long]$SamplePerFile = $ListSamplePerFile,
        [long]$SampleBudget = $ListSampleBudget,
        [string]$FlagTag = ''
    )
    return (Measure-ListRows (Get-ListFileSamples -Entries $Entries -SamplePerFile $SamplePerFile -SampleBudget $SampleBudget -FlagTags @($Entries | ForEach-Object { $FlagTag })))
}

function Get-ZipListSamples {
    # zip ファイル内の AP の tracelog / accesslog を読み取り、コンテナ・ECS サービス別に集計できる形で返す (GUI 用)
    #   戻り値: Kind (trace / access) / Container / Service / Sample (Get-ListFileSamples の 1 件) の配列
    param(
        [string]$Path,
        [long]$SamplePerFile = $ListSamplePerFile,
        [long]$SampleBudget = $ListSampleBudget
    )
    $zipFile = [System.IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $traceTargets = New-Object System.Collections.Generic.List[object]
        $accessTargets = New-Object System.Collections.Generic.List[object]
        foreach ($entry in $zipFile.Entries) {
            $le = Get-LogArchiveEntry $entry
            if ($null -eq $le -or $le.Excluded) { continue }
            if ($le.TraceXml) { $traceTargets.Add(@('trace', $le, $entry)) }
            elseif ($le.AccessXml) { $accessTargets.Add(@('access', $le, $entry)) }
        }
        $result = New-Object System.Collections.Generic.List[object]
        # tracelog と accesslog は CLI (-EstimateListTime) と同様に独立した予算でサンプリングする (片方の大量ファイルで他方が未読にならないようにする)
        foreach ($group in @($traceTargets, $accessTargets)) {
            if ($group.Count -eq 0) { continue }
            $samples = Get-ListFileSamples -Entries @($group | ForEach-Object { $_[2] }) -SamplePerFile $SamplePerFile -SampleBudget $SampleBudget -FlagTags @($group | ForEach-Object { $ListFlagTags[$_[0]] })
            for ($i = 0; $i -lt $group.Count; $i++) {
                $result.Add([pscustomobject]@{ Kind = $group[$i][0]; Container = $group[$i][1].Container; Service = $group[$i][1].Service; Sample = $samples[$i] })
            }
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

function Read-ListCalibrationInternal {
    # 校正 JSON を共有読取 (Delete 許可) で読み取る。Strict 指定時は破損・読取失敗時に例外を送出する
    param([string]$Path, [switch]$Strict)
    $result = @{}
    if (-not $Path -or -not [IO.File]::Exists($Path)) { return $result }
    $raw = $null
    $share = [IO.FileShare]([IO.FileShare]::ReadWrite -bor [IO.FileShare]::Delete)
    for ($try = 0; $try -lt 5; $try++) {
        try {
            $fs = [IO.FileStream]::new($Path, [IO.FileMode]::Open, [IO.FileAccess]::Read, $share)
            try {
                $sr = [IO.StreamReader]::new($fs, [Text.Encoding]::UTF8, $true)
                try { $raw = $sr.ReadToEnd() } finally { $sr.Dispose() }
            }
            finally { $fs.Dispose() }
            break
        }
        catch [IO.FileNotFoundException] { return @{} }
        catch {
            if ($try -ge 4) {
                if ($Strict) { throw }
                return @{}
            }
            [System.Threading.Thread]::Sleep(25 * ($try + 1))
        }
    }
    if ([string]::IsNullOrWhiteSpace($raw)) { return $result }
    try {
        if ($raw.TrimStart().StartsWith('[')) {
            throw '校正ファイルの形式が JSON オブジェクトではありません。'
        }
        $obj = $raw | ConvertFrom-Json
        if ($null -eq $obj -or $obj -is [Array] -or $obj -is [string] -or $obj -is [ValueType]) {
            throw '校正ファイルの形式が JSON オブジェクトではありません。'
        }
        foreach ($p in $obj.PSObject.Properties) {
            $v = $p.Value
            if ($null -eq $v) { throw ("校正項目 '{0}' が空です。" -f $p.Name) }
            $propNames = @($v.PSObject.Properties | ForEach-Object { $_.Name })
            if ($propNames -notcontains 'Parse' -or $propNames -notcontains 'Out' -or $propNames -notcontains 'Rows') {
                throw ("校正項目 '{0}' のプロパティ (Parse / Out / Rows) が不足しています。" -f $p.Name)
            }
            foreach ($numProp in 'Parse', 'Out', 'Rows') {
                $pv = $v.$numProp
                if ($null -eq $pv -or $pv -is [bool] -or $pv -is [Array] -or $pv -is [pscustomobject]) {
                    throw ("校正項目 '{0}' の {1} が数値ではありません。" -f $p.Name, $numProp)
                }
            }
            $parse = 0.0; $out = 0.0; $rows = [long]0
            if (-not [double]::TryParse([string]$v.Parse, [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$parse) -or
                -not [double]::TryParse([string]$v.Out, [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$out) -or
                -not [long]::TryParse([string]$v.Rows, [Globalization.NumberStyles]::Integer, [Globalization.CultureInfo]::InvariantCulture, [ref]$rows) -or
                [double]::IsNaN($parse) -or [double]::IsInfinity($parse) -or $parse -lt 0 -or
                [double]::IsNaN($out) -or [double]::IsInfinity($out) -or $out -lt 0 -or $rows -lt 0) {
                throw ("校正項目 '{0}' の数値が不正です。" -f $p.Name)
            }
            $measured = if ($propNames -contains 'Measured' -and $null -ne $v.Measured) { [string]$v.Measured } else { '' }
            $psVer = if ($propNames -contains 'PsVersion' -and $null -ne $v.PsVersion) { [string]$v.PsVersion } else { '' }
            $result[$p.Name] = @{ Parse = $parse; Out = $out; Rows = $rows; Measured = $measured; PsVersion = $psVer }
        }
    }
    catch {
        if ($Strict) { throw }
        return @{}
    }
    return $result
}

function Read-ListCalibration {
    # 実測値を読む (ない・読めない場合は空の表)。キー: 'trace|Expand' など → @{ Parse; Out; Rows; Measured; PsVersion }
    param([string]$Path)
    return (Read-ListCalibrationInternal -Path $Path)
}

function Publish-FileAtomic {
    # 同一フォルダーの一時ファイルを目的パスへ原子的に公開する (PS 5.1 / PS 7 両対応)
    param([string]$Source, [string]$Destination)
    for ($try = 0; $try -lt 8; $try++) {
        try {
            if ($PSVersionTable.PSVersion.Major -ge 7) {
                [IO.File]::Move($Source, $Destination, $true)
            }
            elseif ([IO.File]::Exists($Destination)) {
                [IO.File]::Replace($Source, $Destination, [NullString]::Value, $true)
            }
            else {
                [IO.File]::Move($Source, $Destination)
            }
            return
        }
        catch [IO.IOException], [UnauthorizedAccessException] {
            if ($try -ge 7) { throw }
            [System.Threading.Thread]::Sleep(30 * ($try + 1))
        }
    }
}

function Save-ListCalibration {
    # 実測値を排他ロック下で再読込 → 更新 → 同一フォルダー内の一時ファイル経由で原子的に公開する。
    # 同じキーは新しい計測値で上書きし、他のキーは保持する。保存できない場合は校正に限った警告を出して既存ファイルを保つ。
    param(
        [string]$Path,
        [string]$Key,
        [double]$ParseMs,
        [double]$OutMs,
        [long]$Rows,
        [int]$LockTimeoutMs = $ListCalibrationLockTimeoutMs
    )
    if (-not $Path) { return }
    $lockStream = $null
    $lockPath = $null
    $tmpPath = $null
    try {
        $fullPath = Resolve-PsFullPath $Path
        if ([IO.Directory]::Exists($fullPath)) { throw "保存先がフォルダーです: $fullPath" }
        $dir = [IO.Path]::GetDirectoryName($fullPath)
        if ($dir -and -not [IO.Directory]::Exists($dir)) { [void][IO.Directory]::CreateDirectory($dir) }
        $lockPath = $fullPath + '.lock'
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        while ($null -eq $lockStream) {
            try {
                $lockStream = [IO.FileStream]::new($lockPath, [IO.FileMode]::OpenOrCreate, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
            }
            catch [IO.IOException], [UnauthorizedAccessException] {
                if ($sw.ElapsedMilliseconds -ge $LockTimeoutMs) {
                    throw ("ロック取得がタイムアウトしました ({0} ms): {1}" -f $LockTimeoutMs, $lockPath)
                }
                [System.Threading.Thread]::Sleep(25)
            }
        }
        # 既存ファイルが破損・読取不可の場合は上書きせず警告して旧内容を保持する
        $all = Read-ListCalibrationInternal -Path $fullPath -Strict
        $all[$Key] = @{
            Parse = [Math]::Round($ParseMs, 4)
            Out = [Math]::Round($OutMs, 4)
            Rows = $Rows
            Measured = (Get-Date).ToString('yyyy/MM/dd HH:mm')
            PsVersion = $PSVersionTable.PSVersion.ToString()
        }
        $ordered = [ordered]@{}
        foreach ($k in @($all.Keys | Sort-Object)) { $ordered[$k] = [pscustomobject]$all[$k] }
        $json = ([pscustomobject]$ordered | ConvertTo-Json -Depth 3)
        $tmpDir = $dir
        if (-not $tmpDir) { $tmpDir = [IO.Directory]::GetCurrentDirectory() }
        $tmpPath = Join-Path $tmpDir ('.cal-' + [IO.Path]::GetRandomFileName() + '.tmp')
        $utf8 = New-Object System.Text.UTF8Encoding($false)
        $fs = [IO.FileStream]::new($tmpPath, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::None)
        try {
            $writer = [IO.StreamWriter]::new($fs, $utf8)
            try { $writer.Write($json); $writer.Flush() } finally { $writer.Dispose() }
        }
        finally { $fs.Dispose() }
        Publish-FileAtomic $tmpPath $fullPath
        $tmpPath = $null
    }
    catch {
        Write-Warning ('処理時間の校正ファイルを保存できませんでした ({0}): {1} (出力済みのレポートは利用できます)' -f $Path, $_.Exception.GetBaseException().Message)
    }
    finally {
        if ($null -ne $tmpPath -and [IO.File]::Exists($tmpPath)) {
            try { [IO.File]::Delete($tmpPath) } catch { }
        }
        if ($null -ne $lockStream) {
            $lockStream.Dispose()
            # ロックファイルの削除は Windows だけ (他のプロセスが開いている間は削除に失敗するため安全)。
            # Linux などでは、削除の直前に他のプロセスが開いたファイルと新しく作成したファイルの両方でロックを取得でき、更新が失われるため残す
            if ($null -ne $lockPath -and [IO.Path]::DirectorySeparatorChar -eq '\') {
                try { [IO.File]::Delete($lockPath) } catch { }
            }
        }
    }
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
    #   Kind: trace / access ／ Mode: Expand / Raw (大小文字を正準化) ／ Rows: 候補行数 (全行の解析時間の根拠) ／ Calibration: Read-ListCalibration の結果
    #   ListRows: 一覧に出力する行数 (ErrorFlag / CA_ERRORFLG が 0 以外の行。省略時 (-1) は Rows と同じ)。出力行数・出力時間・出力上限の根拠
    #   HasDensity: 推定に使える読取データがあるか ($false のときは行数・時間が未確定のため上限候補をすべて残す)
    #   戻り値: Basis (時間の根拠の説明) と Items (Limit / OutRows / Seconds / OverExcel / Text の配列)
    param([string]$Kind, [string]$Mode, [long]$Rows, $Calibration, [long[]]$Candidates = $ListLimitCandidates, [long]$ListRows = -1, [bool]$HasDensity = $true)
    if ($ListRows -lt 0 -or $ListRows -gt $Rows) { $ListRows = $Rows }
    $canonMode = Resolve-XmlModeName $Mode
    $key = $Kind + '|' + $canonMode
    $cost = $null
    if ($null -ne $Calibration -and $Calibration.ContainsKey($key)) {
        $c = $Calibration[$key]
        $cost = @{ Parse = $c.Parse; Out = $c.Out }
        $basis = ('{0} に実測した 1 行あたりの時間 (解析 {1:N3} ms + 出力 {2:N3} ms、{3:N0} 行、PowerShell {4})' -f $c.Measured, $c.Parse, $c.Out, $c.Rows, $c.PsVersion)
    }
    else {
        $d = $ListDefaultCost[$key]
        $f = 1.0
        $basis = ('既定値 (1 行あたり 解析 {0:N3} ms + 出力 {1:N3} ms。まだこの PC で実測していません)' -f $d.Parse, $d.Out)
        if ($PSVersionTable.PSVersion.Major -lt 6 -and $ListPs51Factor -ne 1.0) {
            $f = $ListPs51Factor
            $basis = ('既定値 (1 行あたり 解析 {0:N3} ms + 出力 {1:N3} ms を、Windows PowerShell 5.1 向けに {2} 倍。まだこの PC で実測していません)' -f $d.Parse, $d.Out, $f)
        }
        $cost = @{ Parse = $d.Parse * $f; Out = $d.Out * $f }
    }
    $items = New-Object System.Collections.Generic.List[object]
    foreach ($lim in $Candidates) {
        if (-not $HasDensity) {
            $label = if ($lim -eq 0) { '全件 (推定不可)' } else { '{0:N0} 行まで' -f $lim }
            $items.Add([pscustomobject]@{ Limit = [long]$lim; OutRows = [long]0; Seconds = 0.0; OverExcel = $false; Text = $label })
            continue
        }
        if ($lim -gt 0 -and $lim -ge $ListRows -and $items.Count -gt 0) { continue }    # 一覧の行数以上の上限は「全件」と同じため省く
        $cap = [long]$ListExcelMaxRows
        if ($lim -gt 0) { $cap = [Math]::Min($cap, [long]$lim) }
        $out = [Math]::Min($ListRows, $cap)
        $sec = ($Rows * $cost.Parse + $out * $cost.Out) / 1000.0
        $over = ($lim -eq 0 -and $ListRows -gt $ListExcelMaxRows)
        if ($lim -eq 0) {
            $label = ('全件 (異常 約 {0:N0} 行)' -f $ListRows)
            if ($over) { $label = ('全件 (異常 約 {0:N0} 行 → Excel の上限 {1:N0} 行で打ち切り)' -f $ListRows, $ListExcelMaxRows) }
        }
        else { $label = ('{0:N0} 行まで' -f $lim) }
        $items.Add([pscustomobject]@{ Limit = [long]$lim; OutRows = [long]$out; Seconds = $sec; OverExcel = $over; Text = ('{0} … {1}' -f $label, (Format-ListSeconds $sec)) })
    }
    return [pscustomobject]@{ Basis = $basis; Items = $items.ToArray(); Rows = $Rows; ListRows = $ListRows }
}

#region ---------- GC考察の判定しきい値 (-GcRuleFile。CLI と画面で共用) ----------

function Get-GcDefaultRules {
    # GC考察 (詳細分析) の判定しきい値の既定値。-GcRuleFile の JSON で項目ごとに変更できる (-GcPauseTargetMs は PauseTargetMs より優先)
    $rules = [ordered]@{
        PauseTargetMs = 200.0              # 停止時間の目標 (G1 の -XX:MaxGCPauseMillis の既定値)。ログに -XX:MaxGCPauseMillis があればその値
        TargetExceedNotePct = 5.0          # 目標を超えた停止の割合: 注意
        TargetExceedWarnPct = 10.0         #                         警告
        P99WarnMs = 500.0                  # 停止時間の P99: 目標超過で注意、この値以上で警告
        TypeMixedRatio = 2.0               # Mixed GC の平均停止が Young GC の平均のこの倍数以上: 注意
        RemarkNoteMs = 100.0               # Remark / Cleanup の最大停止: 注意
        PhasePreNotePct = 20.0             # Young / Mixed GC の停止に占める前処理 (Pre Evacuate + Merge Heap Roots) の割合: 注意
        PhasePostNotePct = 30.0            # Young / Mixed GC の停止に占める後処理 + その他 (Post Evacuate + Other) の割合: 注意
        FullLiveWarnPct = 70.0             # Full GC 後のヒープ (最大ヒープに対する割合): 警告
        FullLiveCritPct = 85.0             #                                              重大
        MixedLiveR2 = 0.6                  # Mixed GC の終了時点のヒープの増加傾向: 決定係数がこの値以上
        MixedLiveHeapPct = 5.0             #   かつ 期間中の増加量が最大ヒープのこの割合以上: 警告
        MixedLiveMinPoints = 4             #   判定に必要な Mixed GC の終了時点の数
        ConcCycleNoteSec = 30.0            # 並行サイクル (マーキング) の最大時間: 注意
        IhopNotePct = 80.0                 # 並行マーキング開始時のヒープ使用率 (平均) が最大ヒープのこの割合以上 (開始が遅い): 注意
        HeapResizeNoteCount = 10           # ヒープ容量 (確保済み) の変化の回数 (初期 < 最大の場合): 注意
        BucketOverheadNotePct = 10.0       # 集計単位の区間ごとの GC オーバーヘッド (停止時間 ÷ 区間): 注意
        BucketOverheadWarnPct = 20.0       #                                                           警告
        TtspNoteMs = 100.0                 # 安全点に到達するまでの時間 (TTSP) の最大: 注意
        TtspWarnMs = 1000.0                #                                          警告
        NonGcSafepointNoteMs = 200.0       # GC 以外の安全点の停止の最大: 注意
        ParallelEffNotePct = 50.0          # (User + Sys) ÷ Real ÷ 並列ワーカー数 (50 ms 以上の停止の平均) がこの割合未満: 注意
        CorrPauseMs = 500.0                # access_log との突合せ: 区間内の最大停止がこの値以上 (または Full GC・退避失敗あり) の区間を GC 高負荷とする
        Corr5xxRatio = 2.0                 #   GC 高負荷区間の 5xx の割合が、その他の区間のこの倍数以上
        Corr5xxMin = 3                     #   かつ GC 高負荷区間の 5xx がこの件数以上: 注意
    }
    return $rules
}

$GcRuleComments = [ordered]@{
    PauseTargetMs = '停止時間の目標 (G1 の -XX:MaxGCPauseMillis の既定値)。ログに -XX:MaxGCPauseMillis があればその値'
        TargetExceedNotePct = '目標を超えた停止の割合: 注意'
        TargetExceedWarnPct = '目標を超えた停止の割合: 警告'
        P99WarnMs = '停止時間の P99: 目標超過で注意、この値以上で警告'
        TypeMixedRatio = 'Mixed GC の平均停止が Young GC の平均のこの倍数以上: 注意'
        RemarkNoteMs = 'Remark / Cleanup の最大停止: 注意'
        PhasePreNotePct = 'Young / Mixed GC の停止に占める前処理 (Pre Evacuate + Merge Heap Roots) の割合: 注意'
        PhasePostNotePct = 'Young / Mixed GC の停止に占める後処理 + その他 (Post Evacuate + Other) の割合: 注意'
        FullLiveWarnPct = 'Full GC 後のヒープ (最大ヒープに対する割合): 警告'
        FullLiveCritPct = 'Full GC 後のヒープ (最大ヒープに対する割合): 重大'
        MixedLiveR2 = 'Mixed GC 後のヒープ増加傾向の判定に使う決定係数 (R²) の下限 (0～1)'
        MixedLiveHeapPct = 'Mixed GC 後のヒープ増加傾向: 期間中の増加量が最大ヒープのこの割合以上で警告 (決定係数が下限以上のとき)'
        MixedLiveMinPoints = 'Mixed GC 後のヒープ増加傾向の判定に必要な Mixed GC 終了時点の最小件数'
        ConcCycleNoteSec = '並行サイクル (マーキング) の最大時間: 注意'
        IhopNotePct = '並行マーキング開始時のヒープ使用率 (平均) が最大ヒープのこの割合以上 (開始が遅い): 注意'
        HeapResizeNoteCount = 'ヒープ容量 (確保済み) の変化の回数 (初期 < 最大の場合): 注意'
        BucketOverheadNotePct = '集計単位の区間ごとの GC オーバーヘッド (停止時間 ÷ 区間): 注意'
        BucketOverheadWarnPct = '集計単位の区間ごとの GC オーバーヘッド (停止時間 ÷ 区間): 警告'
        TtspNoteMs = '安全点に到達するまでの時間 (TTSP) の最大: 注意'
        TtspWarnMs = '安全点に到達するまでの時間 (TTSP) の最大: 警告'
        NonGcSafepointNoteMs = 'GC 以外の安全点の停止の最大: 注意'
        ParallelEffNotePct = '(User + Sys) ÷ Real ÷ 並列ワーカー数 (50 ms 以上の停止の平均) がこの割合未満: 注意'
        CorrPauseMs = 'access_log との突合せ: 区間内の最大停止がこの値以上 (または Full GC・退避失敗あり) の区間を GC 高負荷とする'
        Corr5xxRatio = 'GC 高負荷区間の 5xx の割合が、その他の区間のこの倍数以上 (Corr5xxMin 以上のとき注意)'
        Corr5xxMin = 'access_log との突合せ: GC 高負荷区間の 5xx がこの件数以上かつ割合が基準以上のとき注意'
}
function Read-GcRuleFile {
    # -GcRuleFile の JSON ({ "項目名": 数値, ... }) を読み、既定値のしきい値に上書きした結果を返す。
    # ファイルがない・JSON として読めない・値の形式が不正な場合は Error に内容を返す (呼び出し側でエラーにする)。
    # 不明な項目は Unknown に入れて無視する (呼び出し側で警告する)。相対パスは PowerShell の現在の場所が基準
    param([string]$Path)
    $res = [pscustomobject]@{ Path = ''; Rules = (Get-GcDefaultRules); Applied = [ordered]@{}; Unknown = @(); Error = '' }
    if ([string]::IsNullOrEmpty($Path)) { return $res }
    # (.NET の [IO.File] はプロセスの作業フォルダーを基準にするため変換する)
    try { $full = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path) }
    catch { $res.Error = ('ファイルのパスの形式が正しくありません: {0}' -f $Path); return $res }
    $res.Path = $full
    if ([IO.Directory]::Exists($full)) { $res.Error = ('ファイルではなくフォルダーが指定されています: {0}' -f $Path); return $res }
    if (-not [IO.File]::Exists($full)) { $res.Error = ('ファイルが見つかりません: {0}' -f $Path); return $res }
    try {
        $jsonText = [IO.File]::ReadAllText($full, [Text.Encoding]::UTF8)
        $json = $jsonText | ConvertFrom-Json
    }
    catch { $res.Error = ('JSON を読み取れません ({0}): {1}' -f $Path, $_.Exception.Message); return $res }
    # ConvertFrom-Json は 1 要素の配列を展開するため、元の JSON の先頭も確認する。
    if ($jsonText.TrimStart().StartsWith('[') -or $null -eq $json -or $json.GetType().FullName -ne 'System.Management.Automation.PSCustomObject') { $res.Error = ('{{ "項目名": 数値, ... }} の形式の JSON で指定してください: {0}' -f $Path); return $res }
    $unknown = New-Object System.Collections.Generic.List[string]
    foreach ($prop in $json.PSObject.Properties) {
        if (-not $res.Rules.Contains($prop.Name)) { $unknown.Add([string]$prop.Name); continue }
        $val = 0.0
        if ($null -eq $prop.Value -or $prop.Value -is [bool] -or $prop.Value -is [array] -or $prop.Value -is [pscustomobject] -or
            -not [double]::TryParse([string]$prop.Value, [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$val) -or
            $val -lt 0 -or [double]::IsNaN($val) -or [double]::IsInfinity($val)) {
            $res.Error = ('{0} の値 ({1}) は 0 以上の数値で指定してください' -f $prop.Name, $prop.Value)
            return $res
        }
        # 停止時間の目標の 0 は「自動」ではなく 0 ms (すべての停止が目標超過) になるため使用できない (-GcPauseTargetMs・画面の 0 は自動)
        if ($prop.Name -eq 'PauseTargetMs' -and $val -le 0) {
            $res.Error = ('{0} の値 ({1}) は 0 より大きい数値 (ms) で指定してください (自動にする場合は項目を削除してください)' -f $prop.Name, $prop.Value)
            return $res
        }
        if ($prop.Name -eq 'MixedLiveR2' -and $val -gt 1.0) {
            $res.Error = ('{0} の値 ({1}) は 0 ～ 1 の数値で指定してください' -f $prop.Name, $prop.Value)
            return $res
        }
        $res.Rules[$prop.Name] = $val
        $res.Applied[$prop.Name] = $val
    }
    $res.Unknown = $unknown.ToArray()
    return $res
}

function Write-GcRuleTemplate {
    # すべての項目と既定値を含む -GcRuleFile のひな形 (JSON) を書き出す (UTF-8。項目の説明は GUI の [ひな形を保存...] で表示する)
    param([string]$Path)
    $rules = Get-GcDefaultRules
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append("{`n")
    $keys = @($rules.Keys)
    for ($i = 0; $i -lt $keys.Length; $i++) {
        $comma = if ($i -lt $keys.Length - 1) { ',' } else { '' }
        [void]$sb.Append(('  "{0}": {1}{2}' -f $keys[$i], ([double]$rules[$keys[$i]]).ToString('0.####', [Globalization.CultureInfo]::InvariantCulture), $comma)).Append("`n")
    }
    [void]$sb.Append("}`n")
    $fullOut = Resolve-PsFullPath $Path
    [IO.File]::WriteAllText($fullOut, $sb.ToString(), (New-Object System.Text.UTF8Encoding($false)))
}

#endregion
