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
        Sheets      = 'tracelog抽出 / tracelog_XML一覧'
        Description = 'tracelog の ApiAuthInterceptor 抽出行と、AP tracelog 内 XML (CA Dump!! 等・<ErrorFlag> 強調) の一覧を出力します。'
        DefaultCli  = $true
        DefaultGui  = $true
    },
    [pscustomobject]@{
        Id          = 'access'
        Label       = 'accesslog 一覧'
        Sheets      = 'accesslog一覧 (+ サマリーの HTTP 応答状況)'
        Description = 'AP accesslog 内 XML を 1 件 1 行で出力し、<CA_ERRORFLG> 異常を強調表示します (サマリー HTTP 4xx/5xx 集計含む)。'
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
