# CLI の解析対象と GUI の件数表示で同じ ZIP エントリを選ぶための共通定義。
$KnownContainers = @('front', 'back')
$ContainerLabel = @{ front = 'フロントコンテナ (front)'; back = 'バックコンテナ (back)' }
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
        TraceXml = ($kind -eq 'AP' -and $leaf.IndexOf('tracelog', [StringComparison]::OrdinalIgnoreCase) -ge 0)
        AccessXml = ($kind -eq 'AP' -and $leaf.IndexOf('accesslog', [StringComparison]::OrdinalIgnoreCase) -ge 0)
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
                    trace_front = 0; trace_back = 0; access_front = 0; access_back = 0
                }
            }
            $byService[$s][$c] += 1
            $perContainer[$c] += 1
            if ($logEntry.Gc) { $byService[$s]['gc_' + $c] += 1 }
            if ($logEntry.TraceXml) { $byService[$s]['trace_' + $c] += 1 }
            if ($logEntry.AccessXml) { $byService[$s]['access_' + $c] += 1 }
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
