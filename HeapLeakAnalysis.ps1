# This file is loaded only when the heap diagnostics option is enabled.
$script:LogHeapAnalyzerPath = Join-Path $PSScriptRoot 'HeapLeakAnalyzer.cs'
# GC 照合用: タスクごとの採取時刻 (Invoke-LogHeapArchiveAnalysis が実行ごとに初期化する)
$script:LogHeapCaptureTimes = $null

function Get-LogHeapCaptureStamp {
    param($File, [string]$Kind)
    $stem = [regex]::Replace([string]$File.Name, '\.(?:hprof(?:\.gz)?|txt)$','',[Text.RegularExpressions.RegexOptions]::IgnoreCase)
    # ファイル名の before / after は順不同・数字直結 (例: before_heap_..., heap_..._after, before20261216_...) にも対応する
    $isBefore = $stem -match '(?i)(?:^|[^a-z])before(?:$|[^a-z])' -or $stem -match '(?i)(?:^|[^a-z0-9])pre(?:$|[^a-z0-9])' -or $stem -match 'テスト前|試験前'
    $isAfter = $stem -match '(?i)(?:^|[^a-z])after(?:$|[^a-z])' -or $stem -match '(?i)(?:^|[^a-z0-9])post(?:$|[^a-z0-9])' -or $stem -match 'テスト後|試験後'
    $role = if ($isBefore -and $isAfter) { 'conflict' } elseif ($isBefore) { 'before' } elseif ($isAfter) { 'after' } else { '' }
    $stamp = $null
    $basis = ''
    if ($Kind -eq 'HPROF') {
        $header = [JMeterLogHeap.PerfLeakAnalyzer]::ReadHprofHeader([string]$File.Path)
        if ($header.Valid -and $header.TimestampMs -gt 0) {
            try { $stamp = [DateTimeOffset]::FromUnixTimeMilliseconds($header.TimestampMs).UtcDateTime; $basis = 'HPROF ヘッダー (UTC)' } catch { }
        }
    }
    if ($null -eq $stamp) {
        $match = [regex]::Match($stem,'(?<!\d)(20\d{6})[_T-]?(\d{6})(?!\d)')
        if ($match.Success) {
            $candidate = [datetime]::MinValue
            if ([datetime]::TryParseExact(($match.Groups[1].Value + $match.Groups[2].Value),'yyyyMMddHHmmss',[Globalization.CultureInfo]::InvariantCulture,[Globalization.DateTimeStyles]::None,[ref]$candidate)) {
                $stamp = $candidate; $basis = 'ファイル名'
            }
        }
    }
    [pscustomobject]@{ File = $File; Role = $role; Stamp = $stamp; Basis = $basis }
}

function Get-LogHeapFileNameStamp {
    # ファイル名の yyyyMMdd_HHmmss (コンテナの現地時刻) だけを取り出す。HPROF ヘッダー (UTC) とは基準が異なるため、GC 照合ではこちらを優先する
    param($File)
    $stem = [regex]::Replace([string]$File.Name, '\.(?:hprof(?:\.gz)?|txt)$','',[Text.RegularExpressions.RegexOptions]::IgnoreCase)
    $match = [regex]::Match($stem,'(?<!\d)(20\d{6})[_T-]?(\d{6})(?!\d)')
    if (-not $match.Success) { return $null }
    $candidate = [datetime]::MinValue
    if ([datetime]::TryParseExact(($match.Groups[1].Value + $match.Groups[2].Value),'yyyyMMddHHmmss',[Globalization.CultureInfo]::InvariantCulture,[Globalization.DateTimeStyles]::None,[ref]$candidate)) { return $candidate }
    return $null
}

function New-LogHeapDiagnosticRow {
    param($GroupFile, [string]$Evidence, [string]$Status, [hashtable]$Values = @{})
    $row = [ordered]@{
        Service = [string]$GroupFile.Service
        Container = [string]$GroupFile.Container
        TaskId = [string]$GroupFile.TaskId
        Evidence = $Evidence
        Status = $Status
        Candidate = ''
        Program = ''
        ClassFile = ''
        SourceFile = ''
        BeforeCount = $null
        AfterCount = $null
        DeltaCount = $null
        BeforeBytes = $null
        AfterBytes = $null
        DeltaBytes = $null
        RetainedDeltaBytes = $null
        RetainedBytes = $null
        Origin = ''
        PathToRoot = ''
        CollectionSize = $null
        TotalBeforeBytes = $null
        TotalAfterBytes = $null
        GcMeta = $null
        Detail = ''
    }
    foreach ($key in $Values.Keys) { $row[$key] = $Values[$key] }
    [pscustomobject]$row
}

function Get-LogHeapClassFileHint {
    param([string]$ClassName, [string]$ProgramName)
    if (-not $ProgramName) { return '' }
    $classStem = $ClassName -replace '(?:\[\])+$',''
    $java = if ($ProgramName -match '\A[\p{L}_$][\p{L}\p{Nd}_$]*(?:\.[\p{L}_$][\p{L}\p{Nd}_$]*)*\z') {
        $ProgramName.Replace('.','/') + '.java'
    } else { '' }
    if ($classStem -match '\$\$Lambda\$' -or $classStem -notmatch '\A[\p{L}_$][\p{L}\p{Nd}_$]*(?:\.[\p{L}_$][\p{L}\p{Nd}_$]*)*\z') { return $java }
    $classFile = $classStem.Replace('.','/') + '.class'
    if ($java) { return ($classFile + ' / ' + $java) }
    return $classFile
}

function Format-LogHeapBytes {
    param([long]$Bytes)
    $abs = [Math]::Abs($Bytes)
    $sign = if ($Bytes -lt 0) { '-' } else { '' }
    if ($abs -ge 1073741824L) { return ('{0}{1:N2} GB ({2:N0} B)' -f $sign, ($abs / 1073741824.0), $Bytes) }
    if ($abs -ge 1048576L) { return ('{0}{1:N2} MB ({2:N0} B)' -f $sign, ($abs / 1048576.0), $Bytes) }
    if ($abs -ge 1024L) { return ('{0}{1:N1} KB ({2:N0} B)' -f $sign, ($abs / 1024.0), $Bytes) }
    return ('{0:N0} B' -f $Bytes)
}

function Format-LogHeapDeltaBytes {
    param([long]$Bytes)
    $abs = [Math]::Abs($Bytes)
    $sign = if ($Bytes -gt 0) { '+' } elseif ($Bytes -lt 0) { '-' } else { '' }
    if ($abs -ge 1073741824L) { return ('{0}{1:N2} GB ({0}{2:N0} B)' -f $sign, ($abs / 1073741824.0), $abs) }
    if ($abs -ge 1048576L) { return ('{0}{1:N2} MB ({0}{2:N0} B)' -f $sign, ($abs / 1048576.0), $abs) }
    if ($abs -ge 1024L) { return ('{0}{1:N1} KB ({0}{2:N0} B)' -f $sign, ($abs / 1024.0), $abs) }
    return ('{0}{1:N0} B' -f $sign, $abs)
}

function Format-LogHeapShortBytes {
    param([long]$Bytes, [switch]$Signed)
    $abs = [Math]::Abs($Bytes)
    $sign = if ($Bytes -lt 0) { '-' } elseif ($Signed -and $Bytes -gt 0) { '+' } else { '' }
    if ($abs -ge 1073741824L) { return ('{0}{1:N2} GB' -f $sign, ($abs / 1073741824.0)) }
    if ($abs -ge 1048576L) { return ('{0}{1:N2} MB' -f $sign, ($abs / 1048576.0)) }
    if ($abs -ge 1024L) { return ('{0}{1:N1} KB' -f $sign, ($abs / 1024.0)) }
    return ('{0}{1:N0} B' -f $sign, $abs)
}

function Format-LogHeapOffset {
    param([int]$OffsetMinutes)
    $sign = if ($OffsetMinutes -ge 0) { '+' } else { '-' }
    $abs = [Math]::Abs($OffsetMinutes)
    return ('{0}{1:D2}:{2:D2}' -f $sign, [int][Math]::Floor($abs / 60), ($abs % 60))
}

function Invoke-LogHeapLeakAnalysis {
    param([AllowEmptyCollection()][object[]]$Files)
    if ($null -eq $Files -or $Files.Count -eq 0) { return }
    if (-not ('JMeterLogHeap.PerfLeakAnalyzer' -as [type])) {
        Add-Type -TypeDefinition ([IO.File]::ReadAllText($script:LogHeapAnalyzerPath,[Text.Encoding]::UTF8)) -ErrorAction Stop
    }
    $targets = [Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    foreach ($file in $Files) {
        $kind = if ($file.Name -match '\.hprof(?:\.gz)?$') { 'HPROF' } elseif ($file.Name -match '\.txt$') { 'ヒストグラム' } else { continue }
        $key = ([string]$file.Service + "`t" + [string]$file.Container + "`t" + [string]$file.TaskId + "`t" + $kind)
        if (-not $targets.ContainsKey($key)) { $targets[$key] = [pscustomobject]@{ Kind = $kind; Files = [Collections.Generic.List[object]]::new() } }
        $targets[$key].Files.Add($file)
    }
    foreach ($key in @($targets.Keys | Sort-Object)) {
        $group = $targets[$key]; $kind = [string]$group.Kind; $ex = $group.Files[0]
        Set-LogHeapCapturePair $ex $kind $null $null '前後ペア未確定'
        if ($group.Files.Count -gt 16) {
            New-LogHeapDiagnosticRow $ex $kind '比較不可' @{ Detail = '同一対象の採取候補が16件を超えています。試験ごとにファイルを分けてください。' }
            continue
        }
        try {
            $stamps = @($group.Files | ForEach-Object { Get-LogHeapCaptureStamp $_ $kind })
            $be = @($stamps | Where-Object Role -eq before); $af = @($stamps | Where-Object Role -eq after)
            $bad = @($stamps | Where-Object Role -eq conflict)
            $before = $null; $after = $null; $reason = ''; $method = ''; $reference = $null
            if ($bad.Count -gt 0 -or $be.Count -gt 1 -or $af.Count -gt 1) {
                $reason = '前後ラベルが曖昧です。1試験の Before/After を各1件に絞ってください。'
            } elseif ($be.Count -eq 1 -and $af.Count -eq 1) {
                $before = $be[0]; $after = $af[0]; $method = 'ファイル名の前後ラベル'
                if ($null -ne $before.Stamp -and $null -ne $after.Stamp -and $before.Basis -eq $after.Basis -and $before.Stamp -ge $after.Stamp) {
                    $reason = 'Before の取得時刻が After 以上です。ラベルと実際の取得順を確認してください。'
                }
            } elseif ($stamps.Count -eq 2) {
                $ordered = @($stamps | Sort-Object Stamp)
                if ($null -ne $ordered[0].Stamp -and $null -ne $ordered[1].Stamp -and $ordered[0].Basis -eq $ordered[1].Basis -and
                        $ordered[0].Stamp -lt $ordered[1].Stamp -and $ordered[0].Role -ne 'after' -and $ordered[1].Role -ne 'before') {
                    $before = $ordered[0]; $after = $ordered[1]; $method = '採取日時 (' + $before.Basis + ')'
                } else { $reason = '採取順が確定できません。信頼できる日時または明確な前後ラベルが必要です。' }
            } elseif ($stamps.Count -eq 1) {
                $reason = '前後ペアがありません。単一時点の大きいクラス・保持元を参考表示します。'
                $reference = $stamps[0]
            } else { $reason = '安全に前後を確定できません。1試験の Before/After を各1件に絞ってください。' }
            if ($reason) {
                $filesText = ($group.Files | ForEach-Object { [string]$_.Source }) -join ' / '
                $status = if ($reference) { '単一時点' } else { '比較不可' }
                New-LogHeapDiagnosticRow $ex $kind $status @{ SourceFile = $filesText; Detail = $reason }
                Set-LogHeapCapturePair $ex $kind $null $null $reason
                if (-not $reference) { continue }
            }
            $first = $before; $last = $after
            if ($reference) { if ($reference.Role -eq 'before') { $first = $reference } else { $last = $reference } }
            $a = $null; $b = $null; $invalid = $false
            foreach ($stamp in @($first,$last)) {
                if ($null -eq $stamp) { continue }
                $path = [string]$stamp.File.Path
                $fileSize = ([IO.FileInfo]::new($path)).Length
                if ($kind -eq 'ヒストグラム') {
                    if ($fileSize -gt 64MB) { throw 'ヒストグラムの処理上限 (64 MiB) を超えました。' }
                    $parsed = [JMeterLogHeap.PerfLeakAnalyzer]::ParseHistogram($path)
                } else {
                    if ($fileSize -gt 12GB) { throw 'HPROF ファイルの処理上限 (12 GiB) を超えました。' }
                    $parsed = [JMeterLogHeap.PerfLeakAnalyzer]::AnalyzeHprof($path,[string[]]@(),2500000)
                }
                $phase = if ($stamp -eq $first) { 'Before' } else { 'After' }
                if (-not $parsed.Valid) {
                    $invalid = $true
                    New-LogHeapDiagnosticRow $ex $kind '読込不可' @{ SourceFile = [string]$stamp.File.Source; Detail = $phase + '：' + $parsed.Warning }
                } else {
                    if ($parsed.Warning) { New-LogHeapDiagnosticRow $ex $kind '注意' @{ SourceFile = [string]$stamp.File.Source; Detail = $phase + '：' + $parsed.Warning } }
                    if ($phase -eq 'Before') { $a = $parsed } else { $b = $parsed }
                }
            }
            $pair = $null -ne $a -and $null -ne $b -and -not $invalid
            if ($pair) { Set-LogHeapCapturePair $ex $kind $first $last '' }
            elseif ($invalid) { Set-LogHeapCapturePair $ex $kind $null $null '読込不可の採取ファイルを比較から除外しました。' }
            if ($null -eq $a -and $null -eq $b) { continue }
            $source = (@($first,$last) | Where-Object { $null -ne $_ } | ForEach-Object { [string]$_.File.Source }) -join ' → '
            $graphPair = $kind -eq 'HPROF' -and $pair -and $a.IsDetailedGraph -and $b.IsDetailedGraph
            $totalBefore = $null; $totalAfter = $null
            if ($kind -eq 'ヒストグラム') {
                if ($null -ne $a) { $totalBefore = [long]$a.TotalBytes }
                if ($null -ne $b) { $totalAfter = [long]$b.TotalBytes }
            } else {
                if ($null -ne $a) { $totalBefore = [long]$a.TotalShallowBytes }
                if ($null -ne $b) { $totalAfter = [long]$b.TotalShallowBytes }
            }
            $detail = if ($pair) { $method + 'で選択。同一 JVM・試験・採取条件はメタデータなしのため未照合。増加は候補でありリーク確定ではありません。' }
                      else { '前後差分は未計測です。' }
            if ($kind -eq 'HPROF') {
                $detail += ' 浅いサイズ・保持量は64ビット HotSpot（圧縮参照、8 B境界）を仮定した推定です。'
                if ($pair -and -not $graphPair) { $detail += ' 両時点の参照グラフが揃わないため保持差分は未計測です。' }
            }
            New-LogHeapDiagnosticRow $ex $kind $(if ($pair) { '前後比較（取得元未照合）' } else { '単一時点の参考' }) @{
                SourceFile = $source; Detail = $detail
                TotalBeforeBytes = $totalBefore; TotalAfterBytes = $totalAfter
                DeltaBytes = $(if ($pair -and $null -ne $totalBefore -and $null -ne $totalAfter) { $totalAfter - $totalBefore } else { $null })
            }
            $keys = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
            if ($null -ne $a) { $keys.UnionWith($a.ByClass.Keys) }
            if ($null -ne $b) { $keys.UnionWith($b.ByClass.Keys) }
            $results = [Collections.Generic.List[object]]::new()
            $byteField = if ($kind -eq 'HPROF') { 'ShallowBytes' } else { 'Bytes' }
            foreach ($class in $keys) {
                $at = if ($null -ne $a -and $a.ByClass.ContainsKey($class)) { $a.ByClass[$class] }
                $bt = if ($null -ne $b -and $b.ByClass.ContainsKey($class)) { $b.ByClass[$class] }
                $entry = if ($bt) { $bt } else { $at }
                $ac = if ($null -ne $a) { if ($null -ne $at) { [long]$at.Instances } else { 0L } }
                $bc = if ($null -ne $b) { if ($null -ne $bt) { [long]$bt.Instances } else { 0L } }
                $ab = if ($null -ne $a) { if ($null -ne $at) { [long]$at.$byteField } else { 0L } }
                $bb = if ($null -ne $b) { if ($null -ne $bt) { [long]$bt.$byteField } else { 0L } }
                $dc = if ($pair) { $bc - $ac }
                $db = if ($pair) { $bb - $ab }
                $dr = if ($graphPair) { $(if ($null -ne $bt) { [long]$bt.RetainedBytes } else { 0L }) - $(if ($null -ne $at) { [long]$at.RetainedBytes } else { 0L }) }
                $retAfter = if ($kind -eq 'HPROF' -and $null -ne $bt -and $b.IsDetailedGraph) { [long]$bt.RetainedBytes }
                            elseif ($kind -eq 'HPROF' -and -not $pair -and $null -ne $at -and $a.IsDetailedGraph) { [long]$at.RetainedBytes }
                $rank = if ($pair) { [Math]::Max([long]$db,[long]$dr) } else { [Math]::Max([long]$ab,[long]$bb) }
                if ($pair -and $rank -le 0 -and $dc -le 0) { continue }
                $classDetail = [string]$entry.Origin
                $results.Add([pscustomobject]@{ Rank = $rank; DCount = $dc; Class = $class; Program = $entry.ProgramName
                    AC = $ac; BC = $bc; AB = $ab; BB = $bb; DB = $db; DR = $dr; RetAfter = $retAfter; Detail = $classDetail })
            }
            $by = @(@{Expression = {'アプリ / 業務候補' -eq $_.Detail}; Descending = $true},
                @{Expression = {$_.Rank}; Descending = $true}, @{Expression = {$_.DCount}; Descending = $true}, 'Class')
            foreach ($r in @($results | Sort-Object -Property $by | Select-Object -First 40)) {
                $program = [string]$r.Program
                if ($r.Detail -ne 'アプリ / 業務候補') { $program = '' }
                New-LogHeapDiagnosticRow $ex $kind $(if ($pair) { '増加候補' } else { '大きいクラス（参考）' }) @{
                    Candidate = $r.Class; Program = $program; ClassFile = (Get-LogHeapClassFileHint $r.Class $program)
                    SourceFile = $source; Origin = $r.Detail
                    BeforeCount = $r.AC; AfterCount = $r.BC; DeltaCount = $r.DCount
                    BeforeBytes = $r.AB; AfterBytes = $r.BB; DeltaBytes = $r.DB
                    RetainedDeltaBytes = $r.DR; RetainedBytes = $r.RetAfter
                    Detail = $r.Detail + $(if ($program) { '（クラス名から推定したプログラム名）' } else { '' })
                }
            }
            if ($pair -and $results.Count -eq 0) {
                New-LogHeapDiagnosticRow $ex $kind 'クラス増加候補なし' @{ Detail = '比較した2時点でクラス集計の増加候補がありません。リークがないことの証明ではありません。' }
            }
            if ($kind -eq 'HPROF') {
                $graph = if ($null -ne $b -and $b.IsDetailedGraph) { $b } elseif (-not $pair -and $null -ne $a -and $a.IsDetailedGraph) { $a }
                if ($null -ne $graph) {
                    $baseline = [Collections.Generic.Dictionary[string,long]]::new([StringComparer]::Ordinal)
                    if ($graphPair) { foreach ($ret in $a.StaticRetainers) { $baseline[$ret.Key] = $ret.RetainedBytes } }
                    $staticRows = @($graph.StaticRetainers | Where-Object { $_.RetainedBytes -ge 16384 } | Select-Object -First 20)
                    if ($graphPair) {
                        # 前後比較では、絶対量の上位 20 件に入らない「増えている Static 保持元」を先に拾う
                        $grown = @($graph.StaticRetainers | Where-Object { $baseline.ContainsKey($_.Key) -and $_.RetainedBytes - $baseline[$_.Key] -gt 0 } |
                            Sort-Object @{ Expression = { $_.RetainedBytes - $baseline[$_.Key] }; Descending = $true } | Select-Object -First 20)
                        $seenStatic = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
                        $staticRows = @(@($grown) + @($staticRows) | Where-Object { $seenStatic.Add([string]$_.Key) } | Select-Object -First 20)
                    }
                    foreach ($ret in $staticRows) {
                        $delta = if ($graphPair -and $baseline.ContainsKey($ret.Key)) { $ret.RetainedBytes - $baseline[$ret.Key] }
                        $classHint = ''
                        $dot = $ret.Key.LastIndexOf('.')
                        if ($dot -gt 0) { $classHint = Get-LogHeapClassFileHint $ret.Key.Substring(0,$dot) $ret.ProgramName }
                        New-LogHeapDiagnosticRow $ex $kind 'Static 保持元（参考）' @{
                            Candidate = $ret.DisplayName; Program = $ret.ProgramName; ClassFile = $classHint; SourceFile = $source
                            Origin = [string]$ret.Origin; RetainedBytes = [long]$ret.RetainedBytes; RetainedDeltaBytes = $delta
                            PathToRoot = [string]$ret.PathToRoot
                            Detail = ('参照経路: ' + $ret.PathToRoot + (' / 保持量 {0}（推定）' -f (Format-LogHeapBytes ([long]$ret.RetainedBytes))) +
                                $(if ($null -eq $delta) { ' / 保持差分は未計測' } else { '' }))
                        }
                    }
                    foreach ($ret in @($graph.TopDominators | Where-Object { $_.ProgramName } | Select-Object -First 8)) {
                        $domHint = Get-LogHeapClassFileHint ([string]$ret.TargetClass) ([string]$ret.ProgramName)
                        New-LogHeapDiagnosticRow $ex $kind '参照経路（参考）' @{
                            Candidate = $ret.DisplayName; Program = $ret.ProgramName; ClassFile = $domHint; SourceFile = $source
                            Origin = [string]$ret.Origin; RetainedBytes = [long]$ret.RetainedBytes; PathToRoot = [string]$ret.PathToRoot
                            Detail = ('参照経路: ' + $ret.PathToRoot + (' / 保持量 {0}（推定・単一時点）' -f (Format-LogHeapBytes ([long]$ret.RetainedBytes))))
                        }
                    }
                    if ($null -ne $graph.LargeCollections -and $graph.LargeCollections.Count -gt 0) {
                        $cols = @($graph.LargeCollections | Where-Object { $_.ElementCount -ge 1000 -or $_.RetainedBytes -ge 1048576 } |
                            Sort-Object @{ Expression = { $_.OwnerOrigin -eq 'アプリ / 業務候補' }; Descending = $true },
                                @{ Expression = { $_.RetainedBytes }; Descending = $true },
                                @{ Expression = { $_.ElementCount }; Descending = $true } | Select-Object -First 10)
                        foreach ($col in $cols) {
                            $colProg = if ($col.OwnerOrigin -eq 'アプリ / 業務候補') { [string]$col.OwnerProgram } else { '' }
                            $colHint = if ($colProg) { Get-LogHeapClassFileHint $colProg $colProg } else { '' }
                            New-LogHeapDiagnosticRow $ex $kind '大規模コレクション（参考）' @{
                                Candidate = ('{0} ({1})' -f $col.CollectionType, $col.OwnerLabel)
                                Program = $colProg; ClassFile = $colHint; SourceFile = $source
                                Origin = [string]$col.OwnerOrigin; RetainedBytes = [long]$col.RetainedBytes
                                CollectionSize = [int]$col.ElementCount; PathToRoot = [string]$col.PathToRoot
                                Detail = ('要素数 {0:N0} 件 / 保持量 {1}（推定） / 参照経路: {2}' -f $col.ElementCount, (Format-LogHeapBytes ([long]$col.RetainedBytes)), $col.PathToRoot)
                            }
                        }
                    }
                }
            }
        } catch {
            New-LogHeapDiagnosticRow $ex $kind '処理不可' @{ Detail = $_.Exception.Message }
        }
    }
}

function Get-LogHeapGcKey {
    param([string]$Service,[string]$Container,[string]$Task)
    return ($Service.ToLowerInvariant() + "`t" + $Container.ToLowerInvariant() + "`t" + $Task)
}

function Set-LogHeapCapturePair {
    param($GroupFile,[string]$Kind,$Before,$After,[string]$Issue)
    if ($null -eq $script:LogHeapCaptureTimes) { return }
    $key = Get-LogHeapGcKey $GroupFile.Service $GroupFile.Container $GroupFile.TaskId
    if (-not $script:LogHeapCaptureTimes.ContainsKey($key)) {
        $script:LogHeapCaptureTimes[$key] = [pscustomobject]@{
            Service = $GroupFile.Service; Container = $GroupFile.Container; TaskId = $GroupFile.TaskId; Kinds = @{}
        }
    }
    $parts = @{ Issue = $Issue }
    foreach ($role in 'before','after') {
        $capture = if ($role -eq 'before') { $Before } else { $After }
        if ($null -eq $capture) { continue }
        $parts[$role] = [pscustomobject]@{
            FileName = [string]$capture.File.Name
            NameStamp = (Get-LogHeapFileNameStamp $capture.File)
            HeaderStamp = $(if ($capture.Basis -eq 'HPROF ヘッダー (UTC)') { $capture.Stamp } else { $null })
        }
    }
    $script:LogHeapCaptureTimes[$key].Kinds[$Kind] = $parts
}

function Convert-LogHeapGcCapture {
    param($Entry,$Window)
    if ($Window.Utc) {
        if ($null -ne $Entry.HeaderStamp) { return ([datetime]$Entry.HeaderStamp).Ticks }
        if ($null -ne $Entry.NameStamp -and $null -ne $Window.LocalOffset) {
            return (([datetime]$Entry.NameStamp).Ticks - [long]$Window.LocalOffset * [TimeSpan]::TicksPerMinute)
        }
        return $null
    }
    # Without an offset, a filename and the log's displayed clock can only be
    # compared provisionally; an HPROF UTC header is not a wall-clock value.
    if ($null -ne $Entry.NameStamp) { return ([datetime]$Entry.NameStamp).Ticks }
    return $null
}

function Add-LogHeapGcConsistencyRows {
    param($WindowsByTask)
    if ($null -eq $script:LogHeapCaptureTimes -or $script:LogHeapCaptureTimes.Count -eq 0) { return }
    foreach ($key in @($script:LogHeapCaptureTimes.Keys | Sort-Object)) {
        $cap = $script:LogHeapCaptureTimes[$key]
        $names = [Collections.Generic.List[string]]::new()
        $notes = [Collections.Generic.List[string]]::new()
        $hard = $false; $soft = $false; $valid = 0; $evaluated = 0
        $taskEvidence = $null
        if ($null -ne $WindowsByTask -and $WindowsByTask.ContainsKey($key)) { $taskEvidence = $WindowsByTask[$key] }
        $windows = @()
        if ($null -ne $taskEvidence) {
            $windows = @(Join-LogHeapGcWindows $taskEvidence.Windows)
            if ($taskEvidence.Incomplete) { $soft = $true; $notes.Add('GC 記録の一部は読込エラーまたは処理上限のため確認できません') }
        }
        $uniqueOffsets = @($windows | ForEach-Object { if ($_.Utc -and $null -ne $_.LocalOffset) { [int]$_.LocalOffset } } | Select-Object -Unique)
        $primaryOffset = if ($uniqueOffsets.Count -eq 1) { $uniqueOffsets[0] } else { $null }

        if ($windows.Count -eq 0) { $notes.Add('同じコンテナ・サービス・タスクの比較可能な時刻付き GC 記録がありません') }
        else {
            foreach ($w in @($windows | Select-Object -First 4)) {
                $fmt = 'yyyy/MM/dd HH:mm:ss'
                $utcStart = [datetime]::new($w.First).ToString($fmt)
                $utcEnd = [datetime]::new($w.Last).ToString($fmt)
                if ($w.Utc -and $null -ne $w.LocalOffset) {
                    $offTicks = [long]$w.LocalOffset * [TimeSpan]::TicksPerMinute
                    $locStart = [datetime]::new($w.First + $offTicks).ToString($fmt)
                    $locEnd = [datetime]::new($w.Last + $offTicks).ToString($fmt)
                    $offLabel = Format-LogHeapOffset ([int]$w.LocalOffset)
                    $notes.Add(('gc.log {0} ～ {1} ({2} / UTC: {3} ～ {4})' -f $locStart, $locEnd, $offLabel, $utcStart, $utcEnd))
                } else {
                    $notes.Add(('gc.log {0} ～ {1} ({2})' -f $utcStart, $utcEnd, $(if ($w.Utc) { 'UTC' } else { 'ログ表記・オフセット不明' })))
                }
            }
            if ($windows.Count -gt 4) { $notes.Add("GC 記録区間は計 $($windows.Count) 件です") }
            if ($windows.Count -gt 1) { $soft = $true; $notes.Add('複数の GC 記録区間があります（JVM 再起動または未記録区間あり）。区間をまたいで連続とはみなしません') }
        }
        $captureDisplay = [Collections.Generic.List[string]]::new()
        foreach ($kind in @('ヒストグラム','HPROF')) {
            if (-not $cap.Kinds.ContainsKey($kind)) { continue }
            $pair = $cap.Kinds[$kind]
            $bDisp = ''; $aDisp = ''
            foreach ($role in 'before','after') {
                if (-not $pair.ContainsKey($role)) { continue }
                $entry = $pair[$role]
                if ($entry.FileName) { $names.Add([string]$entry.FileName) }
                $label = $kind + ' ' + $role
                $tsText = ''
                if ($null -ne $entry.HeaderStamp) {
                    $utcText = ([datetime]$entry.HeaderStamp).ToString('yyyy/MM/dd HH:mm:ss')
                    if ($null -ne $primaryOffset) {
                        $locDt = [datetime]::new(([datetime]$entry.HeaderStamp).Ticks + [long]$primaryOffset * [TimeSpan]::TicksPerMinute)
                        $tsText = ('{0} ({1} / UTC {2})' -f $locDt.ToString('yyyy/MM/dd HH:mm:ss'), (Format-LogHeapOffset $primaryOffset), $utcText)
                    } else {
                        $tsText = ($utcText + ' (UTC)')
                    }
                    $notes.Add($label + ': ' + ([datetime]$entry.HeaderStamp).ToString('yyyy/MM/dd HH:mm:ss.fff') + ' (HPROF ヘッダー UTC)')
                } elseif ($null -ne $entry.NameStamp) {
                    $tsText = ([datetime]$entry.NameStamp).ToString('yyyy/MM/dd HH:mm:ss') + ' (ファイル名)'
                    $notes.Add($label + ': ' + $tsText)
                } else {
                    $tsText = '時刻不明'
                }
                if ($role -eq 'before') { $bDisp = $tsText } else { $aDisp = $tsText }
            }
            if ($bDisp -or $aDisp) {
                $captureDisplay.Add(('{0}: {1} → {2}' -f $kind, $(if ($bDisp) { $bDisp } else { '-' }), $(if ($aDisp) { $aDisp } else { '-' })))
            }
            if ($pair.Issue -or -not $pair.ContainsKey('before') -or -not $pair.ContainsKey('after')) {
                $soft = $true
                $notes.Add($kind + ' の有効な前後ペアが確定していません' + $(if ($pair.Issue) { ': ' + $pair.Issue } else { '' }))
                continue
            }
            $valid++
            $before = $pair.before; $after = $pair.after
            $comparable = 0; $matches = 0; $reversed = 0; $seenBefore = $false; $seenAfter = $false; $wallReference = $false
            foreach ($w in $windows) {
                $bt = Convert-LogHeapGcCapture $before $w
                $at = Convert-LogHeapGcCapture $after $w
                if ($null -eq $bt -or $null -eq $at) { continue }
                if (-not $w.Utc) {
                    $soft = $true
                    $wallReference = $true
                    continue
                }
                $comparable++
                if ($bt -ge $at) { $reversed++; continue }
                if ($bt -gt $w.Last) { $seenBefore = $true; continue }
                if ($at -lt $w.First) { $seenAfter = $true; continue }
                if ($w.First -lt $w.Last) { $matches++ }
            }
            if ($wallReference) { $notes.Add($kind + ': GC ログの UTC オフセットがないため、ファイル名とログ表記の時刻は参考です') }
            if ($comparable -eq 0) {
                $soft = $true
                if ($windows.Count -gt 0) { $notes.Add($kind + ': 採取と GC 記録を同じ時刻基準にできないか、採取時刻を取得できません') }
                continue
            }
            $evaluated++
            if ($reversed -eq $comparable) {
                $hard = $true; $notes.Add($kind + ' の Before が After 以後です')
            } elseif ($matches -eq 0) {
                if (-not $taskEvidence.Incomplete -and $comparable -eq $windows.Count -and
                    $reversed -eq 0 -and ($seenBefore -xor $seenAfter)) {
                    if (($windows | Where-Object { $_.First -eq $_.Last } | Select-Object -First 1)) { $soft = $true }
                    else { $hard = $true }
                    $notes.Add($kind + ' の前後区間は観測できた GC 記録と重なりません')
                } else { $soft = $true; $notes.Add($kind + ': 重複する連続 GC 記録を確認できません') }
            } elseif ($comparable -lt $windows.Count -or $reversed -gt 0) { $soft = $true }
        }
        # Check different acquisition methods only in a proven shared clock.
        if ($cap.Kinds.ContainsKey('HPROF') -and $cap.Kinds.ContainsKey('ヒストグラム')) {
            $h = $cap.Kinds['HPROF']; $c = $cap.Kinds['ヒストグラム']
            if (-not $h.Issue -and -not $c.Issue -and $uniqueOffsets.Count -eq 1) {
                $basis = [pscustomobject]@{ Utc = $true; LocalOffset = $uniqueOffsets[0] }
                foreach ($role in 'before','after') {
                    if (-not $h.ContainsKey($role) -or -not $c.ContainsKey($role)) { continue }
                    $a = Convert-LogHeapGcCapture $h[$role] $basis
                    $b = Convert-LogHeapGcCapture $c[$role] $basis
                    if ($null -ne $a -and $null -ne $b -and [Math]::Abs($a - $b) -ge [TimeSpan]::FromMinutes(30).Ticks) {
                        $soft = $true; $notes.Add($role + ' のヒストグラムと HPROF が30分以上離れています')
                    }
                }
            }
        }
        $verdict = if ($hard) { '不一致' } elseif ($windows.Count -eq 0 -or $valid -eq 0) { '照合不可' }
            elseif ($soft -or $evaluated -lt $valid) { '要確認' } else { '一致' }
        $notes.Add('記録時刻の照合です。同一 JVM・同一試験やダンプ取得時の GC の発生、メモリリークを証明するものではありません')
        Write-Host ('      GC照合 [{0} / {1} / {2}]: {3}' -f $cap.Service, $cap.Container, $cap.TaskId, $verdict)

        # 構造化メタデータ (レポートの「gc.log との突き合わせ結果」セクションで直接活用)
        $gcTotal = 0; $fullTotal = 0; $evacTotal = 0
        $firstMb = [double]::NaN; $lastMb = [double]::NaN; $minMb = [double]::NaN; $maxMb = [double]::NaN; $capMb = [double]::NaN
        foreach ($w in $windows) {
            $gcTotal += [int]$w.GcCount
            $fullTotal += [int]$w.FullGcCount
            $evacTotal += [int]$w.EvacFailCount
            if (-not [double]::IsNaN($w.FirstHeapAfterMb)) {
                if ([double]::IsNaN($firstMb)) { $firstMb = $w.FirstHeapAfterMb }
                $lastMb = $w.LastHeapAfterMb
            }
            if (-not [double]::IsNaN($w.MinHeapAfterMb) -and ([double]::IsNaN($minMb) -or $w.MinHeapAfterMb -lt $minMb)) { $minMb = $w.MinHeapAfterMb }
            if (-not [double]::IsNaN($w.MaxHeapAfterMb) -and ([double]::IsNaN($maxMb) -or $w.MaxHeapAfterMb -gt $maxMb)) { $maxMb = $w.MaxHeapAfterMb }
            if (-not [double]::IsNaN($w.HeapCapacityMb) -and ([double]::IsNaN($capMb) -or $w.HeapCapacityMb -gt $capMb)) { $capMb = $w.HeapCapacityMb }
        }
        $meta = [pscustomobject]@{
            Verdict = $verdict
            Windows = $windows
            Incomplete = $(if ($null -ne $taskEvidence) { [bool]$taskEvidence.Incomplete } else { $false })
            CaptureDisplay = @($captureDisplay.ToArray())
            PrimaryOffset = $primaryOffset
            GcCount = $gcTotal
            FullGcCount = $fullTotal
            EvacFailCount = $evacTotal
            FirstHeapAfterMb = $firstMb
            LastHeapAfterMb = $lastMb
            MinHeapAfterMb = $minMb
            MaxHeapAfterMb = $maxMb
            HeapCapacityMb = $capMb
            Notes = @($notes.ToArray())
        }
        New-LogHeapDiagnosticRow $cap '照合' ('GC照合: ' + $verdict) @{
            SourceFile = ($names.ToArray() -join ' / ')
            Detail = ($notes.ToArray() -join '。') + '。'
            GcMeta = $meta
        }
    }
}

function Join-LogHeapGcWindows {
    param($Windows)
    # Merge overlapping rotations only if timestamps and inferred JVM boot agree.
    $last = $null
    foreach ($w in @($Windows | Sort-Object First,Last)) {
        $gcCnt = if ($null -ne $w.PSObject.Properties['GcCount']) { [int]$w.GcCount } else { 0 }
        $fullCnt = if ($null -ne $w.PSObject.Properties['FullGcCount']) { [int]$w.FullGcCount } else { 0 }
        $evacCnt = if ($null -ne $w.PSObject.Properties['EvacFailCount']) { [int]$w.EvacFailCount } else { 0 }
        $fMb = if ($null -ne $w.PSObject.Properties['FirstHeapAfterMb']) { [double]$w.FirstHeapAfterMb } else { [double]::NaN }
        $lMb = if ($null -ne $w.PSObject.Properties['LastHeapAfterMb']) { [double]$w.LastHeapAfterMb } else { [double]::NaN }
        $mnMb = if ($null -ne $w.PSObject.Properties['MinHeapAfterMb']) { [double]$w.MinHeapAfterMb } else { [double]::NaN }
        $mxMb = if ($null -ne $w.PSObject.Properties['MaxHeapAfterMb']) { [double]$w.MaxHeapAfterMb } else { [double]::NaN }
        $cpMb = if ($null -ne $w.PSObject.Properties['HeapCapacityMb']) { [double]$w.HeapCapacityMb } else { [double]::NaN }

        if ($null -ne $last -and $last.Utc -eq $w.Utc -and $last.LocalOffset -eq $w.LocalOffset -and
            $null -ne $last.Boot -and $null -ne $w.Boot -and
            [Math]::Abs($w.Boot - $last.Boot) -le [TimeSpan]::FromSeconds(3).Ticks) {
            $last.Last = [Math]::Max($last.Last,$w.Last)
            $last.GcCount += $gcCnt
            $last.FullGcCount += $fullCnt
            $last.EvacFailCount += $evacCnt
            if ([double]::IsNaN($last.FirstHeapAfterMb) -and -not [double]::IsNaN($fMb)) { $last.FirstHeapAfterMb = $fMb }
            if (-not [double]::IsNaN($lMb)) { $last.LastHeapAfterMb = $lMb }
            if (-not [double]::IsNaN($mnMb) -and ([double]::IsNaN($last.MinHeapAfterMb) -or $mnMb -lt $last.MinHeapAfterMb)) { $last.MinHeapAfterMb = $mnMb }
            if (-not [double]::IsNaN($mxMb) -and ([double]::IsNaN($last.MaxHeapAfterMb) -or $mxMb -gt $last.MaxHeapAfterMb)) { $last.MaxHeapAfterMb = $mxMb }
            if (-not [double]::IsNaN($cpMb) -and ([double]::IsNaN($last.HeapCapacityMb) -or $cpMb -gt $last.HeapCapacityMb)) { $last.HeapCapacityMb = $cpMb }
            continue
        }
        if ($null -ne $last) { $last }
        $last = [pscustomobject]@{
            First = $w.First; Last = $w.Last; Utc = $w.Utc; LocalOffset = $w.LocalOffset; Boot = $w.Boot
            GcCount = $gcCnt; FullGcCount = $fullCnt; EvacFailCount = $evacCnt
            FirstHeapAfterMb = $fMb; LastHeapAfterMb = $lMb; MinHeapAfterMb = $mnMb; MaxHeapAfterMb = $mxMb; HeapCapacityMb = $cpMb
        }
    }
    if ($null -ne $last) { $last }
}

# Presentation only: keep acquisition, pair selection and GC clock verdicts unchanged.
function Get-LogHeapReportSummary {
    param([object[]]$Rows)
    $gc = [Collections.Generic.Dictionary[string,string]]::new([StringComparer]::Ordinal)
    $targets = [Collections.Generic.Dictionary[string,int]]::new([StringComparer]::Ordinal)
    foreach ($row in $Rows) {
        $key = Get-LogHeapGcKey $row.Service $row.Container $row.TaskId
        if ($row.Evidence -eq '照合') {
            $gc[$key] = ([string]$row.Status) -replace '^GC照合: ', ''
            continue
        }
        $state = switch ($row.Status) {
            '前後比較（取得元未照合）' { 3 }
            '単一時点の参考' { 2 }
            { $_ -in @('比較不可','読込不可','処理不可') } { 1 }
        }
        if ($null -eq $state) { continue }
        $kindKey = $key + "`t" + $row.Evidence
        if (-not $targets.ContainsKey($kindKey) -or $targets[$kindKey] -lt $state) { $targets[$kindKey] = $state }
    }
    $pairs = 0; $single = 0; $unavailable = 0
    foreach ($state in $targets.Values) {
        switch ($state) { 3 { $pairs++ } 2 { $single++ } 1 { $unavailable++ } }
    }
    $gcCounts = @{ '一致' = 0; '要確認' = 0; '不一致' = 0; '照合不可' = 0 }
    foreach ($status in $gc.Values) {
        if ($gcCounts.ContainsKey($status)) { $gcCounts[$status]++ }
    }

    $programs = [Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    $held = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $candidateRows = 0
    foreach ($row in $Rows) {
        if ($row.Status -eq '増加候補') { $candidateRows++ }
        if (-not $row.Program) { continue }
        $key = Get-LogHeapGcKey $row.Service $row.Container $row.TaskId
        $pairKey = $key + "`t" + $row.Evidence
        if (-not $targets.ContainsKey($pairKey) -or $targets[$pairKey] -ne 3) { continue }
        $gcStatus = if ($gc.ContainsKey($key)) { $gc[$key] } else { '照合不可' }
        $isStatic = $row.Status -like 'Static 保持元*' -and $row.Evidence -eq 'HPROF'
        $metric = ''; $value = 0L; $strength = 0
        if ($isStatic -and [long]$row.RetainedDeltaBytes -gt 0) {
            $metric = '保持サイズ（推定）'; $value = [long]$row.RetainedDeltaBytes; $strength = 4
        } elseif ($row.Status -eq '増加候補') {
            if ($row.Evidence -eq 'HPROF' -and [long]$row.RetainedDeltaBytes -gt 0) {
                $metric = '保持サイズ（推定）'; $value = [long]$row.RetainedDeltaBytes; $strength = 3
            } elseif ([long]$row.DeltaBytes -gt 0) {
                $metric = if ($row.Evidence -eq 'HPROF') { '浅いサイズ（推定）' } else { '浅いサイズ（実測）' }
                $value = [long]$row.DeltaBytes; $strength = 2
            } elseif ([long]$row.DeltaCount -gt 0) {
                $metric = '個数'; $value = [long]$row.DeltaCount; $strength = 1
            }
        }
        if ($strength -eq 0) { continue }
        $programKey = $key + "`t" + $row.Program
        if ($gcStatus -eq '不一致') { [void]$held.Add($programKey); continue }
        $group = $null
        if (-not $programs.TryGetValue($programKey, [ref]$group)) {
            $group = [pscustomobject]@{ Row = $row; Strength = 0; Value = 0L; Metric = ''; Gc = $gcStatus
                Sources = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal) }
            $programs.Add($programKey, $group)
        }
        [void]$group.Sources.Add([string]$row.Evidence)
        if ($strength -gt $group.Strength -or ($strength -eq $group.Strength -and (
            $value -gt $group.Value -or ($value -eq $group.Value -and
                [StringComparer]::Ordinal.Compare(($row.Evidence + $row.Candidate), ($group.Row.Evidence + $group.Row.Candidate)) -lt 0)))) {
            $group.Row = $row; $group.Strength = $strength; $group.Value = $value; $group.Metric = $metric
        }
    }

    $ranked = @($programs.Values | Sort-Object -Property @{ Expression = { $_.Strength }; Descending = $true },
        @{ Expression = { $_.Gc -eq '一致' }; Descending = $true }, @{ Expression = { $_.Value }; Descending = $true },
        @{ Expression = { $_.Row.Program } }, @{ Expression = { $_.Row.Service } }, @{ Expression = { $_.Row.Container } }, @{ Expression = { $_.Row.TaskId } })
    [pscustomobject]@{ TargetCount = $targets.Count; Pairs = $pairs; Single = $single; Unavailable = $unavailable
        CandidateRows = $candidateRows; Gc = $gcCounts; Held = $held.Count; ProgramCount = $ranked.Count
        Programs = @($ranked | Select-Object -First 5) }
}

function Build-LogHeapReportModel {
    param(
        [AllowEmptyCollection()][object[]]$Rows,
        $GcJvms = $null
    )
    $summary = Get-LogHeapReportSummary -Rows $Rows

    # タスク単位の GC分析結果マップ (-Section gc が同時有効な場合に連携)
    $gcJvmMap = [Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    if ($null -ne $GcJvms) {
        $jvmList = if ($GcJvms -is [System.Collections.IDictionary]) { @($GcJvms.Values) } else { @($GcJvms) }
        foreach ($j in $jvmList) {
            if ($null -eq $j) { continue }
            $jk = Get-LogHeapGcKey ([string]$j.Service) ([string]$j.Container) ([string]$j.Task)
            if (-not $gcJvmMap.ContainsKey($jk)) { $gcJvmMap[$jk] = $j }
        }
    }

    # タスク × 採取方法の状態、全体サイズ推移、GC照合行を整理
    $gcStatusByTask = [Collections.Generic.Dictionary[string,string]]::new([StringComparer]::Ordinal)
    $gcRowByTask = [Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    $pairStateByKind = [Collections.Generic.Dictionary[string,int]]::new([StringComparer]::Ordinal)
    $pairSummaryByTask = [Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    $taskInfoByKey = [Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    $pathHintsByProgram = [Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)

    foreach ($row in $Rows) {
        $tk = Get-LogHeapGcKey $row.Service $row.Container $row.TaskId
        if (-not $taskInfoByKey.ContainsKey($tk)) {
            $taskInfoByKey[$tk] = [pscustomobject]@{ Service = $row.Service; Container = $row.Container; TaskId = $row.TaskId }
        }
        if ($row.Evidence -eq '照合') {
            $gcStatusByTask[$tk] = ([string]$row.Status) -replace '^GC照合: ', ''
            $gcRowByTask[$tk] = $row
            continue
        }
        $state = switch ($row.Status) {
            '前後比較（取得元未照合）' { 3 }
            '単一時点の参考' { 2 }
            { $_ -in @('比較不可','読込不可','処理不可') } { 1 }
        }
        if ($null -ne $state) {
            $kk = $tk + "`t" + $row.Evidence
            if (-not $pairStateByKind.ContainsKey($kk) -or $pairStateByKind[$kk] -lt $state) { $pairStateByKind[$kk] = $state }
            if ($state -eq 3 -and $null -ne $row.DeltaBytes) {
                if (-not $pairSummaryByTask.ContainsKey($tk)) { $pairSummaryByTask[$tk] = @{} }
                $pairSummaryByTask[$tk][$row.Evidence] = [pscustomobject]@{
                    TotalBefore = $row.TotalBeforeBytes; TotalAfter = $row.TotalAfterBytes; DeltaBytes = [long]$row.DeltaBytes
                }
            }
        }
        # プログラム別の代表参照経路 (Static保持元 / 支配オブジェクト / 大規模コレクション) を集約
        if ($row.Program -and $row.PathToRoot) {
            $pk = $tk + "`t" + $row.Program
            $retVal = if ($null -ne $row.RetainedDeltaBytes -and [long]$row.RetainedDeltaBytes -gt 0) { [long]$row.RetainedDeltaBytes }
                      elseif ($null -ne $row.RetainedBytes) { [long]$row.RetainedBytes } else { 0L }
            if (-not $pathHintsByProgram.ContainsKey($pk) -or $retVal -gt $pathHintsByProgram[$pk].RetVal) {
                $pathHintsByProgram[$pk] = [pscustomobject]@{
                    Kind = $row.Status; Candidate = $row.Candidate; Path = [string]$row.PathToRoot; RetVal = $retVal
                }
            }
        }
    }

    # --- セクション 2: 優先調査プログラム・クラスファイル一覧 (上位15件 + 保留分) ---
    $progMap = [Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    $heldMap = [Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    $appCandCountByTask = [Collections.Generic.Dictionary[string,int]]::new([StringComparer]::Ordinal)

    foreach ($row in $Rows) {
        if (-not $row.Program) { continue }
        $tk = Get-LogHeapGcKey $row.Service $row.Container $row.TaskId
        $kk = $tk + "`t" + $row.Evidence
        if (-not $pairStateByKind.ContainsKey($kk) -or $pairStateByKind[$kk] -ne 3) { continue }
        $gcSt = if ($gcStatusByTask.ContainsKey($tk)) { $gcStatusByTask[$tk] } else { '照合不可' }
        $isStatic = $row.Status -like 'Static 保持元*' -and $row.Evidence -eq 'HPROF'
        $metric = ''; $value = 0L; $strength = 0
        if ($isStatic -and $null -ne $row.RetainedDeltaBytes -and [long]$row.RetainedDeltaBytes -gt 0) {
            $metric = '保持サイズ（推定）'; $value = [long]$row.RetainedDeltaBytes; $strength = 4
        } elseif ($row.Status -eq '増加候補') {
            if ($row.Evidence -eq 'HPROF' -and $null -ne $row.RetainedDeltaBytes -and [long]$row.RetainedDeltaBytes -gt 0) {
                $metric = '保持サイズ（推定）'; $value = [long]$row.RetainedDeltaBytes; $strength = 3
            } elseif ($null -ne $row.DeltaBytes -and [long]$row.DeltaBytes -gt 0) {
                $metric = if ($row.Evidence -eq 'HPROF') { '浅いサイズ（推定）' } else { '浅いサイズ（実測）' }
                $value = [long]$row.DeltaBytes; $strength = 2
            } elseif ($null -ne $row.DeltaCount -and [long]$row.DeltaCount -gt 0) {
                $metric = '個数'; $value = [long]$row.DeltaCount; $strength = 1
            }
        }
        if ($strength -eq 0) { continue }
        if ($row.Status -eq '増加候補') {
            if (-not $appCandCountByTask.ContainsKey($tk)) { $appCandCountByTask[$tk] = 0 }
            $appCandCountByTask[$tk]++
        }
        $pk = $tk + "`t" + $row.Program
        $targetDict = if ($gcSt -eq '不一致') { $heldMap } else { $progMap }
        $grp = $null
        if (-not $targetDict.TryGetValue($pk, [ref]$grp)) {
            $grp = [pscustomobject]@{
                Row = $row; Strength = 0; Value = 0L; Metric = ''; Gc = $gcSt; Held = ($gcSt -eq '不一致')
                Sources = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
                ClassFile = [string]$row.ClassFile
            }
            $targetDict.Add($pk, $grp)
        }
        [void]$grp.Sources.Add([string]$row.Evidence)
        if (-not $grp.ClassFile -and $row.ClassFile) { $grp.ClassFile = [string]$row.ClassFile }
        if ($strength -gt $grp.Strength -or ($strength -eq $grp.Strength -and (
            $value -gt $grp.Value -or ($value -eq $grp.Value -and
                [StringComparer]::Ordinal.Compare(($row.Evidence + $row.Candidate), ($grp.Row.Evidence + $grp.Row.Candidate)) -lt 0)))) {
            $grp.Row = $row; $grp.Strength = $strength; $grp.Value = $value; $grp.Metric = $metric
            if ($row.ClassFile) { $grp.ClassFile = [string]$row.ClassFile }
        }
    }

    $sortedActive = @($progMap.Values | Sort-Object -Property @{ Expression = { $_.Strength }; Descending = $true },
        @{ Expression = { $_.Gc -eq '一致' }; Descending = $true }, @{ Expression = { $_.Value }; Descending = $true },
        @{ Expression = { $_.Row.Program } }, @{ Expression = { $_.Row.Service } }, @{ Expression = { $_.Row.Container } }, @{ Expression = { $_.Row.TaskId } })
    $sortedHeld = @($heldMap.Values | Sort-Object -Property @{ Expression = { $_.Strength }; Descending = $true },
        @{ Expression = { $_.Value }; Descending = $true }, @{ Expression = { $_.Row.Program } })

    $priorityList = [Collections.Generic.List[object]]::new()
    $rankNo = 0
    foreach ($item in @($sortedActive | Select-Object -First 15)) {
        $rankNo++
        $r = $item.Row
        $tk = Get-LogHeapGcKey $r.Service $r.Container $r.TaskId
        $pk = $tk + "`t" + $r.Program
        $prioLabel = switch ($item.Strength) {
            4 { '高（Static保持増）' }
            3 { '高（保持サイズ増）' }
            2 { '中（サイズ増）' }
            default { '低（個数増）' }
        }
        $prioLevel = switch ($item.Strength) { 4 { 3 } 3 { 3 } 2 { 2 } default { 1 } }
        $deltaDisp = if ($item.Metric -eq '個数') { ('+{0:N0} 個' -f $item.Value) } else { Format-LogHeapDeltaBytes $item.Value }
        $srcArr = @($item.Sources | Sort-Object)
        $srcText = if ($srcArr.Count -gt 1) { ($srcArr -join ' + ') + '（合算なし）' } else { $srcArr[0] + ' のみ' }
        $noteParts = [Collections.Generic.List[string]]::new()
        if ($item.Strength -eq 4) {
            $noteParts.Add(('Static フィールド「{0}」の保持量が増加。上限・解放漏れを最優先確認。' -f $r.Candidate))
        } elseif ($item.Strength -eq 3) {
            $noteParts.Add(('クラス「{0}」の保持サイズが増加。参照元・キャッシュ保持を確認。' -f $r.Candidate))
        } elseif ($item.Strength -eq 2) {
            $cntTxt = if ($null -ne $r.DeltaCount -and [long]$r.DeltaCount -gt 0) { ('（+{0:N0} 個）' -f [long]$r.DeltaCount) } else { '' }
            $noteParts.Add(('クラス「{0}」のインスタンス占有量が増加{1}。一時的な増加か単調増加かを確認。' -f $r.Candidate, $cntTxt))
        } else {
            $noteParts.Add(('クラス「{0}」のインスタンス数が増加。サイズ増を伴うか継続監視。' -f $r.Candidate))
        }
        if ($pathHintsByProgram.ContainsKey($pk)) {
            $ph = $pathHintsByProgram[$pk]
            $noteParts.Add(('参照経路: ' + $ph.Path))
        }
        $priorityList.Add([pscustomobject]@{
            Rank = [string]$rankNo; PriorityLabel = $prioLabel; PriorityLevel = $prioLevel; Held = $false
            Service = $r.Service; Container = $r.Container; TaskId = $r.TaskId
            Program = $r.Program; ClassFile = $(if ($item.ClassFile) { $item.ClassFile } else { Get-LogHeapClassFileHint $r.Candidate $r.Program })
            PrimaryEvidence = ('{0} / {1}' -f $r.Evidence, $item.Metric)
            DeltaDisplay = $deltaDisp; GcStatus = $item.Gc; SourceSummary = $srcText
            ActionNote = ($noteParts.ToArray() -join "`n")
        })
    }
    foreach ($item in @($sortedHeld | Select-Object -First 10)) {
        $r = $item.Row
        $deltaDisp = if ($item.Metric -eq '個数') { ('+{0:N0} 個' -f $item.Value) } else { Format-LogHeapDeltaBytes $item.Value }
        $srcArr = @($item.Sources | Sort-Object)
        $priorityList.Add([pscustomobject]@{
            Rank = '保留'; PriorityLabel = '保留（GC不一致）'; PriorityLevel = 9; Held = $true
            Service = $r.Service; Container = $r.Container; TaskId = $r.TaskId
            Program = $r.Program; ClassFile = $(if ($item.ClassFile) { $item.ClassFile } else { Get-LogHeapClassFileHint $r.Candidate $r.Program })
            PrimaryEvidence = ('{0} / {1}' -f $r.Evidence, $item.Metric)
            DeltaDisplay = $deltaDisp; GcStatus = '不一致'; SourceSummary = ($srcArr -join ' + ')
            ActionNote = ('gc.log の観測期間と採取時刻が不一致のため順位から除外しました。先に採取時刻と対象タスク・JVM を確認してください（対象: {0}）。' -f $r.Candidate)
        })
    }

    # --- セクション 3: gc.log との突き合わせ結果 (タスク単位) ---
    $gcCrossList = [Collections.Generic.List[object]]::new()
    $gcHeapGrowingTasks = 0
    $gcFullGcTasks = 0
    foreach ($tk in @($taskInfoByKey.Keys | Sort-Object)) {
        $ti = $taskInfoByKey[$tk]
        $gcRow = if ($gcRowByTask.ContainsKey($tk)) { $gcRowByTask[$tk] } else { $null }
        $meta = if ($null -ne $gcRow -and $null -ne $gcRow.PSObject.Properties['GcMeta']) { $gcRow.GcMeta } else { $null }
        $verdict = if ($gcStatusByTask.ContainsKey($tk)) { $gcStatusByTask[$tk] } else { '照合不可' }
        $gcJvm = if ($gcJvmMap.ContainsKey($tk)) { $gcJvmMap[$tk] } else { $null }

        $capText = if ($null -ne $meta -and $meta.CaptureDisplay.Count -gt 0) { $meta.CaptureDisplay -join "`n" }
                   elseif ($null -ne $gcRow -and $gcRow.SourceFile) { $gcRow.SourceFile }
                   else { '有効な前後ペアなし' }

        # gc.log 観測期間 (現地時刻 + UTC 併記)
        $winLines = [Collections.Generic.List[string]]::new()
        $restartNote = ''
        if ($null -ne $meta -and $meta.Windows.Count -gt 0) {
            foreach ($w in @($meta.Windows | Select-Object -First 3)) {
                $fmt = 'yyyy/MM/dd HH:mm:ss'
                $u1 = [datetime]::new($w.First).ToString($fmt); $u2 = [datetime]::new($w.Last).ToString($fmt)
                if ($w.Utc -and $null -ne $w.LocalOffset) {
                    $offT = [long]$w.LocalOffset * [TimeSpan]::TicksPerMinute
                    $l1 = [datetime]::new($w.First + $offT).ToString($fmt); $l2 = [datetime]::new($w.Last + $offT).ToString($fmt)
                    $winLines.Add(('{0} ～ {1} ({2})' -f $l1, $l2, (Format-LogHeapOffset ([int]$w.LocalOffset))))
                    $winLines.Add(('[UTC: {0} ～ {1}]' -f $u1, $u2))
                } else {
                    $winLines.Add(('{0} ～ {1} ({2})' -f $u1, $u2, $(if ($w.Utc) { 'UTC' } else { 'オフセット不明' })))
                }
            }
            if ($meta.Windows.Count -gt 3) { $winLines.Add(('…他 {0} 区間（計 {1} 区間）' -f ($meta.Windows.Count - 3), $meta.Windows.Count)) }
            if ($meta.Windows.Count -gt 1) { $restartNote = ('JVM 再起動／ログ断絶あり（{0} 区間）' -f $meta.Windows.Count) }
        } else {
            $winLines.Add('該当タスクの時刻付き gc.log なし')
        }
        $gcWinText = $winLines.ToArray() -join "`n"

        # gc.log ヒープ推移
        $gcHeapText = '-'
        $gcHeapGrowing = $false
        if ($null -ne $meta -and $meta.GcCount -gt 0 -and -not [double]::IsNaN($meta.FirstHeapAfterMb) -and -not [double]::IsNaN($meta.LastHeapAfterMb)) {
            $diffMb = $meta.LastHeapAfterMb - $meta.FirstHeapAfterMb
            $signMb = if ($diffMb -gt 0) { '+' } else { '' }
            $gcHeapText = ('{0:N1} → {1:N1} MB ({2}{3:N1} MB)' -f $meta.FirstHeapAfterMb, $meta.LastHeapAfterMb, $signMb, $diffMb)
            if (-not [double]::IsNaN($meta.MaxHeapAfterMb)) {
                $gcHeapText += ("`n最大 {0:N1} MB" -f $meta.MaxHeapAfterMb)
                if (-not [double]::IsNaN($meta.HeapCapacityMb) -and $meta.HeapCapacityMb -gt 0) {
                    $gcHeapText += (' / 容量 {0:N0} MB' -f $meta.HeapCapacityMb)
                }
            }
            if ($diffMb -ge 20.0) { $gcHeapGrowing = $true; $gcHeapGrowingTasks++ }
        } elseif ($null -ne $gcJvm -and $null -ne $gcJvm.Stats -and -not [double]::IsNaN($gcJvm.Stats.HaMin)) {
            $gcHeapText = ('最小 {0:N1} / 最大 {1:N1} MB' -f $gcJvm.Stats.HaMin, $gcJvm.Stats.HaMax)
        }

        # gc.log 異常・GC分析リーク判定との連携
        $gcCondParts = [Collections.Generic.List[string]]::new()
        $hasFull = $false
        if ($null -ne $meta -and $meta.GcCount -gt 0) {
            $gcCondParts.Add(('GC {0:N0} 回 / Full GC {1:N0} 回' -f $meta.GcCount, $meta.FullGcCount))
            if ($meta.FullGcCount -gt 0) { $hasFull = $true; $gcFullGcTasks++ }
            if ($meta.EvacFailCount -gt 0) { $gcCondParts.Add(('退避失敗 {0:N0} 回' -f $meta.EvacFailCount)) }
        }
        if ($null -ne $gcJvm -and $null -ne $gcJvm.Leak) {
            $gcCondParts.Add(('GC分析判定: ' + [string]$gcJvm.Leak.Short))
            if ($gcJvm.Leak.Status -ceq 'Leak' -or $gcJvm.Leak.Status -ceq 'Sign') { $gcHeapGrowing = $true }
        }
        if ($restartNote) { $gcCondParts.Add($restartNote) }
        $gcStatusText = if ($gcCondParts.Count -gt 0) { $gcCondParts.ToArray() -join "`n" } else { 'gc.log 記録なし' }

        # ヒープ前後差分サマリー
        $diffParts = [Collections.Generic.List[string]]::new()
        if ($pairSummaryByTask.ContainsKey($tk)) {
            foreach ($k in @('ヒストグラム','HPROF')) {
                if ($pairSummaryByTask[$tk].ContainsKey($k)) {
                    $ps = $pairSummaryByTask[$tk][$k]
                    $diffParts.Add(('{0}: 全体 {1}' -f $k, (Format-LogHeapShortBytes $ps.DeltaBytes -Signed)))
                }
            }
        }
        $appCnt = if ($appCandCountByTask.ContainsKey($tk)) { $appCandCountByTask[$tk] } else { 0 }
        if ($appCnt -gt 0) { $diffParts.Add(('アプリ増加候補: {0} 件' -f $appCnt)) }
        $heapDiffText = if ($diffParts.Count -gt 0) { $diffParts.ToArray() -join "`n" } else { '前後比較なし' }

        # 整合性評価 & 突き合わせ所見
        $consLabel = switch ($verdict) {
            '一致' {
                if ($gcHeapGrowing -or $hasFull) { '時刻一致・GC増加/異常あり' }
                elseif ($null -ne $meta -and $meta.GcCount -gt 0) { '時刻一致・GC安定推移' }
                else { '時刻一致（ヒープ値なし）' }
            }
            '要確認' { '時刻要確認（再起動/基準差）' }
            '不一致' { '時刻不一致（比較対象外）' }
            default { '照合不可（gc.log/ペア不足）' }
        }

        $crossNoteParts = [Collections.Generic.List[string]]::new()
        switch ($verdict) {
            '一致' {
                $crossNoteParts.Add('採取ファイルの前後期間と gc.log の観測期間が整合しています。')
                if ($gcHeapGrowing -and $appCnt -gt 0) {
                    $crossNoteParts.Add('gc.log 上でも GC 後ヒープの増加傾向が確認されており、ヒープ採取のアプリ増加候補と整合します。優先的にコード調査を行ってください。')
                } elseif ($hasFull) {
                    $crossNoteParts.Add('gc.log に Full GC が記録されています。ヒープ圧迫との関連を「GC分析」「GC所見」とあわせて確認してください。')
                } elseif ($appCnt -gt 0) {
                    $crossNoteParts.Add('gc.log のヒープ推移は比較的安定していますが、アプリクラスの増加候補があります。一時的なキャッシュ増加か単調増加かを確認してください。')
                } else {
                    $crossNoteParts.Add('gc.log・ヒープ採取ともに顕著な増加兆候は限定的です。')
                }
            }
            '要確認' {
                $crossNoteParts.Add('時刻基準（UTC オフセット不明）・JVM 再起動・採取時刻差（30分以上）等の理由で厳密な連続性を確認できませんでした。採取時のログと時刻を手動確認してください。')
            }
            '不一致' {
                $crossNoteParts.Add('採取ファイルの前後区間と gc.log の観測期間が重なっていません（または Before が After 以後）。別試験・別タスクのファイルが混在していないか確認してください。')
            }
            default {
                $crossNoteParts.Add('同じタスク配下の時刻付き gc.log または有効な前後採取ペアが揃っていないため突き合わせできませんでした。')
            }
        }
        if ($null -ne $meta -and $meta.Incomplete) {
            $crossNoteParts.Add('※ gc.log の一部は読込上限またはエラーのため未読区間があります。')
        }
        $crossNoteParts.Add('（時刻一致は同時間帯の記録を示し、同一 JVM・リーク確定を証明するものではありません）')

        $gcCrossList.Add([pscustomobject]@{
            Verdict = $verdict; Service = $ti.Service; Container = $ti.Container; TaskId = $ti.TaskId
            CaptureTimesText = $capText; GcWindowText = $gcWinText; GcHeapTrendText = $gcHeapText
            GcStatusText = $gcStatusText; HeapDiffSummaryText = $heapDiffText
            ConsistencyLabel = $consLabel; Note = ($crossNoteParts.ToArray() -join "`n")
        })
    }

    # --- セクション 4: HPROF 保持元・参照経路・大規模コレクション分析 ---
    $retainerList = [Collections.Generic.List[object]]::new()
    foreach ($row in $Rows) {
        if ($row.Evidence -ne 'HPROF') { continue }
        $kindLabel = switch -Wildcard ([string]$row.Status) {
            'Static 保持元*' { 'Static 保持元' }
            '参照経路*' { '主要支配オブジェクト' }
            '大規模コレクション*' { '大規模コレクション' }
            default { '' }
        }
        if (-not $kindLabel) { continue }
        $progDisp = if ($row.Program) {
            if ($row.ClassFile) { $row.Program + "`n(" + $row.ClassFile + ')' } else { $row.Program }
        } else {
            if ($row.Origin) { '[' + $row.Origin + ']' } else { '-' }
        }
        $colText = if ($null -ne $row.CollectionSize) { ('要素数: {0:N0}' -f [int]$row.CollectionSize) }
                   elseif ($row.Origin) { [string]$row.Origin } else { '-' }
        $retainerList.Add([pscustomobject]@{
            Kind = $kindLabel; Service = $row.Service; Container = $row.Container; TaskId = $row.TaskId
            Candidate = $row.Candidate; ProgramAndFile = $progDisp
            RetainedBytes = $row.RetainedBytes; RetainedDeltaBytes = $row.RetainedDeltaBytes
            CollectionInfo = $colText; SourceFile = $row.SourceFile
            PathToRoot = $(if ($row.PathToRoot) { $row.PathToRoot } else { $row.Detail })
        })
    }

    # --- セクション 5: 採取データ・クラス増加 詳細一覧 ---
    $detailList = [Collections.Generic.List[object]]::new()
    $statusOrder = @{
        '増加候補' = 1; '大きいクラス（参考）' = 2; 'クラス増加候補なし' = 3
        '単一時点' = 4; '単一時点の参考' = 5; '前後比較（取得元未照合）' = 6
        '注意' = 7; '比較不可' = 8; '読込不可' = 9; '処理不可' = 10
    }
    $detailCandidates = @($Rows | Where-Object {
        $_.Evidence -ne '照合' -and
        $_.Status -notlike 'Static 保持元*' -and
        $_.Status -notlike '参照経路*' -and
        $_.Status -notlike '大規模コレクション*'
    } | Sort-Object -Property @{ Expression = { if ($statusOrder.ContainsKey($_.Status)) { $statusOrder[$_.Status] } else { 99 } } },
        @{ Expression = { $_.Origin -eq 'アプリ / 業務候補' }; Descending = $true },
        @{ Expression = { if ($null -ne $_.RetainedDeltaBytes) { [long]$_.RetainedDeltaBytes } else { 0L } }; Descending = $true },
        @{ Expression = { if ($null -ne $_.DeltaBytes) { [long]$_.DeltaBytes } else { 0L } }; Descending = $true },
        @{ Expression = { if ($null -ne $_.DeltaCount) { [long]$_.DeltaCount } else { 0L } }; Descending = $true },
        'Service', 'Container', 'TaskId', 'Candidate')

    foreach ($row in $detailCandidates) {
        $progAndFile = if ($row.Program) {
            if ($row.ClassFile) { $row.Program + "`n" + $row.ClassFile } else { $row.Program }
        } else {
            if ($row.Origin) { '[' + $row.Origin + ']' } else { '-' }
        }
        $metaParts = [Collections.Generic.List[string]]::new()
        if ($null -ne $row.BeforeCount -or $null -ne $row.AfterCount) {
            $bCnt = if ($null -ne $row.BeforeCount) { '{0:N0}' -f [long]$row.BeforeCount } else { '-' }
            $aCnt = if ($null -ne $row.AfterCount) { '{0:N0}' -f [long]$row.AfterCount } else { '-' }
            $metaParts.Add(('個数: {0} → {1}' -f $bCnt, $aCnt))
        }
        if ($null -ne $row.BeforeBytes -or $null -ne $row.AfterBytes) {
            $bSz = if ($null -ne $row.BeforeBytes) { Format-LogHeapShortBytes ([long]$row.BeforeBytes) } else { '-' }
            $aSz = if ($null -ne $row.AfterBytes) { Format-LogHeapShortBytes ([long]$row.AfterBytes) } else { '-' }
            $metaParts.Add(('浅いサイズ: {0} → {1}' -f $bSz, $aSz))
        }
        if ($row.Detail) { $metaParts.Add($row.Detail) }
        if ($row.SourceFile) { $metaParts.Add('採取元: ' + $row.SourceFile) }
        $detailList.Add([pscustomobject]@{
            Status = $row.Status; Service = $row.Service; Container = $row.Container; TaskId = $row.TaskId
            Candidate = $(if ($row.Candidate) { $row.Candidate } else { '（対象全体サマリー）' })
            ProgramAndFile = $progAndFile; Evidence = $row.Evidence; Program = $row.Program
            DeltaCount = $row.DeltaCount; DeltaBytes = $row.DeltaBytes; RetainedDeltaBytes = $row.RetainedDeltaBytes
            DetailText = ($metaParts.ToArray() -join ' ／ ')
        })
    }

    # --- セクション 1: 調査結果の概況と所感 ---
    $activeCount = $sortedActive.Count
    $staticHitCount = @($sortedActive | Where-Object { $_.Strength -eq 4 }).Count
    $overallAlert = $false
    if ($activeCount -gt 0) {
        $top1 = $sortedActive[0]
        $top1Delta = if ($top1.Metric -eq '個数') { ('+{0:N0} 個' -f $top1.Value) } else { Format-LogHeapDeltaBytes $top1.Value }
        $overallAlert = ($staticHitCount -gt 0 -or $summary.Gc['不一致'] -gt 0)
        $overallText = ('【要調査】メモリリークの疑いがあるアプリ／業務プログラム候補を {0} 件検出しました（うち Static 保持元の増加あり: {1} 件）。' -f $activeCount, $staticHitCount) +
            ("`n最優先確認対象: 「{0}」（{1} / {2} / タスク {3}、{4} {5}、GC照合: {6}）。" -f $top1.Row.Program, $top1.Row.Service, $top1.Row.Container, $top1.Row.TaskId, $top1.Metric, $top1Delta, $top1.Gc)
    } elseif ($summary.Held -gt 0) {
        $overallAlert = $true
        $overallText = ('【要確認】アプリ／業務クラスの増加候補が {0} 件ありますが、gc.log との時刻照合が「不一致」のため判定保留としました。先に採取時刻と対象タスク・JVM を確認してください。' -f $summary.Held)
    } elseif ($summary.Pairs -eq 0) {
        $overallAlert = $true
        $overallText = '【比較不可】有効な前後ペア（Before / After）が揃わなかったため、増加差分によるリーク候補の判定ができませんでした。単一時点の参考データまたは読込エラー内容を下部で確認してください。'
    } else {
        $overallText = '【増加候補なし】前後比較できた対象において、優先調査対象となるアプリ／業務クラスの増加候補は検出されませんでした（※ 採取条件や試験時間によってはリークがない証明にはなりません）。'
    }

    $captureStatusText = ('対象タスク数: {0} タスク ／ 採取組数（タスク × 採取方法）: {1} 組（前後比較成立: {2} 組 ／ 片側のみ参考: {3} 組 ／ 読込・比較不可: {4} 組） ／ クラス増加候補: {5:N0} 行' -f
        $taskInfoByKey.Count, $summary.TargetCount, $summary.Pairs, $summary.Single, $summary.Unavailable, $summary.CandidateRows)

    $gcOverviewText = ('タスク単位の時刻整合: 一致 {0} 件 ／ 要確認 {1} 件 ／ 不一致 {2} 件 ／ 照合不可 {3} 件' -f
        $summary.Gc['一致'], $summary.Gc['要確認'], $summary.Gc['不一致'], $summary.Gc['照合不可'])
    if ($gcHeapGrowingTasks -gt 0 -or $gcFullGcTasks -gt 0) {
        $gcOverviewText += ("`n同じタスクの gc.log 観測で、GC後ヒープの増加傾向（+20 MB以上）が {0} タスク、Full GC 発生が {1} タスク確認されています。セクション 3 で詳細を突き合わせてください。" -f $gcHeapGrowingTasks, $gcFullGcTasks)
    } else {
        $gcOverviewText += "`n時刻「一致」は採取時刻と gc.log 観測期間の整合を示すものであり、同一 JVM やリーク確定の証明ではありません。詳細はセクション 3 を確認してください。"
    }

    $actionBullets = [Collections.Generic.List[string]]::new()
    if ($staticHitCount -gt 0) {
        $sTop = @($sortedActive | Where-Object { $_.Strength -eq 4 } | Select-Object -First 1)[0]
        $actionBullets.Add(('【最優先】Static 保持元（{0}）の保持サイズが増加しています。セクション 2 の `.class` / `.java` 候補とセクション 4 の参照経路（Path to Root）から、static コレクション・キャッシュの上限や解放漏れをソースコードで確認してください。' -f $sTop.Row.Candidate))
    } elseif ($activeCount -gt 0) {
        $actionBullets.Add('セクション 2 の優先調査プログラム・クラスファイル一覧の上位から順に、キャッシュ・セッション・ThreadLocal・コレクション等の保持ロジックを確認してください。')
    }
    if ($summary.Held -gt 0 -or $summary.Gc['不一致'] -gt 0 -or $summary.Gc['要確認'] -gt 0) {
        $actionBullets.Add('gc.log 照合で「不一致」または「要確認」のタスクがあります。セクション 3 で採取ファイルの時刻と gc.log の観測期間（現地時刻）を見比べ、別試験・JVM再起動を跨いだ採取でないか確認してください。')
    }
    $actionBullets.Add('増加候補は一時的なウォームアップやキャッシュ充填でも発生します。同一タスク・同一条件で試験時間を延ばした際に単調増加し続けるか（および GC分析の増加傾向と一致するか）を確認してください。')
    $actionText = @(for ($i = 0; $i -lt $actionBullets.Count; $i++) { '{0}. {1}' -f ($i + 1), $actionBullets[$i] }) -join "`n"

    $premiseText = '・本シートの前後比較はログの集計期間指定とは独立して、perf フォルダ内の採取ファイル（jcmd GC.class_histogram / GC.heap_dump）を同一タスク単位で突き合わせています。' + "`n" +
        '・ヒストグラムのサイズは JVM 実測値、HPROF の浅いサイズ・保持サイズ（Retained）は 64bit HotSpot（圧縮参照・8B境界）仮定の推定値です。増加候補はリークの確定ではありません。'

    $overviewItems = @(
        @('総合判定・概況', $overallText, $overallAlert),
        @('採取・比較の状況', $captureStatusText, ($summary.Unavailable -gt 0)),
        @('gc.log 突き合わせ概況', $gcOverviewText, ($summary.Gc['不一致'] -gt 0)),
        @('所感・推奨される次の確認', $actionText, $false),
        @('評価の前提・制約', $premiseText, $false)
    )

    [pscustomobject]@{
        Summary = $summary
        OverviewItems = $overviewItems
        PriorityCandidates = $priorityList.ToArray()
        ActiveProgramCount = $activeCount
        HeldProgramCount = $sortedHeld.Count
        GcCrossChecks = $gcCrossList.ToArray()
        HprofRetainers = $retainerList.ToArray()
        DetailRows = $detailList.ToArray()
    }
}
