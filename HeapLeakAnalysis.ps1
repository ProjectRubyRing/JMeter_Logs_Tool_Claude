# This file is loaded only when the heap diagnostics option is enabled.
$script:LogHeapAnalyzerPath = Join-Path $PSScriptRoot 'HeapLeakAnalyzer.cs'

function Get-LogHeapCaptureStamp {
    param($File, [string]$Kind)
    $stem = [regex]::Replace([string]$File.Name, '\.(?:hprof(?:\.gz)?|txt)$','',[Text.RegularExpressions.RegexOptions]::IgnoreCase)
    $isBefore = $stem -match '(?i)(?:^|[^a-z0-9])(?:before|pre)(?:$|[^a-z0-9])' -or $stem -match 'テスト前|試験前'
    $isAfter = $stem -match '(?i)(?:^|[^a-z0-9])(?:after|post)(?:$|[^a-z0-9])' -or $stem -match 'テスト後|試験後'
    $role = if ($isBefore -and $isAfter) { 'conflict' } elseif ($isBefore) { 'before' } elseif ($isAfter) { 'after' } else { '' }
    $stamp = $null
    $basis = ''
    if ($Kind -eq 'HPROF') {
        $header = [JMeterLogHeap.PerfLeakAnalyzer]::ReadHprofHeader([string]$File.Path)
        if ($header.Valid -and $header.TimestampMs -gt 0) {
            try { $stamp = ([datetime]'1970-01-01').AddMilliseconds($header.TimestampMs); $basis = 'HPROF ヘッダー (UTC)' } catch { }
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

function New-LogHeapDiagnosticRow {
    param($GroupFile, [string]$Evidence, [string]$Status, [hashtable]$Values = @{})
    $row = [ordered]@{ Service = [string]$GroupFile.Service; Container = [string]$GroupFile.Container; TaskId = [string]$GroupFile.TaskId
        Evidence = $Evidence; Status = $Status; Candidate = ''; Program = ''; ClassFile = ''; SourceFile = ''; BeforeCount = $null; AfterCount = $null
        DeltaCount = $null; BeforeBytes = $null; AfterBytes = $null; DeltaBytes = $null; RetainedDeltaBytes = $null; Detail = '' }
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
                    $parsed = [JMeterLogHeap.PerfLeakAnalyzer]::AnalyzeHprof($path,[string[]]@(),1000000)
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
            if ($null -eq $a -and $null -eq $b) { continue }
            $source = (@($first,$last) | Where-Object { $null -ne $_ } | ForEach-Object { [string]$_.File.Source }) -join ' → '
            $graphPair = $kind -eq 'HPROF' -and $pair -and $a.IsDetailedGraph -and $b.IsDetailedGraph
            $detail = if ($pair) { $method + 'で選択。同一 JVM・試験・採取条件はメタデータなしのため未照合。増加は候補でありリーク確定ではありません。' }
                      else { '前後差分は未計測です。' }
            if ($kind -eq 'HPROF') {
                $detail += ' 浅いサイズ・保持量は64ビット HotSpot（圧縮参照、8 B境界）を仮定した推定です。'
                if ($pair -and -not $graphPair) { $detail += ' 両時点の参照グラフが揃わないため保持差分は未計測です。' }
            }
            New-LogHeapDiagnosticRow $ex $kind $(if ($pair) { '前後比較（取得元未照合）' } else { '単一時点の参考' }) @{
                SourceFile = $source; Detail = $detail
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
                $rank = if ($pair) { [Math]::Max([long]$db,[long]$dr) } else { [Math]::Max([long]$ab,[long]$bb) }
                if ($pair -and $rank -le 0 -and $dc -le 0) { continue }
                $classDetail = [string]$entry.Origin
                $results.Add([pscustomobject]@{ Rank = $rank; DCount = $dc; Class = $class; Program = $entry.ProgramName
                    AC = $ac; BC = $bc; AB = $ab; BB = $bb; DB = $db; DR = $dr; Detail = $classDetail })
            }
            $by = @(@{Expression = {'アプリ / 業務候補' -eq $_.Detail}; Descending = $true},
                @{Expression = {$_.Rank}; Descending = $true}, @{Expression = {$_.DCount}; Descending = $true}, 'Class')
            foreach ($r in @($results | Sort-Object -Property $by | Select-Object -First 40)) {
                $program = [string]$r.Program
                if ($r.Detail -ne 'アプリ / 業務候補') { $program = '' }
                New-LogHeapDiagnosticRow $ex $kind $(if ($pair) { '増加候補' } else { '大きいクラス（参考）' }) @{
                    Candidate = $r.Class; Program = $program; ClassFile = (Get-LogHeapClassFileHint $r.Class $program); SourceFile = $source; BeforeCount = $r.AC; AfterCount = $r.BC
                    DeltaCount = $r.DCount; BeforeBytes = $r.AB; AfterBytes = $r.BB; DeltaBytes = $r.DB; RetainedDeltaBytes = $r.DR
                    Detail = $r.Detail + $(if ($program) { '。クラス名から推定したプログラム名です。' } else { '' })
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
                    foreach ($ret in @($graph.StaticRetainers | Where-Object { $_.RetainedBytes -ge 16384 } | Select-Object -First 20)) {
                        $delta = if ($graphPair -and $baseline.ContainsKey($ret.Key)) { $ret.RetainedBytes - $baseline[$ret.Key] }
                        $classHint = ''
                        $dot = $ret.Key.LastIndexOf('.')
                        if ($dot -gt 0) { $classHint = Get-LogHeapClassFileHint $ret.Key.Substring(0,$dot) $ret.ProgramName }
                        New-LogHeapDiagnosticRow $ex $kind 'Static 保持元（参考）' @{ Candidate = $ret.DisplayName; Program = $ret.ProgramName; ClassFile = $classHint; SourceFile = $source
                            RetainedDeltaBytes = $delta; Detail = ('参照経路: ' + $ret.PathToRoot + (' / 保持量 {0} B（推定）' -f $ret.RetainedBytes) +
                                $(if ($null -eq $delta) { ' / 保持差分は未計測' } else { '' })) }
                    }
                    foreach ($ret in @($graph.TopDominators | Where-Object { $_.ProgramName } | Select-Object -First 8)) {
                        New-LogHeapDiagnosticRow $ex $kind '参照経路（参考）' @{ Candidate = $ret.DisplayName; Program = $ret.ProgramName; SourceFile = $source
                            Detail = ('参照経路: ' + $ret.PathToRoot + (' / 保持量 {0} B（推定・単一時点）' -f $ret.RetainedBytes)) }
                    }
                }
            }
        } catch {
            New-LogHeapDiagnosticRow $ex $kind '処理不可' @{ Detail = $_.Exception.Message }
        }
    }
}
