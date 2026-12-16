# This file is loaded only when the heap diagnostics option is enabled.
$script:LogHeapAnalyzerPath = Join-Path $PSScriptRoot 'HeapLeakAnalyzer.cs'
# GC 照合用: タスクごとの採取時刻 (Invoke-LogHeapArchiveAnalysis が実行ごとに初期化する)
$script:LogHeapCaptureTimes = $null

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
        if ($windows.Count -eq 0) { $notes.Add('同じコンテナ・サービス・タスクの比較可能な時刻付き GC 記録がありません') }
        else {
            foreach ($w in @($windows | Select-Object -First 4)) {
                $fmt = 'yyyy/MM/dd HH:mm:ss'
                $notes.Add(('gc.log {0} ～ {1} ({2})' -f [datetime]::new($w.First).ToString($fmt),
                    [datetime]::new($w.Last).ToString($fmt), $(if ($w.Utc) { 'UTC' } else { 'ログ表記・オフセット不明' })))
            }
            if ($windows.Count -gt 4) { $notes.Add("GC 記録区間は計 $($windows.Count) 件です") }
            if ($windows.Count -gt 1) { $soft = $true; $notes.Add('複数の GC 記録区間があります。未記録の区間・JVM 再起動をまたいで連続とはみなしません') }
        }
        foreach ($kind in @('ヒストグラム','HPROF')) {
            if (-not $cap.Kinds.ContainsKey($kind)) { continue }
            $pair = $cap.Kinds[$kind]
            foreach ($role in 'before','after') {
                if (-not $pair.ContainsKey($role)) { continue }
                $entry = $pair[$role]
                if ($entry.FileName) { $names.Add([string]$entry.FileName) }
                $label = $kind + ' ' + $role
                if ($null -ne $entry.HeaderStamp) { $notes.Add($label + ': ' + ([datetime]$entry.HeaderStamp).ToString('yyyy/MM/dd HH:mm:ss.fff') + ' (HPROF ヘッダー UTC)') }
                elseif ($null -ne $entry.NameStamp) { $notes.Add($label + ': ' + ([datetime]$entry.NameStamp).ToString('yyyy/MM/dd HH:mm:ss') + ' (ファイル名)') }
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
                    # A single GC timestamp can establish disjoint order, but not a strong match.
                    if (($windows | Where-Object { $_.First -eq $_.Last } | Select-Object -First 1)) { $soft = $true }
                    else { $hard = $true }
                    $notes.Add($kind + ' の前後区間は観測できた GC 記録と重なりません')
                } else { $soft = $true; $notes.Add($kind + ': 重複する連続 GC 記録を確認できません') }
            } elseif ($comparable -lt $windows.Count -or $reversed -gt 0) { $soft = $true }
        }
        # Check different acquisition methods only in a proven shared clock.
        if ($cap.Kinds.ContainsKey('HPROF') -and $cap.Kinds.ContainsKey('ヒストグラム')) {
            $h = $cap.Kinds['HPROF']; $c = $cap.Kinds['ヒストグラム']
            $offsets = @($windows | ForEach-Object { if ($_.Utc -and $null -ne $_.LocalOffset) { $_.LocalOffset } } | Select-Object -Unique)
            if (-not $h.Issue -and -not $c.Issue -and $offsets.Count -eq 1) {
                $basis = [pscustomobject]@{ Utc = $true; LocalOffset = $offsets[0] }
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
        New-LogHeapDiagnosticRow $cap '照合' ('GC照合: ' + $verdict) @{
            SourceFile = ($names.ToArray() -join ' / '); Detail = ($notes.ToArray() -join '。') + '。'
        }
    }
}

function Join-LogHeapGcWindows {
    param($Windows)
    # Merge overlapping rotations only if timestamps and inferred JVM boot agree.
    $last = $null
    foreach ($w in @($Windows | Sort-Object First,Last)) {
        if ($null -ne $last -and $last.Utc -eq $w.Utc -and $last.LocalOffset -eq $w.LocalOffset -and
            $null -ne $last.Boot -and $null -ne $w.Boot -and
            [Math]::Abs($w.Boot - $last.Boot) -le [TimeSpan]::FromSeconds(3).Ticks -and $w.First -le $last.Last) {
            $last.Last = [Math]::Max($last.Last,$w.Last)
            continue
        }
        if ($null -ne $last) { $last }
        $last = [pscustomobject]@{ First = $w.First; Last = $w.Last; Utc = $w.Utc; LocalOffset = $w.LocalOffset; Boot = $w.Boot }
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
