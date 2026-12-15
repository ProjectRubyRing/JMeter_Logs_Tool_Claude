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
        if ($group.Files.Count -gt 16) {
            New-LogHeapDiagnosticRow $ex $kind '比較不可' @{ Detail = '同一対象の採取候補が16件を超えています。試験ごとにファイルを分けてください。' }
            continue
        }
        try {
            $stamps = @($group.Files | ForEach-Object { Get-LogHeapCaptureStamp $_ $kind })
            if ($null -ne $script:LogHeapCaptureTimes) {
                $taskKey = ([string]$ex.Service + "`t" + [string]$ex.Container + "`t" + [string]$ex.TaskId)
                if (-not $script:LogHeapCaptureTimes.ContainsKey($taskKey)) {
                    $script:LogHeapCaptureTimes[$taskKey] = [pscustomobject]@{ Service = [string]$ex.Service; Container = [string]$ex.Container; TaskId = [string]$ex.TaskId; Kinds = @{} }
                }
                $kindMap = @{}
                foreach ($stamp in $stamps) {
                    if ($stamp.Role -ne 'before' -and $stamp.Role -ne 'after') { continue }
                    $kindMap[$stamp.Role] = [pscustomobject]@{
                        FileName = [string]$stamp.File.Name
                        NameStamp = (Get-LogHeapFileNameStamp $stamp.File)
                        HeaderStamp = $(if ($stamp.Basis -eq 'HPROF ヘッダー (UTC)') { $stamp.Stamp } else { $null })
                    }
                }
                $script:LogHeapCaptureTimes[$taskKey].Kinds[$kind] = $kindMap
            }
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

function Add-LogHeapGcConsistencyRows {
    # 採取ファイルのタイムスタンプと、同じタスクの gc.log の記録期間 (時刻のある GC イベントの最初と最後) を突き合わせ、
    # タスクごとに 1 行の照合結果を出す。ファイル名の時刻はコンテナの現地時刻であり、GC ログの時刻と同じ基準で比較できる。
    # HPROF ヘッダーの時刻は UTC のため、ファイル名の時刻がない場合だけ使い、その場合は「要確認」どまりとする。
    # GC イベントが 1 件もない実行 (GC 分析の対象外・単体テスト等) では行を出さない。
    if ($null -eq $script:LogHeapCaptureTimes -or $script:LogHeapCaptureTimes.Count -eq 0) { return }
    if (-not (Get-Variable -Name GcJvms -Scope Script -ErrorAction SilentlyContinue)) { return }
    $jvms = $script:GcJvms
    if ($null -eq $jvms -or $jvms.Count -eq 0) { return }
    $windows = @{}
    foreach ($jvm in $jvms) {
        $first = [long]::MaxValue; $last = [long]0
        foreach ($ev in $jvm.Events) {
            $tk = [long]$ev.Ticks
            if ($tk -gt 0) { if ($tk -lt $first) { $first = $tk }; if ($tk -gt $last) { $last = $tk } }
        }
        if ($last -le 0) { continue }
        $wkey = ([string]$jvm.Container + "`t" + [string]$jvm.Service + "`t" + [string]$jvm.Task)
        if (-not $windows.ContainsKey($wkey)) { $windows[$wkey] = @{ First = $first; Last = $last } }
        else {
            if ($first -lt $windows[$wkey].First) { $windows[$wkey].First = $first }
            if ($last -gt $windows[$wkey].Last) { $windows[$wkey].Last = $last }
        }
    }
    $fmt = 'MM/dd HH:mm:ss'
    $gapLimit = [timespan]::FromMinutes(30)
    foreach ($taskKey in @($script:LogHeapCaptureTimes.Keys | Sort-Object)) {
        $cap = $script:LogHeapCaptureTimes[$taskKey]
        $id = [pscustomobject]@{ Service = $cap.Service; Container = $cap.Container; TaskId = $cap.TaskId }
        $names = [Collections.Generic.List[string]]::new()
        $eff = @{}; $basisIssue = $false; $anyStamp = $false
        foreach ($kindName in @('ヒストグラム','HPROF')) {
            $eff[$kindName] = @{}
            if (-not $cap.Kinds.ContainsKey($kindName)) { continue }
            foreach ($role in @('before','after')) {
                if (-not $cap.Kinds[$kindName].ContainsKey($role)) { continue }
                $entry = $cap.Kinds[$kindName][$role]
                $names.Add([string]$entry.FileName)
                $value = $null
                if ($null -ne $entry.NameStamp) { $value = [datetime]$entry.NameStamp }
                elseif ($null -ne $entry.HeaderStamp) { $value = [datetime]$entry.HeaderStamp; $basisIssue = $true }
                $eff[$kindName][$role] = $value
                if ($null -ne $value) { $anyStamp = $true }
            }
        }
        $capText = @()
        foreach ($kindName in @('ヒストグラム','HPROF')) {
            $b = $eff[$kindName]['before']; $a = $eff[$kindName]['after']
            if ($null -eq $b -and $null -eq $a) { continue }
            $capText += ('{0} {1} → {2}' -f $kindName,
                $(if ($null -eq $b) { '時刻不明' } else { $b.ToString($fmt) }),
                $(if ($null -eq $a) { '時刻不明' } else { $a.ToString($fmt) }))
        }
        $wkey = ($cap.Container + "`t" + $cap.Service + "`t" + $cap.TaskId)
        $source = ($names.ToArray() -join ' / ')
        if (-not $windows.ContainsKey($wkey)) {
            New-LogHeapDiagnosticRow $id '照合' 'GC照合: 照合不可' @{ SourceFile = $source
                Detail = ('同じタスクの gc.log (時刻のある GC イベント) が見つからないため、採取時刻と突き合わせできません。採取: ' + ($capText -join ' / ') + '。') }
            continue
        }
        $gcFirst = [datetime]::new([long]$windows[$wkey].First); $gcLast = [datetime]::new([long]$windows[$wkey].Last)
        $gcText = ('gc.log 期間 {0} ～ {1}' -f $gcFirst.ToString($fmt), $gcLast.ToString($fmt))
        if (-not $anyStamp) {
            New-LogHeapDiagnosticRow $id '照合' 'GC照合: 照合不可' @{ SourceFile = $source
                Detail = ($gcText + '。採取ファイルの時刻がファイル名・HPROF ヘッダーから取得できないため、突き合わせできません。') }
            continue
        }
        $hard = [Collections.Generic.List[string]]::new(); $soft = [Collections.Generic.List[string]]::new()
        foreach ($kindName in @('ヒストグラム','HPROF')) {
            $b = $eff[$kindName]['before']; $a = $eff[$kindName]['after']
            if ($null -ne $b -and $null -ne $a -and $b -ge $a) { $hard.Add($kindName + ' の Before が After 以後の時刻です') }
            if ($null -ne $b -and $b -gt $gcLast) { $hard.Add($kindName + ' の Before が gc.log の最終記録より後です') }
            if ($null -ne $a -and $a -lt $gcFirst) { $hard.Add($kindName + ' の After が gc.log の先頭記録より前です') }
        }
        foreach ($role in @('before','after')) {
            $h = $eff['ヒストグラム'][$role]; $p = $eff['HPROF'][$role]
            if ($null -ne $h -and $null -ne $p -and [Math]::Abs(($h - $p).Ticks) -gt $gapLimit.Ticks) {
                $soft.Add(('テスト{0}のヒストグラムと HPROF の採取時刻が30分以上離れています' -f $(if ($role -eq 'before') { '前' } else { '後' })))
            }
        }
        if ($basisIssue) { $soft.Add('ファイル名に時刻のない HPROF はヘッダー (UTC) の時刻で照合しており、現地時刻との基準の差は未確認です') }
        $verdict = if ($hard.Count -gt 0) { '不一致' } elseif ($soft.Count -gt 0) { '要確認' } else { '一致' }
        $reasons = @($hard.ToArray()) + @($soft.ToArray())
        $detail = $gcText + '。採取: ' + ($capText -join ' / ') + '。' +
            $(if ($reasons.Count -gt 0) { ($reasons -join '。') + '。' } else { '採取時刻は gc.log の記録期間と整合しています。' }) +
            'ファイル名の時刻はコンテナの現地時刻として GC ログの時刻と照合しています。'
        Write-Host ('      GC照合 [{0} / {1} / {2}]: {3}' -f $cap.Service, $cap.Container, $cap.TaskId, $verdict)
        New-LogHeapDiagnosticRow $id '照合' ('GC照合: ' + $verdict) @{ SourceFile = $source; Detail = $detail }
    }
}
