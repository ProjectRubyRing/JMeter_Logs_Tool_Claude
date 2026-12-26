# This file is loaded only when the heap diagnostics option is enabled.
$script:LogHeapAnalyzerPath = Join-Path $PSScriptRoot 'HeapLeakAnalyzer.cs'
# GC 照合用: タスクごとの採取時刻 (Invoke-LogHeapArchiveAnalysis が実行ごとに初期化する)
$script:LogHeapCaptureTimes = $null

function Initialize-LogHeapAnalyzer {
    # HPROF・ヒストグラムの解析と GC 照合の処理 (C#) を読み込む (読み込み済みの場合は何もしない)
    if ('JMeterLogHeap.PerfLeakAnalyzer' -as [type]) { return }
    # Add-Type は既定では最適化せずにコンパイルするため、PS 5.1 / PS 7 とも /optimize+ を指定する (指定しないと HPROF 解析時間が 2 倍以上になる)
    $src = [IO.File]::ReadAllText($script:LogHeapAnalyzerPath, [Text.Encoding]::UTF8)
    if ($PSVersionTable.PSVersion.Major -ge 7) {
        Add-Type -TypeDefinition $src -CompilerOptions '/optimize+' -ErrorAction Stop
    } else {
        $cp = New-Object System.CodeDom.Compiler.CompilerParameters
        $cp.GenerateInMemory = $true
        $cp.CompilerOptions = '/optimize+'
        foreach ($asm in @('System.dll', 'System.Core.dll')) { [void]$cp.ReferencedAssemblies.Add($asm) }
        Add-Type -TypeDefinition $src -CompilerParameters $cp -ErrorAction Stop
    }
}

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
        $content = if ($null -ne $File.PSObject.Properties['Content']) { ,$File.Content }
        $header = [JMeterLogHeap.PerfLeakAnalyzer]::ReadHprofHeader([string]$File.Path, $content)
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
        TargetClass = ''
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

$script:ReHeapArraySuffix = [regex]::new('(?:\[\])+$', [Text.RegularExpressions.RegexOptions]::Compiled)
$script:ReHeapIdent = [regex]::new('\A[\p{L}_$][\p{L}\p{Nd}_$]*(?:\.[\p{L}_$][\p{L}\p{Nd}_$]*)*\z', [Text.RegularExpressions.RegexOptions]::Compiled)
$script:ReHeapLambda = [regex]::new('\$\$Lambda\$', [Text.RegularExpressions.RegexOptions]::Compiled)

function Get-LogHeapClassFileHint {
    param([string]$ClassName, [string]$ProgramName)
    if (-not $ProgramName) { return '' }
    $classStem = $script:ReHeapArraySuffix.Replace($ClassName, '')
    $java = if ($script:ReHeapIdent.IsMatch($ProgramName)) {
        $ProgramName.Replace('.','/') + '.java'
    } else { '' }
    if ($script:ReHeapLambda.IsMatch($classStem) -or -not $script:ReHeapIdent.IsMatch($classStem)) { return $java }
    $classFile = $classStem.Replace('.','/') + '.class'
    if ($java) { return ($classFile + ' / ' + $java) }
    return $classFile
}

function Format-LogHeapSize {
    # サイズ (0 以上) を GB / MB (小数 2 桁)・KB (小数 1 桁)・B で表す。
    # ちょうど中間の値 (101.25 KB など) の丸め方が Windows PowerShell 5.1 と PowerShell 7 で違うため、四捨五入してから書式にする
    param([long]$Bytes)
    if ($Bytes -ge 1073741824L) { return ('{0:N2} GB' -f [Math]::Round([decimal]$Bytes / 1073741824, 2, [MidpointRounding]::AwayFromZero)) }
    if ($Bytes -ge 1048576L) { return ('{0:N2} MB' -f [Math]::Round([decimal]$Bytes / 1048576, 2, [MidpointRounding]::AwayFromZero)) }
    if ($Bytes -ge 1024L) { return ('{0:N1} KB' -f [Math]::Round([decimal]$Bytes / 1024, 1, [MidpointRounding]::AwayFromZero)) }
    return ('{0:N0} B' -f $Bytes)
}

function Format-LogHeapMb {
    # GC ログのヒープ使用量 (MB) を小数 1 桁で表す (四捨五入の理由は Format-LogHeapSize と同じ)
    param([double]$Value)
    if ([double]::IsNaN($Value) -or [double]::IsInfinity($Value) -or [Math]::Abs($Value) -ge 1e28) { return '-' }
    return ('{0:N1}' -f [Math]::Round([decimal]$Value, 1, [MidpointRounding]::AwayFromZero))
}

function Format-LogHeapBytes {
    param([long]$Bytes)
    $abs = [Math]::Abs($Bytes)
    if ($abs -lt 1024L) { return ('{0:N0} B' -f $Bytes) }
    $sign = if ($Bytes -lt 0) { '-' } else { '' }
    return ('{0}{1} ({2:N0} B)' -f $sign, (Format-LogHeapSize $abs), $Bytes)
}

function Format-LogHeapDeltaBytes {
    param([long]$Bytes)
    $abs = [Math]::Abs($Bytes)
    $sign = if ($Bytes -gt 0) { '+' } elseif ($Bytes -lt 0) { '-' } else { '' }
    if ($abs -lt 1024L) { return ('{0}{1:N0} B' -f $sign, $abs) }
    return ('{0}{1} ({0}{2:N0} B)' -f $sign, (Format-LogHeapSize $abs), $abs)
}

function Format-LogHeapShortBytes {
    param([long]$Bytes, [switch]$Signed)
    $abs = [Math]::Abs($Bytes)
    $sign = if ($Bytes -lt 0) { '-' } elseif ($Signed -and $Bytes -gt 0) { '+' } else { '' }
    return ($sign + (Format-LogHeapSize $abs))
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
    Initialize-LogHeapAnalyzer
    $targets = [Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    foreach ($file in $Files) {
        $kind = if ($file.Name -match '\.hprof(?:\.gz)?$') { 'HPROF' } elseif ($file.Name -match '\.txt$') { 'ヒストグラム' } else { continue }
        $key = (Get-LogHeapGcKey ([string]$file.Service) ([string]$file.Container) ([string]$file.TaskId)) + "`t" + $kind
        if (-not $targets.ContainsKey($key)) { $targets[$key] = [pscustomobject]@{ Kind = $kind; Files = [Collections.Generic.List[object]]::new() } }
        $targets[$key].Files.Add($file)
    }
    foreach ($key in @($targets.Keys | Sort-Object)) {
        $group = $targets[$key]; $kind = [string]$group.Kind; $ex = $group.Files[0]
        Set-LogHeapCapturePair $ex $kind $null $null '前後ペア未確定'
        if ($group.Files.Count -gt 16) {
            New-LogHeapDiagnosticRow $ex $kind '比較不可' @{ Detail = '同じ対象の採取ファイルの候補が 16 件を超えています。試験ごとにファイルを分けてください。' }
            continue
        }
        try {
            $stamps = @($group.Files | ForEach-Object { Get-LogHeapCaptureStamp $_ $kind })
            $be = @($stamps | Where-Object Role -eq before); $af = @($stamps | Where-Object Role -eq after)
            $bad = @($stamps | Where-Object Role -eq conflict)
            $before = $null; $after = $null; $reason = ''; $method = ''; $reference = $null
            $unusedFiles = @()
            if ($bad.Count -gt 0 -or $be.Count -gt 1 -or $af.Count -gt 1) {
                $reason = 'ファイル名の Before/After の対応が 1 つに決まりません。1 回の試験につき、Before と After を 1 件ずつにしてください。'
            } elseif ($be.Count -eq 1 -and $af.Count -eq 1) {
                $before = $be[0]; $after = $af[0]; $method = 'ファイル名の前後ラベル'
                $unusedFiles = @($stamps | Where-Object { $_ -ne $before -and $_ -ne $after })
                if ($null -ne $before.Stamp -and $null -ne $after.Stamp -and $before.Basis -eq $after.Basis -and $before.Stamp -ge $after.Stamp) {
                    $reason = 'Before の取得時刻が After と同じか、After より後です。ラベルと実際の取得順を確認してください。'
                }
            } elseif ($stamps.Count -eq 2) {
                $ordered = @($stamps | Sort-Object Stamp)
                if ($null -ne $ordered[0].Stamp -and $null -ne $ordered[1].Stamp -and $ordered[0].Basis -eq $ordered[1].Basis -and
                        $ordered[0].Stamp -lt $ordered[1].Stamp -and $ordered[0].Role -ne 'after' -and $ordered[1].Role -ne 'before') {
                    $before = $ordered[0]; $after = $ordered[1]; $method = '採取日時 (' + $before.Basis + ')'
                } else { $reason = '採取順を確定できません。ファイル名に採取日時、または before / after を含めてください。' }
            } elseif ($stamps.Count -eq 1) {
                $reason = '前後の採取ファイルがそろっていません。1 時点だけの大きいクラスと保持元を、参考として表示します。'
                $reference = $stamps[0]
            } else { $reason = '前後の対応を確定できません。1 回の試験につき、Before と After を 1 件ずつにしてください。' }
            if ($reason) {
                $filesText = ($group.Files | ForEach-Object { [string]$_.Source }) -join ' / '
                $status = if ($reference) { '単一時点' } else { '比較不可' }
                New-LogHeapDiagnosticRow $ex $kind $status @{ SourceFile = $filesText; Detail = $reason }
                Set-LogHeapCapturePair $ex $kind $null $null $reason
                if (-not $reference) { continue }
            }
            if (-not $reason -and $unusedFiles.Count -gt 0) {
                $unusedText = ($unusedFiles | ForEach-Object { [string]$_.File.Source }) -join ' / '
                $chosenText = ([string]$before.File.Source + ' → ' + [string]$after.File.Source)
                New-LogHeapDiagnosticRow $ex $kind '注意' @{
                    SourceFile = $unusedText
                    Detail = ('ファイル名に before / after を含む 2 件 ({0}) を比較しました。同じタスクのほかの {1} 件は比較に使っていません: {2}' -f $chosenText, $unusedFiles.Count, $unusedText)
                }
            }
            $first = $before; $last = $after
            if ($reference) { if ($reference.Role -eq 'before') { $first = $reference } else { $last = $reference } }
            $a = $null; $b = $null; $invalid = $false
            foreach ($stamp in @($first,$last)) {
                if ($null -eq $stamp) { continue }
                $path = [string]$stamp.File.Path
                $content = if ($null -ne $stamp.File.PSObject.Properties['Content']) { ,$stamp.File.Content }
                $fileSize = if ($null -ne $content) { $content.LongLength } else { ([IO.FileInfo]::new($path)).Length }
                if ($kind -eq 'ヒストグラム') {
                    if ($fileSize -gt 64MB) { throw 'ヒストグラムの処理上限 (64 MiB) を超えました。' }
                    $parsed = [JMeterLogHeap.PerfLeakAnalyzer]::ParseHistogram($path, $content)
                } else {
                    if ($fileSize -gt 12GB) { throw 'HPROF ファイルの処理上限 (12 GiB) を超えました。' }
                    $parsed = [JMeterLogHeap.PerfLeakAnalyzer]::AnalyzeHprof($path,[string[]]@(),2500000,$false,$content)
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
            $okStamps = @()
            if ($null -ne $a -and $null -ne $first) { $okStamps += $first }
            if ($null -ne $b -and $null -ne $last) { $okStamps += $last }
            $source = ($okStamps | ForEach-Object { [string]$_.File.Source }) -join ' → '
            $graphPair = $kind -eq 'HPROF' -and $pair -and $a.IsDetailedGraph -and $b.IsDetailedGraph
            $totalBefore = $null; $totalAfter = $null
            if ($kind -eq 'ヒストグラム') {
                if ($null -ne $a) { $totalBefore = [long]$a.TotalBytes }
                if ($null -ne $b) { $totalAfter = [long]$b.TotalBytes }
            } else {
                if ($null -ne $a) { $totalBefore = [long]$a.TotalShallowBytes }
                if ($null -ne $b) { $totalAfter = [long]$b.TotalShallowBytes }
            }
            $detail = if ($pair) { '比較する 2 ファイルは、' + $method + 'で選びました。同じ JVM・試験・採取条件かどうかは、採取元の情報がないため確認していません。増加したクラスは候補であり、リークの確定ではありません。' }
                      else { '1 時点だけのため、前後の差はありません。' }
            if ($kind -eq 'HPROF') {
                $detail += '浅いサイズと保持サイズは、64 ビットの HotSpot（圧縮参照・8 B 境界）を仮定した推定値です。'
                if ($pair -and -not $graphPair) { $detail += '参照グラフを作れなかった採取ファイルがあるため、保持サイズの差は求めていません。' }
            }
            New-LogHeapDiagnosticRow $ex $kind $(if ($pair) { '前後比較（取得元未照合）' } else { '単一時点の参考' }) @{
                SourceFile = $source; Detail = $detail
                TotalBeforeBytes = $totalBefore; TotalAfterBytes = $totalAfter
                DeltaBytes = $(if ($pair -and $null -ne $totalBefore -and $null -ne $totalAfter) { $totalAfter - $totalBefore } else { $null })
            }
            $results = if ($kind -eq 'HPROF') { ,([JMeterLogHeap.HeapClassChange]::Hprof($a, $b)) }
                       else { ,([JMeterLogHeap.HeapClassChange]::Histogram($a, $b)) }
            foreach ($r in $results) {
                $program = if ($r.Origin -eq 'アプリ / 業務候補') { $r.ProgramName } else { '' }
                New-LogHeapDiagnosticRow $ex $kind $(if ($pair) { '増加候補' } else { '大きいクラス（参考）' }) @{
                    Candidate = $r.ClassName; Program = $program; ClassFile = (Get-LogHeapClassFileHint $r.ClassName $program)
                    SourceFile = $source; Origin = $r.Origin
                    BeforeCount = $r.BeforeCount; AfterCount = $r.AfterCount; DeltaCount = $r.DeltaCount
                    BeforeBytes = $r.BeforeBytes; AfterBytes = $r.AfterBytes; DeltaBytes = $r.DeltaBytes
                    RetainedDeltaBytes = $r.RetainedDeltaBytes; RetainedBytes = $r.RetainedBytes
                    Detail = $r.Origin + $(if ($program) { '（クラス名から推定したプログラム名）' } else { '' })
                }
            }
            $histoDupNames = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
            if ($kind -eq 'ヒストグラム') {
                if ($null -ne $a -and $null -ne $a.DuplicateClasses) {
                    foreach ($de in $a.DuplicateClasses) { [void]$histoDupNames.Add([string]$de.ClassName) }
                }
                if ($null -ne $b -and $null -ne $b.DuplicateClasses) {
                    foreach ($de in $b.DuplicateClasses) { [void]$histoDupNames.Add([string]$de.ClassName) }
                }
                if ($histoDupNames.Count -gt 0) {
                    $dupList = @($histoDupNames | Sort-Object | ForEach-Object {
                        $bc = if ($null -ne $a -and $a.ByClass.ContainsKey($_)) { [int]$a.ByClass[$_].DuplicateCount } else { 0 }
                        $ac = if ($null -ne $b -and $b.ByClass.ContainsKey($_)) { [int]$b.ByClass[$_].DuplicateCount } else { 0 }
                        '{0} (Before:{1}行 / After:{2}行)' -f $_, $bc, $ac
                    })
                    $shownDups = ($dupList | Select-Object -First 10) -join ', '
                    if ($dupList.Count -gt 10) { $shownDups += (' ほか {0} クラス' -f ($dupList.Count - 10)) }
                    New-LogHeapDiagnosticRow $ex $kind '注意' @{
                        SourceFile = $source
                        Detail = ('同名クラスが複数行に分かれて出力されたため、クラス名ごとに合算して比較しました（{0} 件: {1}）。クラスローダー別の増減は合算により相殺される場合があります。' -f $dupList.Count, $shownDups)
                    }
                }
            }
            if ($pair -and $results.Count -eq 0) {
                if ($kind -eq 'ヒストグラム' -and $histoDupNames.Count -gt 0) {
                    New-LogHeapDiagnosticRow $ex $kind '重複クラスあり（要確認）' @{
                        SourceFile = $source
                        Detail = ('クラス名合算後の増加候補はありませんが、同名クラスが複数行に分かれているため（{0} クラス）、クラスローダー別の増減が相殺された可能性があります。HPROF での確認を推奨します。' -f $histoDupNames.Count)
                    }
                } else {
                    New-LogHeapDiagnosticRow $ex $kind 'クラス増加候補なし' @{ Detail = '比較した 2 時点の間に増加したクラスはありません。ただし、リークがないことの証明ではありません。' }
                }
            }
            if ($kind -eq 'HPROF') {
                $graph = if ($null -ne $b -and $b.IsDetailedGraph) { $b } elseif (-not $pair -and $null -ne $a -and $a.IsDetailedGraph) { $a }
                if ($null -ne $graph) {
                    $baseline = [Collections.Generic.Dictionary[string,long]]::new([StringComparer]::Ordinal)
                    $afterStaticKeys = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
                    if ($graphPair) {
                        foreach ($ret in $a.StaticRetainers) { $baseline[$ret.Key] = [long]$ret.RetainedBytes }
                    }
                    foreach ($ret in $graph.StaticRetainers) { [void]$afterStaticKeys.Add([string]$ret.Key) }
                    $canInferAfterOnly = $graphPair -and -not $a.StaticRetainersTruncated
                    $canInferBeforeOnly = $graphPair -and -not $b.StaticRetainersTruncated
                    $getStaticDelta = {
                        param($ret)
                        if (-not $graphPair) { return $null }
                        if ($baseline.ContainsKey($ret.Key)) { return ([long]$ret.RetainedBytes - $baseline[$ret.Key]) }
                        if ($canInferAfterOnly) { return [long]$ret.RetainedBytes }
                        return $null
                    }
                    $staticItems = [Collections.Generic.List[object]]::new()
                    $seenStatic = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
                    if ($graphPair) {
                        # 前後比較では、既存増分と Before 未出現の新規保持増分を合算・比較し、絶対量の上位 20 件より先に拾う
                        $grown = @($graph.StaticRetainers | ForEach-Object {
                            $d = & $getStaticDelta $_
                            if ($null -ne $d -and [long]$d -gt 0 -and ([long]$_.RetainedBytes -ge 16384 -or [long]$d -ge 16384)) {
                                [pscustomobject]@{ Ret = $_; Delta = [long]$d; AfterOnly = (-not $baseline.ContainsKey($_.Key)); BeforeOnly = $false }
                            }
                        } | Sort-Object @{ Expression = { $_.Delta }; Descending = $true }, @{ Expression = { $_.Ret.Key } } | Select-Object -First 20)
                        foreach ($gItem in $grown) {
                            if ($seenStatic.Add([string]$gItem.Ret.Key)) { $staticItems.Add($gItem) }
                        }
                    }
                    foreach ($ret in @($graph.StaticRetainers | Where-Object { $_.RetainedBytes -ge 16384 })) {
                        if ($staticItems.Count -ge 20) { break }
                        if ($seenStatic.Add([string]$ret.Key)) {
                            $d = & $getStaticDelta $ret
                            $staticItems.Add([pscustomobject]@{ Ret = $ret; Delta = $d; AfterOnly = ($graphPair -and -not $baseline.ContainsKey($ret.Key)); BeforeOnly = $false })
                        }
                    }
                    if ($canInferBeforeOnly -and $staticItems.Count -lt 20) {
                        foreach ($ret in @($a.StaticRetainers | Where-Object { $_.RetainedBytes -ge 16384 -and -not $afterStaticKeys.Contains([string]$_.Key) })) {
                            if ($staticItems.Count -ge 20) { break }
                            if ($seenStatic.Add([string]$ret.Key)) {
                                $staticItems.Add([pscustomobject]@{ Ret = $ret; Delta = (-[long]$ret.RetainedBytes); AfterOnly = $false; BeforeOnly = $true })
                            }
                        }
                    }
                    foreach ($item in $staticItems) {
                        $ret = $item.Ret
                        $delta = $item.Delta
                        $retAfter = if ($item.BeforeOnly) { 0L } else { [long]$ret.RetainedBytes }
                        $isAppStatic = ([string]$ret.Origin -eq 'アプリ / 業務候補')
                        $staticProg = if ($isAppStatic) { [string]$ret.ProgramName } else { '' }
                        $classHint = ''
                        $dot = $ret.Key.LastIndexOf('.')
                        if ($isAppStatic -and $dot -gt 0) { $classHint = Get-LogHeapClassFileHint $ret.Key.Substring(0,$dot) $staticProg }
                        $deltaNote = if ($item.BeforeOnly) {
                            ' / Before のみに存在（After では解放または単独保持から除外、保持差分 ' + (Format-LogHeapDeltaBytes ([long]$delta)) + '）'
                        } elseif ($item.AfterOnly -and $null -ne $delta) {
                            ' / Before には未出現（新規保持または単独保持化、保持差分 ' + (Format-LogHeapDeltaBytes ([long]$delta)) + '）'
                        } elseif ($null -eq $delta) {
                            ' / 保持差分は未計測'
                        } else { '' }
                        New-LogHeapDiagnosticRow $ex $kind 'Static 保持元（参考）' @{
                            Candidate = $ret.DisplayName; Program = $staticProg; ClassFile = $classHint; SourceFile = $source
                            Origin = [string]$ret.Origin; RetainedBytes = $retAfter; RetainedDeltaBytes = $delta
                            PathToRoot = [string]$ret.PathToRoot
                            Detail = ('参照経路: ' + $ret.PathToRoot + (' / 保持量 {0}（推定）' -f (Format-LogHeapBytes $retAfter)) + $deltaNote)
                        }
                    }
                    foreach ($ret in @($graph.TopDominators | Where-Object { $_.ProgramName } | Select-Object -First 8)) {
                        $isAppDom = ([string]$ret.Origin -eq 'アプリ / 業務候補')
                        $domProg = if ($isAppDom) { [string]$ret.ProgramName } else { '' }
                        # 保持されているのが JDK などのクラス (ConcurrentHashMap など) の場合は、保持しているプログラムのファイルを示す
                        $domClass = [string]$ret.TargetClass
                        if ($isAppDom -and [JMeterLogHeap.PerfLeakAnalyzer]::ExtractProgramName($domClass) -cne $domProg) { $domClass = $domProg }
                        $domHint = if ($isAppDom) { Get-LogHeapClassFileHint $domClass $domProg } else { '' }
                        New-LogHeapDiagnosticRow $ex $kind '参照経路（参考）' @{
                            Candidate = $ret.DisplayName; Program = $domProg; ClassFile = $domHint; SourceFile = $source
                            Origin = [string]$ret.Origin; RetainedBytes = [long]$ret.RetainedBytes; PathToRoot = [string]$ret.PathToRoot
                            TargetClass = [string]$ret.TargetClass
                            Detail = ('参照経路: ' + $ret.PathToRoot + (' / 保持量 {0}（推定・単一時点）' -f (Format-LogHeapBytes ([long]$ret.RetainedBytes))))
                        }
                    }
                }

                # 大規模コレクション（詳細グラフ・ストリーミング両経路で共通キーで並べ替え、未計測を 0 B にしない）
                $colSource = if ($null -ne $graph) { $graph } elseif ($null -ne $b) { $b } else { $a }
                if ($null -ne $colSource -and $null -ne $colSource.LargeCollections -and $colSource.LargeCollections.Count -gt 0) {
                    $cols = @($colSource.LargeCollections | Where-Object {
                        $_.ElementCount -ge 1000 -or ($null -ne $_.RetainedBytes -and [long]$_.RetainedBytes -ge 1048576)
                    } | Sort-Object @{ Expression = { $_.OwnerOrigin -eq 'アプリ / 業務候補' }; Descending = $true },
                        @{ Expression = { $null -ne $_.RetainedBytes }; Descending = $true },
                        @{ Expression = { if ($null -ne $_.RetainedBytes) { [long]$_.RetainedBytes } else { -1L } }; Descending = $true },
                        @{ Expression = { [long]$_.ElementCount }; Descending = $true }, @{ Expression = { $_.Key } } | Select-Object -First 10)
                    $colModeNote = if ($colSource.IsDetailedGraph) { '詳細グラフ解析・推定' } else { 'ストリーミング解析・保持量は未計測' }
                    foreach ($col in $cols) {
                        $colProg = if ($col.OwnerOrigin -eq 'アプリ / 業務候補') { [string]$col.OwnerProgram } else { '' }
                        $colHint = if ($colProg) { Get-LogHeapClassFileHint $colProg $colProg } else { '' }
                        $retVal = if ($null -ne $col.RetainedBytes) { [long]$col.RetainedBytes } else { $null }
                        $retText = if ($null -ne $retVal) { (Format-LogHeapBytes $retVal) + '（推定）' } else { '未計測（詳細グラフなし）' }
                        $instSuffix = if ($col.InstanceCount -gt 1) {
                            if ($colSource.IsDetailedGraph) { ' / 対象 {0:N0} 個合算' -f [int]$col.InstanceCount }
                            else { ' / 最大値（計 {0:N0} 個検出）' -f [int]$col.InstanceCount }
                        } else { '' }
                        New-LogHeapDiagnosticRow $ex $kind '大規模コレクション（参考）' @{
                            Candidate = ('{0} ({1})' -f $col.CollectionType, $col.OwnerLabel)
                            Program = $colProg; ClassFile = $colHint; SourceFile = $source
                            Origin = [string]$col.OwnerOrigin; RetainedBytes = $retVal
                            CollectionSize = [long]$col.ElementCount; PathToRoot = [string]$col.PathToRoot
                            Detail = ('要素数 {0:N0} 件{1} / 保持量 {2} / 解析経路: {3} / 参照経路: {4}' -f [long]$col.ElementCount, $instSuffix, $retText, $colModeNote, $col.PathToRoot)
                        }
                    }
                }

                # 複数クラスローダーに重複ロードされたクラス（Static フィールド単位の比較省略を可視化）
                $dupNames = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
                if ($null -ne $a -and $null -ne $a.DuplicateLoadedClasses) { foreach ($dk in $a.DuplicateLoadedClasses.Keys) { [void]$dupNames.Add([string]$dk) } }
                if ($null -ne $b -and $null -ne $b.DuplicateLoadedClasses) { foreach ($dk in $b.DuplicateLoadedClasses.Keys) { [void]$dupNames.Add([string]$dk) } }
                if ($dupNames.Count -gt 0) {
                    $dupEntries = @($dupNames | ForEach-Object {
                        $dn = $_
                        $bDef = if ($null -ne $a -and $a.DuplicateLoadedClasses.ContainsKey($dn)) { [int]$a.DuplicateLoadedClasses[$dn] }
                                elseif ($null -ne $a -and $a.ByClass.ContainsKey($dn)) { [int]$a.ByClass[$dn].DuplicateLoaders } else { 0 }
                        $aDef = if ($null -ne $b -and $b.DuplicateLoadedClasses.ContainsKey($dn)) { [int]$b.DuplicateLoadedClasses[$dn] }
                                elseif ($null -ne $b -and $b.ByClass.ContainsKey($dn)) { [int]$b.ByClass[$dn].DuplicateLoaders } else { 0 }
                        $bStatRet = if ($null -ne $a -and $a.IsDetailedGraph -and $a.ClassStaticRetained.ContainsKey($dn)) { [long]$a.ClassStaticRetained[$dn] } elseif ($null -ne $a -and $a.IsDetailedGraph) { 0L } else { $null }
                        $aStatRet = if ($null -ne $b -and $b.IsDetailedGraph -and $b.ClassStaticRetained.ContainsKey($dn)) { [long]$b.ClassStaticRetained[$dn] } elseif ($null -ne $b -and $b.IsDetailedGraph) { 0L } else { $null }
                        $dStatRet = if ($graphPair -and $null -ne $bStatRet -and $null -ne $aStatRet) { $aStatRet - $bStatRet } else { $null }
                        $orig = if ($null -ne $b -and $b.ByClass.ContainsKey($dn)) { [string]$b.ByClass[$dn].Origin }
                                elseif ($null -ne $a -and $a.ByClass.ContainsKey($dn)) { [string]$a.ByClass[$dn].Origin }
                                else { [JMeterLogHeap.PerfLeakAnalyzer]::ClassifyOrigin($dn, '') }
                        $prog = if ($orig -eq 'アプリ / 業務候補') { [JMeterLogHeap.PerfLeakAnalyzer]::ExtractProgramName($dn) } else { '' }
                        [pscustomobject]@{
                            Name = $dn; Origin = $orig; Program = $prog; BeforeDefs = $bDef; AfterDefs = $aDef
                            BeforeRet = $bStatRet; AfterRet = $aStatRet; DeltaRet = $dStatRet
                        }
                    } | Sort-Object @{ Expression = { $_.Origin -eq 'アプリ / 業務候補' }; Descending = $true },
                        @{ Expression = { if ($null -ne $_.DeltaRet) { [long]$_.DeltaRet } else { 0L } }; Descending = $true },
                        @{ Expression = { [Math]::Max($_.BeforeDefs, $_.AfterDefs) }; Descending = $true }, 'Name')
                    foreach ($de in @($dupEntries | Select-Object -First 10)) {
                        $defDisp = if ($pair) { 'Before: {0} 定義 / After: {1} 定義' -f $de.BeforeDefs, $de.AfterDefs }
                                   elseif ($null -ne $b) { '定義数: {0}' -f $de.AfterDefs } else { '定義数: {0}' -f $de.BeforeDefs }
                        $retDisp = if ($null -ne $de.DeltaRet) {
                            'クラス単位 Static 合算保持量 {0} → {1}（差分 {2}、推定）' -f (Format-LogHeapShortBytes $de.BeforeRet), (Format-LogHeapShortBytes $de.AfterRet), (Format-LogHeapDeltaBytes $de.DeltaRet)
                        } elseif ($null -ne $de.AfterRet -and $de.AfterRet -gt 0) {
                            'クラス単位 Static 合算保持量 {0}（推定・前後差分なし）' -f (Format-LogHeapShortBytes $de.AfterRet)
                        } elseif ($null -ne $de.BeforeRet -and $de.BeforeRet -gt 0) {
                            'クラス単位 Static 合算保持量 {0}（推定・前後差分なし）' -f (Format-LogHeapShortBytes $de.BeforeRet)
                        } else { 'クラス単位の保持量は未計測または 0' }
                        New-LogHeapDiagnosticRow $ex $kind '重複ロードクラス' @{
                            Candidate = $de.Name; Program = $de.Program; ClassFile = (Get-LogHeapClassFileHint $de.Name $de.Program)
                            SourceFile = $source; Origin = $de.Origin
                            RetainedBytes = $(if ($null -ne $de.AfterRet) { $de.AfterRet } else { $de.BeforeRet })
                            RetainedDeltaBytes = $de.DeltaRet
                            Detail = ('複数クラスローダーに同名クラスが定義されているため（{0}）、Static フィールド単位の前後対応は行いません。{1}。再デプロイに伴うクラスローダー残留を確認してください。' -f $defDisp, $retDisp)
                        }
                    }
                    if ($dupEntries.Count -gt 10) {
                        New-LogHeapDiagnosticRow $ex $kind '注意' @{
                            SourceFile = $source
                            Detail = ('複数クラスローダーに重複定義されたクラスが計 {0} 件あり、上位 10 件を「重複ロードクラス」として掲載しました。' -f $dupEntries.Count)
                        }
                    }
                }

                # クラスローダー一覧（詳細グラフは保持量付きのみ出力、ストリーミング経路は保持量「未計測」として実測 0 B にしない）
                $clSource = if ($null -ne $graph) { $graph } elseif ($null -ne $b) { $b } else { $a }
                if ($null -ne $clSource -and $null -ne $clSource.ClassLoaders -and $clSource.ClassLoaders.Count -gt 0) {
                    $clRows = if ($clSource.IsDetailedGraph) {
                        @($clSource.ClassLoaders | Where-Object { $null -ne $_.RetainedBytes } | Select-Object -First 10)
                    } else {
                        @($clSource.ClassLoaders | Select-Object -First 10)
                    }
                    foreach ($cl in $clRows) {
                        $clRet = if ($null -ne $cl.RetainedBytes) { [long]$cl.RetainedBytes } else { $null }
                        $clName = if ($cl.LoaderClass) { [string]$cl.LoaderClass } else { '（クラス名未取得）' }
                        $clDetail = if ($clSource.IsDetailedGraph) {
                            ('ロード済みクラス数: {0:N0} / 保持量 {1}（推定）' -f [int]$cl.LoadedClasses, (Format-LogHeapBytes $clRet))
                        } else {
                            ('ロード済みクラス数: {0:N0} / 到達性・保持量は未計測（ストリーミング解析）' -f [int]$cl.LoadedClasses)
                        }
                        if ($cl.SampleAppClasses) { $clDetail += ' / アプリクラス例: ' + $cl.SampleAppClasses }
                        New-LogHeapDiagnosticRow $ex $kind 'クラスローダー（参考）' @{
                            Candidate = ('{0} [ID: 0x{1:X}]' -f $clName, [uint64]$cl.LoaderId)
                            Program = ''
                            ClassFile = $(if ($cl.SampleAppClasses) { 'アプリ例: ' + $cl.SampleAppClasses } else { '' })
                            SourceFile = $source
                            Origin = 'クラスローダー'
                            RetainedBytes = $clRet
                            CollectionSize = [long]$cl.LoadedClasses
                            PathToRoot = $clDetail
                            Detail = $clDetail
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
        $kindVerdicts = [ordered]@{}
        $taskEvidence = $null
        if ($null -ne $WindowsByTask -and $WindowsByTask.ContainsKey($key)) { $taskEvidence = $WindowsByTask[$key] }
        $windows = @()
        $sawUnsupportedTs = $false
        if ($null -ne $taskEvidence) {
            $windows = @(Join-LogHeapGcWindows $taskEvidence.Windows)
            if ($taskEvidence.Incomplete) { $soft = $true; $notes.Add('GC 記録の一部は読込エラーまたは処理上限のため確認できません') }
            if ($null -ne $taskEvidence.PSObject.Properties['SawUnsupportedTimestamp'] -and $taskEvidence.SawUnsupportedTimestamp) {
                $sawUnsupportedTs = $true
            }
        }
        $uniqueOffsets = @($windows | ForEach-Object { if ($_.Utc -and $null -ne $_.LocalOffset) { [int]$_.LocalOffset } } | Select-Object -Unique)
        $primaryOffset = if ($uniqueOffsets.Count -eq 1) { $uniqueOffsets[0] } else { $null }

        if ($windows.Count -eq 0) {
            if ($sawUnsupportedTs) {
                $notes.Add('GC 記録はありますが、この形式の時刻は照合に未対応です')
            } else {
                $notes.Add('同じコンテナ・サービス・タスクの比較可能な時刻付き GC 記録がありません')
            }
        }
        else {
            foreach ($w in @($windows | Select-Object -First 4)) {
                $fmt = 'yyyy/MM/dd HH:mm:ss'
                $utcStart = [datetime]::new($w.First).ToString($fmt)
                $utcEnd = [datetime]::new($w.Last).ToString($fmt)
                $isZipAnchor = ($null -ne $w.PSObject.Properties['AnchoredFromZip'] -and $w.AnchoredFromZip)
                if ($w.Utc -and $null -ne $w.LocalOffset) {
                    $offTicks = [long]$w.LocalOffset * [TimeSpan]::TicksPerMinute
                    $locStart = [datetime]::new($w.First + $offTicks).ToString($fmt)
                    $locEnd = [datetime]::new($w.Last + $offTicks).ToString($fmt)
                    $offLabel = Format-LogHeapOffset ([int]$w.LocalOffset)
                    $notes.Add(('gc.log {0} ～ {1} ({2} / UTC: {3} ～ {4})' -f $locStart, $locEnd, $offLabel, $utcStart, $utcEnd))
                } else {
                    $lbl = if ($w.Utc) { 'UTC' } elseif ($isZipAnchor) { 'ZIP 更新日時からの推定・オフセット不明' } else { 'ログ表記・オフセット不明' }
                    $notes.Add(('gc.log {0} ～ {1} ({2})' -f $utcStart, $utcEnd, $lbl))
                }
            }
            if ($windows.Count -gt 4) { $notes.Add("GC 記録区間は計 $($windows.Count) 件です") }
            if ($windows.Count -gt 1) { $soft = $true; $notes.Add('複数の GC 記録区間があります（JVM 再起動または未記録区間あり）。区間をまたいで連続とはみなしません') }
        }
        $captureDisplay = [Collections.Generic.List[string]]::new()
        $hardCount = 0
        $nonHardValid = 0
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
                $kindVerdicts[$kind] = '照合不可'
                $notes.Add($kind + ' の有効な前後ペアが確定していません' + $(if ($pair.Issue) { ': ' + $pair.Issue } else { '' }))
                continue
            }
            $valid++
            if ($windows.Count -eq 0) {
                $kindVerdicts[$kind] = '照合不可'
                continue
            }
            $before = $pair.before; $after = $pair.after
            $comparable = 0; $matches = 0; $reversed = 0; $seenBefore = $false; $seenAfter = $false; $wallReference = $false; $zipAnchoredRef = $false
            foreach ($w in $windows) {
                $bt = Convert-LogHeapGcCapture $before $w
                $at = Convert-LogHeapGcCapture $after $w
                if ($null -eq $bt -or $null -eq $at) { continue }
                if (-not $w.Utc) {
                    $soft = $true
                    $wallReference = $true
                    if ($null -ne $w.PSObject.Properties['AnchoredFromZip'] -and $w.AnchoredFromZip) { $zipAnchoredRef = $true }
                    continue
                }
                $comparable++
                if ($bt -ge $at) { $reversed++; continue }
                if ($bt -gt $w.Last) { $seenBefore = $true; continue }
                if ($at -lt $w.First) { $seenAfter = $true; continue }
                if ($w.First -lt $w.Last) { $matches++ }
            }
            if ($zipAnchoredRef) {
                $notes.Add($kind + ': gc.log には経過時間 (uptime) しか記録されておらず UTC との時差が不明なため自動照合を省略しました（ZIP 更新日時からの推定期間を参考として表示しています）')
            } elseif ($wallReference) {
                $notes.Add($kind + ': GC ログの時刻に UTC との時差がないため自動照合を省略しました（ファイル名とログ表記の時刻を参考として確認してください）')
            }
            if ($comparable -eq 0) {
                $soft = $true
                $nonHardValid++
                $kindVerdicts[$kind] = '要確認'
                if ($windows.Count -gt 0 -and -not $wallReference) { $notes.Add($kind + ': 採取時刻を取得できないか、採取時刻と GC 記録の時刻の基準をそろえられません') }
                continue
            }
            $evaluated++
            $kindHard = $false
            $kindSoft = ($windows.Count -gt 1) -or ($null -ne $taskEvidence -and $taskEvidence.Incomplete)
            if ($reversed -eq $comparable) {
                $kindHard = $true; $notes.Add($kind + ' の Before の採取時刻が After と同じか、After より後です')
            } elseif ($matches -eq 0) {
                if (-not $taskEvidence.Incomplete -and $comparable -eq $windows.Count -and
                    $reversed -eq 0 -and ($seenBefore -xor $seenAfter)) {
                    if (($windows | Where-Object { $_.First -eq $_.Last } | Select-Object -First 1)) { $kindSoft = $true }
                    else { $kindHard = $true }
                    $notes.Add($kind + ' の前後区間は観測できた GC 記録と重なりません')
                } else { $kindSoft = $true; $notes.Add($kind + ': 採取の前後区間と重なる、連続した GC 記録を確認できません') }
            } elseif ($comparable -lt $windows.Count -or $reversed -gt 0) { $kindSoft = $true }

            if ($kindHard) {
                $hard = $true
                $hardCount++
                $kindVerdicts[$kind] = '不一致'
            } elseif ($kindSoft -or $wallReference) {
                $soft = $true
                $nonHardValid++
                $kindVerdicts[$kind] = '要確認'
            } else {
                $nonHardValid++
                $kindVerdicts[$kind] = '一致'
            }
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
                        $soft = $true; $notes.Add($role + ' のヒストグラムと HPROF の採取時刻が 30 分以上離れています')
                    }
                }
            }
        }
        # タスク全体の判定: 有効な採取種類がすべて不一致なら「不一致」、種類間で混在（片方一致・片方不一致など）なら「要確認」とし種別ごとに保留を判定する
        $verdict = if ($windows.Count -eq 0 -or $valid -eq 0) { '照合不可' }
            elseif ($hard -and $nonHardValid -eq 0) { '不一致' }
            elseif ($hard -or $soft -or $evaluated -lt $valid) { '要確認' }
            else { '一致' }
        if ($kindVerdicts.Count -gt 1) {
            $kvParts = @($kindVerdicts.Keys | ForEach-Object { '{0}: {1}' -f $_, $kindVerdicts[$_] })
            $notes.Add('採取種類別の照合: ' + ($kvParts -join ' / '))
        }
        $notes.Add('記録時刻の照合です。同一 JVM・同一試験やダンプ取得時の GC の発生、メモリリークを証明するものではありません')
        Write-Host ('      GC照合 [{0} / {1} / {2}]: {3}' -f $cap.Service, $cap.Container, $cap.TaskId, $verdict)

        # 構造化メタデータ (レポートの「gc.log との突き合わせ結果」セクションで直接活用)
        $hasOverlap = @($windows | Where-Object { $_.Overlap }).Count -gt 0
        $gcTotal = 0; $fullTotal = 0; $evacTotal = 0
        $hasGc = $false; $hasFullGc = $false; $hasEvacFail = $false
        $firstMb = [double]::NaN; $lastMb = [double]::NaN; $minMb = [double]::NaN; $maxMb = [double]::NaN; $capMb = [double]::NaN
        foreach ($w in $windows) {
            if ($w.PSObject.Properties['HasGc'] -and $w.HasGc) { $hasGc = $true }
            elseif ($w.GcCount -gt 0) { $hasGc = $true }
            if ($w.PSObject.Properties['HasFullGc'] -and $w.HasFullGc) { $hasFullGc = $true }
            elseif ($w.FullGcCount -gt 0) { $hasFullGc = $true }
            if ($w.PSObject.Properties['HasEvacFail'] -and $w.HasEvacFail) { $hasEvacFail = $true }
            elseif ($w.EvacFailCount -gt 0) { $hasEvacFail = $true }
            if (-not $hasOverlap) {
                $gcTotal += [int]$w.GcCount
                $fullTotal += [int]$w.FullGcCount
                $evacTotal += [int]$w.EvacFailCount
            }
            if (-not [double]::IsNaN($w.FirstHeapAfterMb)) {
                if ([double]::IsNaN($firstMb)) { $firstMb = $w.FirstHeapAfterMb }
                $lastMb = $w.LastHeapAfterMb
            }
            if (-not [double]::IsNaN($w.MinHeapAfterMb) -and ([double]::IsNaN($minMb) -or $w.MinHeapAfterMb -lt $minMb)) { $minMb = $w.MinHeapAfterMb }
            if (-not [double]::IsNaN($w.MaxHeapAfterMb) -and ([double]::IsNaN($maxMb) -or $w.MaxHeapAfterMb -gt $maxMb)) { $maxMb = $w.MaxHeapAfterMb }
            if (-not [double]::IsNaN($w.HeapCapacityMb) -and ([double]::IsNaN($capMb) -or $w.HeapCapacityMb -gt $capMb)) { $capMb = $w.HeapCapacityMb }
        }
        if ($hasOverlap) {
            $gcTotal = -1; $fullTotal = -1; $evacTotal = -1
        }
        $meta = [pscustomobject]@{
            Verdict = $verdict
            KindVerdicts = $kindVerdicts
            Windows = $windows
            Overlap = $hasOverlap
            Incomplete = $(if ($null -ne $taskEvidence) { [bool]$taskEvidence.Incomplete } else { $false })
            SawUnsupportedTimestamp = $sawUnsupportedTs
            CaptureDisplay = @($captureDisplay.ToArray())
            PrimaryOffset = $primaryOffset
            GcCount = $gcTotal
            FullGcCount = $fullTotal
            EvacFailCount = $evacTotal
            HasGc = $hasGc
            HasFullGc = $hasFullGc
            HasEvacFail = $hasEvacFail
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
        $anchored = if ($null -ne $w.PSObject.Properties['AnchoredFromZip']) { [bool]$w.AnchoredFromZip } else { $false }

        $sameOrNoBoot = (($null -ne $last -and $null -ne $last.Boot -and $null -ne $w.Boot -and [Math]::Abs($w.Boot - $last.Boot) -le [TimeSpan]::FromSeconds(3).Ticks) -or
            ($null -ne $last -and $null -eq $last.Boot -and $null -eq $w.Boot))
        if ($null -ne $last -and $w.First -le $last.Last -and $last.Utc -eq $w.Utc -and $last.LocalOffset -eq $w.LocalOffset -and
            $last.AnchoredFromZip -eq $anchored -and $sameOrNoBoot) {
            # 重なり区間は同一 GC が重複記録されている可能性があるため件数を加算しない（有無のみ引き継ぐ）
            $prevLast = $last.Last
            $last.Overlap = $true
            $last.Last = [Math]::Max($last.Last,$w.Last)
            $last.GcCount = -1
            $last.FullGcCount = -1
            $last.EvacFailCount = -1
            if ($gcCnt -gt 0) { $last.HasGc = $true }
            if ($fullCnt -gt 0) { $last.HasFullGc = $true }
            if ($evacCnt -gt 0) { $last.HasEvacFail = $true }
            if ([double]::IsNaN($last.FirstHeapAfterMb) -and -not [double]::IsNaN($fMb)) { $last.FirstHeapAfterMb = $fMb }
            if (-not [double]::IsNaN($lMb) -and ($w.Last -ge $prevLast -or [double]::IsNaN($last.LastHeapAfterMb))) { $last.LastHeapAfterMb = $lMb }
            if (-not [double]::IsNaN($mnMb) -and ([double]::IsNaN($last.MinHeapAfterMb) -or $mnMb -lt $last.MinHeapAfterMb)) { $last.MinHeapAfterMb = $mnMb }
            if (-not [double]::IsNaN($mxMb) -and ([double]::IsNaN($last.MaxHeapAfterMb) -or $mxMb -gt $last.MaxHeapAfterMb)) { $last.MaxHeapAfterMb = $mxMb }
            if (-not [double]::IsNaN($cpMb) -and ([double]::IsNaN($last.HeapCapacityMb) -or $cpMb -gt $last.HeapCapacityMb)) { $last.HeapCapacityMb = $cpMb }
            continue
        }
        if ($null -ne $last) { $last }
        $last = [pscustomobject]@{
            First = $w.First; Last = $w.Last; Utc = $w.Utc; LocalOffset = $w.LocalOffset; Boot = $w.Boot
            AnchoredFromZip = $anchored; Overlap = $false
            GcCount = $gcCnt; FullGcCount = $fullCnt; EvacFailCount = $evacCnt
            HasGc = ($gcCnt -gt 0); HasFullGc = ($fullCnt -gt 0); HasEvacFail = ($evacCnt -gt 0)
            FirstHeapAfterMb = $fMb; LastHeapAfterMb = $lMb; MinHeapAfterMb = $mnMb; MaxHeapAfterMb = $mxMb; HeapCapacityMb = $cpMb
        }
    }
    if ($null -ne $last) { $last }
}

# Presentation only: keep acquisition, pair selection and GC clock verdicts unchanged.
function Get-LogHeapReportSummary {
    param([object[]]$Rows)
    $gc = [Collections.Generic.Dictionary[string,string]]::new([StringComparer]::Ordinal)
    $gcByKind = [Collections.Generic.Dictionary[string,string]]::new([StringComparer]::Ordinal)
    $targets = [Collections.Generic.Dictionary[string,int]]::new([StringComparer]::Ordinal)
    foreach ($row in $Rows) {
        $key = Get-LogHeapGcKey $row.Service $row.Container $row.TaskId
        if ($row.Evidence -eq '照合') {
            $gc[$key] = ([string]$row.Status) -replace '^GC照合: ', ''
            if ($null -ne $row.PSObject.Properties['GcMeta'] -and $null -ne $row.GcMeta -and
                $null -ne $row.GcMeta.PSObject.Properties['KindVerdicts'] -and $null -ne $row.GcMeta.KindVerdicts) {
                foreach ($kvKey in $row.GcMeta.KindVerdicts.Keys) {
                    $gcByKind[$key + "`t" + [string]$kvKey] = [string]$row.GcMeta.KindVerdicts[$kvKey]
                }
            }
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

    $progMap = [Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    $heldMap = [Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    $appCandCountByTask = [Collections.Generic.Dictionary[string,int]]::new([StringComparer]::Ordinal)

    $candidateRows = 0
    foreach ($row in $Rows) {
        if ($row.Status -eq '増加候補') { $candidateRows++ }
        if (-not $row.Program) { continue }
        if ($row.Origin -and $row.Origin -ne 'アプリ / 業務候補') { continue }
        $tk = Get-LogHeapGcKey $row.Service $row.Container $row.TaskId
        $kk = $tk + "`t" + $row.Evidence
        if (-not $targets.ContainsKey($kk) -or $targets[$kk] -ne 3) { continue }
        $gcSt = if ($gcByKind.ContainsKey($kk)) { $gcByKind[$kk] }
                elseif ($gc.ContainsKey($tk)) { $gc[$tk] }
                else { '照合不可' }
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
            $grp.Row = $row; $grp.Strength = $strength; $grp.Value = $value; $grp.Metric = $metric; $grp.Gc = $gcSt
            if ($row.ClassFile) { $grp.ClassFile = [string]$row.ClassFile }
        }
    }

    $sortedActive = @($progMap.Values | Sort-Object -Property @{ Expression = { $_.Strength }; Descending = $true },
        @{ Expression = { $_.Gc -eq '一致' }; Descending = $true }, @{ Expression = { $_.Value }; Descending = $true },
        @{ Expression = { $_.Row.Program } }, @{ Expression = { $_.Row.Service } }, @{ Expression = { $_.Row.Container } }, @{ Expression = { $_.Row.TaskId } })
    $sortedHeld = @($heldMap.Values | Sort-Object -Property @{ Expression = { $_.Strength }; Descending = $true },
        @{ Expression = { $_.Value }; Descending = $true }, @{ Expression = { $_.Row.Program } },
        @{ Expression = { $_.Row.Service } }, @{ Expression = { $_.Row.Container } }, @{ Expression = { $_.Row.TaskId } })
    [pscustomobject]@{ TargetCount = $targets.Count; Pairs = $pairs; Single = $single; Unavailable = $unavailable
        CandidateRows = $candidateRows; Gc = $gcCounts; Held = $sortedHeld.Count; ProgramCount = $sortedActive.Count
        Programs = @($sortedActive | Select-Object -First 5)
        RankedPrograms = $sortedActive; HeldPrograms = $sortedHeld
        GcStatusByTask = $gc; AppCandCountByTask = $appCandCountByTask }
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
    $gcStatusByTask = $summary.GcStatusByTask
    $gcRowByTask = [Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    $pairSummaryByTask = [Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    $taskInfoByKey = [Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    $pathHintsByTarget = [Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)

    foreach ($row in $Rows) {
        $tk = Get-LogHeapGcKey $row.Service $row.Container $row.TaskId
        if (-not $taskInfoByKey.ContainsKey($tk)) {
            $taskInfoByKey[$tk] = [pscustomobject]@{ Service = $row.Service; Container = $row.Container; TaskId = $row.TaskId }
        }
        if ($row.Evidence -eq '照合') {
            $gcRowByTask[$tk] = $row
            continue
        }
        if ($row.Status -eq '前後比較（取得元未照合）' -and $null -ne $row.DeltaBytes) {
            if (-not $pairSummaryByTask.ContainsKey($tk)) { $pairSummaryByTask[$tk] = @{} }
            $pairSummaryByTask[$tk][$row.Evidence] = [pscustomobject]@{
                TotalBefore = $row.TotalBeforeBytes; TotalAfter = $row.TotalAfterBytes; DeltaBytes = [long]$row.DeltaBytes
            }
        }
        # 同一クラス完全一致の参照経路のみ保持（別候補・別オブジェクトの経路を混ぜない）
        if ($row.Status -like '参照経路*' -and $row.PathToRoot) {
            $tgt = if ($null -ne $row.PSObject.Properties['TargetClass'] -and $row.TargetClass) { [string]$row.TargetClass } else { [string]$row.Candidate }
            if ($tgt) {
                $ck = $tk + "`t" + $tgt
                $retVal = if ($null -ne $row.RetainedBytes) { [long]$row.RetainedBytes } else { 0L }
                if (-not $pathHintsByTarget.ContainsKey($ck) -or $retVal -gt $pathHintsByTarget[$ck].RetVal) {
                    $pathHintsByTarget[$ck] = [pscustomobject]@{ Path = [string]$row.PathToRoot; RetVal = $retVal }
                }
            }
        }
    }

    # --- セクション 2: 優先調査プログラム・クラスファイル一覧 (上位15件 + 保留分) ---
    $sortedActive = $summary.RankedPrograms
    $sortedHeld = $summary.HeldPrograms
    $appCandCountByTask = $summary.AppCandCountByTask

    $priorityList = [Collections.Generic.List[object]]::new()
    $rankNo = 0
    $shownActiveCount = 0
    $shownHeldCount = 0
    foreach ($item in @($sortedActive | Select-Object -First 15)) {
        $rankNo++
        $shownActiveCount++
        $r = $item.Row
        $tk = Get-LogHeapGcKey $r.Service $r.Container $r.TaskId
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
            $noteParts.Add(('Static フィールド「{0}」の保持量が増加。上限の有無と解放漏れを最優先で確認してください。' -f $r.Candidate))
        } elseif ($item.Strength -eq 3) {
            $noteParts.Add(('クラス「{0}」の保持サイズが増加。参照元と、キャッシュに残っていないかを確認してください。' -f $r.Candidate))
        } elseif ($item.Strength -eq 2) {
            $cntTxt = if ($null -ne $r.DeltaCount -and [long]$r.DeltaCount -gt 0) { ('（+{0:N0} 個）' -f [long]$r.DeltaCount) } else { '' }
            $noteParts.Add(('クラス「{0}」のインスタンスの合計サイズが増加{1}。一時的な増加か、増え続けているかを確認してください。' -f $r.Candidate, $cntTxt))
        } else {
            $noteParts.Add(('クラス「{0}」のインスタンス数が増加。合計サイズも増えるか、続けて確認してください。' -f $r.Candidate))
        }
        $candPath = ''
        if ($r.PathToRoot) {
            $candPath = [string]$r.PathToRoot
        } elseif ($item.Strength -ne 4 -and $r.Candidate) {
            $ck = $tk + "`t" + [string]$r.Candidate
            if ($pathHintsByTarget.ContainsKey($ck)) { $candPath = [string]$pathHintsByTarget[$ck].Path }
        }
        if ($candPath) {
            $noteParts.Add(('参照経路: ' + $candPath))
        } else {
            $noteParts.Add($(if ($r.Evidence -ne 'HPROF') { '参照経路: （ヒストグラムには参照の情報がないため分かりません。HPROF で確認してください）' }
                             elseif ($null -eq $r.RetainedDeltaBytes) { '参照経路: （オブジェクト間の参照を解析できなかったため分かりません。理由はセクション 5 の「注意」の行を参照してください）' }
                             else { '参照経路: （保持サイズの大きいオブジェクトに含まれないため、出力していません）' }))
        }
        $clsForHint = if ($item.Strength -eq 4) { $r.Program } else { $r.Candidate }
        $priorityList.Add([pscustomobject]@{
            Rank = [string]$rankNo; PriorityLabel = $prioLabel; PriorityLevel = $prioLevel; Held = $false
            Service = $r.Service; Container = $r.Container; TaskId = $r.TaskId
            Program = $r.Program; ClassFile = $(if ($item.ClassFile) { $item.ClassFile } else { Get-LogHeapClassFileHint $clsForHint $r.Program })
            PrimaryEvidence = ('{0} / {1}' -f $r.Evidence, $item.Metric)
            DeltaDisplay = $deltaDisp; GcStatus = $item.Gc; SourceSummary = $srcText
            ActionNote = ($noteParts.ToArray() -join "`n")
        })
    }
    foreach ($item in @($sortedHeld | Select-Object -First 10)) {
        $shownHeldCount++
        $r = $item.Row
        $deltaDisp = if ($item.Metric -eq '個数') { ('+{0:N0} 個' -f $item.Value) } else { Format-LogHeapDeltaBytes $item.Value }
        $srcArr = @($item.Sources | Sort-Object)
        $clsForHint = if ($item.Strength -eq 4) { $r.Program } else { $r.Candidate }
        $priorityList.Add([pscustomobject]@{
            Rank = '保留'; PriorityLabel = '保留（GC不一致）'; PriorityLevel = 9; Held = $true
            Service = $r.Service; Container = $r.Container; TaskId = $r.TaskId
            Program = $r.Program; ClassFile = $(if ($item.ClassFile) { $item.ClassFile } else { Get-LogHeapClassFileHint $clsForHint $r.Program })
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
                $isZipAnchor = ($null -ne $w.PSObject.Properties['AnchoredFromZip'] -and $w.AnchoredFromZip)
                if ($w.Utc -and $null -ne $w.LocalOffset) {
                    $offT = [long]$w.LocalOffset * [TimeSpan]::TicksPerMinute
                    $l1 = [datetime]::new($w.First + $offT).ToString($fmt); $l2 = [datetime]::new($w.Last + $offT).ToString($fmt)
                    $winLines.Add(('{0} ～ {1} ({2})' -f $l1, $l2, (Format-LogHeapOffset ([int]$w.LocalOffset))))
                    $winLines.Add(('[UTC: {0} ～ {1}]' -f $u1, $u2))
                } else {
                    $lbl = if ($w.Utc) { 'UTC' } elseif ($isZipAnchor) { 'ZIP 更新日時からの推定・オフセット不明' } else { 'オフセット不明' }
                    $winLines.Add(('{0} ～ {1} ({2})' -f $u1, $u2, $lbl))
                }
            }
            if ($meta.Windows.Count -gt 3) { $winLines.Add(('…他 {0} 区間（計 {1} 区間）' -f ($meta.Windows.Count - 3), $meta.Windows.Count)) }
            if ($meta.Windows.Count -gt 1) { $restartNote = ('GC の記録が {0} 区間に分かれています' -f $meta.Windows.Count) }
        } else {
            if ($null -ne $meta -and $null -ne $meta.PSObject.Properties['SawUnsupportedTimestamp'] -and $meta.SawUnsupportedTimestamp) {
                $winLines.Add('この形式の時刻は照合に未対応')
            } else {
                $winLines.Add('時刻を確認できる GC 記録なし')
            }
        }
        $gcWinText = $winLines.ToArray() -join "`n"

        # gc.log ヒープ推移
        $gcHeapText = '-'
        $gcHeapGrowing = $false
        $metaHasGc = ($null -ne $meta) -and (($null -ne $meta.PSObject.Properties['HasGc'] -and $meta.HasGc) -or ($null -ne $meta.PSObject.Properties['GcCount'] -and $meta.GcCount -gt 0))
        $hasMeasuredHeap = $metaHasGc -and -not [double]::IsNaN($meta.FirstHeapAfterMb) -and -not [double]::IsNaN($meta.LastHeapAfterMb)
        $canCompareHeap = $hasMeasuredHeap -and $meta.GcCount -ge 2 -and $meta.Windows.Count -eq 1 -and -not $meta.Incomplete -and -not $meta.Overlap
        if ($canCompareHeap) {
            $diffMb = $meta.LastHeapAfterMb - $meta.FirstHeapAfterMb
            $diffText = Format-LogHeapMb $diffMb
            if ([Math]::Abs($diffMb) -lt 0.05) { $diffText = '増減なし' } elseif ($diffMb -gt 0) { $diffText = '+' + $diffText + ' MB' } else { $diffText += ' MB' }
            $gcHeapText = ('{0} → {1} MB ({2})' -f (Format-LogHeapMb $meta.FirstHeapAfterMb), (Format-LogHeapMb $meta.LastHeapAfterMb), $diffText)
            if (-not [double]::IsNaN($meta.MaxHeapAfterMb)) {
                $gcHeapText += ("`n最大 {0} MB" -f (Format-LogHeapMb $meta.MaxHeapAfterMb))
                if (-not [double]::IsNaN($meta.HeapCapacityMb) -and $meta.HeapCapacityMb -gt 0) {
                    $gcHeapText += (' / 容量 {0:N0} MB' -f $meta.HeapCapacityMb)
                }
            }
            if ($diffMb -ge 20.0) { $gcHeapGrowing = $true; $gcHeapGrowingTasks++ }
        } elseif ($hasMeasuredHeap) {
            $gcHeapText = if (-not $meta.Overlap -and $meta.GcCount -eq 1) { '{0} MB（測定は 1 点のみ）' -f (Format-LogHeapMb $meta.FirstHeapAfterMb) }
                          else { '最小 {0} / 最大 {1} MB（記録区間の分断・重複または未読部分があるため、差は求めていません）' -f (Format-LogHeapMb $meta.MinHeapAfterMb), (Format-LogHeapMb $meta.MaxHeapAfterMb) }
        } elseif ($null -ne $gcJvm -and $null -ne $gcJvm.Stats -and -not [double]::IsNaN($gcJvm.Stats.HaMin)) {
            $gcHeapText = ('GC分析の対象期間内で最小 {0} / 最大 {1} MB' -f (Format-LogHeapMb $gcJvm.Stats.HaMin), (Format-LogHeapMb $gcJvm.Stats.HaMax))
        }

        # gc.log 異常・GC分析リーク判定との連携
        $gcCondParts = [Collections.Generic.List[string]]::new()
        $hasFull = $false
        if ($null -ne $meta -and $meta.Overlap) {
            if ($metaHasGc) {
                $gcCondParts.Add('記録区間が重なるため、同じ GC を複数行に数える恐れがあり件数は出力しません')
            }
            if ($null -ne $meta.PSObject.Properties['HasFullGc'] -and $meta.HasFullGc) {
                $gcCondParts.Add('Full GC の記録あり（区間重複のため件数は非表示）')
                $hasFull = $true; $gcFullGcTasks++
            }
            if ($null -ne $meta.PSObject.Properties['HasEvacFail'] -and $meta.HasEvacFail) {
                $gcCondParts.Add('退避失敗の記録あり（区間重複のため件数は非表示）')
            }
        } else {
            if ($null -ne $meta -and $meta.GcCount -gt 0) {
                $gcCondParts.Add(('ヒープ使用量を含む GC 記録 {0:N0} 行（うち Full GC {1:N0} 行）' -f $meta.GcCount, $meta.FullGcCount))
                if ($meta.FullGcCount -gt 0) { $hasFull = $true; $gcFullGcTasks++ }
            }
            if ($null -ne $meta -and $meta.EvacFailCount -gt 0) { $gcCondParts.Add(('退避失敗に関する記録 {0:N0} 行' -f $meta.EvacFailCount)) }
        }
        if ($null -ne $gcJvm -and $null -ne $gcJvm.Leak) {
            $gcCondParts.Add(('GC分析判定（指定期間）: ' + [string]$gcJvm.Leak.Short))
        }
        if ($restartNote) { $gcCondParts.Add($restartNote) }
        $gcStatusText = if ($gcCondParts.Count -gt 0) { $gcCondParts.ToArray() -join "`n" } else { 'ヒープ使用量を含む GC 記録なし' }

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

        # 種別ごとの照合内訳（ヒストグラムと HPROF が混在する場合）
        $kindVerdictLine = ''
        $hasMixedMismatch = $false
        if ($null -ne $meta -and $null -ne $meta.PSObject.Properties['KindVerdicts'] -and $null -ne $meta.KindVerdicts -and $meta.KindVerdicts.Count -gt 1) {
            $kvStrs = @($meta.KindVerdicts.Keys | ForEach-Object { '{0}: {1}' -f $_, $meta.KindVerdicts[$_] })
            $kindVerdictLine = '種別ごとの照合: ' + ($kvStrs -join ' / ')
            if (@($meta.KindVerdicts.Values | Where-Object { $_ -eq '不一致' }).Count -gt 0 -and $verdict -eq '要確認') {
                $hasMixedMismatch = $true
            }
        }

        # 整合性評価 & 突き合わせ所見
        $consLabel = switch ($verdict) {
            '一致' {
                if ($gcHeapGrowing) { '時刻一致・ヒープ増加' }
                elseif ($hasFull) { '時刻一致・Full GC あり' }
                elseif (-not $canCompareHeap) { '時刻一致・推移は判定不可' }
                else { '時刻一致・差分を参照' }
            }
            '要確認' { if ($hasMixedMismatch) { '採取の種類で結果が異なる（不一致の側だけ保留）' } else { '時刻の確認が必要（再起動・時差など）' } }
            '不一致' { '時刻不一致（比較対象外）' }
            default { '照合不可（gc.log または前後の採取ファイルが不足）' }
        }

        $crossNoteParts = [Collections.Generic.List[string]]::new()
        if ($kindVerdictLine) { $crossNoteParts.Add($kindVerdictLine) }
        switch ($verdict) {
            '一致' {
                $crossNoteParts.Add('採取の前後を結ぶ期間と GC の記録期間に重なりがあります。')
                if ($gcHeapGrowing) {
                    $crossNoteParts.Add('GC 後のヒープ使用量が最初の測定から最後の測定までに 20 MB 以上増えました。同じ負荷条件で増加が続くか確認してください。')
                } elseif (-not $canCompareHeap) {
                    $crossNoteParts.Add('連続した区間の比較可能な測定値が不足しているため、ヒープ使用量の推移は判断できません。')
                }
                if ($hasFull) { $crossNoteParts.Add('Full GC の前後でヒープ使用量がどれだけ減ったかを gc.log で確認してください。') }
                if ($appCnt -gt 0) { $crossNoteParts.Add('増加したクラスと保持元をセクション 2、4、5 で確認してください。') }
            }
            '要確認' {
                if ($hasMixedMismatch) {
                    $crossNoteParts.Add('採取種類によって照合結果が異なります。不一致になった種類の増加候補のみ判定保留とし、一致した種類の候補はセクション 2 に残しています。')
                } else {
                    $crossNoteParts.Add('時刻や記録の連続性を確認できません。採取時刻、UTC との時差、GC 記録の空白、JVM の再起動の有無を確認してください。')
                }
                if ($null -ne $meta -and $null -ne $meta.PSObject.Properties['Notes'] -and $null -ne $meta.Notes) {
                    foreach ($mn in @($meta.Notes)) {
                        $ms = [string]$mn
                        if ($ms -like '*30 分以上離れて*' -or $ms -like '*自動照合を省略*' -or $ms -like '*基準をそろえられません*' -or $ms -like '*有効な前後ペアが確定していません*' -or $ms -like '*連続した GC 記録を確認できません*') {
                            $crossNoteParts.Add('理由: ' + $ms + '。')
                        }
                    }
                }
            }
            '不一致' {
                $crossNoteParts.Add('採取ファイルの前後区間と gc.log の観測期間が重なっていません（または Before の採取時刻が After と同じか、After より後です）。別試験・別タスクのファイルが混在していないか確認してください。')
            }
            default {
                if ($null -ne $meta -and $null -ne $meta.PSObject.Properties['SawUnsupportedTimestamp'] -and $meta.SawUnsupportedTimestamp) {
                    $crossNoteParts.Add('同じタスク配下に GC ログはありますが、この形式の時刻表記は照合に未対応のため突き合わせできませんでした。')
                } else {
                    $crossNoteParts.Add('同じタスクのフォルダーに、時刻付きの gc.log、または比較できる前後の採取ファイルがそろっていないため、突き合わせできませんでした。')
                }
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
            'クラスローダー*' { 'クラスローダー' }
            default { '' }
        }
        if (-not $kindLabel) { continue }
        $progDisp = if ($row.Program) {
            if ($row.ClassFile) { $row.Program + "`n(" + $row.ClassFile + ')' } else { $row.Program }
        } elseif ($row.ClassFile) {
            [string]$row.ClassFile
        } else {
            if ($row.Origin) { '[' + $row.Origin + ']' } else { '-' }
        }
        $colText = if ($kindLabel -eq 'クラスローダー' -and $null -ne $row.CollectionSize) { ('ロード数: {0:N0} クラス' -f [long]$row.CollectionSize) }
                   elseif ($null -ne $row.CollectionSize) { ('要素数: {0:N0}' -f [long]$row.CollectionSize) }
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
        '増加候補' = 1; '大きいクラス（参考）' = 2; '重複クラスあり（要確認）' = 3; 'クラス増加候補なし' = 4
        '単一時点' = 5; '単一時点の参考' = 6; '前後比較（取得元未照合）' = 7
        '重複ロードクラス' = 8; '注意' = 9; '比較不可' = 10; '読込不可' = 11; '処理不可' = 12
    }
    $detailCandidates = @($Rows | Where-Object {
        $_.Evidence -ne '照合' -and
        $_.Status -notlike 'Static 保持元*' -and
        $_.Status -notlike '参照経路*' -and
        $_.Status -notlike '大規模コレクション*' -and
        $_.Status -notlike 'クラスローダー*'
    } | Sort-Object -Property @{ Expression = { if ($statusOrder.ContainsKey($_.Status)) { $statusOrder[$_.Status] } else { 99 } } },
        @{ Expression = { $_.Origin -eq 'アプリ / 業務候補' }; Descending = $true },
        @{ Expression = { if ($null -ne $_.RetainedDeltaBytes) { [long]$_.RetainedDeltaBytes } else { 0L } }; Descending = $true },
        @{ Expression = { if ($null -ne $_.DeltaBytes) { [long]$_.DeltaBytes } else { 0L } }; Descending = $true },
        @{ Expression = { if ($null -ne $_.DeltaCount) { [long]$_.DeltaCount } else { 0L } }; Descending = $true },
        'Service', 'Container', 'TaskId', 'Candidate', 'Evidence')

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
    $retainedHitCount = @($sortedActive | Where-Object { $_.Strength -ge 3 }).Count
    $shallowHitCount = @($sortedActive | Where-Object { $_.Strength -ge 2 }).Count
    $overallAlert = $false
    if ($activeCount -gt 0) {
        $top1 = $sortedActive[0]
        $top1Delta = if ($top1.Metric -eq '個数') { ('+{0:N0} 個' -f $top1.Value) } else { Format-LogHeapDeltaBytes $top1.Value }
        $top1Matched = ($top1.Gc -eq '一致')
        $overallAlert = ($staticHitCount -gt 0 -or $top1.Strength -ge 3 -or $summary.Gc['不一致'] -gt 0)
        $headLead = if ($top1.Strength -ge 3) {
            $retSummary = if ($retainedHitCount -eq $activeCount) {
                '保持サイズが増加したアプリ／業務プログラム候補を {0} 件検出しました（うち Static 保持元の増加あり: {1} 件）。' -f $activeCount, $staticHitCount
            } else {
                'アプリ／業務プログラムの増加候補を {0} 件検出しました（うち保持サイズ増加: {1} 件、Static 保持元の増加あり: {2} 件）。' -f $activeCount, $retainedHitCount, $staticHitCount
            }
            if ($top1Matched) {
                '【要調査】' + $retSummary
            } else {
                '【要調査・時刻未確認】' + $retSummary + ('最優先候補は、gc.log との時刻の一致を確認できていません（GC照合: {0}）。' -f $top1.Gc)
            }
        } elseif ($top1.Strength -eq 2) {
            $shSummary = if ($shallowHitCount -eq $activeCount) {
                '浅いサイズが増加したアプリ／業務プログラム候補を {0} 件検出しました' -f $activeCount
            } else {
                'アプリ／業務プログラムの増加候補を {0} 件検出しました（うち浅いサイズ増加: {1} 件）' -f $activeCount, $shallowHitCount
            }
            if ($top1Matched) {
                '【要確認】' + $shSummary + '（保持サイズ増は未確認）。'
            } else {
                '【要確認・時刻未確認】' + $shSummary + ('が、最優先候補は gc.log との時刻の一致を確認できていません（GC照合: {0}）。' -f $top1.Gc)
            }
        } else {
            if ($top1Matched) {
                '【増加候補】インスタンス個数のみ増加したアプリ／業務プログラム候補を {0} 件検出しました（サイズ増・保持サイズ増は未確認）。' -f $activeCount
            } else {
                '【増加候補・時刻未確認】インスタンス個数のみ増加したアプリ／業務プログラム候補を {0} 件検出しましたが、最優先候補は gc.log との時刻の一致を確認できていません（GC照合: {1}）。' -f $activeCount, $top1.Gc
            }
        }
        $overallText = $headLead +
            ("`n最優先確認対象: 「{0}」（{1} / {2} / タスク {3}、{4} {5}、GC照合: {6}）。" -f $top1.Row.Program, $top1.Row.Service, $top1.Row.Container, $top1.Row.TaskId, $top1.Metric, $top1Delta, $top1.Gc)
    } elseif ($summary.Held -gt 0) {
        $overallAlert = $true
        $overallText = ('【要確認】アプリ／業務クラスの増加候補が {0} 件ありますが、gc.log との時刻照合が「不一致」のため判定保留としました。先に採取時刻と対象タスク・JVM を確認してください。' -f $summary.Held)
    } elseif ($summary.Pairs -eq 0) {
        $overallAlert = $true
        $overallText = '【比較不可】試験前後のデータがそろわず、増加量を計算できませんでした。セクション 5 で採取状況と読み込み結果を確認してください。'
    } else {
        $overallText = '【増加候補なし】比較できた範囲では、優先的に調べるアプリケーションのクラスは見つかりませんでした。今回の結果だけでメモリリークの可能性は除外できません。'
    }

    $captureStatusText = ('対象タスク数: {0} タスク ／ 採取組数（タスク × 採取方法）: {1} 組（前後比較成立: {2} 組 ／ 片側のみ参考: {3} 組 ／ 読込・比較不可: {4} 組） ／ 掲載したクラス増加候補: {5:N0} 行（各組上位 40 件まで）' -f
        $taskInfoByKey.Count, $summary.TargetCount, $summary.Pairs, $summary.Single, $summary.Unavailable, $summary.CandidateRows)

    $gcOverviewText = ('タスク単位の時刻整合: 一致 {0} 件 ／ 要確認 {1} 件 ／ 不一致 {2} 件 ／ 照合不可 {3} 件' -f
        $summary.Gc['一致'], $summary.Gc['要確認'], $summary.Gc['不一致'], $summary.Gc['照合不可'])
    if ($gcHeapGrowingTasks -gt 0 -or $gcFullGcTasks -gt 0) {
        $gcOverviewText += ("`nGC 後のヒープ使用量が最初と最後の測定で 20 MB 以上増えたタスクは {0} 件、Full GC の記録があるタスクは {1} 件です。セクション 3 に測定範囲と結果を示します。" -f $gcHeapGrowingTasks, $gcFullGcTasks)
    } else {
        $gcOverviewText += "`n「一致」は、採取時刻が gc.log の記録期間に合っていることだけを示します。同じ JVM であることや、リークがあることの証明ではありません。詳しくはセクション 3 を確認してください。"
    }

    $actionBullets = [Collections.Generic.List[string]]::new()
    if ($staticHitCount -gt 0) {
        $sTop = @($sortedActive | Where-Object { $_.Strength -eq 4 } | Select-Object -First 1)[0]
        $actionBullets.Add(('【最優先】Static 保持元（{0}）の保持サイズが増加しています。セクション 2 の .class / .java の候補とセクション 4 の参照経路（Path to Root）から、static のコレクションやキャッシュに上限があるか、解放漏れがないかをソースコードで確認してください。' -f $sTop.Row.Candidate))
    } elseif ($activeCount -gt 0) {
        $actionBullets.Add('セクション 2 の優先調査プログラム・クラスファイル一覧の上位から順に、キャッシュ・セッション・ThreadLocal・コレクションなどで、オブジェクトを持ち続けている処理がないか確認してください。')
    }
    if ($summary.Held -gt 0 -or $summary.Gc['不一致'] -gt 0 -or $summary.Gc['要確認'] -gt 0) {
        $actionBullets.Add('gc.log 照合で「不一致」または「要確認」のタスクがあります。セクション 3 で採取ファイルの時刻と gc.log の観測期間（現地時刻）を見比べ、別の試験のファイルや、JVM の再起動をまたいだ採取でないか確認してください。')
    }
    $actionBullets.Add('起動直後やキャッシュへの初回登録時には、メモリ使用量が一時的に増えます。同じタスク・同じ負荷で試験を延長し、ウォームアップ後も GC 後の使用量が増え続けるか確認してください。')
    $actionText = @(for ($i = 0; $i -lt $actionBullets.Count; $i++) { '{0}. {1}' -f ($i + 1), $actionBullets[$i] }) -join "`n"

    $premiseText = '・このシートの前後比較は、ログの集計期間の指定とは関係なく、perf フォルダー内の採取ファイル（jcmd GC.class_histogram / GC.heap_dump）を同じタスクどうしで比べています。' + "`n" +
        '・浅いサイズはオブジェクト自身の大きさ、保持サイズ（Retained）は、そのオブジェクトが不要になったときに一緒に解放できるメモリの合計です。' + "`n" +
        '・ヒストグラムのサイズは JVM の実測値、HPROF の浅いサイズと保持サイズは 64 ビットの HotSpot（圧縮参照・8 B 境界）を仮定した推定値です。増加候補はリークの確定ではありません。'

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
        ShownActiveCount = $shownActiveCount
        ShownHeldCount = $shownHeldCount
        GcCrossChecks = $gcCrossList.ToArray()
        HprofRetainers = $retainerList.ToArray()
        DetailRows = $detailList.ToArray()
    }
}
