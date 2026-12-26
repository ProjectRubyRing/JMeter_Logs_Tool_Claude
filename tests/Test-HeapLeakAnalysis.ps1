$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
. (Join-Path (Split-Path -Parent $PSScriptRoot) 'HeapLeakAnalysis.ps1')
$tmp = Join-Path ([IO.Path]::GetTempPath()) ('jmlh-' + [Guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($tmp)
function New-Hist($name,$task,$count,$bytes,[switch]$Broken) {
    $path = Join-Path $tmp $name
    $txt = " num     #instances         #bytes  class name (module)`n-----------------------------------------------`n 1: $count $bytes com.example.Cache`n"
    if (-not $Broken) { $txt += "Total $count $bytes`n" }
    [IO.File]::WriteAllText($path,$txt)
    [pscustomobject]@{Path=$path; Name=$name; Source=('/logs/' + $task + '/' + $name); Service='intra-api'; Container='back'; TaskId=$task}
}
try {
    $files = @(
      (New-Hist 'before_heap_histogram_20261216_140000.txt' 'one' 100 1000)
      (New-Hist 'heap_histogram_20261216_150000_after.txt' 'one' 150 2000)
      (New-Hist 'heap_histogram_before_20261216_150000.txt' 'reverse' 1 16)
      (New-Hist 'heap_histogram_after_20261216_140000.txt' 'reverse' 10000 200000)
      (New-Hist 'heap_histogram_before_1.txt' 'broken' 1 16 -Broken)
      (New-Hist 'heap_histogram_after_1.txt' 'broken' 10000 200000)
      (New-Hist 'heap_histogram_before_2.txt' 'ambiguous' 1 16)
      (New-Hist 'heap_histogram_before_3.txt' 'ambiguous' 1 16)
      (New-Hist 'heap_histogram_after_2.txt' 'ambiguous' 10000 200000)
    )
    $dumps = @(
       @{ Name = 'before_heap_20231114_221320.hprof.gz'; Bytes = 'H4sIAAAAAAACA/NyDHNUCAjyd/P0cVUw1DPQM2IAAg4GBsbu808zGBgZIEACQrH4ZiWWJernJOal6/snZaUml8AUSEEV+KVlVpSUFqXqB+Xnl3jk56SkFsGUyEOV+CPMKEpN0w9KTUstSs1LToWpU4aqC0BVF56amI2hFuauQJi1IFX+eTmVMAUCUAWCBYmVOfmJKY7oEkJQCSd0CeEiiGVwL3JDJUSAEkxI9qdC2TAaHE7ICtKg7DQkBX7ICtKh7HQkBf7ICjKg7AwkBQHICjKh7EwkBYFoPmLQxBEGDFo4woBBG0cYMOgAJWQgTNZbCpgBQBKA2qaAGUwkGQkyBhYmmlAG41eYg2EC3xAWpVNgEQM8a2gzKWDGDorZJPo/kyJnMSgiPAoHGZA8DRb/DlPwHUlBJlLGg4UZC0zLKBgFo2AkAh0YAwBg167tJwgAAA==' }
       @{ Name = 'heap_20231114_221326_after.hprof.gz'; Bytes = 'H4sIAAAAAAACA+3TP0/CQBjH8YM4mLj4bzDGxBonlFD1HWCiUaMUGHSucC3FhpIGjUzq7Itzd/clKKuF3sFJw0AY/X6WPun9uOfuIb0q35atat05v7w+s45LR6UTkVgWIvf+8fXSzYnUVvpYumm7T64duh3fdu7bstHTgW0VqHjBc+8xlnY9inoXUdiUsY7sqogz2SOWnl2XnoxlpyF1bl/lqn9zd9J9yGT1uWq67TDldMK+DqyqwFrX7YeR2yxPL6yrhdPphY04bTa+4opa2EwW8kZ/qWr9HM3JDHiq9oxAxQz4qvaNgGMGWqpuGYGqGQhUHRiB2tSNRGHGDMTBjBmIwxkzEMVkYSct3z6t7ADmorpZ2THNteVwGz2Tgipy3/rA+sXPpJG/QKNkJz2jvJX9d/7sPef9g4WOJfYmFx1rpd/06P1ABwZGIDA+PD2zV/0TAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAD+t6IufgFs2NrYJ4QAAA==' }
    )
    $dumpFiles = foreach ($dump in $dumps) {
        $path = Join-Path $tmp $dump.Name
        [IO.File]::WriteAllBytes($path,[Convert]::FromBase64String($dump.Bytes))
        [pscustomobject]@{ Path=$path; Name=$dump.Name; Source=$dump.Name; Service='intra-api'; Container='back'; TaskId='one' }
    }
    $files += @($dumpFiles)
    $rows = @(Invoke-LogHeapLeakAnalysis -Files $files)
    $hit = @($rows | Where-Object { $_.TaskId -eq 'one' -and $_.Evidence -eq 'ヒストグラム' -and $_.Status -eq '増加候補' })
    if ($hit.Count -ne 1 -or $hit[0].DeltaBytes -ne 1000 -or $hit[0].DeltaCount -ne 50 -or $hit[0].Program -ne 'com.example.Cache') {
        throw ('Expected exactly one valid diff: ' + ($rows | ConvertTo-Json -Compress))
    }
    foreach ($key in @('reverse','ambiguous','broken')) {
        if (@($rows | Where-Object { $_.TaskId -eq $key -and $null -ne $_.DeltaBytes }).Count -ne 0) { throw "Unexpected diff for $key" }
    }
    if (@($rows | Where-Object { $_.TaskId -eq 'broken' -and $_.Status -eq '読込不可' }).Count -ne 1) { throw 'Missing integrity warning' }
    $owner = @($rows | Where-Object { $_.Evidence -eq 'HPROF' -and $_.Candidate -match 'fixture.RootHolder.payloadA' })
    if ($owner.Count -lt 1 -or $owner[0].RetainedDeltaBytes -ne 31744) { throw ('Unexpected HPROF baseline or owner: ' + ($rows | ConvertTo-Json -Compress)) }
    # The overview groups the same program only inside the same ECS target, and never sums overlapping signals.
    $scope = [pscustomobject]@{ Service='intra-api'; Container='back'; TaskId='summary' }
    $wrong = [pscustomobject]@{ Service='intra-api'; Container='front'; TaskId='summary' }
    $noPair = [pscustomobject]@{ Service='intra-api'; Container='back'; TaskId='partial' }
    $review = Get-LogHeapReportSummary -Rows @(
        (New-LogHeapDiagnosticRow $scope 'HPROF' '前後比較（取得元未照合）')
        (New-LogHeapDiagnosticRow $scope 'ヒストグラム' '前後比較（取得元未照合）')
        (New-LogHeapDiagnosticRow $scope '照合' 'GC照合: 一致')
        (New-LogHeapDiagnosticRow $scope 'HPROF' 'Static 保持元（参考）' @{ Program='app.Cache'; Candidate='app.Cache.store'; RetainedDeltaBytes=300 })
        (New-LogHeapDiagnosticRow $scope 'HPROF' 'Static 保持元（参考）' @{ Program='app.Cache'; Candidate='app.Cache.alias'; RetainedDeltaBytes=200 })
        (New-LogHeapDiagnosticRow $scope 'HPROF' '増加候補' @{ Program='app.Cache'; Candidate='app.Cache'; DeltaBytes=700 })
        (New-LogHeapDiagnosticRow $scope 'ヒストグラム' '増加候補' @{ Program='app.Cache'; Candidate='app.Cache'; DeltaBytes=800 })
        (New-LogHeapDiagnosticRow $scope 'HPROF' '増加候補' @{ Program='app.Retainer'; Candidate='app.Retainer'; DeltaBytes=0; DeltaCount=0; RetainedDeltaBytes=250 })
        (New-LogHeapDiagnosticRow $scope 'ヒストグラム' '増加候補' @{ Program='app.CountOnly'; Candidate='app.CountOnly'; DeltaCount=5 })
        (New-LogHeapDiagnosticRow $wrong 'HPROF' '前後比較（取得元未照合）')
        (New-LogHeapDiagnosticRow $wrong '照合' 'GC照合: 不一致')
        (New-LogHeapDiagnosticRow $wrong 'HPROF' 'Static 保持元（参考）' @{ Program='app.Cache'; Candidate='app.Cache.store'; RetainedDeltaBytes=300000 })
        (New-LogHeapDiagnosticRow $noPair 'HPROF' '読込不可')
        (New-LogHeapDiagnosticRow $noPair 'HPROF' '単一時点の参考')
        (New-LogHeapDiagnosticRow $noPair 'HPROF' 'Static 保持元（参考）' @{ Program='app.Partial'; Candidate='app.Partial.cached'; RetainedDeltaBytes=300000 })
    )
    if ($review.TargetCount -ne 4 -or $review.Pairs -ne 3 -or $review.Single -ne 1 -or $review.Unavailable -ne 0) { throw 'Overview double-counted a partially readable pair' }
    if ($review.Gc['一致'] -ne 1 -or $review.Gc['不一致'] -ne 1 -or $review.Held -ne 1 -or $review.ProgramCount -ne 3) { throw 'Wrong GC gating or target keys' }
    if ($review.Programs[0].Row.Candidate -ne 'app.Cache.store' -or $review.Programs[0].Value -ne 300 -or $review.Programs[0].Sources.Count -ne 2) { throw 'Overview must not sum representation or alias deltas' }
    if ($review.Programs[1].Row.Program -ne 'app.Retainer' -or $review.Programs[1].Value -ne 250) { throw 'A class retaining more with unchanged count and shallow size must be visible' }
    if ($review.Programs[2].Metric -ne '個数' -or $review.Programs[2].Value -ne 5) { throw 'Count-only growth lost' }
    $emptySummary = Get-LogHeapReportSummary -Rows @((New-LogHeapDiagnosticRow $noPair 'HPROF' '読込不可'))
    if ($emptySummary.Programs.Count -ne 0 -or $emptySummary.Unavailable -ne 1) { throw 'Missing no-comparison overview state' }
    # The 40-row limit applies after ordering by origin, growth, count and class name.
    $many = [Text.StringBuilder]::new(" num #instances #bytes class name`n-------------------`n")
    for ($i = 1; $i -le 42; $i++) {
        [void]$many.AppendLine((" {0}: 1 {1} app.Type{0}" -f $i, ($i * 8)))
    }
    [void]$many.AppendLine(' 43: 1 40000 java.lang.String')
    [void]$many.AppendLine('Total 43 47224')
    $afterMany = [JMeterLogHeap.PerfLeakAnalyzer]::ParseHistogram('', [Text.Encoding]::UTF8.GetBytes($many.ToString()))
    $beforeOne = [JMeterLogHeap.PerfLeakAnalyzer]::ParseHistogram($files[0].Path)
    $top = [JMeterLogHeap.HeapClassChange]::Histogram($beforeOne, $afterMany)
    if (-not $afterMany.Valid -or $top.Count -ne 40 -or $top[0].ClassName -ne 'app.Type42' -or
        $top[39].ClassName -ne 'app.Type3' -or $top[0].BeforeCount -ne 0 -or $top[0].DeltaBytes -ne 336) { throw 'Incorrect top 40 or new-class delta' }
    $solo = [JMeterLogHeap.HeapClassChange]::Histogram($beforeOne, $null)
    if ($solo[0].BeforeBytes -ne 1000 -or $null -ne $solo[0].AfterBytes -or $null -ne $solo[0].DeltaBytes) { throw 'Missing snapshot must not become a zero' }
    if ([JMeterLogHeap.HeapClassChange]::Histogram($beforeOne, $beforeOne).Count -ne 0) { throw 'Unchanged classes ranked as growth' }
    'HeapLeakAnalysis engine tests OK'

    # A complete HPROF followed by another heap segment is not one snapshot.
    $mem = [IO.MemoryStream]::new()
    $gzTest = [IO.Compression.GZipStream]::new([IO.File]::OpenRead($dumpFiles[0].Path),[IO.Compression.CompressionMode]::Decompress)
    try { $gzTest.CopyTo($mem); $image = $mem.ToArray() }
    finally { $gzTest.Dispose(); $mem.Dispose() }
    $seg = [Array]::IndexOf($image, [byte]0) + 13
    while ($seg -lt $image.Length -and $image[$seg] -ne 0x1c) {
        $length = [byte[]]$image[($seg + 5)..($seg + 8)]
        if ([BitConverter]::IsLittleEndian) { [Array]::Reverse($length) }
        $seg += 9 + [BitConverter]::ToUInt32($length, 0)
    }
    if ($seg -ge $image.Length) { throw 'Expected one complete HPROF fixture segment' }
    $doublePath = Join-Path $tmp 'duplicate-segments.hprof'
    [IO.File]::WriteAllBytes($doublePath, [byte[]]($image + $image[$seg..($image.Length - 1)]))
    if ([JMeterLogHeap.PerfLeakAnalyzer]::AnalyzeHprof($doublePath,[string[]]@(),100000).Valid) {
        throw 'Two heap snapshots accepted as one GC evidence source'
    }

    # Exercise the production clock parser, selected pairs and inference (never a mock of GcJvms).
    $script:LogHeapCaptureTimes = [Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    $extra = @(
        (New-Hist 'capture_20261216_135000.txt' 'inferred' 10 100)
        (New-Hist 'capture_20261216_151000.txt' 'inferred' 20 200)
        (New-Hist 'capture_before_20261216_135000.txt' 'single' 10 100)
    )
    $null = @(Invoke-LogHeapLeakAnalysis -Files @($files + $extra))
    function Clock-Read([string]$text) {
        $stream = [IO.MemoryStream]::new([Text.Encoding]::UTF8.GetBytes($text))
        try { [JMeterLogHeap.HeapGcClockEvidence]::Read($stream, 1048576) }
        finally { $stream.Dispose() }
    }
    $tail = '[info][gc] GC(0) Pause Young (Normal) (G1 Evacuation Pause) 20M->10M(512M) 1.000ms'
    $good = Clock-Read ("[2026-12-16T14:00:00.000+0900][1.000s]$tail`n[2026-12-16T15:00:00.000+09:00][3601.000s]$tail")
    $restart = Clock-Read ("[2026-12-16T14:00:00.000+0900][110.000s]$tail`n[2026-12-16T14:10:00.000+0900][1.000s]$tail")
    if ($good.Windows.Count -ne 1 -or $good.Windows[0].LocalOffset -ne 540 -or $good.Windows[0].GcCount -ne 2 -or $good.Windows[0].FirstHeapAfterMb -ne 10.0 -or $restart.Windows.Count -ne 2) { throw 'Clock parsing / GC heap stats / JVM boundary failed' }
    $forTask = [Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    foreach ($id in 'inferred','ambiguous','single','broken','reverse') { $forTask[(Get-LogHeapGcKey 'intra-api' 'back' $id)] = $good }
    $gcRows = @(Add-LogHeapGcConsistencyRows $forTask)
    function Assert-Status($source,$task,$expected) {
        $m = @($source | Where-Object TaskId -CEQ $task)
        if ($m.Count -ne 1 -or $m[0].Status -ne "GC照合: $expected") { throw ("GC $task expected $expected, got " + ($m | ConvertTo-Json -Compress)) }
    }
    Assert-Status $gcRows 'inferred' '一致'
    foreach ($task in 'ambiguous','single','broken','reverse','one') { Assert-Status $gcRows $task '照合不可' }
    $forTask[(Get-LogHeapGcKey 'intra-api' 'back' 'inferred')] = $restart
    Assert-Status @(Add-LogHeapGcConsistencyRows $forTask) 'inferred' '要確認'
    $forTask[(Get-LogHeapGcKey 'intra-api' 'back' 'inferred')] = (Clock-Read ("[2026-12-15T14:00:00.000+0900][1.000s]$tail`n[2026-12-15T15:00:00.000+0900][3601.000s]$tail"))
    Assert-Status @(Add-LogHeapGcConsistencyRows $forTask) 'inferred' '不一致'
    $forTask[(Get-LogHeapGcKey 'intra-api' 'back' 'inferred')] = (Clock-Read ("[2026-12-16T05:00:00.000Z][1.000s]$tail`n[2026-12-16T06:00:00.000Z][3601.000s]$tail"))
    Assert-Status @(Add-LogHeapGcConsistencyRows $forTask) 'inferred' '要確認'
    # HPROF without a timestamped filename is comparable in UTC when the log carries a zone.
    $cap = [pscustomobject]@{ Service='intra-api'; Container='back'; TaskId='UTC-only'; Kinds=@{'HPROF'=@{
        Issue=''
        before=[pscustomobject]@{ FileName='before.hprof'; NameStamp=$null; HeaderStamp=[datetime]'2026-12-16 04:59:00' }
        after=[pscustomobject]@{ FileName='after.hprof'; NameStamp=$null; HeaderStamp=[datetime]'2026-12-16 06:01:00' }
    }} }
    $utcKey = Get-LogHeapGcKey 'intra-api' 'back' 'UTC-only'
    $script:LogHeapCaptureTimes[$utcKey] = $cap
    $forTask[$utcKey] = $good
    Assert-Status @(Add-LogHeapGcConsistencyRows $forTask) 'UTC-only' '一致'
    $forTask[$utcKey] = (Clock-Read ("[2026-12-16T14:00:00.000][1.000s]$tail`n[2026-12-16T15:00:00.000][3601.000s]$tail"))
    Assert-Status @(Add-LogHeapGcConsistencyRows $forTask) 'UTC-only' '要確認'
    $forTask.Remove($utcKey) | Out-Null
    $forTask[(Get-LogHeapGcKey 'intra-api' 'back' 'utc-only')] = $good
    Assert-Status @(Add-LogHeapGcConsistencyRows $forTask) 'UTC-only' '照合不可'
    # Two rotations with the same inferred boot but no observations during the test.
    $early = Clock-Read ("[2026-12-16T13:00:00.000+0900][1.000s]$tail`n[2026-12-16T13:10:00.000+0900][601.000s]$tail")
    $late = Clock-Read (("[2026-12-16T16:00:00.000+0900][10801.000s]$tail`n[2026-12-16T16:10:00.000+0900][11401.000s]$tail").Replace('->10M','->60M'))
    $infKey = Get-LogHeapGcKey 'intra-api' 'back' 'inferred'
    $forTask[$infKey] = @{ Windows = @($early.Windows[0], $late.Windows[0]); Incomplete = $false }
    $gapRows = @(Add-LogHeapGcConsistencyRows $forTask)
    Assert-Status $gapRows 'inferred' '要確認'
    $gapModel = Build-LogHeapReportModel $gapRows
    $gap = @($gapModel.GcCrossChecks | Where-Object TaskId -eq 'inferred')[0]
    if ($gap.GcHeapTrendText -like '*+50*' -or $gap.GcHeapTrendText -notlike '*区間*') { throw 'Heap change crossed a gap in GC coverage' }
    $forTask[$infKey] = @{ Windows = @($good.Windows[0], $good.Windows[0]); Incomplete = $false }
    $overlapModel = Build-LogHeapReportModel @(Add-LogHeapGcConsistencyRows $forTask)
    $overlapGc = @($overlapModel.GcCrossChecks | Where-Object TaskId -eq 'inferred')[0]
    if ($overlapGc.Verdict -ne '一致' -or $overlapGc.GcStatusText -notlike '*複数行*' -or $overlapGc.GcHeapTrendText -like '*→*') { throw 'Overlapping GC logs reported as separate measurements' }
    $singleValue = Clock-Read ("[2026-12-16T14:00:00.000+0900][1.000s]$tail`n[2026-12-16T15:00:00.000+0900][3601.000s][info][gc] GC(1) Pause Remark 1.00ms")
    $forTask[$infKey] = $singleValue
    $oneRows = @(Add-LogHeapGcConsistencyRows $forTask)
    Assert-Status $oneRows 'inferred' '一致'
    $oneModel = Build-LogHeapReportModel $oneRows
    $oneGc = @($oneModel.GcCrossChecks | Where-Object TaskId -eq 'inferred')[0]
    if ($oneGc.GcHeapTrendText -notlike '*1 点*' -or $oneGc.Note -like '*安定*' -or $oneGc.ConsistencyLabel -like '*安定*') { throw 'A single GC heap sample cannot establish stability' }
    $epoch = Clock-Read ("[1797397200000ms][1000ms]$tail`n[1797397201000000000ns][2000ms]$tail")
    if ($epoch.Windows.Count -ne 1 -or -not $epoch.Windows[0].Utc -or $epoch.Windows[0].Last - $epoch.Windows[0].First -ne [TimeSpan]::TicksPerSecond) { throw 'GC epoch milliseconds/nanoseconds must not use the report host timezone' }
    # タグのない統合ログ (JBoss EAP 8.1 の既定 time,uptimemillis)。領域の内訳の行は、ヒープ全体の推移に数えない
    $plain = Clock-Read ("[2026-12-16T14:00:00.000+0900][1000ms] GC(0) Pause Young (Normal) (G1 Evacuation Pause)`n[2026-12-16T14:00:00.010+0900][1010ms] GC(0) Metaspace: 6K->6K(1056768K)`n" +
        "[2026-12-16T14:00:00.010+0900][1010ms] GC(0) Pause Young (Normal) (G1 Evacuation Pause) 20M->10M(512M) 1.000ms`n[2026-12-16T15:00:00.000+0900][3601000ms] GC(1) Pause Full (System.gc()) 40M->30M(512M) 9.000ms")
    if ($plain.Windows.Count -ne 1 -or $plain.Windows[0].LocalOffset -ne 540 -or $plain.Windows[0].GcCount -ne 2 -or $plain.Windows[0].FullGcCount -ne 1 -or $plain.Windows[0].LastHeapAfterMb -ne 30.0) { throw 'タグのない統合ログの GC の記録を認識できません' }
    $forTask[$infKey] = $plain
    Assert-Status @(Add-LogHeapGcConsistencyRows $forTask) 'inferred' '一致'
    $capTest = [IO.MemoryStream]::new([Text.Encoding]::UTF8.GetBytes(("[2026-12-16T14:00:00.000+0900][1.000s]$tail`n" * 64)))
    try {
        $partial = [JMeterLogHeap.HeapGcClockEvidence]::Read($capTest,512)
        if (-not $partial.Incomplete -or $partial.Chars -ne 512) { throw 'GC evidence read limit was ignored' }
    } finally { $capTest.Dispose() }
    'HeapLeakAnalysis GC consistency tests OK'

    # End-to-end: ZIP map -> selected container/task -> diagnostics -> typed XLSX cells.
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $project = Split-Path -Parent $PSScriptRoot
    . (Join-Path $project 'LogArchive.ps1')
    $cli = Join-Path $project 'Invoke-LogAnalysis.ps1'
    $diagZip = Join-Path $tmp 'heap-only.zip'
    $z = [IO.Compression.ZipFile]::Open($diagZip, [IO.Compression.ZipArchiveMode]::Create)
    try {
        foreach ($fixture in $files) {
            $dir = if ($fixture.Name -like '*.gz') { 'perf/leak' } else { 'perf' }
            $target = ('logs-copy/back/logs/intra-api/mid/{0}/{1}/{2}' -f $fixture.TaskId, $dir, $fixture.Name)
            [void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($z, $fixture.Path, $target)
        }
        # Not the latest or a match for this container; no comparison between front/back.
        [void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($z, $files[1].Path, 'front/logs/intra-api/mid/one/perf/after_heap_histogram_20261216_150000.txt')
        [void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($z, $files[0].Path, 'back/logs/intra-api/mid/unsafe/perf/../heap_histogram_before.txt')
        [void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($z, $files[0].Path, 'back/logs/intra-api/mid/noise/perf/cpu_sched.csv')
        [void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($z, $files[0].Path, 'back/logs/intra-api/mid/current/perf/heap_histogram_before.txt')
    } finally { $z.Dispose() }
    # Exercise both staging paths independently of the private-directory ACL.
    . (Join-Path $project 'LogHeapArchive.ps1')
    $z = [IO.Compression.ZipFile]::OpenRead($diagZip)
    try {
        $entry = $z.Entries[0]
        $copy = Join-Path $tmp 'staged.txt'
        $content = [byte[]]::new($entry.Length)
        Copy-LogHeapEntry -Entry $entry -Destination $copy -Buffer ([byte[]]::new(17))
        Copy-LogHeapEntry -Entry $entry -Content $content
        $expected = [Convert]::ToBase64String([IO.File]::ReadAllBytes($files[0].Path))
        if ([Convert]::ToBase64String([IO.File]::ReadAllBytes($copy)) -cne $expected -or
            [Convert]::ToBase64String($content) -cne $expected) { throw 'ZIP staging changed the capture bytes' }
        foreach ($offset in -1, 1) {
            $rejected = $false
            try { Copy-LogHeapEntry -Entry $entry -Content ([byte[]]::new($entry.Length + $offset)) }
            catch { if ($_.Exception.Message -notlike 'ZIP *') { throw }; $rejected = $true }
            if (-not $rejected) { throw "ZIP size mismatch was accepted: $offset" }
        }
    } finally { $z.Dispose() }
    $inv = Get-ZipLogInventory $diagZip
    $record = @($inv.Services | Where-Object { $_.Name -eq 'intra-api' })[0]
    if ($record.back -ne 0 -or $record.heapleak_back -ne 11 -or $record.heapleak_front -ne 1) {
        throw 'Heap inventory must not count heap files as ordinary logs or include unsafe paths.'
    }
    $book = Join-Path $tmp 'heap-only.xlsx'
    $work = Join-Path $tmp 'heap-work'
    & $cli -ZipPath $diagZip -OutputPath $book -WorkPath $work -KeepWork -Container back -Service intra-api -Section heapleak
    function Read-WorkbookXml($file) {
        $bookZip = [IO.Compression.ZipFile]::OpenRead($file)
        try {
            $parts = @{}
            foreach ($entry in $bookZip.Entries) {
                if ($entry.FullName -notmatch '^xl/(?:workbook\.xml|styles\.xml|worksheets/sheet[0-9]+\.xml)$') { continue }
                $reader = [IO.StreamReader]::new($entry.Open())
                try { $parts[$entry.FullName] = $reader.ReadToEnd() } finally { $reader.Dispose() }
            }
            return $parts
        } finally { $bookZip.Dispose() }
    }
    $parts = Read-WorkbookXml $book
    $workbook = [xml]$parts['xl/workbook.xml']
    $sheetDefs = @($workbook.workbook.sheets.sheet)
    if ($sheetDefs.Count -ne 1 -or $sheetDefs[0].GetAttribute('name') -ne 'メモリリーク調査') {
        throw 'Heap-only ZIP must create the optional sheet without empty log worksheets.'
    }
    $table = [xml]$parts['xl/worksheets/sheet1.xml']
    $allRows = @($table.worksheet.sheetData.row)
    $sheetText = ($allRows | ForEach-Object { $_.InnerText }) -join "`n"
    foreach ($phrase in @(
        '■ 1. 調査結果の概況と所感',
        '■ 2. メモリリーク疑い 優先調査プログラム・クラスファイル一覧',
        '■ 3. gc.log との突き合わせ結果',
        '■ 4. HPROF 保持元・参照経路・大規模コレクション分析',
        '■ 5. 採取データ・クラス増加 詳細一覧',
        'fixture.RootHolder',
        'com.example.Cache',
        '所感・推奨される次の確認',
        'リークの確定ではありません'
    )) {
        if (-not $sheetText.Contains($phrase)) { throw "Missing redesigned section/text: $phrase" }
    }
    if (@($table.worksheet.mergeCells.mergeCell | Where-Object { $_.GetAttribute('ref') -eq 'A1:L1' }).Count -ne 1) { throw 'Title should merge across A1:L1' }
    if (@($table.worksheet.mergeCells.mergeCell | Where-Object { $_.GetAttribute('ref') -eq 'C5:L5' }).Count -ne 1) { throw 'Overview body should merge across C5:L5' }
    $filter = $table.worksheet.autoFilter.GetAttribute('ref')
    if (-not $filter -or $filter -notmatch '^A[0-9]+:L[0-9]+$') { throw "Detail table autoFilter should cover A:L, got: $filter" }
    $pane = $table.worksheet.sheetViews.sheetView.pane
    if ($pane.GetAttribute('ySplit') -ne '1') { throw 'Overview should scroll, only the title is frozen' }
    $stylesDoc = [xml]$parts['xl/styles.xml']
    $overviewRow = @($allRows | Where-Object { [int]$_.GetAttribute('r') -eq 5 })[0]
    $overviewBodyCell = @($overviewRow.c | Where-Object { $_.GetAttribute('r') -eq 'C5' })[0]
    $overviewStyle = $stylesDoc.styleSheet.cellXfs.xf[[int]$overviewBodyCell.GetAttribute('s')]
    if ($overviewStyle.alignment.GetAttribute('wrapText') -ne '1') { throw 'Overview body should wrap text' }
    $delta = $null; $retained = $null
    foreach ($rr in $allRows) {
        $cells = @{}
        foreach ($cell in $rr.c) { $cells[$cell.GetAttribute('r') -replace '[0-9]+$',''] = $cell.InnerText }
        if ($cells.ContainsKey('D') -and $cells['D'] -eq 'front') { throw 'Incorrect container filter.' }
        if ($cells.ContainsKey('E') -and $cells['E'] -in @('unsafe','noise')) { throw 'Incorrect path filter.' }
        if ($cells.ContainsKey('E') -and $cells['E'] -eq 'one' -and $cells.ContainsKey('H') -and $cells['H'] -eq 'ヒストグラム' -and $cells.ContainsKey('F') -and $cells['F'] -eq 'com.example.Cache') {
            $delta = [long]$cells['J']
            if ($cells['G'] -notlike '*com/example/Cache.class / com/example/Cache.java*') { throw 'Missing class/source path hint in detail table.' }
        }
        if ($cells.ContainsKey('E') -and $cells['E'] -eq 'one' -and $cells.ContainsKey('B') -and $cells['B'] -eq 'Static 保持元' -and $cells.ContainsKey('F') -and $cells['F'] -like '*fixture.RootHolder.payloadA*') {
            $retained = [long]$cells['I']
        }
    }
    if ($delta -ne 1000 -or $retained -ne 31744) { throw ("Wrong Excel measurements: histogram=$delta; static=$retained.") }
    if (@(Get-ChildItem -LiteralPath $work -Force | Where-Object Name -ne 'signature.txt').Count -gt 0) { throw 'Raw evidence or per-file work left behind.' }

    # Both default settings and -Section all preserve the ordinary categories without opting into heap analysis.
    $mixedZip = Join-Path $tmp 'mixed.zip'
    [IO.File]::Copy($diagZip, $mixedZip)
    $z = [IO.Compression.ZipFile]::Open($mixedZip, [IO.Compression.ZipArchiveMode]::Update)
    try {
        $e = $z.CreateEntry('front/logs/intra-api/mid/one/server.log')
        $writer = [IO.StreamWriter]::new($e.Open())
        try { $writer.WriteLine('2026-12-16 14:00:00,000 INFO [fixture] startup') } finally { $writer.Dispose() }
    } finally { $z.Dispose() }
    foreach ($explicitAll in @($false,$true)) {
        $normal = Join-Path $tmp ("normal-" + $explicitAll + '.xlsx')
        $argsMap = @{ ZipPath = $mixedZip; OutputPath = $normal }
        if ($explicitAll) { $argsMap.Section = 'all' }
        & $cli @argsMap
        $reportParts = Read-WorkbookXml $normal
        $xml = $reportParts['xl/workbook.xml']
        if ($xml -like '*メモリリーク調査*' -or $xml -notlike '*サマリー*') { throw 'Unexpected default workbook sheets.' }
    }
    $mixed = Join-Path $tmp 'mixed.xlsx'
    & $cli -ZipPath $mixedZip -OutputPath $mixed -Section core -MemoryLeakAnalysis
    $reportParts = Read-WorkbookXml $mixed
    $xml = $reportParts['xl/workbook.xml']
    if ($xml -notlike '*メモリリーク調査*' -or $xml -notlike '*サマリー*') { throw '-MemoryLeakAnalysis did not append the sheet to ordinary logs.' }
    $mixedBook = [xml]$reportParts['xl/workbook.xml']
    $mixedSheets = @($mixedBook.workbook.sheets.sheet | ForEach-Object { $_.GetAttribute('name') })
    if ($mixedSheets.Count -lt 2 -or $mixedSheets[0] -ne 'サマリー' -or $mixedSheets[1] -ne 'メモリリーク調査') {
        throw 'Heap sheet must be placed immediately after the summary sheet.'
    }

    # Same inputs with an adjacent same-task GC log: this must appear in the
    # actual CLI-generated workbook, even with GC worksheets turned off.
    $gcZip = Join-Path $tmp 'gc-and-heap.zip'
    [IO.File]::Copy($diagZip,$gcZip)
    $z = [IO.Compression.ZipFile]::Open($gcZip, [IO.Compression.ZipArchiveMode]::Update)
    try {
        foreach ($path in @('logs-copy/back/logs/intra-api/mid/one/gc.log','front/logs/intra-api/mid/one/gc.log')) {
            $w = [IO.StreamWriter]::new($z.CreateEntry($path).Open())
            try {
                $day = if ($path.StartsWith('front/')) { '2026-12-17' } else { '2026-12-16' }
                $w.WriteLine("[$day" + "T14:15:00.000+0900][1.000s]$tail")
                $w.WriteLine("[$day" + "T14:45:00.000+0900][1801.000s]$tail")
            } finally { $w.Dispose() }
        }
        # 同一パスの ZIP エントリでも、別の GC 記録区間を失わないこと。
        foreach ($f in $files[0..1]) {
            [void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($z, $f.Path, ('back/logs/intra-api/mid/dup-gc/perf/' + $f.Name))
        }
        foreach ($day in '2026-12-16','2026-12-15') {
            $w = [IO.StreamWriter]::new($z.CreateEntry('back/logs/intra-api/mid/dup-gc/gc.log').Open())
            try {
                $w.WriteLine("[$day" + "T14:20:00.000+0900][1.000s]$tail")
                $w.WriteLine("[$day" + "T14:40:00.000+0900][1201.000s]$tail")
            } finally { $w.Dispose() }
        }
        # Dated historic fixture renamed without a timestamp; only HPROF UTC is available.
        [void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($z, $dumpFiles[0].Path, 'back/logs/intra-api/mid/header-utc/perf/heap_before.hprof.gz')
        [void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($z, $dumpFiles[1].Path, 'back/logs/intra-api/mid/header-utc/perf/heap_after.hprof.gz')
        $gzRaw = $z.CreateEntry('back/logs/intra-api/mid/header-utc/gc.log.1.gz').Open()
        $gz = [IO.Compression.GZipStream]::new($gzRaw,[IO.Compression.CompressionMode]::Compress)
        $gwWriter = [IO.StreamWriter]::new($gz)
        try {
            $gwWriter.WriteLine("[2023-11-15T07:13:21.000+0900][31.000s]$tail")
            $gwWriter.WriteLine("[2023-11-15T07:13:25.000+0900][35.000s]$tail")
        } finally { $gwWriter.Dispose() }
    } finally { $z.Dispose() }
    # With a single JVM PowerShell may unwrap the array into a single hashtable.
    $oneZip = Join-Path $tmp 'one-jvm.zip'
    $z = [IO.Compression.ZipFile]::Open($oneZip, [IO.Compression.ZipArchiveMode]::Create)
    try {
        foreach ($f in $files[0..1]) {
            [void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($z, $f.Path, ('back/logs/intra-api/mid/one/perf/' + $f.Name))
        }
        $w = [IO.StreamWriter]::new($z.CreateEntry('back/logs/intra-api/mid/one/gc.log').Open())
        try {
            $w.WriteLine("[2026-12-16T14:15:00.000+0900][1.000s]$tail")
            $w.WriteLine("[2026-12-16T14:45:00.000+0900][1801.000s]$tail")
        } finally { $w.Dispose() }
    } finally { $z.Dispose() }
    $oneBook = Join-Path $tmp 'one-jvm.xlsx'
    & $cli -ZipPath $oneZip -OutputPath $oneBook -Section core,gc,heapleak
    $oneParts = Read-WorkbookXml $oneBook
    $oneSheet = ([xml]$oneParts['xl/worksheets/sheet2.xml']).worksheet.sheetData.InnerText
    if ($oneSheet -notlike '*GC分析判定*' -or $oneSheet -notlike '*GC照合: 一致*') { throw 'Single JVM assessment missing from heap worksheet' }
    $oneSummary = ([xml]$oneParts['xl/worksheets/sheet1.xml']).worksheet.sheetData.InnerText
    if ($oneSummary -notlike '*ヒープ診断用の採取ファイル 2 件*' -or $oneSummary -notlike '*この期間にかかわらず*') { throw 'Heap count or independent period missing from summary' }
    $gw = Join-Path $tmp 'gc-heap-work'
    foreach ($mode in @('gc,heapleak','gc,heapleak','heapleak')) {
        $gbook = Join-Path $tmp ('gc-test-' + [Guid]::NewGuid().ToString('N') + '.xlsx')
        $cliArgs = @{ ZipPath=$gcZip; OutputPath=$gbook; WorkPath=$gw; KeepWork=$true; Container='back'; Service='intra-api'; Section=($mode -split ',') }
        if ($mode -eq 'heapleak') { $cliArgs.WorkPath = Join-Path $tmp 'gc-heap-only-work' }
        & $cli @cliArgs
        $rbook = Read-WorkbookXml $gbook
        $raw = ($rbook.Values -join "`n")
        if ($raw -notmatch 'GC照合: 一致' -or $raw -notmatch '2023/11/14 22:13:21') {
            throw ('HPROF header and gzip GC timestamps did not match in UTC (mode ' + $mode + ')')
        }
        if ($raw -notmatch 'GC照合:' -or $raw -notmatch '2026/12/16 14:15:00' -or $raw -notmatch '2026/12/16 05:15:00' -or $raw -notmatch '2026/12/16 05:45:00' -or $raw -match '2026/12/17 05:15:00') {
            throw ('GC evidence missing or incorrect ZIP scope (mode ' + $mode + ')')
        }
        $wb = [xml]$rbook['xl/workbook.xml']
        $heapSheet = $wb.workbook.sheets.sheet | Where-Object { $_.GetAttribute('name') -eq 'メモリリーク調査' }
        $heapXml = [xml]$rbook[('xl/worksheets/sheet' + $heapSheet.GetAttribute('sheetId') + '.xml')]
        $dupRows = @($heapXml.worksheet.sheetData.row | Where-Object {
            $_.InnerText.Contains('dup-gc') -and $_.InnerText.Contains('GC照合: 要確認') -and
            $_.InnerText.Contains('2026/12/15 14:20:00') -and $_.InnerText.Contains('2026/12/16 14:40:00')
        })
        if ($dupRows.Count -ne 1) { throw "同名の gc.log の記録区間が正しく照合されませんでした ($mode)" }
        if ($mode -eq 'heapleak') {
            if (@($wb.workbook.sheets.sheet).Count -ne 1) { throw 'Heap-only GC evidence must not enable GC worksheets' }
        }
    }
    'HeapLeakAnalysis ZIP/XLSX tests OK'

    # =========================================================================
    # Extended regression tests: B1, B2, B4, B5, B6, B7, B8, B9, B10, I1, I3, P3, R3, R11
    # =========================================================================
    function Write-BeUInt16([IO.BinaryWriter]$w, [uint16]$v) {
        $w.Write([byte](($v -shr 8) -band 0xFF)); $w.Write([byte]($v -band 0xFF))
    }
    function Write-BeUInt32([IO.BinaryWriter]$w, [uint32]$v) {
        $w.Write([byte](($v -shr 24) -band 0xFF)); $w.Write([byte](($v -shr 16) -band 0xFF))
        $w.Write([byte](($v -shr 8) -band 0xFF)); $w.Write([byte]($v -band 0xFF))
    }
    function Write-BeUInt64([IO.BinaryWriter]$w, [uint64]$v) {
        for ($sh = 56; $sh -ge 0; $sh -= 8) { $w.Write([byte](($v -shr $sh) -band 0xFF)) }
    }
    function New-HprofRecord([byte]$tag, [byte[]]$body) {
        $ms = [IO.MemoryStream]::new()
        $bw = [IO.BinaryWriter]::new($ms)
        try {
            $bw.Write($tag); Write-BeUInt32 $bw 0; Write-BeUInt32 $bw ([uint32]$body.Length)
            if ($body.Length -gt 0) { $bw.Write($body) }
            return ,$ms.ToArray()
        } finally { $bw.Dispose(); $ms.Dispose() }
    }
    function New-SyntheticHprof {
        param(
            [long]$TimestampMs = 1700000000000L,
            [hashtable]$Strings,
            [object[]]$LoadClasses,
            [byte[]]$HeapSubRecords
        )
        $ms = [IO.MemoryStream]::new()
        $bw = [IO.BinaryWriter]::new($ms)
        try {
            $hdr = [Text.Encoding]::ASCII.GetBytes("JAVA PROFILE 1.0.2`0")
            $bw.Write($hdr)
            Write-BeUInt32 $bw 8
            Write-BeUInt64 $bw ([uint64]$TimestampMs)
            foreach ($sid in @($Strings.Keys | Sort-Object)) {
                $sb = [IO.MemoryStream]::new(); $sw = [IO.BinaryWriter]::new($sb)
                try {
                    Write-BeUInt64 $sw ([uint64]$sid)
                    $bytes = [Text.Encoding]::UTF8.GetBytes([string]$Strings[$sid])
                    $sw.Write($bytes)
                    $bw.Write((New-HprofRecord 0x01 $sb.ToArray()))
                } finally { $sw.Dispose(); $sb.Dispose() }
            }
            $serial = [uint32]1
            foreach ($lc in $LoadClasses) {
                $cb = [IO.MemoryStream]::new(); $cw = [IO.BinaryWriter]::new($cb)
                try {
                    Write-BeUInt32 $cw $serial; $serial++
                    Write-BeUInt64 $cw ([uint64]$lc.ClassId)
                    Write-BeUInt32 $cw 0
                    Write-BeUInt64 $cw ([uint64]$lc.NameId)
                    $bw.Write((New-HprofRecord 0x02 $cb.ToArray()))
                } finally { $cw.Dispose(); $cb.Dispose() }
            }
            $bw.Write((New-HprofRecord 0x1C $HeapSubRecords))
            $bw.Write((New-HprofRecord 0x2C ([byte[]]@())))
            return ,$ms.ToArray()
        } finally { $bw.Dispose(); $ms.Dispose() }
    }
    function Build-ClassDumpSub {
        param([uint64]$ClassId, [uint64]$SuperId = 0, [uint64]$LoaderId = 0, [uint32]$InstSize = 16, [object[]]$Statics = @(), [object[]]$InstFields = @())
        $ms = [IO.MemoryStream]::new(); $bw = [IO.BinaryWriter]::new($ms)
        try {
            $bw.Write([byte]0x20)
            Write-BeUInt64 $bw $ClassId; Write-BeUInt32 $bw 0
            Write-BeUInt64 $bw $SuperId; Write-BeUInt64 $bw $LoaderId
            Write-BeUInt64 $bw 0; Write-BeUInt64 $bw 0; Write-BeUInt64 $bw 0; Write-BeUInt64 $bw 0
            Write-BeUInt32 $bw $InstSize
            Write-BeUInt16 $bw 0
            Write-BeUInt16 $bw ([uint16]$Statics.Length)
            foreach ($st in $Statics) {
                Write-BeUInt64 $bw ([uint64]$st.NameId)
                $bw.Write([byte]$st.Type)
                if ($st.Type -eq 2) { Write-BeUInt64 $bw ([uint64]$st.Val) }
                elseif ($st.Type -eq 10) { Write-BeUInt32 $bw ([uint32]$st.Val) }
            }
            Write-BeUInt16 $bw ([uint16]$InstFields.Length)
            foreach ($f in $InstFields) {
                Write-BeUInt64 $bw ([uint64]$f.NameId)
                $bw.Write([byte]$f.Type)
            }
            return ,$ms.ToArray()
        } finally { $bw.Dispose(); $ms.Dispose() }
    }
    function Build-RootStickySub([uint64]$ObjId) {
        $ms = [IO.MemoryStream]::new(); $bw = [IO.BinaryWriter]::new($ms)
        try { $bw.Write([byte]0x05); Write-BeUInt64 $bw $ObjId; return ,$ms.ToArray() }
        finally { $bw.Dispose(); $ms.Dispose() }
    }
    function Build-InstanceSub([uint64]$ObjId, [uint64]$ClassId, [byte[]]$Data = @()) {
        $ms = [IO.MemoryStream]::new(); $bw = [IO.BinaryWriter]::new($ms)
        try {
            $bw.Write([byte]0x21); Write-BeUInt64 $bw $ObjId; Write-BeUInt32 $bw 0; Write-BeUInt64 $bw $ClassId
            Write-BeUInt32 $bw ([uint32]$Data.Length)
            if ($Data.Length -gt 0) { $bw.Write($Data) }
            return ,$ms.ToArray()
        } finally { $bw.Dispose(); $ms.Dispose() }
    }
    function Build-PrimArraySub([uint64]$ObjId, [int]$Count) {
        $ms = [IO.MemoryStream]::new(); $bw = [IO.BinaryWriter]::new($ms)
        try {
            $bw.Write([byte]0x23); Write-BeUInt64 $bw $ObjId; Write-BeUInt32 $bw 0
            Write-BeUInt32 $bw ([uint32]$Count); $bw.Write([byte]8) # T_BYTE
            if ($Count -gt 0) { $bw.Write([byte[]]::new($Count)) }
            return ,$ms.ToArray()
        } finally { $bw.Dispose(); $ms.Dispose() }
    }
    function Build-ObjArraySub([uint64]$ObjId, [uint64]$ArrClassId, [uint64[]]$Elems) {
        $ms = [IO.MemoryStream]::new(); $bw = [IO.BinaryWriter]::new($ms)
        try {
            $bw.Write([byte]0x22); Write-BeUInt64 $bw $ObjId; Write-BeUInt32 $bw 0
            Write-BeUInt32 $bw ([uint32]$Elems.Length); Write-BeUInt64 $bw $ArrClassId
            foreach ($el in $Elems) { Write-BeUInt64 $bw $el }
            return ,$ms.ToArray()
        } finally { $bw.Dispose(); $ms.Dispose() }
    }
    function Join-ByteArrays([object[]]$Parts) {
        $ms = [IO.MemoryStream]::new()
        try { foreach ($p in $Parts) { if ($null -ne $p -and $p.Length -gt 0) { $ms.Write($p, 0, $p.Length) } }; return ,$ms.ToArray() }
        finally { $ms.Dispose() }
    }
    function Pack-GzipChunk([byte[]]$Data) {
        $ms = [IO.MemoryStream]::new()
        $gz = [IO.Compression.GZipStream]::new($ms, [IO.Compression.CompressionMode]::Compress, $true)
        try { $gz.Write($Data, 0, $Data.Length) } finally { $gz.Dispose() }
        try { return ,$ms.ToArray() } finally { $ms.Dispose() }
    }

    # --- B10: Multi-member gzip HPROF (works on PS 5.1 & PS 7) + corrupt CRC rejection ---
    $mid = [int]($image.Length / 2)
    $m1 = Pack-GzipChunk ([byte[]]$image[0..($mid - 1)])
    $m2 = Pack-GzipChunk ([byte[]]$image[$mid..($image.Length - 1)])
    $multiBytes = Join-ByteArrays @($m1, $m2)
    $multiPath = Join-Path $tmp 'multi_member_before.hprof.gz'
    [IO.File]::WriteAllBytes($multiPath, $multiBytes)
    $singleRes = [JMeterLogHeap.PerfLeakAnalyzer]::AnalyzeHprof($dumpFiles[0].Path, [string[]]@(), 100000)
    $multiRes = [JMeterLogHeap.PerfLeakAnalyzer]::AnalyzeHprof($multiPath, [string[]]@(), 100000)
    if (-not $multiRes.Valid -or $multiRes.TotalObjects -ne $singleRes.TotalObjects -or $multiRes.TotalShallowBytes -ne $singleRes.TotalShallowBytes) {
        throw ('B10 failed: multi-member gzip HPROF result mismatch: ' + $multiRes.Warning)
    }
    $corruptMulti = [byte[]]$multiBytes.Clone()
    $corruptMulti[$corruptMulti.Length - 6] = [byte]($corruptMulti[$corruptMulti.Length - 6] -bxor 0xFF)
    $corruptPath = Join-Path $tmp 'multi_member_badcrc.hprof.gz'
    [IO.File]::WriteAllBytes($corruptPath, $corruptMulti)
    $corruptRes = [JMeterLogHeap.PerfLeakAnalyzer]::AnalyzeHprof($corruptPath, [string[]]@(), 100000)
    if ($corruptRes.Valid) { throw 'B10 failed: corrupted 2nd member CRC was accepted' }

    # --- B1 (After-only Static), B2 (Duplicate Loaded Class + ClassLoader), B8 (Disjoint Collections), B7/P3 (Budget Fallback) ---
    $commonStrings = @{
        1 = 'java/lang/Object'; 2 = 'app/OldHolder'; 3 = 'app/NewHolder'; 4 = 'gone'; 5 = 'cache'
        6 = 'app/DupClass'; 7 = 'app/LoaderA'; 8 = 'app/LoaderB'
        9 = 'java/util/ArrayList'; 10 = 'elementData'; 11 = 'size'; 12 = '[Ljava/lang/Object;'
        13 = 'app/ListOwner1'; 14 = 'app/ListOwner2'; 15 = 'list'
    }
    $commonClasses = @(
        @{ ClassId = 100; NameId = 1 }, @{ ClassId = 101; NameId = 2 }, @{ ClassId = 102; NameId = 3 },
        @{ ClassId = 103; NameId = 6 }, @{ ClassId = 104; NameId = 6 },
        @{ ClassId = 105; NameId = 7 }, @{ ClassId = 106; NameId = 8 },
        @{ ClassId = 107; NameId = 9 }, @{ ClassId = 108; NameId = 12 },
        @{ ClassId = 109; NameId = 13 }, @{ ClassId = 110; NameId = 14 }
    )
    # Before HPROF: OldHolder.gone -> byte[2048], NewHolder.cache -> null, 1 DupClass under LoaderA
    $bSub = Join-ByteArrays @(
        (Build-RootStickySub 101), (Build-RootStickySub 102), (Build-RootStickySub 105), (Build-RootStickySub 106),
        (Build-ClassDumpSub -ClassId 100 -InstSize 0),
        (Build-ClassDumpSub -ClassId 105 -SuperId 100 -InstSize 0),
        (Build-ClassDumpSub -ClassId 106 -SuperId 100 -InstSize 0),
        (Build-InstanceSub 500 105), (Build-InstanceSub 501 106),
        (Build-ClassDumpSub -ClassId 101 -SuperId 100 -InstSize 0 -Statics @(@{ NameId = 4; Type = 2; Val = 600 })),
        (Build-ClassDumpSub -ClassId 102 -SuperId 100 -InstSize 0 -Statics @(@{ NameId = 5; Type = 2; Val = 0 })),
        (Build-ClassDumpSub -ClassId 103 -SuperId 100 -LoaderId 500 -InstSize 0),
        (Build-ClassDumpSub -ClassId 104 -SuperId 100 -LoaderId 501 -InstSize 0),
        (Build-ClassDumpSub -ClassId 107 -SuperId 100 -InstSize 12 -InstFields @(@{ NameId = 10; Type = 2 }, @{ NameId = 11; Type = 10 })),
        (Build-ClassDumpSub -ClassId 108 -SuperId 100 -InstSize 0),
        (Build-ClassDumpSub -ClassId 109 -SuperId 100 -InstSize 0),
        (Build-ClassDumpSub -ClassId 110 -SuperId 100 -InstSize 0),
        (Build-PrimArraySub 600 2048),
        (Build-InstanceSub 610 103)
    )
    # After HPROF: OldHolder.gone -> null, NewHolder.cache -> byte[16384], 2 DupClass under LoaderA + LoaderB,
    # and 2 disjoint ArrayList instances (700 & 701) under ListOwner1/ListOwner2 holding 100 and 200 elements + byte[4096] each
    $msF1 = [IO.MemoryStream]::new(); $bwF1 = [IO.BinaryWriter]::new($msF1)
    Write-BeUInt64 $bwF1 710; Write-BeUInt32 $bwF1 100; $alData1 = $msF1.ToArray(); $bwF1.Dispose(); $msF1.Dispose()
    $msF2 = [IO.MemoryStream]::new(); $bwF2 = [IO.BinaryWriter]::new($msF2)
    Write-BeUInt64 $bwF2 711; Write-BeUInt32 $bwF2 200; $alData2 = $msF2.ToArray(); $bwF2.Dispose(); $msF2.Dispose()
    $aSub = Join-ByteArrays @(
        (Build-RootStickySub 101), (Build-RootStickySub 102), (Build-RootStickySub 105), (Build-RootStickySub 106),
        (Build-RootStickySub 109), (Build-RootStickySub 110),
        (Build-ClassDumpSub -ClassId 100 -InstSize 0),
        (Build-ClassDumpSub -ClassId 105 -SuperId 100 -InstSize 0),
        (Build-ClassDumpSub -ClassId 106 -SuperId 100 -InstSize 0),
        (Build-InstanceSub 500 105), (Build-InstanceSub 501 106),
        (Build-ClassDumpSub -ClassId 101 -SuperId 100 -InstSize 0 -Statics @(@{ NameId = 4; Type = 2; Val = 0 })),
        (Build-ClassDumpSub -ClassId 102 -SuperId 100 -InstSize 0 -Statics @(@{ NameId = 5; Type = 2; Val = 601 })),
        (Build-ClassDumpSub -ClassId 103 -SuperId 100 -LoaderId 500 -InstSize 0),
        (Build-ClassDumpSub -ClassId 104 -SuperId 100 -LoaderId 501 -InstSize 0),
        (Build-ClassDumpSub -ClassId 107 -SuperId 100 -InstSize 12 -InstFields @(@{ NameId = 10; Type = 2 }, @{ NameId = 11; Type = 10 })),
        (Build-ClassDumpSub -ClassId 108 -SuperId 100 -InstSize 0),
        (Build-ClassDumpSub -ClassId 109 -SuperId 100 -InstSize 0 -Statics @(@{ NameId = 15; Type = 2; Val = 700 })),
        (Build-ClassDumpSub -ClassId 110 -SuperId 100 -InstSize 0 -Statics @(@{ NameId = 15; Type = 2; Val = 701 })),
        (Build-PrimArraySub 601 16384),
        (Build-InstanceSub 610 103), (Build-InstanceSub 611 104),
        (Build-InstanceSub 700 107 $alData1), (Build-ObjArraySub 710 108 @([uint64]720)), (Build-PrimArraySub 720 4096),
        (Build-InstanceSub 701 107 $alData2), (Build-ObjArraySub 711 108 @([uint64]721)), (Build-PrimArraySub 721 4096)
    )
    $bHprofPath = Join-Path $tmp 'syn_before_20261216_140000.hprof'
    $aHprofPath = Join-Path $tmp 'syn_after_20261216_150000.hprof'
    [IO.File]::WriteAllBytes($bHprofPath, (New-SyntheticHprof -TimestampMs 1765861200000L -Strings $commonStrings -LoadClasses $commonClasses -HeapSubRecords $bSub))
    [IO.File]::WriteAllBytes($aHprofPath, (New-SyntheticHprof -TimestampMs 1765864800000L -Strings $commonStrings -LoadClasses $commonClasses -HeapSubRecords $aSub))

    $synFiles = @(
        [pscustomobject]@{ Path=$bHprofPath; Name='syn_before_20261216_140000.hprof'; Source='syn_before'; Service='intra-api'; Container='back'; TaskId='syn' }
        [pscustomobject]@{ Path=$aHprofPath; Name='syn_after_20261216_150000.hprof'; Source='syn_after'; Service='intra-api'; Container='back'; TaskId='syn' }
    )
    $synRows = @(Invoke-LogHeapLeakAnalysis -Files $synFiles)
    # B1: After-only static retainer app.NewHolder.cache MUST appear with positive RetainedDeltaBytes; OldHolder.gone (Before-only) must NOT appear as positive growth
    $newHolderRows = @($synRows | Where-Object { $_.Status -eq 'Static 保持元（参考）' -and $_.Candidate -like '*app.NewHolder.cache*' })
    if ($newHolderRows.Count -ne 1 -or [long]$newHolderRows[0].RetainedDeltaBytes -lt 16384 -or $newHolderRows[0].Detail -notlike '*Before には未出現*') {
        throw ('B1 failed: After-only static retainer missing or wrong delta: ' + ($synRows | ConvertTo-Json -Compress))
    }
    $oldHolderRows = @($synRows | Where-Object { $_.Status -eq 'Static 保持元（参考）' -and $_.Candidate -like '*app.OldHolder.gone*' })
    if ($oldHolderRows.Count -ne 0) { throw 'B1 failed: Before-only (shrunk) static retainer emitted as growth' }
    # B2: Duplicate loaded class app.DupClass detected & ClassLoader rows resolve app.LoaderA / app.LoaderB
    $aRes = [JMeterLogHeap.PerfLeakAnalyzer]::AnalyzeHprof($aHprofPath, [string[]]@(), 100000)
    if (-not $aRes.DuplicateLoadedClasses.ContainsKey('app.DupClass') -or $aRes.DuplicateLoadedClasses['app.DupClass'] -ne 2) {
        throw 'B2 failed: duplicate loaded class count not tracked'
    }
    $loaderNames = @($aRes.ClassLoaders | ForEach-Object { $_.LoaderClass })
    if ($loaderNames -notcontains 'app.LoaderA' -or $loaderNames -notcontains 'app.LoaderB') {
        throw ('B2 failed: Tier 2 ClassLoader class names missing: ' + ($loaderNames -join ','))
    }
    # B2 histogram duplicate class cancellation check
    $dupHisto = " num     #instances         #bytes  class name`n----------------------------------------------`n 1: 10 100 app.DupClass`n 2: 20 200 app.DupClass`nTotal 30 300`n"
    $dupHistoRes = [JMeterLogHeap.PerfLeakAnalyzer]::ParseHistogram('', [Text.Encoding]::UTF8.GetBytes($dupHisto))
    if ($dupHistoRes.ByClass['app.DupClass'].Instances -ne 30 -or $dupHistoRes.ByClass['app.DupClass'].DuplicateCount -ne 2) {
        throw 'B2 failed: duplicate histogram rows not aggregated properly'
    }
    # B7 & P3: Graph budget overflow falls back cleanly in single pass with Pass 1 classes preserved and null RetainedBytes
    $streamRes = [JMeterLogHeap.PerfLeakAnalyzer]::AnalyzeHprof($aHprofPath, [string[]]@(), 3)
    if (-not $streamRes.Valid -or $streamRes.IsDetailedGraph -or $streamRes.ByClass.Count -eq 0 -or $streamRes.ByClass['app.DupClass'].Instances -ne 2) {
        throw ('B7/P3 failed: streaming fallback did not preserve Pass 1 histogram: ' + $streamRes.Warning)
    }
    if ($streamRes.ClassLoaders.Count -gt 0 -and $null -ne $streamRes.ClassLoaders[0].RetainedBytes) {
        throw 'B7 failed: streaming fallback ClassLoader RetainedBytes should be null (unmeasured), not 0'
    }
    # B8: Two disjoint ArrayList instances summed (both ElementCount=300 and RetainedBytes >= 8192)
    $alCols = @($aRes.LargeCollections | Where-Object { $_.CollectionType -eq 'java.util.ArrayList' })
    if ($alCols.Count -lt 1) { throw 'B8 failed: ArrayList collections missing' }
    $totalAlElems = ($alCols | Measure-Object -Property ElementCount -Sum).Sum
    $totalAlRet = ($alCols | Measure-Object -Property RetainedBytes -Sum).Sum
    if ($totalAlElems -ne 300 -or $totalAlRet -lt 8192) {
        throw "B8 failed: disjoint ArrayList sum wrong (elems=$totalAlElems, ret=$totalAlRet)"
    }

    # --- DOM1: 長い双方向リスト (java.util.LinkedList) があっても、詳細グラフ (支配木) を最後まで作る ---
    # 反復で支配木を求める方式は要素数と同じくらいの反復が必要で、100 回の上限に達して詳細グラフを破棄していた
    function Build-FieldData([object[]]$Values) {
        $ms = [IO.MemoryStream]::new(); $bw = [IO.BinaryWriter]::new($ms)
        try {
            foreach ($v in $Values) { if ($v -is [uint32]) { Write-BeUInt32 $bw $v } else { Write-BeUInt64 $bw ([uint64]$v) } }
            return ,$ms.ToArray()
        } finally { $bw.Dispose(); $ms.Dispose() }
    }
    $llStrings = @{
        1 = 'java/lang/Object'; 2 = 'app/Queue'; 3 = 'chain'; 4 = 'java/util/LinkedList'; 5 = 'size'; 6 = 'first'; 7 = 'last'
        8 = 'java/util/LinkedList$Node'; 9 = 'next'; 10 = 'prev'; 11 = 'java/util/ArrayList'; 12 = 'elementData'
        13 = 'app/PluginLoader'; 14 = 'app/Plugin'
    }
    $llClasses = @(
        @{ ClassId = 100; NameId = 1 }, @{ ClassId = 101; NameId = 2 }, @{ ClassId = 102; NameId = 4 }, @{ ClassId = 103; NameId = 8 },
        @{ ClassId = 104; NameId = 11 }, @{ ClassId = 105; NameId = 13 }, @{ ClassId = 106; NameId = 14 }
    )
    $llCount = 600
    $llParts = [Collections.Generic.List[object]]::new()
    foreach ($rootId in 101, 105, 106, 910, 990) { $llParts.Add((Build-RootStickySub $rootId)) }
    $llParts.Add((Build-ClassDumpSub -ClassId 100 -InstSize 0))
    $llParts.Add((Build-ClassDumpSub -ClassId 101 -SuperId 100 -InstSize 0 -Statics @(@{ NameId = 3; Type = 2; Val = 900 })))
    $llParts.Add((Build-ClassDumpSub -ClassId 102 -SuperId 100 -InstSize 20 -InstFields @(@{ NameId = 5; Type = 10 }, @{ NameId = 6; Type = 2 }, @{ NameId = 7; Type = 2 })))
    $llParts.Add((Build-ClassDumpSub -ClassId 103 -SuperId 100 -InstSize 16 -InstFields @(@{ NameId = 9; Type = 2 }, @{ NameId = 10; Type = 2 })))
    $llParts.Add((Build-ClassDumpSub -ClassId 104 -SuperId 100 -InstSize 12 -InstFields @(@{ NameId = 12; Type = 2 }, @{ NameId = 5; Type = 10 })))
    $llParts.Add((Build-ClassDumpSub -ClassId 105 -SuperId 100 -InstSize 0))
    $llParts.Add((Build-ClassDumpSub -ClassId 106 -SuperId 100 -LoaderId 500 -InstSize 0))
    $llParts.Add((Build-InstanceSub 500 105))
    $llParts.Add((Build-InstanceSub 900 102 (Build-FieldData @([uint32]$llCount, [uint64]1001, [uint64](1000 + $llCount)))))
    for ($i = 1; $i -le $llCount; $i++) {
        $nextId = if ($i -lt $llCount) { 1001 + $i } else { 0 }
        $prevId = if ($i -gt 1) { 999 + $i } else { 0 }
        $llParts.Add((Build-InstanceSub ([uint64](1000 + $i)) 103 (Build-FieldData @([uint64]$nextId, [uint64]$prevId))))
    }
    $llParts.Add((Build-InstanceSub 910 104 (Build-FieldData @([uint64]0, [uint32]700))))      # static ではない保持元の ArrayList
    $llParts.Add((Build-InstanceSub 990 999))                                                  # クラスの情報 (CLASS_DUMP) がないインスタンス
    $llPath = Join-Path $tmp 'linked_list.hprof'
    [IO.File]::WriteAllBytes($llPath, (New-SyntheticHprof -Strings $llStrings -LoadClasses $llClasses -HeapSubRecords (Join-ByteArrays $llParts.ToArray())))
    $llRes = [JMeterLogHeap.PerfLeakAnalyzer]::AnalyzeHprof($llPath, [string[]]@(), 100000)
    if (-not $llRes.Valid -or -not $llRes.IsDetailedGraph -or $llRes.Warning) { throw ('DOM1 failed: detailed graph was discarded for a linked list: ' + $llRes.Warning) }
    $llStatic = @($llRes.StaticRetainers | Where-Object { $_.DisplayName -like '*app.Queue.chain*' })
    if ($llStatic.Count -ne 1 -or $llStatic[0].RetainedBytes -ne (24 + 24 * $llCount) -or $llStatic[0].CollectionSize -ne $llCount) {
        throw ('DOM1 failed: wrong retained size of the linked list: ' + ($llStatic | ConvertTo-Json -Compress))
    }
    # クラスの情報がないインスタンスを、最初に登録したクラス (java.lang.Object など) の保持サイズへ加えない
    if ($llRes.ByClass['(unknown)'].Instances -ne 1 -or $llRes.ByClass['(unknown)'].RetainedBytes -ne 16) { throw 'DOM1 failed: unknown class was counted as another class' }

    # --- P1: 2 回目の読み込みのあとに詳細グラフを打ち切った場合は、読み直さずに、読み直した場合と同じ結果を出す ---
    $llMemory = [JMeterLogHeap.PerfLeakAnalyzer]::AnalyzeHprof($llPath, [string[]]@(), 100000, $false, $null, $true, 0)
    $llStream = [JMeterLogHeap.PerfLeakAnalyzer]::AnalyzeHprof($llPath, [string[]]@(), 3)
    if (-not $llMemory.Valid -or $llMemory.IsDetailedGraph -or $llMemory.Warning -notlike '*計算量が上限に達したため、詳細グラフを破棄*') { throw ('P1 failed: ' + $llMemory.Warning) }
    if ($llMemory.FullReads -ne 2 -or $llStream.FullReads -ne 2) { throw "P1 failed: dump was read $($llMemory.FullReads) times" }
    $llTexts = foreach ($res in $llMemory, $llStream) {
        $lines = @($res.LargeCollections | ForEach-Object { '{0}|{1}|{2}|{3}|{4}|{5}|[{6}]' -f $_.Key, $_.OwnerOrigin, $_.OwnerProgram, $_.ElementCount, $_.InstanceCount, $_.PathToRoot, $_.RetainedBytes })
        $lines += @($res.ClassLoaders | ForEach-Object { '{0}|{1}|{2}|{3}|[{4}]' -f $_.LoaderId, $_.LoaderClass, $_.LoadedClasses, $_.SampleAppClasses, $_.RetainedBytes })
        $lines += @($res.ByClass.Keys | Sort-Object | ForEach-Object { '{0}|{1}|{2}|{3}' -f $_, $res.ByClass[$_].Instances, $res.ByClass[$_].ShallowBytes, $res.ByClass[$_].RetainedBytes })
        $lines -join "`n"
    }
    if ($llTexts[0] -cne $llTexts[1]) { throw ("P1 failed: result differs from the re-read result:`n" + $llTexts[0] + "`n---`n" + $llTexts[1]) }
    foreach ($expected in '[Static] app.Queue.chain|java.util.LinkedList|', '(インスタンス保持・大規模ヒープ)|java.util.ArrayList|', '500|app.PluginLoader|1|app.Plugin|[]') {
        if (-not $llTexts[0].Contains($expected)) { throw ('P1 failed: missing ' + $expected + ' in ' + $llTexts[0]) }
    }
    'HeapLeakAnalyzer linked list / budget fallback tests OK'

    # --- B4: Per-kind GC consistency gating (Histogram matches GC, HPROF mismatches GC via real Add-LogHeapGcConsistencyRows) ---
    $b4Scope = [pscustomobject]@{ Service='intra-api'; Container='back'; TaskId='b4task' }
    $b4Key = Get-LogHeapGcKey 'intra-api' 'back' 'b4task'
    $script:LogHeapCaptureTimes[$b4Key] = [pscustomobject]@{
        Service='intra-api'; Container='back'; TaskId='b4task'
        Kinds=@{
            'ヒストグラム' = @{
                Issue = ''
                before = [pscustomobject]@{ FileName='before_20261216_140000.txt'; NameStamp=[datetime]'2026-12-16 14:00:00'; HeaderStamp=$null }
                after  = [pscustomobject]@{ FileName='after_20261216_150000.txt';  NameStamp=[datetime]'2026-12-16 15:00:00'; HeaderStamp=$null }
            }
            'HPROF' = @{
                Issue = ''
                before = [pscustomobject]@{ FileName='before.hprof'; NameStamp=$null; HeaderStamp=[datetime]'2026-12-10 05:00:00' }
                after  = [pscustomobject]@{ FileName='after.hprof';  NameStamp=$null; HeaderStamp=[datetime]'2026-12-10 06:00:00' }
            }
        }
    }
    $b4GcMap = [Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    $b4GcMap[$b4Key] = $good
    $b4GcRow = @((Add-LogHeapGcConsistencyRows $b4GcMap) | Where-Object { $_.TaskId -eq 'b4task' })[0]
    if ($b4GcRow.Status -ne 'GC照合: 要確認' -or $b4GcRow.GcMeta.KindVerdicts['ヒストグラム'] -ne '一致' -or $b4GcRow.GcMeta.KindVerdicts['HPROF'] -ne '不一致') {
        throw ('B4 failed: wrong per-kind GC consistency: ' + ($b4GcRow | ConvertTo-Json -Compress))
    }
    $b4Rows = @(
        (New-LogHeapDiagnosticRow $b4Scope 'ヒストグラム' '前後比較（取得元未照合）')
        (New-LogHeapDiagnosticRow $b4Scope 'HPROF' '前後比較（取得元未照合）')
        $b4GcRow
        (New-LogHeapDiagnosticRow $b4Scope 'ヒストグラム' '増加候補' @{ Program='app.GoodHisto'; Candidate='app.GoodHisto'; DeltaBytes=4096 })
        (New-LogHeapDiagnosticRow $b4Scope 'HPROF' '増加候補' @{ Program='app.BadHprof'; Candidate='app.BadHprof'; RetainedDeltaBytes=8192 })
    )
    $b4Model = Build-LogHeapReportModel -Rows $b4Rows
    if ($b4Model.ActiveProgramCount -ne 1 -or $b4Model.HeldProgramCount -ne 1) {
        throw "B4 failed: expected 1 active (Histogram) and 1 held (HPROF), got active=$($b4Model.ActiveProgramCount), held=$($b4Model.HeldProgramCount)"
    }
    if ($b4Model.PriorityCandidates[0].Program -ne 'app.GoodHisto' -or $b4Model.PriorityCandidates[0].Held) {
        throw 'B4 failed: matching Histogram candidate was wrongly held by HPROF mismatch'
    }
    $null = $script:LogHeapCaptureTimes.Remove($b4Key)

    # --- B5: Unused 3rd extra file warning ---
    $b5Files = @(
        (New-Hist 'before_heap_histogram_20261216_140000.txt' 'b5extra' 10 100)
        (New-Hist 'after_heap_histogram_20261216_150000.txt' 'b5extra' 20 200)
        (New-Hist 'extra_heap_histogram_20261216_143000.txt' 'b5extra' 15 150)
    )
    $b5Rows = @(Invoke-LogHeapLeakAnalysis -Files $b5Files)
    $b5Warn = @($b5Rows | Where-Object { $_.TaskId -eq 'b5extra' -and $_.Status -eq '注意' -and $_.Detail -like '*extra_heap_histogram*' })
    if ($b5Warn.Count -lt 1) { throw ('B5 failed: missing warning for unused 3rd file: ' + ($b5Rows | ConvertTo-Json -Compress)) }

    # --- B6: Exact candidate PathToRoot isolation (CandB must NOT inherit CandA's path) ---
    $b6Scope = [pscustomobject]@{ Service='intra-api'; Container='back'; TaskId='b6task' }
    $b6Rows = @(
        (New-LogHeapDiagnosticRow $b6Scope 'HPROF' '前後比較（取得元未照合）')
        (New-LogHeapDiagnosticRow $b6Scope '照合' 'GC照合: 一致')
        (New-LogHeapDiagnosticRow $b6Scope 'HPROF' '増加候補' @{ Program='app.CandA'; Candidate='app.CandA'; RetainedDeltaBytes=5000 })
        (New-LogHeapDiagnosticRow $b6Scope 'HPROF' '増加候補' @{ Program='app.CandB'; Candidate='app.CandB'; RetainedDeltaBytes=4000 })
        (New-LogHeapDiagnosticRow $b6Scope 'HPROF' '参照経路（参考）' @{ Program='app.CandA'; Candidate='app.CandA'; PathToRoot='ROOT -> app.CandA' })
    )
    $b6Model = Build-LogHeapReportModel -Rows $b6Rows
    $b6CandB = @($b6Model.PriorityCandidates | Where-Object { $_.Program -eq 'app.CandB' })[0]
    if ($b6CandB.ActionNote -like '*ROOT -> app.CandA*') { throw 'B6 failed: CandB inherited CandA PathToRoot' }

    # --- B9: JDK 8 dated/G1 GC log + Uptime-only ZIP anchor + Unsupported timestamp ---
    $jdk8Log = "2026-12-16T14:15:00.000+0900: 10.000: [GC pause (G1 Evacuation Pause) (young), 0.015 secs]`n   [Eden: 100.0M(100.0M)->0.0B(100.0M) Survivors: 10.0M->10.0M Heap: 200.0M(512.0M)->110.0M(512.0M)]`n2026-12-16T14:45:00.000+0900: 1810.000: [GC pause (G1 Evacuation Pause) (young), 0.012 secs]`n   [Eden: 100.0M(100.0M)->0.0B(100.0M) Survivors: 10.0M->10.0M Heap: 250.0M(512.0M)->160.0M(512.0M)]`n"
    $jdk8Ev = Clock-Read $jdk8Log
    if ($jdk8Ev.Windows.Count -ne 1 -or $jdk8Ev.Windows[0].LocalOffset -ne 540 -or $jdk8Ev.Windows[0].GcCount -ne 2 -or $jdk8Ev.Windows[0].FirstHeapAfterMb -ne 110.0 -or $jdk8Ev.Windows[0].LastHeapAfterMb -ne 160.0) {
        throw 'B9 failed: JDK 8 G1 dated GC log parsing failed'
    }
    $uptimeOnlyLog = "[1.000s][info][gc] GC(0) Pause Young (Normal) (G1 Evacuation Pause) 50M->20M(512M) 1.000ms`n[1801.000s][info][gc] GC(1) Pause Young (Normal) (G1 Evacuation Pause) 60M->30M(512M) 1.000ms`n"
    $anchorMs = [IO.MemoryStream]::new([Text.Encoding]::UTF8.GetBytes($uptimeOnlyLog))
    try {
        $anchorTicks = ([datetime]'2026-12-16 14:45:00').Ticks
        $upEv = [JMeterLogHeap.HeapGcClockEvidence]::Read($anchorMs, 1048576, $anchorTicks)
    } finally { $anchorMs.Dispose() }
    if ($upEv.Windows.Count -ne 1 -or -not $upEv.Windows[0].AnchoredFromZip -or $upEv.Windows[0].GcCount -ne 2) {
        throw 'B9 failed: uptime-only GC log ZIP anchor failed'
    }
    $unsupEv = Clock-Read "[info][gc] GC(0) Pause Young (Normal) 50M->20M(512M) 1.0ms`n"
    if (-not $unsupEv.SawUnsupportedTimestamp -or $unsupEv.Windows.Count -ne 0) {
        throw 'B9 failed: unsupported timestamp flag not set'
    }

    # --- I1: Overlapping GC logs must not double-sum GcCount ---
    $i1ForTask = [Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    $i1ForTask[$infKey] = @{ Windows = @($good.Windows[0], $good.Windows[0]); Incomplete = $false }
    $i1Model = Build-LogHeapReportModel @(Add-LogHeapGcConsistencyRows $i1ForTask)
    $i1Gc = @($i1Model.GcCrossChecks | Where-Object TaskId -eq 'inferred')[0]
    if ($i1Gc.GcStatusText -like '*4 回*' -or $i1Gc.GcStatusText -like '*4 行*') {
        throw ('I1 failed: overlapping GC windows summed counts: ' + $i1Gc.GcStatusText)
    }

    # --- R3: Evidence-strength-aware headings ---
    $r3Scope = [pscustomobject]@{ Service='intra-api'; Container='back'; TaskId='r3' }
    $r3CountOnly = Build-LogHeapReportModel -Rows @(
        (New-LogHeapDiagnosticRow $r3Scope 'ヒストグラム' '前後比較（取得元未照合）')
        (New-LogHeapDiagnosticRow $r3Scope '照合' 'GC照合: 一致')
        (New-LogHeapDiagnosticRow $r3Scope 'ヒストグラム' '増加候補' @{ Program='app.Tiny'; Candidate='app.Tiny'; DeltaCount=1; DeltaBytes=0 })
    )
    if ($r3CountOnly.OverviewItems[0][1] -like '*リークの疑い*' -or $r3CountOnly.OverviewItems[0][1] -notlike '*増加候補*') {
        throw ('R3 failed: count-only growth used leak heading: ' + $r3CountOnly.OverviewItems[0][1])
    }
    $r3Unverified = Build-LogHeapReportModel -Rows @(
        (New-LogHeapDiagnosticRow $r3Scope 'HPROF' '前後比較（取得元未照合）')
        (New-LogHeapDiagnosticRow $r3Scope '照合' 'GC照合: 要確認')
        (New-LogHeapDiagnosticRow $r3Scope 'HPROF' '増加候補' @{ Program='app.Ret'; Candidate='app.Ret'; RetainedDeltaBytes=8192 })
    )
    if ($r3Unverified.OverviewItems[0][1] -notlike '*要調査*' -or $r3Unverified.OverviewItems[0][1] -notlike '*時刻未確認*') {
        throw ('R3 failed: unverified retained growth heading missing 要調査/時刻未確認: ' + $r3Unverified.OverviewItems[0][1])
    }

    # --- R11: 16 active / 11 held truncation counts ---
    $r11Rows = [Collections.Generic.List[object]]::new()
    $r11OkScope = [pscustomobject]@{ Service='intra-api'; Container='back'; TaskId='r11ok' }
    $r11NgScope = [pscustomobject]@{ Service='intra-api'; Container='back'; TaskId='r11ng' }
    $r11Rows.Add((New-LogHeapDiagnosticRow $r11OkScope 'ヒストグラム' '前後比較（取得元未照合）'))
    $r11Rows.Add((New-LogHeapDiagnosticRow $r11OkScope '照合' 'GC照合: 一致'))
    for ($i = 1; $i -le 16; $i++) {
        $r11Rows.Add((New-LogHeapDiagnosticRow $r11OkScope 'ヒストグラム' '増加候補' @{ Program="app.Act$i"; Candidate="app.Act$i"; DeltaBytes=(1000 * $i) }))
    }
    $r11Rows.Add((New-LogHeapDiagnosticRow $r11NgScope 'ヒストグラム' '前後比較（取得元未照合）'))
    $r11Rows.Add((New-LogHeapDiagnosticRow $r11NgScope '照合' 'GC照合: 不一致'))
    for ($i = 1; $i -le 11; $i++) {
        $r11Rows.Add((New-LogHeapDiagnosticRow $r11NgScope 'ヒストグラム' '増加候補' @{ Program="app.Held$i"; Candidate="app.Held$i"; DeltaBytes=(1000 * $i) }))
    }
    $r11Model = Build-LogHeapReportModel -Rows $r11Rows.ToArray()
    if ($r11Model.ActiveProgramCount -ne 16 -or $r11Model.ShownActiveCount -ne 15 -or $r11Model.HeldProgramCount -ne 11 -or $r11Model.ShownHeldCount -ne 10) {
        throw "R11 failed: active=$($r11Model.ActiveProgramCount)/$($r11Model.ShownActiveCount), held=$($r11Model.HeldProgramCount)/$($r11Model.ShownHeldCount)"
    }
    # --- サイズの表示: ちょうど中間の値も、Windows PowerShell 5.1 と PowerShell 7 で同じく四捨五入する (101.25 KB・2.125 MB) ---
    $sizeTexts = @((Format-LogHeapBytes 103680), (Format-LogHeapShortBytes -2228224), (Format-LogHeapDeltaBytes 103680), (Format-LogHeapShortBytes 1023 -Signed), (Format-LogHeapMb 12.25)) -join ' | '
    if ($sizeTexts -cne '101.3 KB (103,680 B) | -2.13 MB | +101.3 KB (+103,680 B) | +1,023 B | 12.3') { throw "size format failed: $sizeTexts" }

    # --- Back-edge Static Retainer (HashMap <-> EntrySet.this$0), CopyOnWriteArrayList, ConcurrentHashMap + CounterCell ---
    $advStrings = @{
        1 = 'java/lang/Object'; 2 = 'app/MapOwner'; 3 = 'cache'; 4 = 'java/util/HashMap'; 5 = 'size'; 6 = 'entrySet'; 7 = 'payload'
        8 = 'java/util/HashMap$EntrySet'; 9 = 'this$0'
        10 = 'app/CowOwner'; 11 = 'cowList'; 12 = 'java/util/concurrent/CopyOnWriteArrayList'; 13 = 'array'; 14 = '[Ljava/lang/Object;'
        15 = 'app/ChmOwner'; 16 = 'chm'; 17 = 'java/util/concurrent/ConcurrentHashMap'; 18 = 'baseCount'; 19 = 'counterCells'
        20 = 'java/util/concurrent/ConcurrentHashMap$CounterCell'; 21 = 'value'; 22 = '[Ljava/util/concurrent/ConcurrentHashMap$CounterCell;'
        23 = 'app/SharedOwnerA'; 24 = 'app/SharedOwnerB'; 25 = 'sharedRef'
    }
    $advClasses = @(
        @{ ClassId = 100; NameId = 1 }, @{ ClassId = 101; NameId = 2 }, @{ ClassId = 102; NameId = 4 }, @{ ClassId = 103; NameId = 8 },
        @{ ClassId = 104; NameId = 10 }, @{ ClassId = 105; NameId = 12 }, @{ ClassId = 106; NameId = 14 },
        @{ ClassId = 107; NameId = 15 }, @{ ClassId = 108; NameId = 17 }, @{ ClassId = 109; NameId = 20 }, @{ ClassId = 110; NameId = 22 },
        @{ ClassId = 111; NameId = 23 }, @{ ClassId = 112; NameId = 24 }
    )
    function Build-Int64Data([int64]$Value) {
        $ms = [IO.MemoryStream]::new(); $bw = [IO.BinaryWriter]::new($ms)
        try {
            $b = [BitConverter]::GetBytes($Value)
            if ([BitConverter]::IsLittleEndian) { [Array]::Reverse($b) }
            $bw.Write($b)
            return ,$ms.ToArray()
        } finally { $bw.Dispose(); $ms.Dispose() }
    }
    $cowElems = [uint64[]]::new(600)
    $chmData = Join-ByteArrays @((Build-Int64Data 100L), (Build-FieldData @([uint64]2300)))
    $advParts = [Collections.Generic.List[object]]::new()
    foreach ($rid in 101, 104, 107, 111, 112) { $advParts.Add((Build-RootStickySub $rid)) }
    $advParts.Add((Build-ClassDumpSub -ClassId 100 -InstSize 0))
    $advParts.Add((Build-ClassDumpSub -ClassId 101 -SuperId 100 -InstSize 0 -Statics @(@{ NameId = 3; Type = 2; Val = 2000 })))
    $advParts.Add((Build-ClassDumpSub -ClassId 102 -SuperId 100 -InstSize 20 -InstFields @(@{ NameId = 5; Type = 10 }, @{ NameId = 6; Type = 2 }, @{ NameId = 7; Type = 2 })))
    $advParts.Add((Build-ClassDumpSub -ClassId 103 -SuperId 100 -InstSize 8 -InstFields @(@{ NameId = 9; Type = 2 })))
    $advParts.Add((Build-ClassDumpSub -ClassId 104 -SuperId 100 -InstSize 0 -Statics @(@{ NameId = 11; Type = 2; Val = 2100 })))
    $advParts.Add((Build-ClassDumpSub -ClassId 105 -SuperId 100 -InstSize 8 -InstFields @(@{ NameId = 13; Type = 2 })))
    $advParts.Add((Build-ClassDumpSub -ClassId 106 -SuperId 100 -InstSize 0))
    $advParts.Add((Build-ClassDumpSub -ClassId 107 -SuperId 100 -InstSize 0 -Statics @(@{ NameId = 16; Type = 2; Val = 2200 })))
    $advParts.Add((Build-ClassDumpSub -ClassId 108 -SuperId 100 -InstSize 16 -InstFields @(@{ NameId = 18; Type = 11 }, @{ NameId = 19; Type = 2 })))
    $advParts.Add((Build-ClassDumpSub -ClassId 109 -SuperId 100 -InstSize 8 -InstFields @(@{ NameId = 21; Type = 11 })))
    $advParts.Add((Build-ClassDumpSub -ClassId 110 -SuperId 100 -InstSize 0))
    $advParts.Add((Build-ClassDumpSub -ClassId 111 -SuperId 100 -InstSize 0 -Statics @(@{ NameId = 25; Type = 2; Val = 2400 })))
    $advParts.Add((Build-ClassDumpSub -ClassId 112 -SuperId 100 -InstSize 0 -Statics @(@{ NameId = 25; Type = 2; Val = 2400 })))
    # HashMap (2000) -> EntrySet (2001, with this$0 back-edge -> 2000) + payload byte[8192] (2002)
    $advParts.Add((Build-InstanceSub 2000 102 (Build-FieldData @([uint32]40, [uint64]2001, [uint64]2002))))
    $advParts.Add((Build-InstanceSub 2001 103 (Build-FieldData @([uint64]2000))))
    $advParts.Add((Build-PrimArraySub 2002 8192))
    # CopyOnWriteArrayList (2100) -> Object[600] (2101)
    $advParts.Add((Build-InstanceSub 2100 105 (Build-FieldData @([uint64]2101))))
    $advParts.Add((Build-ObjArraySub 2101 106 $cowElems))
    # ConcurrentHashMap (2200, baseCount=100) -> CounterCell[2] (2300) -> cells 2301 (250) + 2302 (300) = 650 total
    $advParts.Add((Build-InstanceSub 2200 108 $chmData))
    $advParts.Add((Build-ObjArraySub 2300 110 @([uint64]2301, [uint64]2302)))
    $advParts.Add((Build-InstanceSub 2301 109 (Build-Int64Data 250L)))
    $advParts.Add((Build-InstanceSub 2302 109 (Build-Int64Data 300L)))
    # Shared target (2400) referenced by BOTH SharedOwnerA and SharedOwnerB -> must NOT be attributed exclusively
    $advParts.Add((Build-PrimArraySub 2400 16384))
    $advPath = Join-Path $tmp 'adv_collections.hprof'
    [IO.File]::WriteAllBytes($advPath, (New-SyntheticHprof -Strings $advStrings -LoadClasses $advClasses -HeapSubRecords (Join-ByteArrays $advParts.ToArray())))
    $advDet = [JMeterLogHeap.PerfLeakAnalyzer]::AnalyzeHprof($advPath, [string[]]@(), 100000)
    $advStr = [JMeterLogHeap.PerfLeakAnalyzer]::AnalyzeHprof($advPath, [string[]]@(), 3)
    if (-not $advDet.Valid -or -not $advDet.IsDetailedGraph) { throw ('ADV detailed failed: ' + $advDet.Warning) }
    $mapRet = @($advDet.StaticRetainers | Where-Object { $_.Key -eq 'app.MapOwner.cache' })
    if ($mapRet.Count -ne 1 -or $mapRet[0].RetainedBytes -lt 8192 -or $mapRet[0].CollectionSize -ne 40) {
        throw ('ADV failed: HashMap with internal EntrySet.this$0 back-edge was not reported as exclusive static retainer: ' + ($advDet.StaticRetainers | ConvertTo-Json -Compress))
    }
    $sharedRet = @($advDet.StaticRetainers | Where-Object { $_.Key -like 'app.SharedOwner*' })
    if ($sharedRet.Count -ne 0) {
        throw ('ADV failed: externally shared static target was falsely attributed exclusively: ' + ($sharedRet | ConvertTo-Json -Compress))
    }
    foreach ($pairRes in @(@('detailed', $advDet), @('streaming', $advStr))) {
        $lbl = $pairRes[0]; $rObj = $pairRes[1]
        $cowCol = @($rObj.LargeCollections | Where-Object { $_.CollectionType -eq 'java.util.concurrent.CopyOnWriteArrayList' })
        if ($cowCol.Count -ne 1 -or $cowCol[0].ElementCount -ne 600) {
            throw ("ADV ($lbl) failed: CopyOnWriteArrayList element count wrong: " + ($cowCol | ConvertTo-Json -Compress))
        }
        $chmCol = @($rObj.LargeCollections | Where-Object { $_.CollectionType -eq 'java.util.concurrent.ConcurrentHashMap' })
        if ($chmCol.Count -ne 1 -or $chmCol[0].ElementCount -ne 650) {
            throw ("ADV ($lbl) failed: ConcurrentHashMap baseCount+CounterCells wrong: " + ($chmCol | ConvertTo-Json -Compress))
        }
    }

    # --- Hidden class /0x... normalization + mixed dated/uptime GC Incomplete + no-boot overlap merge + non-app static retainer filter ---
    $normHidden = [JMeterLogHeap.PerfLeakAnalyzer]::ExtractProgramName('com.example.Worker/0x0000000801234567')
    if ($normHidden -cne 'com.example.Worker') { throw "Hidden class normalization failed: $normHidden" }
    $mixedGc = Clock-Read ("[2026-12-16T14:00:00.000+0900][1.000s]$tail`n[2.000s]$tail")
    if (-not $mixedGc.Incomplete) { throw 'Mixed dated + uptime-only GC log must set Incomplete=$true' }
    $noBootA = [pscustomobject]@{ First = ([datetime]'2026-12-16 14:00:00').Ticks; Last = ([datetime]'2026-12-16 15:00:00').Ticks; Utc = $false; LocalOffset = 540; Boot = $null; AnchoredFromZip = $false; GcCount = 2; FullGcCount = 0; EvacFailCount = 0; FirstHeapAfterMb = 10.0; LastHeapAfterMb = 40.0; MinHeapAfterMb = 10.0; MaxHeapAfterMb = 40.0; HeapCapacityMb = 512.0 }
    $noBootB = [pscustomobject]@{ First = ([datetime]'2026-12-16 14:10:00').Ticks; Last = ([datetime]'2026-12-16 14:40:00').Ticks; Utc = $false; LocalOffset = 540; Boot = $null; AnchoredFromZip = $false; GcCount = 2; FullGcCount = 0; EvacFailCount = 0; FirstHeapAfterMb = 20.0; LastHeapAfterMb = 25.0; MinHeapAfterMb = 20.0; MaxHeapAfterMb = 25.0; HeapCapacityMb = 512.0 }
    $mergedNoBoot = @(Join-LogHeapGcWindows @($noBootA, $noBootB))
    if ($mergedNoBoot.Count -ne 1 -or -not $mergedNoBoot[0].Overlap -or $mergedNoBoot[0].LastHeapAfterMb -ne 40.0) {
        throw ('No-boot overlapping GC window merge failed: ' + ($mergedNoBoot | ConvertTo-Json -Compress))
    }
    $jdkScope = [pscustomobject]@{ Service='intra-api'; Container='back'; TaskId='jdkret' }
    $jdkModel = Build-LogHeapReportModel -Rows @(
        (New-LogHeapDiagnosticRow $jdkScope 'HPROF' '前後比較（取得元未照合）')
        (New-LogHeapDiagnosticRow $jdkScope '照合' 'GC照合: 一致')
        (New-LogHeapDiagnosticRow $jdkScope 'HPROF' 'Static 保持元（参考）' @{ Origin='JDK / 配列'; Program='java.lang.System'; Candidate='java.lang.System.props'; RetainedDeltaBytes=65536 })
    )
    if ($jdkModel.ActiveProgramCount -ne 0) {
        throw ('Non-app JDK static retainer was wrongly ranked as active app candidate: ' + ($jdkModel.PriorityCandidates | ConvertTo-Json -Compress))
    }

    'HeapLeakAnalysis extended regression tests (B1-B10, I1/I3, P3, R3/R11, ADV) OK'
} finally { Remove-Item -LiteralPath $tmp -Recurse -Force }
