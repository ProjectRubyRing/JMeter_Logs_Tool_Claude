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
        if ($mode -eq 'heapleak') {
            $wb = [xml]$rbook['xl/workbook.xml']
            if (@($wb.workbook.sheets.sheet).Count -ne 1) { throw 'Heap-only GC evidence must not enable GC worksheets' }
        }
    }
    'HeapLeakAnalysis ZIP/XLSX tests OK'
} finally { Remove-Item -LiteralPath $tmp -Recurse -Force }
