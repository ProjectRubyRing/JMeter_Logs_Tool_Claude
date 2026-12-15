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
    'HeapLeakAnalysis engine tests OK'

    # GC consistency: capture timestamps vs the same task's gc.log window.
    $script:GcJvms = [Collections.Generic.List[object]]::new()
    $script:GcJvms.Add(@{ Container = 'back'; Service = 'intra-api'; Task = 'one'
        Events = @([pscustomobject]@{ Ticks = ([datetime]'2026-12-16 13:00:00').Ticks }, [pscustomobject]@{ Ticks = ([datetime]'2026-12-16 16:00:00').Ticks }) })
    $script:LogHeapCaptureTimes = [Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    $capKinds = @{ 'ヒストグラム' = @{
        before = [pscustomobject]@{ FileName = 'heap_histogram_before_20261216_140000.txt'; NameStamp = [datetime]'2026-12-16 14:00:00'; HeaderStamp = $null }
        after  = [pscustomobject]@{ FileName = 'heap_histogram_after_20261216_150000.txt';  NameStamp = [datetime]'2026-12-16 15:00:00'; HeaderStamp = $null } } }
    $script:LogHeapCaptureTimes[('intra-api' + "`t" + 'back' + "`t" + 'one')] =
        [pscustomobject]@{ Service = 'intra-api'; Container = 'back'; TaskId = 'one'; Kinds = $capKinds }
    $script:LogHeapCaptureTimes[('intra-api' + "`t" + 'back' + "`t" + 'nogc')] =
        [pscustomobject]@{ Service = 'intra-api'; Container = 'back'; TaskId = 'nogc'; Kinds = $capKinds }
    $gcRows = @(Add-LogHeapGcConsistencyRows)
    $matchRow = @($gcRows | Where-Object { $_.TaskId -eq 'one' })
    if ($matchRow.Count -ne 1 -or $matchRow[0].Status -ne 'GC照合: 一致') { throw ('GC consistency (match) failed: ' + ($gcRows | ConvertTo-Json -Compress)) }
    $noGcRow = @($gcRows | Where-Object { $_.TaskId -eq 'nogc' })
    if ($noGcRow.Count -ne 1 -or $noGcRow[0].Status -ne 'GC照合: 照合不可') { throw 'GC consistency (no gc.log) failed' }
    $capKinds['ヒストグラム'].after.NameStamp = [datetime]'2026-12-16 12:30:00'
    $gcRows2 = @(Add-LogHeapGcConsistencyRows)
    $badRow = @($gcRows2 | Where-Object { $_.TaskId -eq 'one' })
    if ($badRow.Count -ne 1 -or $badRow[0].Status -ne 'GC照合: 不一致') { throw 'GC consistency (order violation) failed' }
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
                if ($entry.FullName -notmatch '^xl/(?:workbook.xml|worksheets/sheet[0-9]+.xml)$') { continue }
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
    $data = @($table.worksheet.sheetData.row | Where-Object { [int]$_.GetAttribute('r') -ge 5 })
    $delta = $null; $retained = $null
    foreach ($rr in $data) {
        $cells = @{}
        foreach ($cell in $rr.c) { $cells[$cell.GetAttribute('r') -replace '[0-9]+$',''] = $cell.InnerText }
        if ($cells['B'] -eq 'front' -or $cells['C'] -in @('unsafe','noise')) { throw 'Incorrect container/path filter.' }
        if ($cells['C'] -eq 'one' -and $cells['D'] -eq 'ヒストグラム' -and $cells['F'] -eq 'com.example.Cache') {
            $delta = [long]$cells['N']
            if ($cells['P'] -ne 'com/example/Cache.class / com/example/Cache.java') { throw 'Missing class/source path hint.' }
        }
        if ($cells['C'] -eq 'one' -and $cells['D'] -eq 'HPROF' -and $cells['E'] -like 'Static 保持元*' -and $cells['F'] -like '*fixture.RootHolder.payloadA*') {
            $retained = [long]$cells['O']
        }
    }
    if ($delta -ne 1000 -or $retained -ne 31744) { throw ("Wrong Excel measurements: histogram=$delta; static=$retained. Sheet=" + ($data | ForEach-Object { $_.InnerText }) -join " | ") }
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
    'HeapLeakAnalysis ZIP/XLSX tests OK'
} finally { Remove-Item -LiteralPath $tmp -Recurse -Force }
