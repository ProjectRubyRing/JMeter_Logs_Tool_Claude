# ZIP 内の採取ファイルだけを、メモリ内または専用の一時フォルダーへ展開する。
# ログ解析のチェックポイントや Excel にヒープの実データは書かない。
function New-LogHeapPrivateDirectory {
    $path = [IO.Path]::Combine([IO.Path]::GetTempPath(), 'jmeter-heap-' + [guid]::NewGuid().ToString('N'))
    if ([Environment]::OSVersion.Platform -eq [PlatformID]::Win32NT) {
        $account = [Security.Principal.WindowsIdentity]::GetCurrent()
        try {
            $acl = New-Object Security.AccessControl.DirectorySecurity
            $acl.SetAccessRuleProtection($true, $false)
            $rule = [Security.AccessControl.FileSystemAccessRule]::new(
                $account.User, [Security.AccessControl.FileSystemRights]::FullControl,
                [Security.AccessControl.InheritanceFlags]'ContainerInherit, ObjectInherit',
                [Security.AccessControl.PropagationFlags]::None,
                [Security.AccessControl.AccessControlType]::Allow)
            $acl.AddAccessRule($rule)
            if ($PSVersionTable.PSEdition -eq 'Desktop') {
                [void][IO.Directory]::CreateDirectory($path, $acl)
            } else {
                [void][IO.FileSystemAclExtensions]::CreateDirectory($acl, $path)
            }
        } finally { $account.Dispose() }
    } else {
        $mkdir = (Get-Command mkdir -CommandType Application -ErrorAction Stop | Select-Object -First 1).Source
        & $mkdir -m 700 -- $path
        if ($LASTEXITCODE -ne 0) { throw 'ヒープ診断用の非公開作業フォルダーを作成できません。' }
    }
    return $path
}

function Copy-LogHeapEntry {
    param($Entry, [string]$Destination, [byte[]]$Buffer, [byte[]]$Content)
    $inputStream = $null; $outputStream = $null
    try {
        $inputStream = $Entry.Open()
        if ($null -ne $Content) {
            $pos = 0
            while ($pos -lt $Content.Length) {
                $n = $inputStream.Read($Content, $pos, $Content.Length - $pos)
                if ($n -eq 0) { throw 'ZIP の採取ファイルが途中で切れています。' }
                $pos += $n
            }
            if ($inputStream.ReadByte() -ne -1) { throw 'ZIP の採取ファイルの展開サイズが目録を超えました。' }
            return
        }
        $outputStream = [IO.FileStream]::new($Destination, [IO.FileMode]::CreateNew,
            [IO.FileAccess]::Write, [IO.FileShare]::None, $Buffer.Length, [IO.FileOptions]::SequentialScan)
        $length = [long]$Entry.Length
        $done = 0L
        while (($n = $inputStream.Read($Buffer, 0, $Buffer.Length)) -gt 0) {
            if ($n -gt $length - $done) { throw 'ZIP の採取ファイルの展開サイズが目録を超えました。' }
            $outputStream.Write($Buffer, 0, $n)
            $done += $n
        }
        if ($done -ne $length) { throw 'ZIP の採取ファイルの展開サイズが目録と異なります。' }
    } finally {
        if ($null -ne $outputStream) { $outputStream.Dispose() }
        if ($null -ne $inputStream) { $inputStream.Dispose() }
    }
}

function Invoke-LogHeapArchiveAnalysis {
    param(
        [AllowEmptyCollection()][object[]]$Entries,
        [AllowEmptyCollection()][object[]]$GcEntries = @(),
        $PreReadGcByEntry = $null,
        [switch]$DeferGcConsistency
    )
    if ($Entries.Length -eq 0) { return }
    # GC 照合用に、タスクごとの採取時刻の記録をこの実行分だけに初期化する
    $script:LogHeapCaptureTimes = [Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    $byCapture = $Entries | Group-Object -CaseSensitive -Property {
        $_.Service.ToLowerInvariant() + "`t" + $_.Log.Container.ToLowerInvariant() + "`t" + $_.Log.Task + "`t" + $(if ($_.Log.Name -match '(?i)\.hprof(?:\.gz)?$') { 'HPROF' } else { 'ヒストグラム' })
    }
    $buf = $null
    foreach ($g in $byCapture) {
        $head = $g.Group[0]
        $id = [pscustomobject]@{ Service = $head.Service; Container = $head.Log.Container; TaskId = $head.Log.Task }
        $kind = if ($head.Log.Name -match '(?i)\.hprof(?:\.gz)?$') { 'HPROF' } else { 'ヒストグラム' }
        $source = ($g.Group | Select-Object -First 16 | ForEach-Object { $_.Log.ZipPath }) -join ' / '
        $reason = ''
        if ($g.Count -gt 16) { $reason = '同じ対象・種類の採取候補が16件を超えています。試験ごとにファイルを分けてください。' }
        elseif (@($g.Group | Group-Object -Property { $_.Log.ZipPath } | Where-Object Count -gt 1).Count -gt 0) {
            $reason = 'ZIP 内に同じ名前のエントリーが複数あります。意図した採取ファイルを選び直してください。'
        }
        else {
            $limit = if ($kind -eq 'HPROF') { 12GB } else { 64MB }
            $total = 0L
            foreach ($f in $g.Group) {
                if ($f.Log.Size -le 0 -or $f.Log.Size -gt $limit) {
                    $reason = '空または展開上限を超える採取ファイルのため比較できません。HPROF は 12 GiB、ヒストグラムは 64 MiB が各ファイルの上限です。'
                    break
                }
                $total += [long]$f.Log.Size
            }
            if ($total -gt 24GB) { $reason = '同じ対象・種類の展開合計が 24 GiB を超えています。採取ファイルを試験ごとに分けてください。' }
        }
        if ($reason) {
            Set-LogHeapCapturePair $id $kind $null $null $reason
            New-LogHeapDiagnosticRow $id $kind '比較不可' @{ SourceFile = $source; Detail = $reason }
            continue
        }
        $tmp = $null
        $staged = [Collections.Generic.List[object]]::new()
        $stageDone = $false
        try {
            # 同一タスク・種類の合計で制限し、小さい組はディスクに残さず解析する。
            $inMemory = $total -le 16MB
            if (-not $inMemory) {
                $tmp = New-LogHeapPrivateDirectory
                $availBytes = $null
                try {
                    if ([Environment]::OSVersion.Platform -eq [PlatformID]::Win32NT) {
                        $root = [IO.Path]::GetPathRoot($tmp)
                        if ($root -and -not $root.StartsWith('\\', [StringComparison]::Ordinal)) {
                            $disk = [IO.DriveInfo]::new($root)
                            if ($disk.IsReady) { $availBytes = [long]$disk.AvailableFreeSpace }
                        }
                    } else {
                        $bestLen = -1
                        foreach ($drv in [IO.DriveInfo]::GetDrives()) {
                            $r = $drv.RootDirectory.FullName
                            if ($r -and $tmp.StartsWith($r, [StringComparison]::Ordinal) -and $r.Length -gt $bestLen -and $drv.IsReady) {
                                $bestLen = $r.Length
                                $availBytes = [long]$drv.AvailableFreeSpace
                            }
                        }
                    }
                } catch { $availBytes = $null }
                if ($null -ne $availBytes -and $total -gt $availBytes - 128MB) {
                    throw '採取ファイルを展開する一時ディスクの空き容量が不足しています。'
                }
                if ($null -eq $buf) { $buf = [byte[]]::new(1MB) }
            }
            foreach ($f in $g.Group) {
                $local = ''; $content = $null
                if ($inMemory) { $content = [byte[]]::new([int]$f.Log.Size) }
                else {
                    $ext = if ($f.Log.Name -match '(?i)\.hprof\.gz$') { '.hprof.gz' } elseif ($kind -eq 'HPROF') { '.hprof' } else { '.txt' }
                    $local = Join-Path $tmp ([string]$staged.Count + $ext)
                }
                $staged.Add([pscustomobject]@{
                    Path = $local; Content = $content; Name = $f.Log.Name; Source = $f.Log.ZipPath
                    Service = $f.Service; Container = $f.Log.Container; TaskId = $f.Log.Task
                })
                Copy-LogHeapEntry $f.Entry $local $buf $content
            }
            $stageDone = $true
            Invoke-LogHeapLeakAnalysis -Files $staged.ToArray()
        } catch {
            $errIssue = if ($stageDone) { '採取ファイルを解析できません。' } else { '採取ファイルを展開できません。' }
            Set-LogHeapCapturePair $id $kind $null $null $errIssue
            New-LogHeapDiagnosticRow $id $kind '読込不可' @{ SourceFile = $source; Detail = ('ヒープ診断を完了できません: ' + $_.Exception.GetBaseException().Message) }
        } finally {
            foreach ($capture in $staged) {
                if ($null -ne $capture.Content) { [Array]::Clear($capture.Content, 0, $capture.Content.Length) }
            }
            if ($null -ne $tmp) {
                try { [IO.Directory]::Delete($tmp, $true) }
                catch { Write-Warning ('採取ファイルの一時フォルダーを削除できません。手動で削除してください: ' + $tmp) }
            }
        }
    }
    if ($null -ne $buf) { [Array]::Clear($buf, 0, $buf.Length) }
    if ($DeferGcConsistency) { return }
    # Use the original archived GC lines (or pre-read evidence from Stage 2/3), independent of display filters.
    $gcClock = Read-LogHeapGcWindows -GcEntries $GcEntries -PreReadGcByEntry $PreReadGcByEntry
    Add-LogHeapGcConsistencyRows -WindowsByTask $gcClock
}

function Read-LogHeapGcWindows {
    param(
        [AllowEmptyCollection()][object[]]$GcEntries,
        $PreReadGcByEntry = $null
    )
    $map = [Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    if ($null -eq $script:LogHeapCaptureTimes -or $script:LogHeapCaptureTimes.Count -eq 0 -or $null -eq $GcEntries -or $GcEntries.Count -eq 0) { return ,$map }
    if (-not ('JMeterLogHeap.HeapGcClockEvidence' -as [type])) {
        if (Get-Command Initialize-LogHeapAnalyzer -ErrorAction SilentlyContinue) { Initialize-LogHeapAnalyzer }
    }
    if (-not ('JMeterLogHeap.HeapGcClockEvidence' -as [type])) { return ,$map }
    $total = 0L
    foreach ($file in $GcEntries) {
        $key = Get-LogHeapGcKey $file.Service $file.Container $file.Task
        if (-not $script:LogHeapCaptureTimes.ContainsKey($key)) { continue }
        if (-not $map.ContainsKey($key)) {
            $map[$key] = [pscustomobject]@{
                Windows = [Collections.Generic.List[object]]::new(); Chars = 0L; Incomplete = $false; Files = 0
                SawUnsupportedTimestamp = $false; SawUptimeOnlyGc = $false
            }
        }
        $task = $map[$key]
        $task.Files++
        $limit = [Math]::Min(64MB, [Math]::Min(128MB - $task.Chars, 512MB - $total))
        if ($task.Files -gt 32 -or $task.Windows.Count -ge 256 -or $limit -le 0) { $task.Incomplete = $true; continue }
        $evidence = $null
        if ($null -ne $PreReadGcByEntry -and $PreReadGcByEntry.ContainsKey($file.Entry)) {
            $pre = $PreReadGcByEntry[$file.Entry]
            # 残り上限を超えた場合は下で上限まで読み直す。
            if ($null -ne $pre -and $pre.Chars -le $limit) { $evidence = $pre }
        }
        if ($null -eq $evidence) {
            $raw = $null; $bufStream = $null; $stream = $null
            try {
                $raw = $file.Entry.Open()
                $stream = $raw
                if ($file.ZipPath.EndsWith('.gz',[StringComparison]::OrdinalIgnoreCase)) {
                    # PS 5.1 (.NET Framework) の GZipStream はマルチメンバー gzip の 2 メンバー目以降を読み捨てるため MultiMemberGzipStream を使う
                    if ($PSVersionTable.PSVersion.Major -lt 6 -and $file.Entry.Length -le 32MB) {
                        $bufStream = New-Object System.IO.MemoryStream
                        $raw.CopyTo($bufStream)
                        $bufStream.Position = 0
                        $stream = [JMeterLogHeap.PerfLeakAnalyzer]::OpenGzipStream($bufStream, $true)
                    } else {
                        $stream = [IO.Compression.GZipStream]::new($raw,[IO.Compression.CompressionMode]::Decompress,$true)
                    }
                }
                $anchorTicks = 0L
                if ($null -ne $file.Entry) {
                    try { $anchorTicks = [long]$file.Entry.LastWriteTime.DateTime.Ticks } catch { $anchorTicks = 0L }
                }
                $evidence = [JMeterLogHeap.HeapGcClockEvidence]::Read($stream, [long]$limit, $anchorTicks)
            } catch {
                $task.Incomplete = $true
                # A failed decode may already have consumed up to its limit.
                $task.Chars += $limit; $total += $limit
                continue
            } finally {
                if ($null -ne $stream -and -not [object]::ReferenceEquals($stream,$raw) -and -not [object]::ReferenceEquals($stream,$bufStream)) { $stream.Dispose() }
                if ($null -ne $bufStream) { $bufStream.Dispose() }
                if ($null -ne $raw) { $raw.Dispose() }
            }
        }
        $task.Chars += [long]$evidence.Chars; $total += [long]$evidence.Chars
        if ($evidence.Incomplete) { $task.Incomplete = $true }
        if ($evidence.SawUnsupportedTimestamp) { $task.SawUnsupportedTimestamp = $true }
        if ($evidence.SawUptimeOnlyGc) { $task.SawUptimeOnlyGc = $true }
        foreach ($w in $evidence.Windows) {
            if ($task.Windows.Count -ge 256) { $task.Incomplete = $true; break }
            $task.Windows.Add($w)
        }
    }
    return ,$map
}
