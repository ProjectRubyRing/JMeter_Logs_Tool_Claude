# ZIP 内の採取ファイルだけを、一時的な専用フォルダーへ展開する。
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
    param($Entry, [string]$Destination, [byte[]]$Buffer)
    $inputStream = $null; $outputStream = $null
    try {
        $inputStream = $Entry.Open()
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
    param([AllowEmptyCollection()][object[]]$Entries)
    if ($Entries.Length -eq 0) { return }
    # GC 照合用に、タスクごとの採取時刻の記録をこの実行分だけに初期化する
    $script:LogHeapCaptureTimes = [Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    $byCapture = $Entries | Group-Object -CaseSensitive -Property {
        $_.Service + "`t" + $_.Log.Container + "`t" + $_.Log.Task + "`t" + $(if ($_.Log.Name -match '(?i)\.hprof(?:\.gz)?$') { 'HPROF' } else { 'ヒストグラム' })
    }
    $buf = New-Object byte[] 1048576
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
            New-LogHeapDiagnosticRow $id $kind '比較不可' @{ SourceFile = $source; Detail = $reason }
            continue
        }
        $tmp = $null
        try {
            $tmp = New-LogHeapPrivateDirectory
            $disk = [IO.DriveInfo]::new([IO.Path]::GetPathRoot($tmp))
            if ($disk.IsReady -and $total -gt $disk.AvailableFreeSpace - 128MB) {
                throw '採取ファイルを展開する一時ディスクの空き容量が不足しています。'
            }
            $staged = [Collections.Generic.List[object]]::new()
            foreach ($f in $g.Group) {
                $ext = if ($f.Log.Name -match '(?i)\.hprof\.gz$') { '.hprof.gz' } elseif ($kind -eq 'HPROF') { '.hprof' } else { '.txt' }
                $local = Join-Path $tmp ([string]$staged.Count + $ext)
                Copy-LogHeapEntry $f.Entry $local $buf
                $staged.Add([pscustomobject]@{
                    Path = $local; Name = $f.Log.Name; Source = $f.Log.ZipPath
                    Service = $f.Service; Container = $f.Log.Container; TaskId = $f.Log.Task
                })
            }
            Invoke-LogHeapLeakAnalysis -Files $staged.ToArray()
        } catch {
            New-LogHeapDiagnosticRow $id $kind '読込不可' @{ SourceFile = $source; Detail = ('ヒープ診断を完了できません: ' + $_.Exception.GetBaseException().Message) }
        } finally {
            if ($null -ne $tmp) {
                try { [IO.Directory]::Delete($tmp, $true) }
                catch { Write-Warning ('採取ファイルの一時フォルダーを削除できません。手動で削除してください: ' + $tmp) }
            }
        }
    }
    # 全対象の解析が終わった時点で、採取時刻と gc.log の記録期間の照合行を追加する
    if (Get-Command Add-LogHeapGcConsistencyRows -ErrorAction SilentlyContinue) { Add-LogHeapGcConsistencyRows }
}
