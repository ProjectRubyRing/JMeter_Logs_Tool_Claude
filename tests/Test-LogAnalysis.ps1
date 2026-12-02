#Requires -Version 5.1
# 実際の ZIP を CLI に渡し、生成された xlsx のセルを元ログと照合する。
Set-StrictMode -Version 3.0
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$toolRoot = Split-Path -Parent $PSScriptRoot
$analyzer = Join-Path $toolRoot 'Invoke-LogAnalysis.ps1'
. (Join-Path $toolRoot 'LogArchive.ps1')

function New-LogZip($Path, $Entries) {
    $zip = [IO.Compression.ZipFile]::Open($Path, [IO.Compression.ZipArchiveMode]::Create)
    try {
        foreach ($name in $Entries.Keys) {
            $entry = $zip.CreateEntry($name)
            $entry.LastWriteTime = [datetimeoffset]::new(2026, 11, 11, 10, 20, 0, [timespan]::Zero)
            $stream = $entry.Open()
            if ($Entries[$name] -is [byte[]]) {
                try { $stream.Write($Entries[$name], 0, $Entries[$name].Length) } finally { $stream.Dispose() }
                continue
            }
            if ($name.EndsWith('.gz')) {
                $stream = [IO.Compression.GzipStream]::new($stream, [IO.Compression.CompressionMode]::Compress)
            }
            $writer = [IO.StreamWriter]::new($stream, [Text.UTF8Encoding]::new($false))
            try { $writer.Write($Entries[$name]) } finally { $writer.Dispose() }
        }
    }
    finally { $zip.Dispose() }
}

function Read-Report($Path) {
    $zip = [IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $parts = @{}
        foreach ($entry in $zip.Entries) {
            $stream = $entry.Open()
            try {
                $xml = [xml]::new()
                $xml.Load($stream)
                $parts[$entry.FullName] = $xml
            }
            finally { $stream.Dispose() }
        }
        $sheets = @{}
        foreach ($sheet in $parts['xl/workbook.xml'].workbook.sheets.sheet) {
            $id = $sheet.GetAttribute('sheetId')
            $sheets[$sheet.GetAttribute('name')] = $parts["xl/worksheets/sheet$id.xml"].worksheet.sheetData
        }
        return $sheets
    }
    finally { $zip.Dispose() }
}

function Get-TableRow($Sheet, [int]$Number = 5) {
    $record = @{}
    $headers = @{}
    foreach ($cell in ($Sheet.row | Where-Object r -eq 4).c) {
        $headers[($cell.r -replace '\d+$')] = $cell.InnerText.Replace("`n", '')
    }
    foreach ($cell in ($Sheet.row | Where-Object r -eq $Number).c) {
        $record[$headers[($cell.r -replace '\d+$')]] = $cell.InnerText
    }
    return $record
}

function Get-TableCellStyles($Sheet, [int]$Number = 5) {
    $styles = @{}
    $headers = @{}
    foreach ($cell in ($Sheet.row | Where-Object r -eq 4).c) {
        $headers[($cell.r -replace '\d+$')] = $cell.InnerText.Replace("`n", '')
    }
    foreach ($cell in ($Sheet.row | Where-Object r -eq $Number).c) {
        $styles[$headers[($cell.r -replace '\d+$')]] = $cell.GetAttribute('s')
    }
    return $styles
}

function Get-HeaderCellStyles($Sheet) {
    $styles = @{}
    foreach ($cell in ($Sheet.row | Where-Object r -eq 4).c) {
        $styles[$cell.InnerText.Replace("`n", '')] = $cell.GetAttribute('s')
    }
    return $styles
}

function Get-TableRows($Sheet) {
    $headers = @{}
    foreach ($cell in ($Sheet.row | Where-Object r -eq 4).c) {
        $headers[($cell.r -replace '\d+$')] = $cell.InnerText.Replace("`n", '')
    }
    $list = [Collections.Generic.List[object]]::new()
    foreach ($row in ($Sheet.row | Where-Object { [int]$_.r -gt 4 })) {
        $record = @{}
        foreach ($cell in $row.c) {
            $record[$headers[($cell.r -replace '\d+$')]] = $cell.InnerText
        }
        $list.Add($record)
    }
    return , $list.ToArray()
}

function Test-HttpSummary($Summary) {
    $section = $Summary.row | Where-Object { $_.FirstChild.InnerText -eq '■ accesslog の HTTP 応答状況' }
    $row = $section.NextSibling.NextSibling
    $seen = @{}
    while ($row.FirstChild.InnerText -ne 'HTTP 合計') {
        $seen[$row.c[1].InnerText] = $row
        $row = $row.NextSibling
    }
    Assert-Equal '6,3,1,1,3' (($seen.api.c[2..6] | ForEach-Object InnerText) -join ',') 'api の HTTP 内訳'
    Assert-Equal 66.67 ([math]::Round([double]$seen.api.c[7].InnerText, 2)) 'api の HTTP エラー率'
    Assert-Equal '' $seen.jobs.c[7].InnerText '判定可能な HTTP 応答がない場合の率'
    Assert-Equal '8,4,1,1,4,50' (($row.c[2..7] | ForEach-Object InnerText) -join ',') 'HTTP 全体の件数と加重した率'
}

function Get-SheetRows($Sheet) {
    # 行ごとの @{ 列名 (A, B, …) → セルの文字列 } (行の順)
    $rows = [Collections.Generic.List[object]]::new()
    foreach ($row in $Sheet.row) {
        $cells = @{}
        foreach ($cell in $row.c) { $cells[($cell.r -replace '\d+$')] = $cell.InnerText }
        $rows.Add($cells)
    }
    return , $rows
}

function Assert-Fails([scriptblock]$Action, [string]$MessagePart) {
    try { & $Action | Out-Null }
    catch {
        if ($_.Exception.Message -notlike ('*' + $MessagePart + '*')) { throw }
        return
    }
    throw "想定したエラーが発生しませんでした ($MessagePart)"
}

function Assert-Equal($Expected, $Actual, [string]$Label) {
    if ($Expected -cne $Actual) { throw "$Label (期待値 [$Expected], 実際 [$Actual])" }
}

$tempRoot = [IO.Path]::GetTempPath()
$caseDir = Join-Path $tempRoot ('LogAnalysis-Test-' + [guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($caseDir)
try {
    $zipPath = Join-Path $caseDir 'logs.zip'
    $report = Join-Path $caseDir 'report.xlsx'
    $work = Join-Path $caseDir 'work'
    New-LogZip $zipPath ([ordered]@{
        'front/logs/api/app.log.gz' = @'
2026-11-11 10:00:12,300 INFO [app] (t) SQL: select id from items where id = ?, 12
2026-11-11 10:00:13,100 WARN [app] (t) warning
2026-11-11 10:00:14,100 ERROR [app] (t) first error
2026-11-11 10:00:15,100 ERROR [app] (t) second error
2026-11-11 09:30:12,345 INFO [app] (t) earliest timestamp arrives late
2026-11-11 10:20:34,567 INFO [app] (t) latest timestamp arrives early
2026-11-11 10:00:16,100 INFO [app] (t) SQL: select 1
2026-11-11 10:00:17,100 INFO [app] (t) SQL: select 'a;  b' from items -- explanation
where enabled = 1
2026-11-11 10:00:18,100 INFO [app] (t) SQL: select id from items where id = ? order by a, b
2026-11-11 10:00:19,100 INFO [app] (t) SQL: create table audit_log (id integer)
'@
        'front/logs/api/accesslog.log' = @'
2026-11-11 10:00:00 INFO [access] <log><status>200</status></log>
2026-11-11 10:00:01 INFO [access] <log><response>
<statusCode>404</statusCode></response></log>
2026-11-11 10:00:02 INFO [access] <log><response status="503"/></log>
2026-11-11 10:00:03 INFO [access] <log><request><status>500</status></request></log>
2026-11-11 10:00:04 INFO [access] <log><status>200</status><httpStatus>503</httpStatus></log>
2026-11-11 10:00:05 INFO [access] <log><status>200</status><unfinished></log>
'@
        'back/logs/jobs/accesslog.log' = '2026-11-11 10:01:00 INFO [access] <log><status>-</status></log>'
        'back\logs\edge\accesslog.log' = '2026-11-11 10:00:00 INFO [access] <accessLog httpStatusCode="302"/>'
        'front/logs/api/mid/task/image.png' = [byte[]](1, 2)
        'front/logs/api/nested/other.log' = 'search only'
        'front/logs/api/tracelog.log' = '2026-11-11 10:01:00 INFO [auth] ApiAuthInterceptor RequestHeaders'
        'front/logs/api/mid/task/server.log' = @'
2026-11-11 10:02:00,001 ERROR [stderr] (t) java.lang.IllegalStateException: failed
2026-11-11 10:02:00,002 ERROR [stderr] (t)     at sample.Service.run(Service.java:2)
'@
        'front/logs/api/mid/task/gc.log' = @'
[2026-11-11T10:00:00.000+0900][0.000s][info][gc] Using G1
[2026-11-11T10:00:01.000+0900][1.000s][info][gc] GC(1) Pause Young (Normal) (G1 Evacuation Pause) 80M->64M(100M) 6000.0ms
[2026-11-11T10:10:01.000+0900][601.000s][info][gc] GC(2) Pause Young (Normal) (G1 Evacuation Pause) 95M->75M(100M) 12.0ms
'@
        'front/logs/api/mid/task/perf/perf.log' = '2026-11-11 10:05:00 ERROR excluded NEEDLE'
        'extra/other.log' = @'
{"level":"INFO","timestamp":"2026-11-11T10:07:08.125","message":"header"}
continuation NEEDLE
'@
    })
    $params = @{ ZipPath = $zipPath; OutputPath = $report; WorkPath = $work; GcLog = $true
        SearchText = 'NEEDLE'; MaxDetailRows = 1; MaxAccessRows = 1; KeepWork = $true; PassThru = $true }
    $inventory = Get-ZipLogInventory $zipPath
    Assert-Equal 5 $inventory.Containers.front 'GUI の front ファイル数'
    Assert-Equal 2 $inventory.Containers.back 'GUI の back ファイル数'
    Assert-Equal 1 ($inventory.Services | Where-Object { $_.Name -eq 'api' }).gc_front 'GUI の GC ファイル数'
    Assert-Equal 1 $inventory.Excluded 'GUI の除外数'
    [void][IO.Directory]::CreateDirectory($work)
    $unrelated = Join-Path $work 'training.ckpt'
    [IO.File]::WriteAllText($unrelated, 'preserve')
    $file = & $analyzer @params
    Assert-Equal $report $file.FullName 'PassThru'
    $sheets = Read-Report $report
    $apTotal = ($sheets['サマリー'].row | Where-Object { $_.FirstChild.InnerText -eq '合計' }).c
    Assert-Equal '2' $apTotal[2].InnerText 'AP エラー全件'
    Assert-Equal '1' $apTotal[3].InnerText 'AP 警告'
    Assert-Equal '1' $apTotal[4].InnerText 'MW エラーのマージ'
    Assert-Equal '2' (Get-TableRow $sheets['MW_エラー一覧(マージ後)'])['まとめた行数'] 'マージ元の行数'
    Assert-Equal 1 @($sheets['accesslog一覧'].row | Where-Object { [int]$_.r -gt 4 }).Count 'accesslog の明細上限'
    Assert-Equal '置換済' (Get-TableRow $sheets['SQL一覧'])['パラメーター(?) の置換'] 'SQL のバインド'
    Assert-Equal 'RequestHeaders' (Get-TableRow $sheets['tracelog抽出'])['抽出区分'] 'tracelog'
    Test-HttpSummary $sheets['サマリー']
    $sqlTextHeader = 'SQL クエリ (パラメーター ? を実値に置き換えた、そのまま実行できる形式)'
    Assert-Equal 'select 1' (Get-TableRow $sheets['SQL一覧'] 6)[$sqlTextHeader] '短い SQL'
    Assert-Equal "select 'a;  b' from items /* explanation */ where enabled = 1" (Get-TableRow $sheets['SQL一覧'] 7)[$sqlTextHeader] 'リテラル内の区切り・空白と行コメント'
    Assert-Equal '未置換' (Get-TableRow $sheets['SQL一覧'] 8)['パラメーター(?) の置換'] 'ORDER BY の列名とバインド値を区別'
    Assert-Equal 'create table audit_log (id integer)' (Get-TableRow $sheets['SQL一覧'] 9)[$sqlTextHeader] 'SQL と明記された DDL'
    $period = $sheets['サマリー'].row | Where-Object { $_.FirstChild.InnerText -eq 'ログ期間' }
    Assert-Equal '2026/11/11 09:30:12 ～ 2026/11/11 10:20:34' $period.c[1].InnerText '全ログの時刻範囲'
    $gc = Get-TableRow $sheets['GC分析']
    Assert-Equal '2' $gc['GC 回数(停止)'] 'GC 回数'
    Assert-Equal '75' $gc['生存データ量の推定 (MB)'] '区間の最初の GC 後ヒープ'
    Assert-Equal 99.0 ([double]$gc['最低スループット(10 分間, %)']) '10 分間に 6 秒間停止'
    $hit = Get-TableRow $sheets['検索結果']
    Assert-Equal 'continuation NEEDLE' $hit['行の内容'] '検索専用ログと perf 除外'
    Assert-Equal ([datetime]'2026-11-11T10:07:08.125') ([datetime]::FromOADate([double]$hit['時刻(時刻のない行は直前のログの時刻)'])) '検索専用 JSON の継続行時刻'

    # 詳細の上限を変更しても、再開時の全件集計は同じになる。
    $checkpoints = @(Get-ChildItem -LiteralPath $work -Filter '*.ckpt' | Where-Object { $_.Name -match '^[0-9]' })
    $stamp = $checkpoints[0].LastWriteTimeUtc
    $staleTemp = Join-Path $work '000001.CkPt.TmP'
    [IO.File]::WriteAllText($staleTemp, 'unfinished')
    $params.MaxAccessRows = 20
    [void](& $analyzer @params)
    Assert-Equal $stamp ([IO.File]::GetLastWriteTimeUtc($checkpoints[0].FullName)) 'チェックポイントの再利用'
    Assert-Equal $false ([IO.File]::Exists($staleTemp)) '再開時に未完の一時ファイルを削除'
    $resumed = Read-Report $report
    Assert-Equal 8 @($resumed['accesslog一覧'].row | Where-Object { [int]$_.r -gt 4 }).Count '再開後の明細'
    Test-HttpSummary $resumed['サマリー']

    $signaturePath = Join-Path $work 'signature.txt'
    $currentSignature = [IO.File]::ReadAllText($signaturePath)
    [IO.File]::WriteAllText($signaturePath, ($currentSignature -replace '^LGCK[0-9]+', 'LGCK1'))
    $oldStamp = [datetime]::UtcNow.Date.AddDays(-2)
    [IO.File]::SetLastWriteTimeUtc($checkpoints[0].FullName, $oldStamp)
    [void](& $analyzer @params)
    Assert-Equal $currentSignature ([IO.File]::ReadAllText($signaturePath)) '旧形式から現行の署名へ更新'
    Assert-Equal $true ([IO.File]::GetLastWriteTimeUtc($checkpoints[0].FullName) -gt $oldStamp) '旧形式の途中結果を再解析'
    Test-HttpSummary (Read-Report $report)['サマリー']

    $lockPath = Join-Path $work '.loganalysis.lock'
    $lock = [IO.File]::Open($lockPath, 'CreateNew', 'Write', 'None')
    try { Assert-Fails { & $analyzer @params } '作業フォルダーを確保できません' }
    finally { $lock.Dispose(); [IO.File]::Delete($lockPath) }
    $reportHash = (Get-FileHash -LiteralPath $report).Hash
    $lockedReport = [IO.File]::Open($report, 'Open', 'Read', 'Read')
    $params.KeepWork = $false
    try {
        $failure = $null
        try { [void](& $analyzer @params) } catch { $failure = $_.Exception.GetBaseException() }
        Assert-Equal $true ($failure -is [IO.IOException] -or $failure -is [UnauthorizedAccessException]) '使用中のレポートは上書きエラー'
    }
    finally { $lockedReport.Dispose() }
    Assert-Equal $reportHash (Get-FileHash -LiteralPath $report).Hash '出力失敗時の既存レポート'
    Assert-Equal $true ([IO.File]::Exists($checkpoints[0].FullName)) '出力失敗時の再開データ'
    Assert-Equal 2 @([IO.Directory]::GetFiles($caseDir)).Count '出力失敗時の一時ファイルの清掃'
    [void](& $analyzer @params)
    Assert-Equal 'preserve' ([IO.File]::ReadAllText($unrelated)) '別用途の ckpt を保持'
    Assert-Equal 1 @([IO.Directory]::GetFileSystemEntries($work)).Count '解析完了後の清掃'

    foreach ($name in '000001.CKPT', '000001.CkPt.TmP') {
        $foreignCheckpoint = Join-Path $work $name
        [IO.File]::WriteAllText($foreignCheckpoint, 'different application')
        Assert-Fails { & $analyzer @params } '識別情報のないチェックポイント'
        Assert-Equal 'different application' ([IO.File]::ReadAllText($foreignCheckpoint)) "署名のない $name を保持"
        [IO.File]::Delete($foreignCheckpoint)
    }
    [IO.File]::WriteAllText($signaturePath, 'different application')
    Assert-Fails { & $analyzer @params -Restart } 'signature.txt'
    Assert-Equal 'different application' ([IO.File]::ReadAllText($signaturePath)) '別用途の署名を保持'

    $uptimeZip = Join-Path $caseDir 'uptime.zip'
    New-LogZip $uptimeZip @{
        'back/logs/api/mid/task/gc.log.gz' = @'
[10.000s][info][gc] GC(0) Pause Young (Normal) (G1 Evacuation Pause) 20M->10M(50M) 5.0ms
[70.000s][info][gc] GC(1) Pause Young (Normal) (G1 Evacuation Pause) 20M->12M(50M) 3.0ms
'@
    }
    [void](& $analyzer -ZipPath $uptimeZip -OutputPath $report -GcLog)
    $uptime = Read-Report $report
    $fileRow = Get-TableRow $uptime['対象ファイル']
    Assert-Equal '2' $fileRow['GCイベント数'] '稼働時間のみの GC'
    Assert-Equal '' $fileRow['備考'] '解析済み GC の状態'
    Assert-Equal ([datetime]'2026-11-11T10:19:00') ([datetime]::FromOADate([double]$fileRow['ログ開始時刻'])) 'ZIP 更新日時からの復元'
    Assert-Equal $false ([IO.Directory]::Exists($uptimeZip + '.work')) '既定の作業フォルダーの清掃'

    $restartZip = Join-Path $caseDir 'restart.zip'
    New-LogZip $restartZip @{
        'front/logs/api/mid/jvm/gc.log' = @'
[2026-11-11T10:02:00.000+0900][100.000s][info][gc] GC(50) Pause Young (Normal) (G1 Evacuation Pause) 30M->10M(100M) 4.0ms
[2026-11-11T10:02:30.000+0900][0.000s][info][gc] Using G1
[2026-11-11T10:02:31.000+0900][1.000s][info][gc] GC(0) Pause Young (Normal) (G1 Evacuation Pause) 90M->80M(100M) 3.0ms
'@
        'back/logs/api/mid/jdk8/gc.log' = '2026-11-11T10:03:00.123+0900: 5.123: [GC (Allocation Failure) [PSYoungGen: 65536K->10720K(76288K)] 65536K->10728K(251392K), 0.0123456 secs] [Times: user=0.03 sys=0.01, real=0.01 secs]'
    }
    [void](& $analyzer -ZipPath $restartZip -OutputPath $report -GcLog)
    $restartSheets = Read-Report $report
    $jvms = @{}
    foreach ($rowNo in 5, 6) {
        $record = Get-TableRow $restartSheets['GC分析'] $rowNo
        $jvms[$record['ECS タスクID']] = $record
    }
    Assert-Equal '80' $jvms.jvm['生存データ量の推定 (MB)'] '同じ分に再起動したときのヒープ'
    Assert-Equal 12.3456 ([math]::Round([double]$jvms.jdk8['最大停止(ms)'], 4)) 'JDK 8 の停止時間'

    $noTimeZip = Join-Path $caseDir 'no-time.zip'
    New-LogZip $noTimeZip @{
        'back/logs/jobs/app.log' = '処理中に例外が発生しました'
        'back/logs/jobs/broken.log.gz' = [Text.Encoding]::ASCII.GetBytes('invalid gzip payload')
        'front/logs/api/other.log' = 'NEEDLE'
    }
    [void](& $analyzer -ZipPath $noTimeZip -OutputPath $report -Container back -Service jobs -SearchText NEEDLE -SearchTargetOnly -WarningAction SilentlyContinue)
    $noTime = Read-Report $report
    $summary = $noTime['サマリー']
    Assert-Equal '不明 (時刻を特定できるログなし)' ($summary.row | Where-Object { $_.FirstChild.InnerText -eq 'ログ期間' }).c[1].InnerText '時刻不明の表示'
    Assert-Equal '1' ($summary.row | Where-Object { $_.FirstChild.InnerText -eq '合計' }).c[2].InnerText '時刻不明の AP エラーも件数に含める'
    Assert-Equal $true (($summary.row | Where-Object { $_.FirstChild.InnerText -eq '読み込みエラー' }).c[1].InnerText.StartsWith('1 ファイル')) '部分的な解析の明示'
    Assert-Equal $false ($noTime.ContainsKey('GC分析')) 'GC オプションなし'
    Assert-Equal $false ($summary.InnerText.Contains('HTTP 合計')) 'accesslog なし'
    Assert-Equal '該当するデータはありません。' ($noTime['検索結果'].row | Where-Object r -eq 5).InnerText '検索対象の限定'

    # 最初の形式判定の最中に GZip の末尾で CRC 不一致が発生する。
    $buffer = [IO.MemoryStream]::new()
    $gzip = [IO.Compression.GZipStream]::new($buffer, [IO.Compression.CompressionMode]::Compress, $true)
    $writer = [IO.StreamWriter]::new($gzip, [Text.UTF8Encoding]::new($false))
    try {
        $writer.WriteLine('2026-11-11 10:01:00,100 ERROR [app] (t) readable entry')
        $writer.WriteLine('2026-11-11 10:01:01,100 INFO [app] (t) next')
        $padding = 'x' * 12000
        for ($i = 0; $i -lt 180; $i++) { $writer.WriteLine($padding) }
    }
    finally {
        $writer.Dispose()
        $bytes = $buffer.ToArray()
        $buffer.Dispose()
    }
    $bytes[$bytes.Length - 8] = $bytes[$bytes.Length - 8] -bxor 1
    $partialZip = Join-Path $caseDir 'partial.zip'
    New-LogZip $partialZip @{ 'front/logs/api/app.log.gz' = $bytes; 'extra/trace.log.gz' = $bytes }
    [void](& $analyzer -ZipPath $partialZip -OutputPath $report -SearchText 'readable entry' -WarningAction SilentlyContinue)
    $partial = Read-Report $report
    $summary = $partial['サマリー']
    Assert-Equal '1' ($summary.row | Where-Object { $_.FirstChild.InnerText -eq '合計' }).c[2].InnerText '破損前に読み込めた AP エラー'
    Assert-Equal $true (($summary.row | Where-Object { $_.FirstChild.InnerText -eq '読み込みエラー' }).c[1].InnerText.StartsWith('2 ファイル ')) '検索専用ログの読み込みエラーを含む'
    Assert-Equal 2 @($partial['検索結果'].row | Where-Object { [int]$_.r -gt 4 }).Count '破損前に読み込めた検索結果'

    # タスク負荷分散: tracelog (ファイル名の IP アドレス = タスク) と access_log (mid/<ECSタスクID>/ = タスク) のタスク別の集計と、IP とタスクID の対応付け
    $taskA = '0123456789abcdef0123456789abcdef'
    $taskB = 'fedcba9876543210fedcba9876543210'
    $traceA = [Text.StringBuilder]::new(); $traceB = [Text.StringBuilder]::new()
    $accA = [Text.StringBuilder]::new(); $accB = [Text.StringBuilder]::new()
    $sumA = 0; $sumB = 0
    for ($m = 0; $m -lt 60; $m++) {
        # 分ごとの件数をタスクごとに変えて、時系列の一致から対応付けられるようにする
        $counts = @((1 + ($m % 3)), (1 + ((7 * $m) % 5)))
        for ($q = 0; $q -lt 2; $q++) {
            for ($k = 0; $k -lt $counts[$q]; $k++) {
                $ts = '2026-11-11 10:{0:00}:{1:00},000' -f $m, $k
                $tb = @($traceA, $traceB)[$q]
                [void]$tb.AppendLine("$ts INFO [http-1] c.e.ApiAuthInterceptor - RequestHeaders: {host=api}")
                [void]$tb.AppendLine("$ts INFO [http-1] c.e.ApiAuthInterceptor - 入力情報: {id=1}")
                [void]@($accA, $accB)[$q].AppendLine(('10.9.0.{2} - - [11/Nov/2026:10:{0:00}:{1:00} +0900] "GET /api/items HTTP/1.1" 200 12' -f $m, $k, ($k + 1)))
            }
        }
        $sumA += $counts[0]; $sumB += $counts[1]
    }
    [void]$accA.AppendLine('10.9.0.1 - - [11/Nov/2026:10:30:30 +0900] "GET /health HTTP/1.1" 200 2 "-" "ELB-HealthChecker/2.0"')
    [void]$accA.AppendLine('access log line without a timestamp')
    [void]$accB.AppendLine('10.9.0.1 - - [11/Nov/2026:10:59:59 +0900] "GET /api/items HTTP/1.1" 503 0')
    $taskZip = Join-Path $caseDir 'task.zip'
    New-LogZip $taskZip ([ordered]@{
        'front/logs/api/tracelog-10.0.0.1' = $traceA.ToString()
        'front/logs/api/tracelog-10.0.0.2.2026-11-11-10' = $traceB.ToString()
        "front/logs/api/mid/$taskA/access_log.log" = $accA.ToString()
        "front/logs/api/mid/$taskB/access_log.2026-11-11.log" = $accB.ToString()
        'back/logs/web/tracelog-ip-10-0-5-5' = '2026-11-11 10:00:00,000 INFO [http-1] c.e.ApiAuthInterceptor - RequestHeaders: {host=web}'
    })
    [void](& $analyzer -ZipPath $taskZip -OutputPath $report)
    $task = Read-Report $report
    foreach ($name in 'タスク負荷分散', 'タスク負荷グラフ', 'タスク負荷時間帯', 'ECS突合せ', 'タスク負荷データ') {
        Assert-Equal $true $task.ContainsKey($name) "タスク負荷分散のシート ($name)"
    }
    $ecs = @((Get-SheetRows $task['ECS突合せ']).ToArray())
    $rowA = @($ecs | Where-Object { $_['E'] -eq $taskA -and $_['G'] -like '*時系列*' })
    $rowB = @($ecs | Where-Object { $_['E'] -eq $taskB -and $_['G'] -like '*時系列*' })
    Assert-Equal 1 $rowA.Count 'タスク一覧の access_log のタスク'
    Assert-Equal '10.0.0.1' $rowA[0]['F'] 'tracelog の IP とタスクID の対応 (時系列の一致)'
    Assert-Equal '10.0.0.2' $rowB[0]['F'] 'ローテーションした tracelog の IP とタスクID の対応'
    Assert-Equal ([string]$sumA) $rowA[0]['L'] 'access_log のリクエスト数 (ヘルスチェック・時刻のない行を除く)'
    Assert-Equal ([string]$sumA) $rowA[0]['O'] 'tracelog のリクエスト数 (RequestHeaders の行)'
    Assert-Equal ([string]($sumB + 1)) $rowB[0]['L'] 'access_log の 5xx の行もリクエスト'
    Assert-Equal '1' $rowB[0]['Q'] 'access_log の 5xx'
    $web = @($ecs | Where-Object { $_['F'] -eq '10.0.5.5' -and $_['E'] -eq '(未特定)' })
    Assert-Equal $true ($web.Count -ge 1) 'access_log のないサービスの tracelog (ホスト名形式の IP)'
    $peak = @($ecs | Where-Object { $_['B'] -eq '1' -and $_['D'] -eq 'api' -and $_['E'] -like 'access_log*' })
    Assert-Equal 1 $peak.Count 'ピーク時刻のタスク別リクエスト数'
    $utcHours = ([datetime]::FromOADate([double]$peak[0]['H']) - [datetime]::FromOADate([double]$peak[0]['I'])).TotalHours
    Assert-Equal 9 ([math]::Round($utcHours)) 'access_log のタイムゾーン (+0900) による UTC の換算'
    $summaryRow = @((Get-SheetRows $task['タスク負荷分散']).ToArray() | Where-Object { $_['D'] -eq 'api' -and $_['E'] -like 'access_log*' })[0]
    Assert-Equal ([string]($sumA + $sumB + 1)) $summaryRow['H'] 'サービス全体のリクエスト数'
    $fileRows = @((Get-SheetRows $task['対象ファイル']).ToArray() | Where-Object { $_['G'] -like "*$taskA/access_log.log" })
    Assert-Equal $true ($fileRows[0].Values -contains 'access_log の時刻を認識できない行: 1 行 (リクエスト数に含めていません)') 'access_log の時刻のない行の備考'

    $longZip = Join-Path $caseDir 'long.zip'
    New-LogZip $longZip @{
        'front/logs/api/mid/task/gc.log' = @'
[2022-01-01T00:00:00.000Z] GC(1) Pause Young (Normal) 36M->8M(64M) 4.0ms
[2026-01-01T00:00:00.000Z] GC(2) Pause Young (Normal) 32M->7M(64M) 3.0ms
'@
    }
    Assert-Fails { & $analyzer -ZipPath $longZip -OutputPath $report -GcLog -GcBucketMinutes 1 -WarningAction SilentlyContinue } 'Excel の上限'
    Assert-Equal $true ([IO.File]::Exists((Join-Path ($longZip + '.work') '000001.ckpt'))) '時系列の上限超過時にも再開データを保持'

    # 割り当て速度は測定した間隔で割り、昇格の割合は割り当て量に対する比にする。
    # ヒープのない Remark が間にあると、ログ全体の経過時間 (10 秒) と測定できた間隔 (5 秒) がずれる。
    $rateZip = Join-Path $caseDir 'rate.zip'
    New-LogZip $rateZip @{
        'front/logs/api/mid/fast/gc.log' = @'
[2026-11-11T10:00:00.000+0900][0.000s][info][gc] Using G1
[2026-11-11T10:00:00.000+0900][0.000s][info][gc] GC(0) Pause Young (Normal) (G1 Evacuation Pause) 10M->10M(2000M) 5.0ms
[2026-11-11T10:00:10.000+0900][10.000s][info][gc] GC(1) Pause Young (Normal) (G1 Evacuation Pause) 10010M->10M(2000M) 5.0ms
'@
        'front/logs/api/mid/promo/gc.log' = @'
[2026-11-11T10:00:00.000+0900][0.000s][info][gc,heap] Heap region size: 1M
[2026-11-11T10:00:00.000+0900][0.000s][info][gc] GC(1) Old regions: 10->10
[2026-11-11T10:00:00.000+0900][0.000s][info][gc] GC(1) Pause Young (Normal) (G1 Evacuation Pause) 20M->10M(2000M) 5.0ms
[2026-11-11T10:00:05.000+0900][5.000s][info][gc] GC(2) Pause Remark 4.0ms
[2026-11-11T10:00:10.000+0900][10.000s][info][gc] GC(3) Old regions: 10->260
[2026-11-11T10:00:10.000+0900][10.000s][info][gc] GC(3) Pause Young (Normal) (G1 Evacuation Pause) 1010M->272M(2000M) 5.0ms
'@
    }
    [void](& $analyzer -ZipPath $rateZip -OutputPath $report -GcLog)
    $rate = Read-Report $report
    $rateJvm = @{}
    foreach ($rowNo in 5, 6) {
        $record = Get-TableRow $rate['GC分析'] $rowNo
        $rateJvm[$record['ECS タスクID']] = $record
    }
    Assert-Equal 1000 ([math]::Round([double]$rateJvm.fast['割り当て速度平均 (MB/秒)'])) '10 秒で 10,000 MB の割り当て速度'
    Assert-Equal 200 ([math]::Round([double]$rateJvm.promo['割り当て速度平均 (MB/秒)'])) 'ヒープを測れなかった Remark の 5 秒を分母に含めない'
    Assert-Equal 50 ([math]::Round([double]$rateJvm.promo['昇格速度平均 (MB/秒)'])) '昇格速度は割り当てと同じ測定間隔'
    $findingRows = @((Get-SheetRows $rate['GC所見']).ToArray())
    $fastFinding = @($findingRows | Where-Object { $_['E'] -eq 'fast' -and $_['F'] -eq '割り当て速度が高い' })
    Assert-Equal 1 $fastFinding.Count '割り当て速度の所見'
    Assert-Equal $true ($fastFinding[0]['G'].Contains('最大は 1,000 MB/秒')) '1 分の最大を 60 秒で割らない'
    Assert-Equal $false ($fastFinding[0]['G'].Contains('167')) '60 秒で割った過大な値を出さない'
    $promoFinding = @($findingRows | Where-Object { $_['E'] -eq 'promo' -and $_['F'] -eq 'Old 領域への昇格が多い' })
    Assert-Equal 1 $promoFinding.Count '昇格量 25% の所見'
    Assert-Equal $true ($promoFinding[0]['G'].Contains('1,000 MB') -and $promoFinding[0]['G'].Contains('250 MB') -and $promoFinding[0]['G'].Contains('25%')) '昇格割合は割り当て量に対する比'
    $summaryText = ($rate['サマリー'].InnerText)
    Assert-Equal $true ($summaryText.Contains('総合評価') -and $summaryText.Contains('データ品質') -and $summaryText.Contains('読み込みエラーはありません')) 'サマリーの評価とデータ品質'
    Assert-Equal $true ($summaryText.Contains('重大 0 個、警告 0 個、注意 2 個、良好 0 個')) 'GC の総合評価の内訳'

    # JSON の不正エスケープ (\p, \xZZ, \u12) と \/ や \uXXXX エスケープ日本語で例外を出さずに解析できること
    $jsonZip = Join-Path $caseDir 'json-escape.zip'
    New-LogZip $jsonZip @{
        'front/logs/api/app.log' = @'
{"level":"INFO","timestamp":"2026-11-11T10:00:00.000","message":"url https:\/\/example.com\/a \u4f8b\u5916\u304c\u767a\u751f\u3057\u307e\u3057\u305f"}
{"level":"ERROR","timestamp":"2026-11-11T10:00:01.000","message":"bad escape \p \xZZ \u12","stack_trace":"java.lang.RuntimeException: boom\n\tat a.B(B.java:1) \u12"}
'@
    }
    [void](& $analyzer -ZipPath $jsonZip -OutputPath $report)
    $jsonSheets = Read-Report $report
    Assert-Equal '2' ($jsonSheets['サマリー'].row | Where-Object { $_.FirstChild.InnerText -eq '合計' }).c[2].InnerText 'JSON 不正エスケープと \uXXXX の AP エラー件数'
    $jRow1 = Get-TableRow $jsonSheets['AP_エラー一覧'] 5
    $jRow2 = Get-TableRow $jsonSheets['AP_エラー一覧'] 6
    Assert-Equal $true ($jRow1['エラーの内容 (メッセージ)'].Contains('https://example.com/a') -and $jRow1['エラーの内容 (メッセージ)'].Contains('例外が発生しました')) 'JSON の \/ と \uXXXX の復元'
    Assert-Equal $true ($jRow2['エラーの内容 (メッセージ)'].Contains('\p \xZZ \u12')) 'JSON の不正エスケープを安全に保持'

    # GC デコレーターキャッシュ ([100ms] vs [100s]、同一時刻での稼働時間巻き戻り) と昇格失敗/並行マーキング中止の初回時刻、GC一覧上限の判定
    $gcEdgeZip = Join-Path $caseDir 'gc-edge.zip'
    New-LogZip $gcEdgeZip ([ordered]@{
        'front/logs/api/mid/unit/gc.log' = @'
[100ms][info][gc] GC(0) Pause Young (Normal) (G1 Evacuation Pause) 30M->10M(100M) 5.0ms
[100s][info][gc] GC(1) Pause Young (Normal) (G1 Evacuation Pause) 40M->12M(100M) 5.0ms
'@
        'front/logs/api/mid/samets/gc.log' = @'
[2026-11-11T10:00:00.000+0900][100.000s][info][gc] GC(10) Pause Young (Normal) (G1 Evacuation Pause) 30M->10M(100M) 5.0ms
[2026-11-11T10:00:00.000+0900][0.500s][info][gc] GC(0) Pause Young (Normal) (G1 Evacuation Pause) 80M->70M(100M) 5.0ms
'@
        'front/logs/api/mid/promofail/gc.log' = '2026-11-11T10:05:00.000+0900: 10.000: [GC (Allocation Failure) (promotion failed) [ParNew: 10000K->10000K(10000K), 0.0500000 secs] 50000K->50000K(100000K), 0.0500000 secs]'
        'front/logs/api/mid/markabort/gc.log' = '[2026-11-11T10:06:00.000+0900][12.000s][info][gc] GC(2) Concurrent Mark Abort'
    })
    [void](& $analyzer -ZipPath $gcEdgeZip -OutputPath $report -GcLog)
    $gcEdge = Read-Report $report
    $edgeJvms = @{}
    foreach ($rn in 5..8) {
        $rec = Get-TableRow $gcEdge['GC分析'] $rn
        $edgeJvms[$rec['ECS タスクID']] = $rec
    }
    Assert-Equal $true ($edgeJvms.samets['JVM の起動・再起動・停止'].Contains('再起動 1 回')) '同一壁時計時刻での稼働時間巻き戻り再起動'
    $unitRows = @((Get-SheetRows $gcEdge['GC一覧']).ToArray() | Where-Object { $_['F'] -eq 'unit' })
    Assert-Equal '0.1,100' (($unitRows | ForEach-Object { $_['C'] }) -join ',') 'GC デコレーター [100ms] と [100s] のキャッシュ分離'
    $edgeFindings = @((Get-SheetRows $gcEdge['GC所見']).ToArray())
    $pfFind = @($edgeFindings | Where-Object { $_['E'] -eq 'promofail' -and $_['F'] -eq '退避失敗・昇格失敗' })
    $maFind = @($edgeFindings | Where-Object { $_['E'] -eq 'markabort' -and $_['F'] -eq '退避失敗・昇格失敗' })
    Assert-Equal '2026/11/11 10:05:00' $pfFind[0]['J'] '昇格失敗の関連する時刻'
    Assert-Equal '2026/11/11 10:06:00' $maFind[0]['J'] '並行マーキング中止の関連する時刻'

    # GC一覧の省略判定 (時刻不明イベント・JVM 起動行を含む場合も実出力行数と一致させる)
    $gcCapZip = Join-Path $caseDir 'gc-cap.zip'
    New-LogZip $gcCapZip @{
        'front/logs/api/mid/cap/gc.log' = @'
[2026-11-11T10:00:00.000+0900][0.000s][info][gc] Using G1
[2026-11-11T10:00:01.000+0900][1.000s][info][gc] GC(0) Pause Young (Normal) (G1 Evacuation Pause) 30M->10M(100M) 5.0ms
[2026-11-11T10:00:02.000+0900][2.000s][info][gc] GC(1) Pause Young (Normal) (G1 Evacuation Pause) 30M->10M(100M) 5.0ms
[GC (Allocation Failure) [PSYoungGen: 1024K->512K(2048K)] 1024K->512K(4096K), 0.0050000 secs]
'@
    }
    [void](& $analyzer -ZipPath $gcCapZip -OutputPath $report -GcLog -MaxGcRows 3)
    $gcCapExact = Read-Report $report
    $capNoteExact = ($gcCapExact['サマリー'].row | Where-Object { $_.FirstChild.InnerText -eq '一覧の上限' }).c[1].InnerText
    Assert-Equal '一覧シートの出力上限による省略はありません。' $capNoteExact 'GC一覧がちょうど上限一致・時刻不明イベントありで誤警告しない'
    [void](& $analyzer -ZipPath $gcCapZip -OutputPath $report -GcLog -MaxGcRows 2)
    $gcCapCut = Read-Report $report
    $capNoteCut = ($gcCapCut['サマリー'].row | Where-Object { $_.FirstChild.InnerText -eq '一覧の上限' }).c[1].InnerText
    Assert-Equal $true ($capNoteCut.Contains('GC一覧 は 3 行中 2 行')) 'GC一覧の実際の省略件数を正確に報告'

    # 非約数の -TaskBucketMinutes (7 分) で不要な空バケットを大量生成しないこと、および長期 access_log の行数上限事前検証
    $taskEdgeZip = Join-Path $caseDir 'task-edge.zip'
    New-LogZip $taskEdgeZip @{
        'front/logs/api/mid/task1/access_log.log' = @'
10.0.0.1 - - [11/Nov/2026:10:05:00 +0900] "GET /a HTTP/1.1" 200 10
10.0.0.1 - - [11/Nov/2026:10:25:00 +0900] "GET /a HTTP/1.1" 200 10
'@
    }
    [void](& $analyzer -ZipPath $taskEdgeZip -OutputPath $report -TaskBucketMinutes 7)
    $taskEdge = Read-Report $report
    $taskDataRows = @($taskEdge['タスク負荷データ'].row).Count
    Assert-Equal $true ($taskDataRows -lt 25) "非約数 TaskBucketMinutes=7 で過剰な先頭空区間を作らない (実際: $taskDataRows 行)"

    $longTaskZip = Join-Path $caseDir 'long-task.zip'
    New-LogZip $longTaskZip @{
        'front/logs/api/mid/task1/access_log.log' = @'
10.0.0.1 - - [01/Jan/2022:00:00:00 +0900] "GET /a HTTP/1.1" 200 10
10.0.0.1 - - [01/Jan/2026:00:00:00 +0900] "GET /a HTTP/1.1" 200 10
'@
    }
    Assert-Fails { & $analyzer -ZipPath $longTaskZip -OutputPath $report -TaskBucketMinutes 1 -WarningAction SilentlyContinue } 'Excel の行数の上限を超えます'
    Assert-Equal $true ([IO.File]::Exists((Join-Path ($longTaskZip + '.work') '000001.ckpt'))) 'タスク負荷データの行数超過時も再開データを保持'

    # サービス名の大文字・小文字の統一 (サマリー / グラフデータ / タスク負荷分散) と検索専用ファイルの「時刻の範囲」除外
    $caseZip = Join-Path $caseDir 'case-service.zip'
    New-LogZip $caseZip ([ordered]@{
        'front/logs/API/app1.log' = '2026-11-11 10:00:00,000 ERROR [app] (t) err-upper'
        'front/logs/api/app2.log' = '2026-11-11 10:01:00,000 ERROR [app] (t) err-lower'
        'front/logs/API/mid/task1/access_log.1.log' = '10.0.0.1 - - [11/Nov/2026:10:00:00 +0900] "GET /a HTTP/1.1" 200 10'
        'front/logs/api/mid/task1/access_log.2.log' = '10.0.0.1 - - [11/Nov/2026:10:01:00 +0900] "GET /b HTTP/1.1" 200 10'
        'extra/searchonly.log' = '2026-11-11 10:02:00,000 INFO [other] NEEDLE'
    })
    [void](& $analyzer -ZipPath $caseZip -OutputPath $report -SearchText NEEDLE)
    $caseSheets = Read-Report $report
    Assert-Equal '2' ($caseSheets['サマリー'].row | Where-Object { $_.FirstChild.InnerText -eq '合計' }).c[2].InnerText 'サービス名大小文字の統合 (サマリー)'
    $timeRangeNote = ($caseSheets['サマリー'].row | Where-Object { $_.FirstChild.InnerText -eq '時刻の範囲' }).c[1].InnerText
    Assert-Equal $true ($timeRangeNote.Contains('4 / 4 です')) '時刻の範囲に検索専用ファイルを混ぜない'
    $graphSvcRow = ($caseSheets['グラフデータ'].row | Where-Object r -eq 6).c
    Assert-Equal '2' $graphSvcRow[1].InnerText 'サービス名大小文字の統合 (グラフデータ 直近 3 日間)'
    $taskCaseRow = @((Get-SheetRows $caseSheets['タスク負荷分散']).ToArray() | Where-Object { $_['E'] -like 'access_log*' })[0]
    Assert-Equal '1' $taskCaseRow['F'] 'サービス名大小文字の統合 (同一タスクの統合)'
    Assert-Equal '2' $taskCaseRow['H'] 'サービス名大小文字の統合 (リクエスト数合計)'

    # ------------------------------------------------------------------
    # 新機能テスト:
    #   1) AP tracelog XML (CA Dump!! + <ErrorFlag> 強調 + Expand / Raw 切替)
    #   2) AP accesslog XML (<IPADDRESS>...<CA_ERRORFLG> + Expand / Raw 切替 + CA_ERRORFLG 必須展開)
    #   3) MW access_log 集計 (JMeter / ヘルスチェック / 通常リクエスト の IP別・時間帯別・ステータス別・詳細集計)
    #   4) モード切替時のチェックポイント再解析
    # ------------------------------------------------------------------
    $featZip = Join-Path $caseDir 'features.zip'
    $featWork = Join-Path $caseDir 'feat-work'
    $taskId1 = 'aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa'
    $taskId2 = 'bbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbb'
    New-LogZip $featZip ([ordered]@{
        'front/logs/esys/tracelog-10.3.193.122.2026-12-02-05' = @'
2026-12-02 05:00:25.100 INFO [http-1] c.e.ApiAuthInterceptor - RequestHeaders: {host=esys}
2026-12-02 05:00:26.000,No MainBean,,jp.iwin.base.bolero.interceptor.IBORequestCycleInterceptorImpl,Plain line with List<String>
2026-12-02 05:00:26.500,No MainBean,,jp.iwin.base.bolero.interceptor.IBORequestCycleInterceptorImpl,CA Dump!!,<CA><InfraHeader><ErrorFlag>0</ErrorFlag><ReqId>REQ-OK</ReqId></InfraHeader><Body><Item>normal</Item></Body></CA>
2026-12-02 05:00:26.983,No MainBean,,jp.iwin.base.bolero.interceptor.IBORequestCycleInterceptorImpl,CA Dump!!,<CA><InfraHeader><ErrorFlag>1</ErrorFlag><ReqId>REQ-ERR</ReqId></InfraHeader><Body><Item>failed</Item></Body></CA>
2026-12-02 05:00:27.500,No MainBean,,jp.iwin.base.bolero.interceptor.IBORequestCycleInterceptorImpl,CA Dump!!,<CA><InfraHeader><ErrorFlag>true</ErrorFlag><ReqId>REQ-TRUNC</ReqId>
2026-12-02 05:00:28.000 ERROR [http-1] sample.Err - boom
    at sample.Err.<init>(Err.java:10)
'@
        'front/logs/esys/accesslog-10.3.193.122.2026-12-02-11' = @'
2026-12-02 11:34:02.025,<IPADDRESS>10.16.100.183</IPADDRESS><USER>u01</USER><CA_ERRORFLG>0</CA_ERRORFLG><API>/iwinmichl/api_esys/pas</API>
2026-12-02 11:34:03.100,<IPADDRESS>10.16.100.184</IPADDRESS><USER>u02</USER><CA_ERRORFLG>1</CA_ERRORFLG><API>/iwinmichl/api_esys/pas</API>
2026-12-02 11:34:04.200 INFO [access] <log><status>500</status><CA_ERRORFLG>0</CA_ERRORFLG></log>
'@
        "front/logs/esys/mid/$taskId1/access_log.log" = @'
10.19.128.123 - - [02/Dec/2026:00:00:13 +0900] "GET /iwinmichl/healthcheck HTTP/1.1" 200 66 "-" "ELB-HealthChecker/2.0"
10.19.128.124 - - [02/Dec/2026:00:05:13 +0900] "GET /iwinmichl/healthcheck HTTP/1.1" 503 12 "-" "ELB-HealthChecker/2.0"
10.16.100.183 - - [02/Dec/2026:11:01:51 +0900] "POST /iwinmichl/api_esys/pas HTTP/1.1" 200 25644 "-" "Apache-HttpClient/4.5.14（Java/21.0.4)"
10.16.100.183 - - [02/Dec/2026:11:02:10 +0900] "POST /iwinmichl/api_esys/pas HTTP/1.1" 500 512 "-" "Apache-HttpClient/4.5.14 (Java/21.0.4)"
10.20.30.40 - - [02/Dec/2026:11:10:00 +0900] "GET /iwinmichl/home HTTP/1.1" 200 3000 "-" "Mozilla/5.0"
10.20.30.41 - - [02/Dec/2026:11:15:00 +0900] "-" 400 -
'@
        "front/logs/esys/mid/$taskId2/access_log.2026-08-20.log" = @'
10.19.128.125 - - [02/Dec/2026:01:00:00 +0900] "GET /iwinmichl/healthcheck HTTP/1.1" 200 66 "-" "curl/8.0"
10.16.100.184 - - [02/Dec/2026:12:01:00 +0900] "POST /iwinmichl/api_esys/pas HTTP/1.1" 200 1000 "-" "Apache-HttpClient/4.5.14 (Java/21.0.4)"
'@
        "back/logs/empty/mid/$taskId1/access_log.log" = ''
    })
    $featInv = Get-ZipLogInventory $featZip
    $esysInv = @($featInv.Services | Where-Object { $_.Name -eq 'esys' })[0]
    Assert-Equal 1 $esysInv.trace_front 'GUI インベントリ: AP tracelog ファイル数'
    Assert-Equal 1 $esysInv.access_front 'GUI インベントリ: AP accesslog ファイル数'

    # 1) Raw モードで実行 (XML 列展開なし。ErrorFlag と CA_ERRORFLG は専用列に必ず展開)
    [void](& $analyzer -ZipPath $featZip -OutputPath $report -WorkPath $featWork -TraceXmlMode Raw -AccessXmlMode Raw -KeepWork)
    $rawSheets = Read-Report $report
    Assert-Equal $true $rawSheets.ContainsKey('tracelog_XML一覧') 'Raw モードで tracelog_XML一覧 を出力'
    Assert-Equal 3 @($rawSheets['tracelog_XML一覧'].row | Where-Object { [int]$_.r -gt 4 }).Count 'tracelog XML の抽出件数 (List<String> と <init> を除外)'
    $txHdrRaw = Get-HeaderCellStyles $rawSheets['tracelog_XML一覧']
    Assert-Equal '38' $txHdrRaw['ErrorFlag(★重要)'] 'ErrorFlag 見出しの強調スタイル'
    Assert-Equal $false $txHdrRaw.ContainsKey('InfraHeader/ReqId') 'Raw モードでは tracelog XML を列展開しない'
    $txRow1Raw = Get-TableRow $rawSheets['tracelog_XML一覧'] 5
    $txRow2Raw = Get-TableRow $rawSheets['tracelog_XML一覧'] 6
    $txRow3Raw = Get-TableRow $rawSheets['tracelog_XML一覧'] 7
    $txSt1Raw = Get-TableCellStyles $rawSheets['tracelog_XML一覧'] 5
    $txSt2Raw = Get-TableCellStyles $rawSheets['tracelog_XML一覧'] 6
    $txSt3Raw = Get-TableCellStyles $rawSheets['tracelog_XML一覧'] 7
    Assert-Equal '0' $txRow1Raw['ErrorFlag(★重要)'] 'tracelog Raw ErrorFlag 正常値'
    Assert-Equal '40' $txSt1Raw['ErrorFlag(★重要)'] 'tracelog Raw ErrorFlag 正常セルの強調背景'
    Assert-Equal '1' $txRow2Raw['ErrorFlag(★重要)'] 'tracelog Raw ErrorFlag 異常値 (1)'
    Assert-Equal '39' $txSt2Raw['ErrorFlag(★重要)'] 'tracelog Raw ErrorFlag 異常セルの赤強調スタイル'
    Assert-Equal 'true' $txRow3Raw['ErrorFlag(★重要)'] 'tracelog Raw 途中切れ XML の ErrorFlag 抽出 (true)'
    Assert-Equal '39' $txSt3Raw['ErrorFlag(★重要)'] 'tracelog Raw ErrorFlag (true) の赤強調スタイル'
    Assert-Equal '10.3.193.122' $txRow2Raw['IP アドレス'] 'tracelog ファイル名からの IP アドレス抽出'
    Assert-Equal $true ($txRow2Raw['XML 全文※全文はセルを選択して確認'].Contains('<CA><InfraHeader><ErrorFlag>1</ErrorFlag>')) 'tracelog Raw XML 全文保持'

    $axHdrRaw = Get-HeaderCellStyles $rawSheets['accesslog一覧']
    Assert-Equal '38' $axHdrRaw['CA_ERRORFLG'] 'accesslog CA_ERRORFLG 見出しの強調スタイル'
    Assert-Equal $false $axHdrRaw.ContainsKey('IPADDRESS') 'Raw モードでは CA_ERRORFLG 以外を列展開しない'
    $axRow1Raw = Get-TableRow $rawSheets['accesslog一覧'] 5
    $axRow2Raw = Get-TableRow $rawSheets['accesslog一覧'] 6
    $axSt1Raw = Get-TableCellStyles $rawSheets['accesslog一覧'] 5
    $axSt2Raw = Get-TableCellStyles $rawSheets['accesslog一覧'] 6
    Assert-Equal '0' $axRow1Raw['CA_ERRORFLG'] 'accesslog Raw モードでも CA_ERRORFLG=0 を必ず展開'
    Assert-Equal '40' $axSt1Raw['CA_ERRORFLG'] 'accesslog CA_ERRORFLG=0 のスタイル'
    Assert-Equal '1' $axRow2Raw['CA_ERRORFLG'] 'accesslog Raw モードでも CA_ERRORFLG=1 を必ず展開'
    Assert-Equal '39' $axSt2Raw['CA_ERRORFLG'] 'accesslog CA_ERRORFLG=1 の赤強調スタイル'
    Assert-Equal '' $axRow1Raw['XML 以外の出力内容(レベル・スレッドなど)'] 'タイムスタンプ直後のカンマを整形'
    Assert-Equal $true ($axRow1Raw['XML 全文※全文はセルを選択して確認'].Contains('<IPADDRESS>10.16.100.183</IPADDRESS>')) 'accesslog Raw XML 全文保持'
    $httpRowRaw = ($rawSheets['サマリー'].row | Where-Object { $_.FirstChild.InnerText -eq 'HTTP 合計' })
    Assert-Equal '3,1,0,1,2,100' (($httpRowRaw.c[2..7] | ForEach-Object InnerText) -join ',') 'Raw モードでも HTTP ステータス集計を維持'

    # 2) 同じ WorkPath のまま Expand モードへ切替 -> チェックポイントを再解析して全 XML 項目を展開
    [void](& $analyzer -ZipPath $featZip -OutputPath $report -WorkPath $featWork -TraceXmlMode Expand -AccessXmlMode Expand)
    $expSheets = Read-Report $report
    $txHdrExp = Get-HeaderCellStyles $expSheets['tracelog_XML一覧']
    Assert-Equal '38' $txHdrExp['ErrorFlag(★重要)'] 'Expand モード ErrorFlag 専用列の見出し'
    Assert-Equal '38' $txHdrExp['InfraHeader/ErrorFlag'] 'Expand モード 階層付き ErrorFlag 列の見出しも強調'
    Assert-Equal $true $txHdrExp.ContainsKey('InfraHeader/ReqId') 'Expand モードで tracelog XML の列を展開'
    $txRow2Exp = Get-TableRow $expSheets['tracelog_XML一覧'] 6
    $txSt2Exp = Get-TableCellStyles $expSheets['tracelog_XML一覧'] 6
    Assert-Equal 'CA' $txRow2Exp['XML のルート要素'] 'tracelog Expand ルート要素'
    Assert-Equal '1' $txRow2Exp['ErrorFlag(★重要)'] 'tracelog Expand ErrorFlag 値'
    Assert-Equal '39' $txSt2Exp['ErrorFlag(★重要)'] 'tracelog Expand ErrorFlag 赤強調'
    Assert-Equal '1' $txRow2Exp['InfraHeader/ErrorFlag'] 'tracelog Expand InfraHeader/ErrorFlag 値'
    Assert-Equal '39' $txSt2Exp['InfraHeader/ErrorFlag'] 'tracelog Expand InfraHeader/ErrorFlag 赤強調'
    Assert-Equal 'REQ-ERR' $txRow2Exp['InfraHeader/ReqId'] 'tracelog Expand ReqId 値'
    Assert-Equal 'failed' $txRow2Exp['Body/Item'] 'tracelog Expand Body/Item 値'

    $axHdrExp = Get-HeaderCellStyles $expSheets['accesslog一覧']
    Assert-Equal $true $axHdrExp.ContainsKey('IPADDRESS') 'Expand モードで IPADDRESS 列を展開'
    Assert-Equal $true $axHdrExp.ContainsKey('USER') 'Expand モードで USER 列を展開'
    $axHdrCountCa = @((($expSheets['accesslog一覧'].row | Where-Object r -eq 4).c) | Where-Object { $_.InnerText -eq 'CA_ERRORFLG' }).Count
    Assert-Equal 1 $axHdrCountCa 'Expand モードで CA_ERRORFLG 列を重複させない'
    $axRow1Exp = Get-TableRow $expSheets['accesslog一覧'] 5
    $axRow2Exp = Get-TableRow $expSheets['accesslog一覧'] 6
    Assert-Equal '0' $axRow1Exp['CA_ERRORFLG'] 'accesslog Expand CA_ERRORFLG=0'
    Assert-Equal '10.16.100.183' $axRow1Exp['IPADDRESS'] 'accesslog Expand IPADDRESS'
    Assert-Equal 'u01' $axRow1Exp['USER'] 'accesslog Expand USER'
    Assert-Equal '/iwinmichl/api_esys/pas' $axRow1Exp['API'] 'accesslog Expand API'
    Assert-Equal '1' $axRow2Exp['CA_ERRORFLG'] 'accesslog Expand CA_ERRORFLG=1'

    # 3) MW アクセスログ集計シートの検証 (JMeter / ヘルスチェック / 通常リクエスト)
    foreach ($name in 'MWアクセス集計', 'MWアクセス_IP別', 'MWアクセス_時間帯別', 'MWアクセス_詳細集計') {
        Assert-Equal $true $expSheets.ContainsKey($name) "MW アクセスログ集計シート ($name)"
    }
    $mwSumRows = @((Get-SheetRows $expSheets['MWアクセス集計']).ToArray())
    $jmSum = @($mwSumRows | Where-Object { $_['A'] -eq 'JMeter' })[0]
    $hcSum = @($mwSumRows | Where-Object { $_['A'] -eq 'ヘルスチェック' })[0]
    $nmSum = @($mwSumRows | Where-Object { $_['A'] -eq '通常リクエスト' })[0]
    $totSum = @($mwSumRows | Where-Object { $_['A'] -eq '合計' })[0]
    Assert-Equal '3' $jmSum['B'] 'MWアクセス集計: JMeter 件数 (全角括弧と半角括弧の両方を認識)'
    Assert-Equal '2' $jmSum['D'] 'MWアクセス集計: JMeter 送信元IP数'
    Assert-Equal '2' $jmSum['E'] 'MWアクセス集計: JMeter 2xx'
    Assert-Equal '1' $jmSum['H'] 'MWアクセス集計: JMeter 5xx'
    Assert-Equal '3' $hcSum['B'] 'MWアクセス集計: ヘルスチェック件数 (ELB-HealthChecker + /healthcheck)'
    Assert-Equal '3' $hcSum['D'] 'MWアクセス集計: ヘルスチェック送信元IP数'
    Assert-Equal '2' $hcSum['E'] 'MWアクセス集計: ヘルスチェック 2xx'
    Assert-Equal '1' $hcSum['H'] 'MWアクセス集計: ヘルスチェック 5xx'
    Assert-Equal '2' $nmSum['B'] 'MWアクセス集計: 通常リクエスト件数 (通常 UA + "-" 400)'
    Assert-Equal '1' $nmSum['E'] 'MWアクセス集計: 通常リクエスト 2xx'
    Assert-Equal '1' $nmSum['G'] 'MWアクセス集計: 通常リクエスト 4xx'
    Assert-Equal '8' $totSum['B'] 'MWアクセス集計: 全区分合計'

    # IP 別集計の検証
    $ipRows = Get-TableRows $expSheets['MWアクセス_IP別']
    $jmIp1 = @($ipRows | Where-Object { $_['リクエスト区分'] -eq 'JMeter' -and $_['送信元IPアドレス'] -eq '10.16.100.183' })
    Assert-Equal 1 $jmIp1.Count 'MWアクセス_IP別: JMeter IP 10.16.100.183'
    Assert-Equal '2' $jmIp1[0]['リクエスト数'] 'MWアクセス_IP別: 10.16.100.183 件数'
    Assert-Equal '1' $jmIp1[0]['HTTP 200'] 'MWアクセス_IP別: 10.16.100.183 HTTP 200'
    Assert-Equal '1' $jmIp1[0]['HTTP 500'] 'MWアクセス_IP別: 10.16.100.183 HTTP 500'
    $hcIp2 = @($ipRows | Where-Object { $_['リクエスト区分'] -eq 'ヘルスチェック' -and $_['送信元IPアドレス'] -eq '10.19.128.124' })
    Assert-Equal '1' $hcIp2[0]['HTTP 503'] 'MWアクセス_IP別: ヘルスチェック 10.19.128.124 HTTP 503'
    $nmIp2 = @($ipRows | Where-Object { $_['リクエスト区分'] -eq '通常リクエスト' -and $_['送信元IPアドレス'] -eq '10.20.30.41' })
    Assert-Equal '1' $nmIp2[0]['HTTP 400'] 'MWアクセス_IP別: 通常リクエスト 10.20.30.41 HTTP 400'

    # 時間帯別集計の検証
    $hrRows = Get-TableRows $expSheets['MWアクセス_時間帯別']
    $jmHr11 = @($hrRows | Where-Object { $_['リクエスト区分'] -eq 'JMeter' -and ([datetime]::FromOADate([double]$_['時間帯(1 時間ごと)'])).Hour -eq 11 })
    Assert-Equal 1 $jmHr11.Count 'MWアクセス_時間帯別: JMeter 11時台'
    Assert-Equal '2' $jmHr11[0]['リクエスト数'] 'MWアクセス_時間帯別: JMeter 11時台 件数'
    Assert-Equal '1' $jmHr11[0]['HTTP 200'] 'MWアクセス_時間帯別: JMeter 11時台 HTTP 200'
    Assert-Equal '1' $jmHr11[0]['HTTP 500'] 'MWアクセス_時間帯別: JMeter 11時台 HTTP 500'
    $hcHr00 = @($hrRows | Where-Object { $_['リクエスト区分'] -eq 'ヘルスチェック' -and ([datetime]::FromOADate([double]$_['時間帯(1 時間ごと)'])).Hour -eq 0 })
    Assert-Equal '2' $hcHr00[0]['リクエスト数'] 'MWアクセス_時間帯別: ヘルスチェック 0時台 件数'
    Assert-Equal '2' $hcHr00[0]['送信元IP数'] 'MWアクセス_時間帯別: ヘルスチェック 0時台 IP数'

    # 詳細集計 (区分 × 時間帯 × タスク × IP × ステータスコード) の検証
    $detRows = Get-TableRows $expSheets['MWアクセス_詳細集計']
    Assert-Equal 8 $detRows.Count 'MWアクセス_詳細集計: 全 8 組合せ'
    $detJm500 = @($detRows | Where-Object { $_['リクエスト区分'] -eq 'JMeter' -and $_['送信元IPアドレス'] -eq '10.16.100.183' -and $_['ステータスコード'] -eq '500' })
    Assert-Equal 1 $detJm500.Count 'MWアクセス_詳細集計: JMeter × IP × 500'
    Assert-Equal $taskId1 $detJm500[0]['ECS タスクID'] 'MWアクセス_詳細集計: ECS タスクID'

    # サマリーの総合評価に ErrorFlag / CA_ERRORFLG 異常の指摘が含まれること
    $expSummaryText = $expSheets['サマリー'].InnerText
    Assert-Equal $true ($expSummaryText.Contains('<ErrorFlag>') -and $expSummaryText.Contains('<CA_ERRORFLG>')) 'サマリー総合評価に ErrorFlag / CA_ERRORFLG 異常を表示'
    Assert-Equal $true ($expSummaryText.Contains('ミドルウェア access_log リクエスト区分別件数')) 'サマリーに MW アクセス区分別サマリーを表示'

    # 配置スクリプトの構文・PowerShell 5.1 互換性・文字コード (UTF-8 BOM / bat の ASCII+CRLF) を検証する
    $ps7AstTypes = @('TernaryExpressionAst', 'PipelineChainAst')
    foreach ($rel in 'Invoke-LogAnalysis.ps1', 'Invoke-LogAnalysisGui.ps1', 'LogArchive.ps1', 'tests/Test-LogAnalysis.ps1') {
        $full = Join-Path $toolRoot $rel
        $raw = [IO.File]::ReadAllBytes($full)
        Assert-Equal $true ($raw.Length -ge 3 -and $raw[0] -eq 0xEF -and $raw[1] -eq 0xBB -and $raw[2] -eq 0xBF) "$rel は UTF-8 (BOM 付き)"
        $tks = $null; $perrs = $null
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($full, [ref]$tks, [ref]$perrs)
        Assert-Equal 0 $perrs.Count "$rel の構文エラーなし"
        Assert-Equal 0 @($ast.FindAll({ param($n) $ps7AstTypes -contains $n.GetType().Name }, $true)).Count "$rel に PowerShell 7 専用構文なし"
        Assert-Equal 0 @($tks | Where-Object { $_.Kind -in @('QuestionQuestion', 'QuestionQuestionEquals') }).Count "$rel に ?? 演算子なし"
    }
    $batBytes = [IO.File]::ReadAllBytes((Join-Path $toolRoot 'Invoke-LogAnalysis.bat'))
    Assert-Equal 0 @($batBytes | Where-Object { $_ -gt 127 }).Count 'Invoke-LogAnalysis.bat は ASCII のみ'
    Assert-Equal 0 ([regex]::Matches([Text.Encoding]::ASCII.GetString($batBytes), '(?<!\r)\n')).Count 'Invoke-LogAnalysis.bat は CRLF'

    Write-Host '回帰テストに成功しました。'
}
finally {
    $resolved = [IO.Path]::GetFullPath($caseDir)
    if ([IO.Path]::GetDirectoryName($resolved) -eq $tempRoot.TrimEnd('\', '/') -and
        [IO.Path]::GetFileName($resolved) -match '^LogAnalysis-Test-[a-f0-9]{32}$') {
        Remove-Item -LiteralPath $resolved -Recurse -Force
    }
}
