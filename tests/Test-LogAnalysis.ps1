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

function Get-DefinedNames([string]$Path) {
    # workbook.xml の名前の定義 (名前 -> 数式)
    $zip = [IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $stream = $zip.GetEntry('xl/workbook.xml').Open()
        try { $xml = [xml]::new(); $xml.Load($stream) } finally { $stream.Dispose() }
        $names = @{}
        foreach ($dn in @($xml.workbook.definedNames.definedName)) { if ($null -ne $dn) { $names[$dn.GetAttribute('name')] = $dn.InnerText } }
        return $names
    }
    finally { $zip.Dispose() }
}

function Get-CellText($Sheet, [string]$Ref) {
    # セル (例: C3) の文字列。セルがない場合は $null
    $rowNo = [int]($Ref -replace '^[A-Z]+')
    $row = $Sheet.row | Where-Object r -eq ([string]$rowNo)
    if ($null -eq $row) { return $null }
    $cell = @($row.c) | Where-Object { $_.r -eq $Ref }
    if ($null -eq $cell) { return $null }
    return $cell.InnerText
}

function Get-OverviewText($Summary, [string]$Label) {
    # サマリーの総合評価の欄 (A 列 = Label) の文章
    $row = @($Summary.row | Where-Object { $_.FirstChild.InnerText -eq $Label })[0]
    return $row.c[1].InnerText
}

function Test-HttpSummary($Summary) {
    $section = $Summary.row | Where-Object { $_.FirstChild.InnerText -eq '■ アプリケーションの accesslog (XML) の HTTP 応答状況' }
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

function Test-WorkbookStructure([string]$Path) {
    # OOXML ブックの構造整合性 (シート数 >= 1、tabSelected="1" がちょうど 1 枚、空の definedNames なし、描画・グラフ参照の整合) を検証する
    $zip = [IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $entryNames = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
        $parts = @{}
        foreach ($entry in $zip.Entries) {
            [void]$entryNames.Add($entry.FullName)
            $stream = $entry.Open()
            try {
                $xml = [xml]::new()
                $xml.Load($stream)
                $parts[$entry.FullName] = $xml
            }
            finally { $stream.Dispose() }
        }
        $wb = $parts['xl/workbook.xml'].workbook
        $sheetNodes = @($wb.sheets.sheet)
        Assert-Equal $true ($sheetNodes.Count -ge 1) 'ブックのシート数が 1 以上'
        $selectedCount = 0
        foreach ($sn in $sheetNodes) {
            $id = $sn.GetAttribute('sheetId')
            $wsPath = "xl/worksheets/sheet$id.xml"
            Assert-Equal $true $parts.ContainsKey($wsPath) "ワークシート存在 ($wsPath)"
            $sv = $parts[$wsPath].worksheet.sheetViews.sheetView
            if ($null -ne $sv -and $sv.GetAttribute('tabSelected') -eq '1') { $selectedCount++ }
        }
        Assert-Equal 1 $selectedCount 'tabSelected="1" のシートがちょうど 1 枚'
        if ($null -ne $wb.SelectSingleNode('*[local-name()="definedNames"]')) {
            $dnCount = @($wb.SelectNodes('*[local-name()="definedNames"]/*[local-name()="definedName"]')).Count
            Assert-Equal $true ($dnCount -ge 1) 'definedNames 要素が空でない'
        }
        $ctParts = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
        foreach ($ov in @($parts['[Content_Types].xml'].Types.Override)) {
            [void]$ctParts.Add($ov.GetAttribute('PartName').TrimStart('/'))
        }
        foreach ($k in $parts.Keys) {
            if ($k -match '^xl/worksheets/_rels/sheet(\d+)\.xml\.rels$') {
                foreach ($rel in @($parts[$k].Relationships.Relationship)) {
                    $target = 'xl/' + $rel.GetAttribute('Target').TrimStart('./')
                    Assert-Equal $true $entryNames.Contains($target) "シート描画ターゲット存在 ($target)"
                    Assert-Equal $true $ctParts.Contains($target) "Content_Types に描画登録 ($target)"
                }
            }
            elseif ($k -match '^xl/drawings/_rels/drawing(\d+)\.xml\.rels$') {
                foreach ($rel in @($parts[$k].Relationships.Relationship)) {
                    $target = 'xl/' + $rel.GetAttribute('Target').TrimStart('./')
                    Assert-Equal $true $entryNames.Contains($target) "グラフターゲット存在 ($target)"
                    Assert-Equal $true $ctParts.Contains($target) "Content_Types にグラフ登録 ($target)"
                }
            }
        }
    }
    finally { $zip.Dispose() }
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
2026-11-11 10:00:00 INFO [access] <log><status>200</status><CA_ERRORFLG>1</CA_ERRORFLG></log>
2026-11-11 10:00:01 INFO [access] <log><response>
<statusCode>404</statusCode></response></log>
2026-11-11 10:00:02 INFO [access] <log><response status="503"/><CA_ERRORFLG>E01</CA_ERRORFLG></log>
2026-11-11 10:00:03 INFO [access] <log><request><status>500</status></request></log>
2026-11-11 10:00:04 INFO [access] <log><status>200</status><httpStatus>503</httpStatus><CA_ERRORFLG>true</CA_ERRORFLG></log>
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
    $sqlTextHeader = 'SQL クエリ (置換済の行は実値を表示、未置換の行は ? が残ります)'
    Assert-Equal "select id from items where id = '12'" (Get-TableRow $sheets['SQL一覧'])[$sqlTextHeader] '置換済の SQL は実値を表示'
    Assert-Equal 'select 1' (Get-TableRow $sheets['SQL一覧'] 6)[$sqlTextHeader] '短い SQL'
    Assert-Equal "select 'a;  b' from items /* explanation */ where enabled = 1" (Get-TableRow $sheets['SQL一覧'] 7)[$sqlTextHeader] 'リテラル内の区切り・空白と行コメント'
    Assert-Equal '未置換' (Get-TableRow $sheets['SQL一覧'] 8)['パラメーター(?) の置換'] 'ORDER BY の列名とバインド値を区別'
    $unboundSql = 'select id from items where id = ? order by a, b'
    Assert-Equal $unboundSql (Get-TableRow $sheets['SQL一覧'] 8)[$sqlTextHeader] '未置換の SQL は ? を保持'
    Assert-Equal $unboundSql (Get-TableRow $sheets['SQL集計'] 8)['代表ログの SQL クエリ(未置換の行は ? が残ります)'] '未置換の代表 SQL も ? を保持'
    Assert-Equal 'create table audit_log (id integer)' (Get-TableRow $sheets['SQL一覧'] 9)[$sqlTextHeader] 'SQL と明記された DDL'
    $period = $sheets['サマリー'].row | Where-Object { $_.FirstChild.InnerText -eq 'ログの全期間 (参考)' }
    Assert-Equal '2026/11/11 09:30:12 ～ 2026/11/11 10:20:34' $period.c[1].InnerText '全ログの時刻範囲'
    $win = $sheets['サマリー'].row | Where-Object { $_.FirstChild.InnerText -eq '対象期間' }
    Assert-Equal $true ($win.c[1].InnerText.StartsWith('2026/11/11 00:00:00 ～ 2026/11/11 10:20:34 (開始時刻 ～ 終了時刻')) '対象期間 = 終了日の 0:00 ～ 終了時刻'
    Assert-Equal $true $win.c[1].InnerText.Contains('開始時刻 = ログの終了日の 0:00 (既定)') '対象期間: 開始時刻は既定 (終了日の 0:00)'
    Assert-Equal 'なし' ($sheets['サマリー'].row | Where-Object { $_.FirstChild.InnerText -eq '対象期間外 (集計から除外)' }).c[1].InnerText '1 日分のログは除外なし'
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
    Assert-Equal 3 @($resumed['accesslog一覧'].row | Where-Object { [int]$_.r -gt 4 }).Count '再開後の明細 (CA_ERRORFLG が 0 以外の 3 行だけ。XML 8 行のうち)'
    Test-HttpSummary $resumed['サマリー']

    # バイト数だけが一致していても、逆転した期間や DateTime の範囲外の値は再利用しない。
    $spanPath = [IO.Path]::ChangeExtension($checkpoints[0].FullName, '.span')
    $currentSpan = [IO.File]::ReadAllText($spanPath)
    foreach ($badRange in '100 99', '1 9223372036854775807', '0 1') {
        [IO.File]::WriteAllText($spanPath, ($badRange + ' ' + $checkpoints[0].Length))
        [void](& $analyzer @params)
        Assert-Equal $currentSpan ([IO.File]::ReadAllText($spanPath)) "異常な期間 $badRange の再解析"
    }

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
    # 異常終了 (PC の再起動・電源断など) で残った、どのプロセスも開いていないロックファイルは引き継いで実行できる
    [IO.File]::WriteAllText($lockPath, '')
    [void](& $analyzer @params)
    Assert-Equal $false ([IO.File]::Exists($lockPath)) '残ったロックファイルを引き継いで実行し、終了時に削除'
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

    # 語に区切り文字を含む場合も、別の検索条件で一致行を再利用しない。
    $searchWork = Join-Path $caseDir 'search-work'
    [void](& $analyzer -ZipPath $zipPath -OutputPath $report -Section core -KeepWork -WorkPath $searchWork -SearchText ('NEEDLE' + [char]1 + 'unused'))
    [void](& $analyzer -ZipPath $zipPath -OutputPath $report -Section core -WorkPath $searchWork -SearchText @('NEEDLE','unused'))
    Assert-Equal 1 @(Get-TableRows (Read-Report $report)['検索結果']).Count '区切り文字を含む 1 語と複数語の再開条件を区別'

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
    Assert-Equal '不明 (時刻を特定できるログなし)' ($summary.row | Where-Object { $_.FirstChild.InnerText -eq 'ログの全期間 (参考)' }).c[1].InnerText '時刻不明の表示'
    Assert-Equal $true (($summary.row | Where-Object { $_.FirstChild.InnerText -eq '対象期間' }).c[1].InnerText.StartsWith('全期間 (時刻を特定できるログがないため')) '時刻不明なら期間で絞り込まない'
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
    Assert-Equal $true (Get-OverviewText $summary '総合評価').Contains('読み込めた範囲') '一部のログが破損した場合は総合評価にも明記'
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
    # 対象期間 (ログの終了日の 0:00 ～ 終了時刻) の外の GC は集計しないため、期間が長い GC ログでも時系列は 1 日分に収まる
    [void](& $analyzer -ZipPath $longZip -OutputPath $report -GcLog -GcBucketMinutes 1 -WarningAction SilentlyContinue)
    $long = Read-Report $report
    Assert-Equal '1' (Get-TableRow $long['GC分析'])['GC 回数(停止)'] '対象期間外 (終了日より前) の GC は集計しない'
    $longOut = ($long['サマリー'].row | Where-Object { $_.FirstChild.InnerText -eq '対象期間外 (集計から除外)' }).c[1].InnerText
    Assert-Equal 'GC 1 件' $longOut '対象期間外の GC の件数'

    # 割り当て速度は測定した間隔で割り、昇格の割合は割り当て量に対する比にする。
    # 欠測をまたぐヒープ差分を除外し、測定済みの 5 秒だけで割り当てと昇格の速度を求める。
    $rateZip = Join-Path $caseDir 'rate.zip'
    New-LogZip $rateZip @{
        'front/logs/api/mid/fast/gc.log' = @'
[2026-11-11T10:00:00.000+0900][0.000s][info][gc] Using G1
[2026-11-11T10:00:00.000+0900][0.000s][info][gc] GC(0) Pause Young (Normal) (G1 Evacuation Pause) 10M->10M(2000M) 5.0ms
[2026-11-11T10:00:10.000+0900][10.000s][info][gc] GC(1) Pause Young (Normal) (G1 Evacuation Pause) 10010M->10M(2000M) 5.0ms
'@
        'front/logs/api/mid/promo/gc.log' = @'
[2026-11-11T10:00:00.000+0900][0.000s][info][gc,heap] Heap region size: 1M
[2026-11-11T10:00:00.000+0900][0.000s][info][gc] GC(1) Old regions: 0->10
[2026-11-11T10:00:00.000+0900][0.000s][info][gc] GC(1) Pause Young (Normal) (G1 Evacuation Pause) 20M->10M(2000M) 5.0ms
[2026-11-11T10:00:02.000+0900][2.000s][info][gc] GC(2) Pause Remark 4.0ms
[2026-11-11T10:00:05.000+0900][5.000s][info][gc] GC(3) Pause Remark 50M->10M(2000M) 4.0ms
[2026-11-11T10:00:10.000+0900][10.000s][info][gc] GC(4) Old regions: 10->260
[2026-11-11T10:00:10.000+0900][10.000s][info][gc] GC(4) Pause Young (Normal) (G1 Evacuation Pause) 1010M->272M(2000M) 5.0ms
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
    Assert-Equal 200 ([math]::Round([double]$rateJvm.promo['割り当て速度平均 (MB/秒)'])) 'ヒープ値が欠けた Remark をまたぐ 40 MB と 5 秒は測定対象外'
    Assert-Equal 50 ([math]::Round([double]$rateJvm.promo['昇格速度平均 (MB/秒)'])) '昇格と割り当てが両方測定できた間隔の速度 (最初の GC の 10 MB を除外)'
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
    # 時系列はグラフと同じくログの日の 0:00 から区切る (7 分: 00:00 ～ 10:25 を含む区間 = 90 区間。見出しなど 10 行 + 90 行)
    $taskDataRows = @($taskEdge['タスク負荷データ'].row).Count
    Assert-Equal 98 $taskDataRows "非約数 TaskBucketMinutes=7 でも 0:00 起点・最終時刻を含む区間まで (実際: $taskDataRows 行)"
    Assert-Equal ([datetime]'2026-11-11 00:00').ToOADate() ([double](Get-CellText $taskEdge['タスク負荷データ'] 'A11')) 'TaskBucketMinutes=7: 先頭の区間は 0:00'
    Assert-Equal ([datetime]'2026-11-11 10:23').ToOADate() ([double](Get-CellText $taskEdge['タスク負荷データ'] 'A100')) 'TaskBucketMinutes=7: 最後の区間は最終時刻 10:25 を含む 10:23'

    $longTaskZip = Join-Path $caseDir 'long-task.zip'
    New-LogZip $longTaskZip @{
        'front/logs/api/mid/task1/access_log.log' = @'
10.0.0.1 - - [01/Jan/2022:00:00:00 +0900] "GET /a HTTP/1.1" 200 10
10.0.0.1 - - [01/Jan/2026:00:00:00 +0900] "GET /a HTTP/1.1" 200 10
'@
    }
    # タスク負荷データは終了日の 0:00 からのため、ログの期間が長くても 1 日分 (Excel の行数の上限を超えない)
    [void](& $analyzer -ZipPath $longTaskZip -OutputPath $report -TaskBucketMinutes 1 -WarningAction SilentlyContinue)
    $longTask = Read-Report $report
    Assert-Equal ([datetime]'2026-01-01 00:00').ToOADate() ([double](Get-CellText $longTask['タスク負荷データ'] 'A11')) '長期間のログ: タスク負荷データは終了日の 0:00 から'
    Assert-Equal $null (Get-CellText $longTask['タスク負荷データ'] 'A12') '長期間のログ: タスク負荷データは最終時刻を含む区間まで'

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
    Assert-Equal '2' $graphSvcRow[1].InnerText 'サービス名大小文字の統合 (グラフデータ 終了日)'
    $taskCaseRow = @((Get-SheetRows $caseSheets['タスク負荷分散']).ToArray() | Where-Object { $_['E'] -like 'access_log*' })[0]
    Assert-Equal '1' $taskCaseRow['F'] 'サービス名大小文字の統合 (同一タスクの統合)'
    Assert-Equal '2' $taskCaseRow['H'] 'サービス名大小文字の統合 (リクエスト数合計)'

    # グラフ・グラフデータ・タスク負荷データの時間軸: 集計単位 1 時間 / 30 分 / 10 分 (既定 1 時間)、
    # 開始はログの終了日 (最終時刻の日付) の 0:00、終了はログの最終時刻を含む区間 (終了日より前のログはグラフの対象外)
    $periodZip = Join-Path $caseDir 'graph-period.zip'
    $periodAcc = [Text.StringBuilder]::new()
    foreach ($ts in '02/Dec/2026:09:40:00', '02/Dec/2026:18:05:00', '03/Dec/2026:14:20:00') {
        [void]$periodAcc.AppendLine(('10.16.100.183 - - [{0} +0900] "POST /api HTTP/1.1" 200 10 "-" "Apache-HttpClient/4.5.14 (Java/21)"' -f $ts))
    }
    New-LogZip $periodZip ([ordered]@{
        'front/logs/api/app.log' = "2026-12-02 09:41:00,000 ERROR [app] (t) e1`n2026-12-03 14:17:00,000 ERROR [app] (t) e2`n"
        'front/logs/api/mid/0123456789abcdef0123456789abcdef/access_log.log' = $periodAcc.ToString()
    })
    [void](& $analyzer -ZipPath $periodZip -OutputPath $report)
    Test-WorkbookStructure $report
    $pSheets = Read-Report $report
    $pNames = Get-DefinedNames $report
    Assert-Equal '1 時間' (Get-CellText $pSheets['グラフ'] 'C3') 'グラフ: 集計単位の初期表示は 1 時間'
    Assert-Equal '終了日 12/03 0:00 ～' (Get-CellText $pSheets['グラフ'] 'F3') 'グラフ: 表示期間は終了日の 0:00 から (選択なし)'
    Assert-Equal $true $pNames['GraphUnitNo'].Contains('{"1 時間","30 分","10 分"}') "グラフ: 集計単位の選択肢 (実際: $($pNames['GraphUnitNo']))"
    Assert-Equal '1' $pNames['GraphPeriodNo'] 'グラフ: 表示期間は終了日の 1 つのみ'
    Assert-Equal 'CHOOSE(GraphPeriodNo,1)' $pNames['GraphStart1'] 'グラフ: 1 時間の表は先頭 (終了日の 0:00) から'
    Assert-Equal 'CHOOSE(GraphPeriodNo,1)' $pNames['GraphStart3'] 'グラフ: 10 分の表は先頭 (終了日の 0:00) から'
    $gd = $pSheets['グラフデータ']
    Assert-Equal '■ ECS サービス別 発生件数 (終了日: 2026/12/03 00:00 ～)' (Get-CellText $gd 'A4') 'グラフデータ: 開始は終了日の 0:00'
    Assert-Equal $true (Get-CellText $gd 'A3').Contains('ログの終了日 (2026/12/03) の 0:00 から') 'グラフデータ: 時間軸の説明'
    # 時間帯別の表 (見出し 10 行目、1 行目 = 11 行目): 1 時間 = A 列 15 区間、30 分 = G 列 29 区間、10 分 = M 列 87 区間
    Assert-Equal '00:00' (Get-CellText $gd 'A11') 'グラフデータ: 1 時間の先頭は終了日の 0:00'
    Assert-Equal '14:00' (Get-CellText $gd 'A25') 'グラフデータ: 1 時間の最後は最終時刻 14:20 を含む区間'
    Assert-Equal $null (Get-CellText $gd 'A26') 'グラフデータ: 1 時間は最終時刻を含む区間で終わる'
    Assert-Equal '00:00' (Get-CellText $gd 'G11') 'グラフデータ: 30 分の先頭は終了日の 0:00'
    Assert-Equal '14:00' (Get-CellText $gd 'G39') 'グラフデータ: 30 分の最後'
    Assert-Equal '00:00' (Get-CellText $gd 'M11') 'グラフデータ: 10 分の先頭は終了日の 0:00'
    Assert-Equal '14:20' (Get-CellText $gd 'M97') 'グラフデータ: 10 分の最後'
    Assert-Equal $null (Get-CellText $gd 'M98') 'グラフデータ: 10 分は最終時刻を含む区間で終わる'
    Assert-Equal '1' (Get-CellText $gd 'B25') 'グラフデータ: 14:17 のエラーは 14:00 の区間'
    Assert-Equal '0' (Get-CellText $gd 'B20') 'グラフデータ: 前日 09:41 のエラーは含まない'
    $td = $pSheets['タスク負荷データ']
    Assert-Equal $true (Get-CellText $td 'A2').Contains('時系列は 1 時間ごとに集計 (ログの終了日の 0:00 から') 'タスク負荷データ: グラフと同じ 1 時間・終了日の 0:00 起点'
    Assert-Equal ([datetime]'2026-12-03 00:00').ToOADate() ([double](Get-CellText $td 'A11')) 'タスク負荷データ: 先頭はグラフと同じ 12/03 0:00'
    Assert-Equal ([datetime]'2026-12-03 14:00').ToOADate() ([double](Get-CellText $td 'A25')) 'タスク負荷データ: 最後はグラフと同じ 12/03 14:00 の区間'
    Assert-Equal $null (Get-CellText $td 'A26') 'タスク負荷データ: グラフと同じ区間数'
    Assert-Equal '1' (Get-CellText $td 'B25') 'タスク負荷データ: 14:20 のリクエストは 14:00 の区間'
    # タスク負荷時間帯シートも対象期間 (ログの終了日の 0:00 ～ 終了時刻)。前日の分は含めない
    Assert-Equal ([datetime]'2026-12-03 00:00').ToOADate() ([double](Get-CellText $pSheets['タスク負荷時間帯'] 'A7')) 'タスク負荷時間帯: 終了日の 0:00 の時間帯から表示'
    # 初期表示の変更: -BucketMinutes 10 (タスク負荷データも 10 分)。-PeriodDays は廃止 (指定しても警告のみ)
    $pdWarn = $null
    [void](& $analyzer -ZipPath $periodZip -OutputPath $report -BucketMinutes 10 -PeriodDays 3 -WarningVariable pdWarn -WarningAction SilentlyContinue)
    $pSheets = Read-Report $report
    Assert-Equal '10 分' (Get-CellText $pSheets['グラフ'] 'C3') 'グラフ: -BucketMinutes 10 で初期表示 10 分'
    Assert-Equal '終了日 12/03 0:00 ～' (Get-CellText $pSheets['グラフ'] 'F3') 'グラフ: -PeriodDays を指定しても終了日の 0:00 から'
    Assert-Equal $true (@($pdWarn | Where-Object { "$_".Contains('PeriodDays') }).Count -ge 1) '-PeriodDays の指定は警告'
    Assert-Equal ([datetime]'2026-12-03 00:00').ToOADate() ([double](Get-CellText $pSheets['タスク負荷データ'] 'A11')) 'タスク負荷データ (10 分): 先頭は終了日の 0:00'
    Assert-Equal ([datetime]'2026-12-03 14:20').ToOADate() ([double](Get-CellText $pSheets['タスク負荷データ'] 'A97')) 'タスク負荷データ (10 分): 最後は 14:20 の区間'
    # 互換: -BucketHours 6 は選択肢に加えて初期表示にする
    [void](& $analyzer -ZipPath $periodZip -OutputPath $report -BucketHours 6)
    Assert-Equal '6 時間' (Get-CellText (Read-Report $report)['グラフ'] 'C3') 'グラフ: -BucketHours 6 (互換) で初期表示 6 時間'
    Assert-Equal $true (Get-DefinedNames $report)['GraphUnitNo'].Contains('{"6 時間","1 時間","30 分","10 分"}') 'グラフ: -BucketHours 6 は選択肢に追加'
    # 対象期間: グラフ以外のすべてのシート (分析・一覧・件数・タスク負荷時間帯) も、ログの終了日の 0:00 ～ 終了時刻
    $pWin = Read-Report $report
    Assert-Equal '1' ($pWin['サマリー'].row | Where-Object { $_.FirstChild.InnerText -eq '合計' }).c[2].InnerText 'サマリー: 前日 09:41 の AP エラーは件数に含めない'
    $pWinErrs = Get-TableRows $pWin['AP_エラー一覧']
    Assert-Equal 1 $pWinErrs.Length 'AP_エラー一覧: 前日のエラーは出力しない'
    Assert-Equal ([datetime]'2026-12-03 00:00').ToOADate() ([double](Get-CellText $pWin['タスク負荷時間帯'] 'A7')) 'タスク負荷時間帯: 対象期間 (終了日の 0:00) から表示'
    Assert-Equal 'AP エラー 1 件 / タスク負荷 (行・リクエスト) 2 件 / MW アクセス (リクエスト) 2 件' ($pWin['サマリー'].row | Where-Object { $_.FirstChild.InnerText -eq '対象期間外 (集計から除外)' }).c[1].InnerText 'サマリー: 対象期間外として除いた件数'

    # 対象期間の開始時刻の変更 (-AnalysisStart。画面では -StartTimeSelector のダイアログ): 終了時刻 (ログの最終時刻) は変わらず、
    # すべてのシート・グラフの時間軸が開始時刻に従う。区間の区切りは 0:00 起点で、最初の区間は開始時刻を含む区間
    [void](& $analyzer -ZipPath $periodZip -OutputPath $report -AnalysisStart '2026-12-03 09:30')
    Test-WorkbookStructure $report
    $aSheets = Read-Report $report
    $aWin = ($aSheets['サマリー'].row | Where-Object { $_.FirstChild.InnerText -eq '対象期間' }).c[1].InnerText
    Assert-Equal $true $aWin.StartsWith('2026/12/03 09:30:00 ～ 2026/12/03 14:20:00 (開始時刻 ～ 終了時刻') "解析開始 09:30: サマリーの対象期間 (実際: $aWin)"
    Assert-Equal $true ($aWin.Contains('開始時刻 = 指定 (パラメーター -AnalysisStart。既定のログの終了日の 0:00 = 2026/12/03 00:00 から変更)') -and $aWin.Contains('終了時刻 = 読み込んだ出力対象のログのタイムスタンプの最大値')) '解析開始 09:30: 指定したことと既定値・終了時刻の説明'
    Assert-Equal '指定開始 12/03 9:30 ～' (Get-CellText $aSheets['グラフ'] 'F3') '解析開始 09:30: グラフの表示期間'
    Assert-Equal $true (Get-CellText $aSheets['グラフ'] 'I3').Contains('指定した開始時刻 (2026/12/03 09:30) から') '解析開始 09:30: グラフの時間軸の説明'
    $agd = $aSheets['グラフデータ']
    Assert-Equal '09:00' (Get-CellText $agd 'A11') '解析開始 09:30: 1 時間の先頭は開始時刻を含む 09:00 の区間'
    Assert-Equal '14:00' (Get-CellText $agd 'A16') '解析開始 09:30: 1 時間の最後は最終時刻を含む区間'
    Assert-Equal $null (Get-CellText $agd 'A17') '解析開始 09:30: 1 時間は最終時刻を含む区間で終わる'
    Assert-Equal '09:30' (Get-CellText $agd 'G11') '解析開始 09:30: 30 分の先頭'
    Assert-Equal '14:00' (Get-CellText $agd 'G20') '解析開始 09:30: 30 分の最後'
    Assert-Equal '09:30' (Get-CellText $agd 'M11') '解析開始 09:30: 10 分の先頭'
    Assert-Equal '14:20' (Get-CellText $agd 'M40') '解析開始 09:30: 10 分の最後'
    Assert-Equal $null (Get-CellText $agd 'M41') '解析開始 09:30: 10 分は最終時刻を含む区間で終わる'
    Assert-Equal '1' (Get-CellText $agd 'B16') '解析開始 09:30: 14:17 のエラーは 14:00 の区間'
    Assert-Equal $true (Get-CellText $agd 'A4').Contains('2026/12/03 09:30') '解析開始 09:30: グラフデータの見出しに開始時刻'
    $atd = $aSheets['タスク負荷データ']
    Assert-Equal ([datetime]'2026-12-03 09:00').ToOADate() ([double](Get-CellText $atd 'A11')) '解析開始 09:30: タスク負荷データの先頭は開始時刻を含む 09:00 の区間'
    Assert-Equal ([datetime]'2026-12-03 14:00').ToOADate() ([double](Get-CellText $atd 'A16')) '解析開始 09:30: タスク負荷データの最後'
    Assert-Equal $null (Get-CellText $atd 'A17') '解析開始 09:30: タスク負荷データはグラフと同じ区間数'
    Assert-Equal $true (Get-CellText $atd 'A2').Contains('指定した開始時刻 (2026/12/03 09:30) から') '解析開始 09:30: タスク負荷データの説明'
    Assert-Equal ([datetime]'2026-12-03 09:00').ToOADate() ([double](Get-CellText $aSheets['タスク負荷時間帯'] 'A7')) '解析開始 09:30: タスク負荷時間帯は開始時刻を含む 09:00 の時間帯から'
    Assert-Equal 'AP エラー 1 件 / タスク負荷 (行・リクエスト) 2 件 / MW アクセス (リクエスト) 2 件' ($aSheets['サマリー'].row | Where-Object { $_.FirstChild.InnerText -eq '対象期間外 (集計から除外)' }).c[1].InnerText '解析開始 09:30: 対象期間外の件数 (前日分)'
    # 開始時刻をずらすと、その前の記録は全シートで除外される (14:18 開始 → 14:17 のエラーは除外、14:20 のアクセスは残る)
    [void](& $analyzer -ZipPath $periodZip -OutputPath $report -AnalysisStart '2026-12-03 14:18')
    $a2 = Read-Report $report
    Assert-Equal $false $a2['AP_エラー一覧'].InnerText.Contains('e2') '解析開始 14:18: 14:17 のエラーは一覧から除外'
    Assert-Equal '0' ($a2['サマリー'].row | Where-Object { $_.FirstChild.InnerText -eq '合計' }).c[2].InnerText '解析開始 14:18: サマリーの AP エラー件数'
    Assert-Equal 'AP エラー 2 件 / タスク負荷 (行・リクエスト) 2 件 / MW アクセス (リクエスト) 2 件' ($a2['サマリー'].row | Where-Object { $_.FirstChild.InnerText -eq '対象期間外 (集計から除外)' }).c[1].InnerText '解析開始 14:18: 対象期間外の件数'
    Assert-Equal '14:00' (Get-CellText $a2['グラフデータ'] 'A11') '解析開始 14:18: 1 時間の先頭は 14:00'
    Assert-Equal $null (Get-CellText $a2['グラフデータ'] 'A12') '解析開始 14:18: 1 時間は 1 区間'
    Assert-Equal '14:10' (Get-CellText $a2['グラフデータ'] 'M11') '解析開始 14:18: 10 分の先頭は 14:10'
    Assert-Equal '14:20' (Get-CellText $a2['グラフデータ'] 'M12') '解析開始 14:18: 10 分の最後は 14:20'
    # 終了日より前の日付も指定できる (複数日: 時間軸は MM/dd HH:mm 形式。前日の記録も集計に含む)
    [void](& $analyzer -ZipPath $periodZip -OutputPath $report -AnalysisStart '2026-12-02 09:00')
    Test-WorkbookStructure $report
    $a3 = Read-Report $report
    Assert-Equal '指定開始 12/02 9:00 ～' (Get-CellText $a3['グラフ'] 'F3') '解析開始 前日 09:00: グラフの表示期間'
    Assert-Equal '12/02 09:00' (Get-CellText $a3['グラフデータ'] 'A11') '解析開始 前日 09:00: 1 時間の先頭 (複数日は MM/dd HH:mm)'
    Assert-Equal '12/03 14:00' (Get-CellText $a3['グラフデータ'] 'A40') '解析開始 前日 09:00: 1 時間の最後'
    Assert-Equal $null (Get-CellText $a3['グラフデータ'] 'A41') '解析開始 前日 09:00: 1 時間は最終時刻を含む区間で終わる'
    Assert-Equal '1' (Get-CellText $a3['グラフデータ'] 'B11') '解析開始 前日 09:00: 前日 09:41 のエラーも集計'
    Assert-Equal '1' (Get-CellText $a3['グラフデータ'] 'B40') '解析開始 前日 09:00: 14:17 のエラー'
    Assert-Equal $true ($a3['AP_エラー一覧'].InnerText.Contains('e1') -and $a3['AP_エラー一覧'].InnerText.Contains('e2')) '解析開始 前日 09:00: 前日のエラーも一覧に出力'
    Assert-Equal 'なし' ($a3['サマリー'].row | Where-Object { $_.FirstChild.InnerText -eq '対象期間外 (集計から除外)' }).c[1].InnerText '解析開始 前日 09:00: 除外なし'
    Assert-Equal ([datetime]'2026-12-02 09:00').ToOADate() ([double](Get-CellText $a3['タスク負荷データ'] 'A11')) '解析開始 前日 09:00: タスク負荷データの先頭'
    Assert-Equal ([datetime]'2026-12-02 09:00').ToOADate() ([double](Get-CellText $a3['タスク負荷時間帯'] 'A7')) '解析開始 前日 09:00: タスク負荷時間帯の先頭'
    # 既定と同じ時刻 (終了日の 0:00) の指定は「既定」のまま。終了時刻以降は指定できない
    [void](& $analyzer -ZipPath $periodZip -OutputPath $report -AnalysisStart '2026-12-03 00:00')
    Assert-Equal $true (((Read-Report $report)['サマリー'].row | Where-Object { $_.FirstChild.InnerText -eq '対象期間' }).c[1].InnerText.Contains('開始時刻 = ログの終了日の 0:00 (既定)')) '解析開始 = 既定と同じ: 既定のまま'
    Assert-Fails { & $analyzer -ZipPath $periodZip -OutputPath $report -AnalysisStart '2026-12-03 14:21' } '終了時刻'
    Assert-Fails { & $analyzer -ZipPath $periodZip -OutputPath $report -AnalysisStart '2026-12-03 14:20' } '終了時刻'
    # 画面のダイアログ (-StartTimeSelector): 既定の開始時刻・終了時刻・ログの最初の時刻を渡し、返された開始時刻を使う
    $selRec = @{}
    $selBlock = { param($DefaultStart, $EndTime, $Earliest) $selRec['Default'] = $DefaultStart; $selRec['End'] = $EndTime; $selRec['Earliest'] = $Earliest; return [datetime]'2026-12-03 10:00' }.GetNewClosure()
    [void](& $analyzer -ZipPath $periodZip -OutputPath $report -StartTimeSelector $selBlock)
    Assert-Equal ([datetime]'2026-12-03 00:00') $selRec['Default'] 'ダイアログ: 既定の開始時刻は終了日の 0:00'
    Assert-Equal ([datetime]'2026-12-03 14:20:00') $selRec['End'] 'ダイアログ: 終了時刻はログのタイムスタンプの最大値'
    Assert-Equal ([datetime]'2026-12-02 09:40:00') $selRec['Earliest'] 'ダイアログ: ログの最初のタイムスタンプ'
    $selSheets = Read-Report $report
    Assert-Equal '指定開始 12/03 10:00 ～' (Get-CellText $selSheets['グラフ'] 'F3') 'ダイアログで指定した開始時刻をグラフに反映'
    Assert-Equal $true (($selSheets['サマリー'].row | Where-Object { $_.FirstChild.InnerText -eq '対象期間' }).c[1].InnerText.Contains('開始時刻 = 指定 (画面で指定。')) 'ダイアログで指定したことをサマリーに出力'
    $selRec.Clear()
    $selDefault = { param($DefaultStart, $EndTime, $Earliest) return $DefaultStart }
    [void](& $analyzer -ZipPath $periodZip -OutputPath $report -StartTimeSelector $selDefault)
    Assert-Equal '終了日 12/03 0:00 ～' (Get-CellText (Read-Report $report)['グラフ'] 'F3') 'ダイアログで既定のまま (OK): 終了日の 0:00'
    $selCancel = { param($DefaultStart, $EndTime, $Earliest) return $null }
    Assert-Fails { & $analyzer -ZipPath $periodZip -OutputPath $report -StartTimeSelector $selCancel } '解析を中止しました'
    # -AnalysisStart を指定した場合はダイアログを呼び出さない
    $selRec.Clear()
    [void](& $analyzer -ZipPath $periodZip -OutputPath $report -AnalysisStart '2026-12-03 11:00' -StartTimeSelector $selBlock)
    Assert-Equal 0 $selRec.Count '-AnalysisStart 指定時はダイアログを呼び出さない'
    Assert-Equal '指定開始 12/03 11:00 ～' (Get-CellText (Read-Report $report)['グラフ'] 'F3') '-AnalysisStart が優先'

    # dbloader0log-<IP> (ローテートされず前日以前の行が残るログ) の対象期間外のエラー・警告・SQL・検索一致は、どのシートにも出力しない
    $dbZip = Join-Path $caseDir 'dbloader-window.zip'
    New-LogZip $dbZip ([ordered]@{
        'front/logs/api/app.log' = "2026-12-03 09:00:00,000 INFO [app] (t) start`n2026-12-03 14:20:00,000 ERROR [app] (t) app-in-window`n"
        'front/logs/api/dbloader0log-10.19.130.5' = "2026-11-28 10:00:00,000 ERROR [db] (t) db-old-error`n2026-12-01 10:00:00,000 INFO [db] (t) SQL: select old_value from t where id = ?, 1`n2026-12-02 23:59:59,000 WARN [db] (t) db-old-warn`n2026-12-03 00:00:00,000 ERROR [db] (t) db-midnight-error`n2026-12-03 08:00:00,000 INFO [db] (t) SQL: select new_value from t where id = ?, 2`n"
    })
    [void](& $analyzer -ZipPath $dbZip -OutputPath $report -SearchText 'db-')
    Test-WorkbookStructure $report
    $db = Read-Report $report
    $dbSum = $db['サマリー']
    $dbWin = ($dbSum.row | Where-Object { $_.FirstChild.InnerText -eq '対象期間' }).c[1].InnerText
    Assert-Equal $true $dbWin.StartsWith('2026/12/03 00:00:00 ～ 2026/12/03 14:20:00 (開始時刻 ～ 終了時刻') "dbloader: 対象期間 (実際: $dbWin)"
    Assert-Equal $true $dbWin.Contains('front/logs/api/app.log の 2026/12/03 14:20:00') "dbloader: 終了時刻のファイル (実際: $dbWin)"
    Assert-Equal 'AP エラー 1 件 / AP 警告 1 件 / SQL 1 件 / 検索結果 2 件' ($dbSum.row | Where-Object { $_.FirstChild.InnerText -eq '対象期間外 (集計から除外)' }).c[1].InnerText 'dbloader: 対象期間外として除いた件数'
    Assert-Equal '2026/11/28 10:00:00 ～ 2026/12/03 14:20:00' ($dbSum.row | Where-Object { $_.FirstChild.InnerText -eq 'ログの全期間 (参考)' }).c[1].InnerText 'dbloader: ログの全期間 (参考)'
    Assert-Equal '2' ($dbSum.row | Where-Object { $_.FirstChild.InnerText -eq '合計' }).c[2].InnerText 'dbloader: AP エラーは対象期間内の 2 件 (終了日の 0:00 ちょうどを含む)'
    $dbErrRows = Get-TableRows $db['AP_エラー一覧']
    $dbErrs = @($dbErrRows | ForEach-Object { $_['エラーの内容 (メッセージ)'] })
    Assert-Equal 2 $dbErrs.Count 'dbloader: AP_エラー一覧は 2 件'
    Assert-Equal 0 @($dbErrs | Where-Object { "$_".Contains('db-old-error') }).Count 'dbloader: 対象期間外のエラーは一覧に出さない'
    Assert-Equal 1 @($dbErrs | Where-Object { "$_".Contains('db-midnight-error') }).Count 'dbloader: 終了日の 0:00 のエラーは一覧に出す'
    $dbAllText = (@($db.Keys | Where-Object { $_ -ne '対象ファイル' -and $_ -ne 'サマリー' } | ForEach-Object { $db[$_].InnerText }) -join "`n")
    Assert-Equal $false $dbAllText.Contains('db-old-error') 'dbloader: 対象期間外のエラーはどのシートにも出さない'
    Assert-Equal $false $dbAllText.Contains('db-old-warn') 'dbloader: 対象期間外の警告はどのシートにも出さない'
    Assert-Equal $false $dbAllText.Contains('old_value') 'dbloader: 対象期間外の SQL はどのシートにも出さない'
    Assert-Equal $true $dbAllText.Contains('new_value') 'dbloader: 対象期間内の SQL は出す'
    $dbHitRows = Get-TableRows $db['検索結果']
    $dbHits = @($dbHitRows | Where-Object { "$($_.Values)".Contains('db-') })
    Assert-Equal 1 $dbHits.Count 'dbloader: 検索結果は対象期間内の 1 行'
    $dbFileRows = Get-TableRows $db['対象ファイル']
    $dbFile = @($dbFileRows | Where-Object { $_['zip 内のパス'] -eq 'front/logs/api/dbloader0log-10.19.130.5' })[0]
    Assert-Equal '5' $dbFile['対象期間外(除外件数)'] 'dbloader: 対象ファイルの対象期間外 (除外件数)'
    Assert-Equal '1' $dbFile['エラー件数'] 'dbloader: 対象ファイルのエラー件数は対象期間内'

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
    # 一覧に出力するのは ErrorFlag が 0 以外の行だけ (XML は 3 件: ErrorFlag 0 (REQ-OK) は出力しない。List<String> と <init> は XML として数えない)
    Assert-Equal 2 @($rawSheets['tracelog_XML一覧'].row | Where-Object { [int]$_.r -gt 4 }).Count 'tracelog XML の一覧は ErrorFlag が 0 以外の 2 件'
    Assert-Equal $false $rawSheets['tracelog_XML一覧'].InnerText.Contains('REQ-OK') 'tracelog XML: ErrorFlag=0 の行は一覧に出力しない'
    Assert-Equal $true (Get-CellText $rawSheets['tracelog_XML一覧'] 'A2').Contains('ErrorFlag が異常な 2 件のみ出力') 'tracelog XML の注記: 異常のみ出力'
    Assert-Equal $true (Get-CellText $rawSheets['tracelog_XML一覧'] 'A2').Contains('XML 全 3 行 (正常な 1 行は出力しません)') 'tracelog XML の注記: 全件数と出力しない件数'
    Assert-Equal $true (Get-CellText $rawSheets['tracelog_XML一覧'] 'A3').Contains('正常とみなし、出力しません: 値なし、0 を表す数値 (0・00・0.0・-0 など)、false、none、normal、ok、「-」。') 'tracelog XML の注記: 正常とみなす値の定義'
    $txHdrRaw = Get-HeaderCellStyles $rawSheets['tracelog_XML一覧']
    Assert-Equal '38' $txHdrRaw['ErrorFlag(★重要)'] 'ErrorFlag 見出しの強調スタイル'
    Assert-Equal $false $txHdrRaw.ContainsKey('InfraHeader/ReqId') 'Raw モードでは tracelog XML を列展開しない'
    $txRow2Raw = Get-TableRow $rawSheets['tracelog_XML一覧'] 5
    $txRow3Raw = Get-TableRow $rawSheets['tracelog_XML一覧'] 6
    $txSt2Raw = Get-TableCellStyles $rawSheets['tracelog_XML一覧'] 5
    $txSt3Raw = Get-TableCellStyles $rawSheets['tracelog_XML一覧'] 6
    Assert-Equal '1' $txRow2Raw['ErrorFlag(★重要)'] 'tracelog Raw ErrorFlag 異常値 (1)'
    Assert-Equal '39' $txSt2Raw['ErrorFlag(★重要)'] 'tracelog Raw ErrorFlag 異常セルの赤強調スタイル'
    Assert-Equal 'true' $txRow3Raw['ErrorFlag(★重要)'] 'tracelog Raw 途中切れ XML の ErrorFlag 抽出 (true)'
    Assert-Equal '39' $txSt3Raw['ErrorFlag(★重要)'] 'tracelog Raw ErrorFlag (true) の赤強調スタイル'
    Assert-Equal '10.3.193.122' $txRow2Raw['IP アドレス'] 'tracelog ファイル名からの IP アドレス抽出'
    Assert-Equal $true ($txRow2Raw['XML 全文※全文はセルを選択して確認'].Contains('<CA><InfraHeader><ErrorFlag>1</ErrorFlag>')) 'tracelog Raw XML 全文保持'

    $axHdrRaw = Get-HeaderCellStyles $rawSheets['accesslog一覧']
    Assert-Equal '38' $axHdrRaw['CA_ERRORFLG'] 'accesslog CA_ERRORFLG 見出しの強調スタイル'
    Assert-Equal $false $axHdrRaw.ContainsKey('IPADDRESS') 'Raw モードでは CA_ERRORFLG 以外を列展開しない'
    # accesslog は 3 件 (CA_ERRORFLG が 0 / 1 / 0)。一覧に出力するのは CA_ERRORFLG が 0 以外の 1 件だけ
    Assert-Equal 1 @($rawSheets['accesslog一覧'].row | Where-Object { [int]$_.r -gt 4 }).Count 'accesslog の一覧は CA_ERRORFLG が 0 以外の 1 件'
    Assert-Equal $true (Get-CellText $rawSheets['accesslog一覧'] 'A2').Contains('CA_ERRORFLG が異常な 1 件のみ出力') 'accesslog の注記: 異常のみ出力'
    Assert-Equal $true (Get-CellText $rawSheets['accesslog一覧'] 'A2').Contains('XML 全 3 行 (正常な 2 行は出力しません)') 'accesslog の注記: 全件数と出力しない件数'
    $axRow1Raw = Get-TableRow $rawSheets['accesslog一覧'] 5
    $axRow2Raw = $axRow1Raw
    $axSt2Raw = Get-TableCellStyles $rawSheets['accesslog一覧'] 5
    Assert-Equal '1' $axRow2Raw['CA_ERRORFLG'] 'accesslog Raw モードでも CA_ERRORFLG=1 を必ず展開'
    Assert-Equal '39' $axSt2Raw['CA_ERRORFLG'] 'accesslog CA_ERRORFLG=1 の赤強調スタイル'
    Assert-Equal '' $axRow1Raw['XML 以外の出力内容(レベル・スレッドなど)'] 'タイムスタンプ直後のカンマを整形'
    Assert-Equal $true ($axRow1Raw['XML 全文※全文はセルを選択して確認'].Contains('<IPADDRESS>10.16.100.184</IPADDRESS>')) 'accesslog Raw XML 全文保持'
    $httpRowRaw = ($rawSheets['サマリー'].row | Where-Object { $_.FirstChild.InnerText -eq 'HTTP 合計' })
    Assert-Equal '3,1,0,1,2,100' (($httpRowRaw.c[2..7] | ForEach-Object InnerText) -join ',') 'Raw モードでも HTTP ステータス集計を維持'
    # サマリーの「HTTP 応答」欄はミドルウェアの access_log で判断する (JMeter 3 件: 200 / 500 / 200、ヘルスチェック 3 件: 200 / 503 / 200、通常 2 件: 200 / 400)
    $httpOv = Get-OverviewText $rawSheets['サマリー'] 'HTTP 応答'
    foreach ($part in @(
            'ミドルウェアの access_log (',
            '合計 8 リクエスト) の HTTP ステータスで判断しています。',
            'JMeter (負荷試験) のリクエスト 3 件: 2xx (成功) 2 件 (66.67%)、3xx (リダイレクト) 0 件、4xx (クライアントエラー) 0 件 (0.00%)、5xx (サーバーエラー) 1 件 (33.33%)。',
            'エラー率 (4xx + 5xx) は 33.33% です',
            'ヘルスチェック 3 件 (うち 4xx / 5xx 1 件)', '通常リクエスト 2 件 (うち 4xx / 5xx 1 件)',
            '5xx はサーバー側', 'ELB がタスクを異常と判定した可能性', '「MWアクセス集計」シート',
            'アプリケーションの accesslog (XML) では、判定できた 1 件のうち 4xx が 0 件、5xx が 1 件')) {
        Assert-Equal $true $httpOv.Contains($part) "サマリーの HTTP 応答: [$part] を含む (実際: $httpOv)"
    }

    # 2) 同じ WorkPath のまま Expand モードへ切替 -> チェックポイントを再解析して全 XML 項目を展開
    [void](& $analyzer -ZipPath $featZip -OutputPath $report -WorkPath $featWork -TraceXmlMode Expand -AccessXmlMode Expand)
    $expSheets = Read-Report $report
    $txHdrExp = Get-HeaderCellStyles $expSheets['tracelog_XML一覧']
    Assert-Equal '38' $txHdrExp['ErrorFlag(★重要)'] 'Expand モード ErrorFlag 専用列の見出し'
    Assert-Equal '38' $txHdrExp['InfraHeader/ErrorFlag'] 'Expand モード 階層付き ErrorFlag 列の見出しも強調'
    Assert-Equal $true $txHdrExp.ContainsKey('InfraHeader/ReqId') 'Expand モードで tracelog XML の列を展開'
    $txRow2Exp = Get-TableRow $expSheets['tracelog_XML一覧'] 5
    $txSt2Exp = Get-TableCellStyles $expSheets['tracelog_XML一覧'] 5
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
    Assert-Equal '1' $axRow1Exp['CA_ERRORFLG'] 'accesslog Expand CA_ERRORFLG=1 (0 の行は一覧に出さない)'
    Assert-Equal '10.16.100.184' $axRow1Exp['IPADDRESS'] 'accesslog Expand IPADDRESS'
    Assert-Equal 'u02' $axRow1Exp['USER'] 'accesslog Expand USER'
    Assert-Equal '/iwinmichl/api_esys/pas' $axRow1Exp['API'] 'accesslog Expand API'
    Assert-Equal $false $expSheets['accesslog一覧'].InnerText.Contains('u01') 'accesslog Expand: CA_ERRORFLG=0 の行は一覧に出力しない'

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

    # 4) 一覧の出力上限 (-MaxTraceXmlRows / -MaxAccessRows、既定は全件) と概要シート (ErrorFlag / CA_ERRORFLG の時間帯別件数分布。常に全件で集計)
    Assert-Equal 2 @($expSheets['tracelog_XML一覧'].row | Where-Object { [int]$_.r -gt 4 }).Count '既定 (全件): tracelog_XML一覧 は ErrorFlag が 0 以外の全 2 行'
    Assert-Equal $false (Get-CellText $expSheets['tracelog_XML一覧'] 'A2').Contains('(上限 -MaxTraceXmlRows') '既定 (全件): 打ち切りの注意なし'
    [void](& $analyzer -ZipPath $featZip -OutputPath $report -WorkPath $featWork -MaxTraceXmlRows 1 -MaxAccessRows 1)
    Test-WorkbookStructure $report
    $limSheets = Read-Report $report
    $wbZip = [IO.Compression.ZipFile]::OpenRead($report)
    try {
        $wbReader = [IO.StreamReader]::new($wbZip.GetEntry('xl/workbook.xml').Open())
        try { $wbXml = [xml]$wbReader.ReadToEnd() } finally { $wbReader.Dispose() }
    }
    finally { $wbZip.Dispose() }
    $limOrder = @($wbXml.workbook.sheets.sheet | ForEach-Object { $_.GetAttribute('name') })
    Assert-Equal ([array]::IndexOf($limOrder, 'tracelog_XML一覧') + 1) ([array]::IndexOf($limOrder, 'tracelog_XML概要')) 'tracelog_XML概要 は一覧の直後'
    Assert-Equal ([array]::IndexOf($limOrder, 'accesslog一覧') + 1) ([array]::IndexOf($limOrder, 'accesslog概要')) 'accesslog概要 は一覧の直後'
    Assert-Equal 1 @($limSheets['tracelog_XML一覧'].row | Where-Object { [int]$_.r -gt 4 }).Count '-MaxTraceXmlRows 1: 一覧は 1 行'
    Assert-Equal $true ((Get-CellText $limSheets['tracelog_XML一覧'] 'A2').Contains('ErrorFlag が異常 (正常値以外) の 2 件のうち 1 件のみ出力 (上限 -MaxTraceXmlRows') -and (Get-CellText $limSheets['tracelog_XML一覧'] 'A2').Contains('異常と判定した行のうち、zip 内の並び順で先に見つかった 1 件を時刻順に並べています')) '-MaxTraceXmlRows 1: 一覧の注意 (出力対象は ErrorFlag 異常の行)'
    Assert-Equal 1 @($limSheets['accesslog一覧'].row | Where-Object { [int]$_.r -gt 4 }).Count '-MaxAccessRows 1: 一覧は 1 行'
    $txOv = @((Get-SheetRows $limSheets['tracelog_XML概要']).ToArray())
    Assert-Equal $true ((Get-CellText $limSheets['tracelog_XML概要'] 'A2').Contains('一覧シートには ErrorFlag が異常な 2 行のうち 1 行 (出力上限) だけを出力していますが、') -and (Get-CellText $limSheets['tracelog_XML概要'] 'A2').Contains('正常な行を含む全 3 行を集計')) 'tracelog_XML概要: 一覧の条件・上限にかかわらず正常な行を含む全件を集計'
    $txVal = @{}
    foreach ($row in ($txOv | Where-Object { $_['D'] -eq '正常' -or $_['D'] -eq '異常' })) { $txVal[$row['A']] = $row['B'] + '/' + $row['D'] }
    Assert-Equal '1/正常' $txVal['0'] 'tracelog_XML概要: ErrorFlag=0 は 1 件・正常'
    Assert-Equal '1/異常' $txVal['1'] 'tracelog_XML概要: ErrorFlag=1 は 1 件・異常'
    Assert-Equal '1/異常' $txVal['true'] 'tracelog_XML概要: ErrorFlag=true は 1 件・異常'
    $txHdrIdx = -1
    for ($i = 0; $i -lt $txOv.Length; $i++) { if ($txOv[$i]['A'] -eq '時間帯 (開始)') { $txHdrIdx = $i } }
    Assert-Equal $true ($txHdrIdx -ge 0) 'tracelog_XML概要: 時間帯別の表がある'
    $txHdr = $txOv[$txHdrIdx]
    Assert-Equal 'ErrorFlag=0' $txHdr['B'] 'tracelog_XML概要: 正常値の列が先'
    $txH05 = $txOv[$txHdrIdx + 1]
    Assert-Equal ([datetime]'2026-12-02 05:00').ToOADate() ([double]$txH05['A']) 'tracelog_XML概要: 05:00 の時間帯'
    $txTotCol = @($txHdr.Keys | Where-Object { $txHdr[$_] -eq '合計' })[0]
    $txErrCol = @($txHdr.Keys | Where-Object { $txHdr[$_] -like '異常*' })[0]
    Assert-Equal '3' $txH05[$txTotCol] 'tracelog_XML概要: 05:00 の合計 3 件 (一覧に出力しなかった行を含む)'
    Assert-Equal '2' $txH05[$txErrCol] 'tracelog_XML概要: 05:00 の異常 2 件'
    $axOv = @((Get-SheetRows $limSheets['accesslog概要']).ToArray())
    $axVal = @{}
    foreach ($row in ($axOv | Where-Object { $_['D'] -eq '正常' -or $_['D'] -eq '異常' })) { $axVal[$row['A']] = $row['B'] + '/' + $row['D'] }
    Assert-Equal '2/正常' $axVal['0'] 'accesslog概要: CA_ERRORFLG=0 は 2 件・正常 (全件)'
    Assert-Equal '1/異常' $axVal['1'] 'accesslog概要: CA_ERRORFLG=1 は 1 件・異常'
    $axH11 = @($axOv | Where-Object { $_['A'] -match '^[0-9.]+$' -and [double]$_['A'] -eq ([datetime]'2026-12-02 11:00').ToOADate() })
    Assert-Equal 1 $axH11.Count 'accesslog概要: 11:00 の時間帯'
    Assert-Equal $true ((Get-CellText $limSheets['accesslog一覧'] 'A3').Contains('accesslog概要')) 'accesslog一覧: 概要シートへの案内'
    Assert-Fails { & $analyzer -ZipPath $featZip -OutputPath $report -MaxTraceXmlRows 1048573 } 'MaxTraceXmlRows'

    # 時刻が分からない行は「時刻不明」にまとめる
    $tuZip = Join-Path $caseDir 'time-unknown.zip'
    New-LogZip $tuZip ([ordered]@{
        'front/logs/esys/accesslog-10.3.193.122' = "<log><CA_ERRORFLG>1</CA_ERRORFLG></log>`n2026-12-02 10:00:04.000,<log><CA_ERRORFLG>0</CA_ERRORFLG></log>`n"
        'front/logs/esys/tracelog-10.3.193.122' = "<CA><ErrorFlag>1</ErrorFlag></CA>`n2026-12-02 10:00:03,000,No MainBean,,c.e.I,CA Dump!!,<CA><InfraHeader><ErrorFlag>0</ErrorFlag></InfraHeader></CA>`n"
    })
    [void](& $analyzer -ZipPath $tuZip -OutputPath $report -Section trace, access)
    Test-WorkbookStructure $report
    $tuSheets = Read-Report $report
    foreach ($ovName in 'tracelog_XML概要', 'accesslog概要') {
        $tuRows = @((Get-SheetRows $tuSheets[$ovName]).ToArray())
        $tuUnknown = @($tuRows | Where-Object { $_['A'] -eq '時刻不明' })
        Assert-Equal 1 $tuUnknown.Count "${ovName}: 時刻不明の行"
        Assert-Equal '1' $tuUnknown[0]['D'] "${ovName}: 時刻不明は 1 件"
        Assert-Equal '1' $tuUnknown[0]['E'] "${ovName}: 時刻不明の 1 件は異常"
        $tuTotal = @($tuRows | Where-Object { $_['A'] -eq '合計' }) | Select-Object -Last 1
        Assert-Equal '2' $tuTotal['D'] "${ovName}: 時間帯別の合計は全 2 件"
    }

    # 一覧に出力するのはフラグが 0 以外の行だけ: 空欄・タグなし・正常値 (0 / 0.0 / false / ok / -) は出力しない。数字以外 (E01) や 0 以外の小数は出力する。
    # 出力上限は出力対象 (0 以外の行) に対して適用し、概要・サマリーの集計は全行を対象とする
    $flZip = Join-Path $caseDir 'flag-only.zip'
    $flTr = [Text.StringBuilder]::new()
    $flAc = [Text.StringBuilder]::new()
    $flIdx = 0
    foreach ($fv in @('0', '', '0.0', 'false', 'OK', '-', 'E01', '0.1', '2', 'true', '<none/>')) {
        $flIdx++
        $flTs = '2026-12-02 10:00:{0:D2}' -f $flIdx
        $flTagT = '<ErrorFlag>' + $fv + '</ErrorFlag>'
        $flTagA = '<CA_ERRORFLG>' + $fv + '</CA_ERRORFLG>'
        if ($fv -eq '<none/>') { $flTagT = ''; $flTagA = '' }
        [void]$flTr.AppendLine(('{0},000,No MainBean,,c.e.I,CA Dump!!,<CA><InfraHeader>{1}<ReqId>TR-{2:D2}</ReqId></InfraHeader></CA>' -f $flTs, $flTagT, $flIdx))
        [void]$flAc.AppendLine(('{0},000 <log>{1}<IPADDRESS>AC-{2:D2}</IPADDRESS></log>' -f $flTs, $flTagA, $flIdx))
    }
    New-LogZip $flZip ([ordered]@{
        'front/logs/esys/tracelog-10.3.193.122' = $flTr.ToString()
        'front/logs/esys/accesslog-10.3.193.122' = $flAc.ToString()
    })
    # 出力されるのは E01 (07)・0.1 (08)・2 (09)・true (10) の 4 行 (空欄 02・タグなし 11・正常値は出力しない)
    $flExpectIds = @('07', '08', '09', '10')
    $flExpectNot = @('01', '02', '03', '04', '05', '06', '11')
    foreach ($flMode in @('Fast', 'Ps')) {
        if ($flMode -eq 'Ps') { $env:LOGANALYSIS_DISABLE_FAST = '1' } else { Remove-Item Env:\LOGANALYSIS_DISABLE_FAST -ErrorAction SilentlyContinue }
        try { [void](& $analyzer -ZipPath $flZip -OutputPath $report -Section trace, access -WarningAction SilentlyContinue) }
        finally { Remove-Item Env:\LOGANALYSIS_DISABLE_FAST -ErrorAction SilentlyContinue }
        Test-WorkbookStructure $report
        $flSheets = Read-Report $report
        foreach ($flPair in @(@('tracelog_XML一覧', 'TR-', 'tracelog_XML概要', 'ErrorFlag'), @('accesslog一覧', 'AC-', 'accesslog概要', 'CA_ERRORFLG'))) {
            $flText = $flSheets[$flPair[0]].InnerText
            Assert-Equal 4 @($flSheets[$flPair[0]].row | Where-Object { [int]$_.r -gt 4 }).Count "フラグ限定 ($flMode): $($flPair[0]) は 0 以外の 4 行"
            foreach ($id in $flExpectIds) { Assert-Equal $true $flText.Contains($flPair[1] + $id) "フラグ限定 ($flMode): $($flPair[0]) に $($flPair[1])$id を出力" }
            foreach ($id in $flExpectNot) { Assert-Equal $false $flText.Contains($flPair[1] + $id) "フラグ限定 ($flMode): $($flPair[0]) に $($flPair[1])$id を出力しない" }
            $flNote = Get-CellText $flSheets[$flPair[0]] 'A2'
            Assert-Equal $true ($flNote.Contains('全 11 行') -and $flNote.Contains('7 行は出力しません')) "フラグ限定 ($flMode): $($flPair[0]) の注記に全行数と出力しない行数 ($flNote)"
            # 概要は全 11 行 (空欄・タグなしを含む) を集計する
            $flOvRows = @((Get-SheetRows $flSheets[$flPair[2]]).ToArray())
            $flOvSum = 0
            foreach ($ovRow in ($flOvRows | Where-Object { $_['D'] -eq '正常' -or $_['D'] -eq '異常' })) { $flOvSum += [int]$ovRow['B'] }
            Assert-Equal 11 $flOvSum "フラグ限定 ($flMode): $($flPair[2]) は値ごとの件数で全 11 行を集計"
        }
    }
    # 出力上限は 0 以外の行に対して適用する (上限 2 → 先頭の 2 行 07・08)
    [void](& $analyzer -ZipPath $flZip -OutputPath $report -Section trace, access -MaxTraceXmlRows 2 -MaxAccessRows 2 -WarningAction SilentlyContinue)
    $flLim = Read-Report $report
    foreach ($flPair in @(@('tracelog_XML一覧', 'TR-'), @('accesslog一覧', 'AC-'))) {
        Assert-Equal 2 @($flLim[$flPair[0]].row | Where-Object { [int]$_.r -gt 4 }).Count "フラグ限定の上限 2: $($flPair[0]) は 2 行"
        Assert-Equal $true ($flLim[$flPair[0]].InnerText.Contains($flPair[1] + '07') -and $flLim[$flPair[0]].InnerText.Contains($flPair[1] + '08') -and -not $flLim[$flPair[0]].InnerText.Contains($flPair[1] + '09')) "フラグ限定の上限 2: $($flPair[0]) は 0 以外の先頭 2 行"
    }

    # -EstimateListTime: 推定行数と出力上限ごとの処理時間の目安を表示して終了する (レポートは出力しない)
    $estReport = Join-Path $caseDir 'estimate-should-not-exist.xlsx'
    $estCal = Join-Path $caseDir 'calibration-none.json'
    $estOut = (& $analyzer -ZipPath $featZip -OutputPath $estReport -EstimateListTime -CalibrationPath $estCal 6>&1 | Out-String -Width 4096)
    Assert-Equal $false (Test-Path -LiteralPath $estReport) '-EstimateListTime はレポートを出力しない'
    Assert-Equal $true $estOut.Contains('tracelog_XML一覧 (1 ファイル') "-EstimateListTime: tracelog_XML一覧 の対象ファイル (実際: $estOut)"
    Assert-Equal $true $estOut.Contains('候補 約 3 行のうち一覧に出力 (フラグが正常値以外) 約 2 行 (全ファイル走査済みの候補行数)') "-EstimateListTime: 候補 3 行のうち ErrorFlag が正常値以外の 2 行を出力 (List<String> の行は数えない) (実際: $estOut)"
    Assert-Equal $true $estOut.Contains('候補 約 3 行のうち一覧に出力 (フラグが正常値以外) 約 1 行') "-EstimateListTime: accesslog は CA_ERRORFLG が正常値以外の 1 行 (実際: $estOut)"
    Assert-Equal $true $estOut.Contains('accesslog一覧 (1 ファイル') '-EstimateListTime: accesslog一覧 の対象ファイル'
    Assert-Equal $true $estOut.Contains('* -MaxTraceXmlRows 0 全件') '-EstimateListTime: 既定 (全件) に印'
    Assert-Equal $true $estOut.Contains('既定値 (1 行あたり') '-EstimateListTime: 実測値がない場合は既定値'

    # 処理時間の目安の計算 (LogArchive.ps1)
    $calSample = @{ 'trace|Expand' = @{ Parse = 0.5; Out = 0.1; Rows = 5000; Measured = '2026/12/04 10:00'; PsVersion = '7.4.6' } }
    $estBig = Get-ListTimeEstimate 'trace' 'Expand' 2000000 $calSample
    Assert-Equal 7 $estBig.Items.Length '目安: 全行数が多い場合は全候補'
    Assert-Equal ([long]1048572) $estBig.Items[0].OutRows '目安: 全件は Excel の上限 1,048,572 行で打ち切り'
    Assert-Equal $true $estBig.Items[0].OverExcel '目安: 全件の Excel 上限超過'
    Assert-Equal 1104.8572 ([Math]::Round($estBig.Items[0].Seconds, 4)) '目安: 全件 = 全行 × 解析 + 出力行 × 出力'
    Assert-Equal 1001.0 ([Math]::Round(@($estBig.Items | Where-Object { $_.Limit -eq 10000 })[0].Seconds, 4)) '目安: 10,000 行まで'
    Assert-Equal $true $estBig.Basis.Contains('2026/12/04 10:00 に実測') '目安の根拠: 実測値'
    $estSmall = Get-ListTimeEstimate 'trace' 'Expand' 30000 $calSample
    Assert-Equal '0,10000' (($estSmall.Items | ForEach-Object { $_.Limit }) -join ',') '目安: 全行数以上の上限は候補から省く'
    Assert-Equal '1 秒未満' (Format-ListSeconds 0.4) '時間の表示: 1 秒未満'
    Assert-Equal '約 45 秒' (Format-ListSeconds 45) '時間の表示: 秒'
    Assert-Equal '約 3 分 10 秒' (Format-ListSeconds 190) '時間の表示: 分秒'
    Assert-Equal '約 1 時間 5 分' (Format-ListSeconds 3900) '時間の表示: 時間'
    # 一覧に出力する行数 (ListRows = フラグが 0 以外の行) で、出力行数・出力時間・上限の候補を決める (全行の解析時間は候補行数のまま)
    $estFlag = Get-ListTimeEstimate 'trace' 'Expand' 2000000 $calSample ([long[]]@(0, 1000000, 500000, 200000, 100000, 50000, 10000)) 30000
    Assert-Equal '0,10000' (($estFlag.Items | ForEach-Object { $_.Limit }) -join ',') '目安: 一覧の行数 (異常行) 以上の上限は候補から省く'
    Assert-Equal ([long]30000) $estFlag.Items[0].OutRows '目安: 全件の出力行数は異常行の数'
    Assert-Equal $false $estFlag.Items[0].OverExcel '目安: 異常行が Excel の上限以下なら打ち切りなし'
    Assert-Equal 1003.0 ([Math]::Round($estFlag.Items[0].Seconds, 4)) '目安: 全件 = 全候補行 × 解析 + 異常行 × 出力'
    Assert-Equal $true $estFlag.Items[0].Text.StartsWith('全件 (異常 約 30,000 行)') '目安の表示: 全件は異常行の数'
    $mrFlag = Measure-ListRows @([pscustomobject]@{ Size = 1000.0; ReadBytes = 1000; Rows = 10; FlagRows = 4; Eof = $true }, [pscustomobject]@{ Size = 10000.0; ReadBytes = 500; Rows = 5; FlagRows = 1; Eof = $false })
    Assert-Equal ([long]110) $mrFlag.Rows '行数の推定: 候補行数'
    Assert-Equal ([long]24) $mrFlag.FlagRows '行数の推定: 出力する行数 = 実数 + 異常行の密度 × ファイルサイズ'
    # フラグの判定は Invoke-LogAnalysis.ps1 の Test-IsFlagError と同じ (正常値・空・タグなしは出力しない)
    $flagRe = Get-ListFlagRegex 'ErrorFlag'
    foreach ($fc in @(@('<A><ErrorFlag>0</ErrorFlag></A>', $false), @('<A><ErrorFlag>00.0</ErrorFlag></A>', $false), @('<A><ErrorFlag> </ErrorFlag></A>', $false), @('<A><ErrorFlag></ErrorFlag></A>', $false),
            @('<A><ErrorFlag>False</ErrorFlag></A>', $false), @('<A><ErrorFlag>OK</ErrorFlag></A>', $false), @('<A><ErrorFlag>-</ErrorFlag></A>', $false), @('<A><X>1</X></A>', $false), @('<A><CA_ERRORFLG>1</CA_ERRORFLG></A>', $false),
            @('<A><ErrorFlag>1</ErrorFlag></A>', $true), @('<A><ErrorFlag>true</ErrorFlag></A>', $true), @('<A><ErrorFlag>E01</ErrorFlag></A>', $true), @('<A><ErrorFlag><![CDATA[2]]></ErrorFlag></A>', $true), @('<A><ErrorFlag>0</ErrorFlag><B><ErrorFlag>3</ErrorFlag></B></A>', $true))) {
        Assert-Equal $fc[1] (Test-ListLineFlagError $fc[0] $flagRe) ('候補行のフラグ判定: ' + $fc[0])
    }
    Assert-Equal $true (Test-ListLineFlagError '<A><CA_ERRORFLG>9</CA_ERRORFLG></A>' (Get-ListFlagRegex 'CA_ERRORFLG')) 'CA_ERRORFLG の判定'
    $mr = Measure-ListRows @([pscustomobject]@{ Size = 1000.0; ReadBytes = 1000; Rows = 10; Eof = $true }, [pscustomobject]@{ Size = 10000.0; ReadBytes = 500; Rows = 5; Eof = $false })
    Assert-Equal ([long]110) $mr.Rows '行数の推定: 実数 + 密度 × ファイルサイズ'
    Assert-Equal $false $mr.Exact '行数の推定: 途中までのファイルがあれば推定'
    $mrFb = Measure-ListRows @([pscustomobject]@{ Size = 2000.0; ReadBytes = 0; Rows = 0; Eof = $false }) 0.02
    Assert-Equal ([long]40) $mrFb.Rows '行数の推定: 読めなかったファイルは他のファイルの密度'
    # 行数の推定は、ファイルから実際に読んだバイト数で密度を求める (CRLF の改行・shift_jis のログでも、ファイルの大きさと同じ単位で数える)
    $estSb = [Text.StringBuilder]::new()
    for ($i = 0; $i -lt 8000; $i++) { [void]$estSb.Append(('2026-12-03 10:{0:D2}:{1:D2}.000,<log><id>{2:D6}</id><名前>値の例です</名前></log>' -f [int][Math]::Floor($i / 60 % 60), ($i % 60), $i)).Append("`r`n") }
    $estZip = Join-Path $caseDir 'estimate-bytes.zip'
    $estZipFile = [IO.Compression.ZipFile]::Open($estZip, [IO.Compression.ZipArchiveMode]::Create)
    try {
        foreach ($enc in @(@('front/logs/esys/accesslog-utf8-crlf', [Text.UTF8Encoding]::new($false)), @('front/logs/esys/accesslog-sjis-crlf', [Text.Encoding]::GetEncoding(932)))) {
            $bytes = $enc[1].GetBytes($estSb.ToString())
            $stream = $estZipFile.CreateEntry($enc[0]).Open()
            try { $stream.Write($bytes, 0, $bytes.Length) } finally { $stream.Dispose() }
        }
    }
    finally { $estZipFile.Dispose() }
    $estZipRead = [IO.Compression.ZipFile]::OpenRead($estZip)
    try {
        foreach ($entry in $estZipRead.Entries) {
            Assert-Equal $true ($entry.Length -gt $ListSamplePerFile) "行数の推定: 先頭だけを読む大きさ ($($entry.FullName))"
            $estStats = Get-ListSampleStats @($entry)
            Assert-Equal ([long]8000) $estStats.Rows "行数の推定: 読んだバイト数で密度を求める ($($entry.FullName))"
        }
    }
    finally { $estZipRead.Dispose() }
    $calFile = Join-Path $caseDir 'calibration.json'
    Save-ListCalibration $calFile 'access|Raw' 0.25 0.05 1234
    $calRead = Read-ListCalibration $calFile
    Assert-Equal 0.25 $calRead['access|Raw'].Parse '実測値の保存と読み込み (解析)'
    Assert-Equal ([long]1234) $calRead['access|Raw'].Rows '実測値の保存と読み込み (行数)'
    Assert-Equal 0 (Read-ListCalibration (Join-Path $caseDir 'no-such.json')).Count '実測値がない場合は空'

    # 1,000 行以上を出力した実行で 1 行あたりの時間を保存し、-EstimateListTime がその値を使う
    $calZip = Join-Path $caseDir 'calibrate.zip'
    $calSb = [Text.StringBuilder]::new()
    for ($i = 0; $i -lt 1200; $i++) {
        [void]$calSb.AppendLine(('2026-12-02 10:{0:D2}:{1:D2}.000,No MainBean,,c.e.I,CA Dump!!,<CA><InfraHeader><ErrorFlag>{2}</ErrorFlag><ReqId>R{3}</ReqId></InfraHeader></CA>' -f [int][Math]::Floor($i / 60), ($i % 60), [int]($i % 7 -ne 0), $i))
    }
    New-LogZip $calZip ([ordered]@{ 'front/logs/esys/tracelog-10.3.193.122' = $calSb.ToString() })
    $calRun = Join-Path $caseDir 'calibration-run.json'
    [void](& $analyzer -ZipPath $calZip -OutputPath $report -Section trace -CalibrationPath $calRun)
    $calRunRead = Read-ListCalibration $calRun
    Assert-Equal $true ($calRunRead.ContainsKey('trace|Expand') -and $calRunRead['trace|Expand'].Parse -gt 0 -and $calRunRead['trace|Expand'].Out -gt 0) '1,000 行以上の実行で実測値を保存'
    Assert-Equal ([long]1200) $calRunRead['trace|Expand'].Rows '実測値の行数 (解析した XML の全行数。出力は ErrorFlag が 0 以外の 1,028 行)'
    $calEst = (& $analyzer -ZipPath $calZip -OutputPath $report -Section trace -EstimateListTime -CalibrationPath $calRun 6>&1 | Out-String -Width 4096)
    Assert-Equal $true $calEst.Contains('に実測した 1 行あたりの時間') '-EstimateListTime は実測値を使う'
    Assert-Equal $true $calEst.Contains('候補 約 1,200 行のうち一覧に出力 (フラグが正常値以外) 約 1,028 行 (全ファイル走査済みの候補行数)') "-EstimateListTime: 候補 1,200 行・出力 1,028 行 (実際: $calEst)"

    # ------------------------------------------------------------------
    # 出力カテゴリ選択 (-Section) および GUI 選択・説明表示の検証
    # ------------------------------------------------------------------
    Assert-Equal 8 $OutputSections.Length '出力カテゴリ定義は 8 種類 (メモリリーク調査を含む)'
    Assert-Equal $true $SectionById['sql'].Description.Contains('未置換の行は ? が残るため、そのまま実行できません') 'GUI の SQL 説明で未置換を区別'
    $guiHelp = (Get-Help (Join-Path $toolRoot 'Invoke-LogAnalysisGui.ps1')).Description.Text -join ' '
    Assert-Equal $true ($guiHelp.Contains('ErrorFlag が正常値以外') -and $guiHelp.Contains('CA_ERRORFLG が正常値以外')) 'GUI ヘルプの XML 一覧条件'
    foreach ($sec in $OutputSections) {
        Assert-Equal $true ($sec.Label.Length -gt 0 -and $sec.Sheets.Length -gt 0 -and $sec.Description.Length -gt 0) "カテゴリ $($sec.Id) に名称・シート・説明がある"
    }
    Assert-Equal 1 $esysInv.trace_any_front 'GUI インベントリ: tracelog 全体ファイル数'
    Assert-Equal 2 $esysInv.mwaccess_front 'GUI インベントリ: MW access_log ファイル数'

    $secZip = Join-Path $caseDir 'sections.zip'
    $secWork = Join-Path $caseDir 'sec-work'
    New-LogZip $secZip ([ordered]@{
        'front/logs/esys/app.log' = @'
2026-12-02 10:00:00,100 ERROR [app] (t) app boom
2026-12-02 10:00:01,100 INFO [app] (t) SQL: select id from users where id = ?, 42
'@
        'front/logs/esys/tracelog-10.3.193.122' = @'
2026-12-02 10:00:02,000 INFO [http-1] c.e.ApiAuthInterceptor - RequestHeaders: {host=esys}
2026-12-02 10:00:02,500 INFO [http-1] c.e.Other - non-request line
2026-12-02 10:00:03,000,No MainBean,,c.e.I,CA Dump!!,<CA><InfraHeader><ErrorFlag>1</ErrorFlag></InfraHeader></CA>
'@
        'front/logs/esys/accesslog-10.3.193.122' = '2026-12-02 10:00:04.000,<log><USER>u01</USER><CA_ERRORFLG>1</CA_ERRORFLG><status>500</status></log>'
        "front/logs/esys/mid/$taskId1/server.log" = '2026-12-02 10:00:05,000 ERROR [stderr] (t) java.lang.RuntimeException: mw boom'
        "front/logs/esys/mid/$taskId1/gc.log" = @'
[2026-12-02T10:00:00.000+0900][0.000s][info][gc] Using G1
[2026-12-02T10:00:06.000+0900][6.000s][info][gc] GC(0) Pause Young (Normal) (G1 Evacuation Pause) 50M->20M(100M) 8.0ms
'@
        "front/logs/esys/mid/$taskId1/access_log.log" = @'
10.16.100.183 - - [02/Dec/2026:10:00:07 +0900] "POST /api HTTP/1.1" 200 100 "-" "Apache-HttpClient/4.5.14 (Java/21.0.4)"
10.19.128.123 - - [02/Dec/2026:10:00:08 +0900] "GET /healthcheck HTTP/1.1" 200 10 "-" "ELB-HealthChecker/2.0"
'@
    })

    # 1) core のみ: エラー・警告・グラフ・対象ファイルのみ出力、未選択カテゴリは解析省略・サマリーに明示
    [void](& $analyzer -ZipPath $secZip -OutputPath $report -WorkPath $secWork -Section core -KeepWork)
    Test-WorkbookStructure $report
    $sCore = Read-Report $report
    Assert-Equal $true ($sCore.ContainsKey('サマリー') -and $sCore.ContainsKey('グラフ') -and $sCore.ContainsKey('AP_エラー一覧') -and $sCore.ContainsKey('対象ファイル')) 'core のみ: 基本シートを出力'
    foreach ($absent in 'GC分析', 'タスク負荷分散', 'MWアクセス集計', 'SQL一覧', 'SQL集計', 'tracelog抽出', 'tracelog_XML一覧', 'accesslog一覧') {
        Assert-Equal $false $sCore.ContainsKey($absent) "core のみ: 未選択シート ($absent) を出力しない"
    }
    Assert-Equal '-' ($sCore['サマリー'].row | Where-Object { $_.FirstChild.InnerText -eq '合計' }).c[6].InnerText 'core のみ: SQL 未選択時は合計欄を - 表示'
    Assert-Equal $true $sCore['サマリー'].InnerText.Contains('出力対象外') 'core のみ: サマリーに未選択カテゴリの旨を表示'
    $httpCore = Get-OverviewText $sCore['サマリー'] 'HTTP 応答'
    Assert-Equal $true $httpCore.StartsWith('MW アクセス集計を出力対象に選んでいないため') "core のみ: HTTP 応答に MW アクセス集計が未選択の旨 (実際: $httpCore)"
    $coreFileRows = Get-TableRows $sCore['対象ファイル']
    $mwAccFileRow = @($coreFileRows | Where-Object { $_['zip 内のパス'] -like '*access_log.log' })[0]
    Assert-Equal 'スキップ' $mwAccFileRow['処理区分'] 'core のみ: MW access_log は読み込みスキップ'

    # 同一 -Section でチェックポイントを再利用し、-Section 変更時は自動再解析されること
    $secCkpts = @(Get-ChildItem -LiteralPath $secWork -Filter '*.ckpt' | Where-Object { $_.Name -match '^[0-9]' })
    $secStamp = $secCkpts[0].LastWriteTimeUtc
    [void](& $analyzer -ZipPath $secZip -OutputPath $report -WorkPath $secWork -Section core -KeepWork)
    Assert-Equal $secStamp ([IO.File]::GetLastWriteTimeUtc($secCkpts[0].FullName)) '同一 -Section でチェックポイント再利用'
    [void](& $analyzer -ZipPath $secZip -OutputPath $report -WorkPath $secWork -Section core, sql)
    Test-WorkbookStructure $report
    $sCoreSql = Read-Report $report
    Assert-Equal $true ($sCoreSql.ContainsKey('SQL一覧') -and $sCoreSql.ContainsKey('SQL集計')) '-Section 変更で SQL シートを出力'
    Assert-Equal '置換済' (Get-TableRow $sCoreSql['SQL一覧'])['パラメーター(?) の置換'] '-Section 変更で再解析された SQL が反映'

    # 2) gc のみ (単独でも有効な OOXML・GCグラフ描画あり・tabSelected=1)
    [void](& $analyzer -ZipPath $secZip -OutputPath $report -Section gc)
    Test-WorkbookStructure $report
    $sGc = Read-Report $report
    Assert-Equal $false $sGc.ContainsKey('サマリー') 'gc のみ: サマリーなし'
    foreach ($gn in 'GC分析', 'GC所見', 'GCグラフ', 'GC時系列', 'GC一覧', 'GC原因別', 'GC解説') {
        Assert-Equal $true $sGc.ContainsKey($gn) "gc のみ: $gn を出力"
    }
    Assert-Equal '1' (Get-TableRow $sGc['GC分析'])['GC 回数(停止)'] 'gc のみ: GC 回数を集計'

    # 3) task のみ (trace / mwaccess なしでも tracelog の RequestHeaders 行と access_log を正しく計数)
    [void](& $analyzer -ZipPath $secZip -OutputPath $report -Section task)
    Test-WorkbookStructure $report
    $sTask = Read-Report $report
    Assert-Equal $false ($sTask.ContainsKey('サマリー') -or $sTask.ContainsKey('tracelog抽出') -or $sTask.ContainsKey('MWアクセス集計')) 'task のみ: 他カテゴリなし'
    foreach ($tn in 'タスク負荷分散', 'タスク負荷グラフ', 'タスク負荷時間帯', 'ECS突合せ', 'タスク負荷データ') {
        Assert-Equal $true $sTask.ContainsKey($tn) "task のみ: $tn を出力"
    }
    $taskRows = @((Get-SheetRows $sTask['タスク負荷分散']).ToArray())
    $trTaskRow = @($taskRows | Where-Object { $_['D'] -eq 'esys' -and $_['E'] -like 'tracelog*' })[0]
    $acTaskRow = @($taskRows | Where-Object { $_['D'] -eq 'esys' -and $_['E'] -like 'access_log*' })[0]
    Assert-Equal '1' $trTaskRow['H'] 'task のみ: tracelog は RequestHeaders の 1 件のみ計数 (他行を含めない)'
    Assert-Equal '1' $acTaskRow['H'] 'task のみ: access_log はヘルスチェック除外の 1 件を計数'

    # 4) mwaccess のみ (task なしでも MW アクセス集計 4 シートが正しく出力され、複数 ECS タスクID も保持・分離されること)
    [void](& $analyzer -ZipPath $secZip -OutputPath $report -Section mwaccess)
    Test-WorkbookStructure $report
    $sMw = Read-Report $report
    Assert-Equal $false ($sMw.ContainsKey('サマリー') -or $sMw.ContainsKey('タスク負荷分散')) 'mwaccess のみ: 他カテゴリなし'
    foreach ($mn in 'MWアクセス集計', 'MWアクセス_IP別', 'MWアクセス_時間帯別', 'MWアクセス_詳細集計') {
        Assert-Equal $true $sMw.ContainsKey($mn) "mwaccess のみ: $mn を出力"
    }
    $mwOnlyRows = @((Get-SheetRows $sMw['MWアクセス集計']).ToArray())
    Assert-Equal '1' (@($mwOnlyRows | Where-Object { $_['A'] -eq 'JMeter' })[0]['B']) 'mwaccess のみ: JMeter 件数'
    Assert-Equal '1' (@($mwOnlyRows | Where-Object { $_['A'] -eq 'ヘルスチェック' })[0]['B']) 'mwaccess のみ: ヘルスチェック件数'
    Assert-Equal $taskId1 (Get-TableRow $sMw['MWアクセス_詳細集計'])['ECS タスクID'] 'mwaccess のみ: task 未選択でも ECS タスクID を保持'
    [void](& $analyzer -ZipPath $featZip -OutputPath $report -Section mwaccess)
    $sMwFeatDet = Get-TableRows (Read-Report $report)['MWアクセス_詳細集計']
    $mwTaskIds = @($sMwFeatDet | ForEach-Object { $_['ECS タスクID'] } | Sort-Object -Unique)
    Assert-Equal ($taskId1 + ',' + $taskId2) ($mwTaskIds -join ',') 'mwaccess のみ: 複数 ECS タスクID を統合せず分離保持'

    # 5) sql のみ / trace のみ / access のみ / core+mwaccess+access (task なし) / all / all -GcLog:$false
    [void](& $analyzer -ZipPath $secZip -OutputPath $report -Section sql)
    Test-WorkbookStructure $report
    $sSql = Read-Report $report
    Assert-Equal 2 $sSql.Count 'sql のみ: 2 シートのみ'
    Assert-Equal '置換済' (Get-TableRow $sSql['SQL一覧'])['パラメーター(?) の置換'] 'sql のみ: SQL 抽出'

    [void](& $analyzer -ZipPath $secZip -OutputPath $report -Section trace)
    Test-WorkbookStructure $report
    $sTrace = Read-Report $report
    Assert-Equal 3 $sTrace.Count 'trace のみ: tracelog抽出 + tracelog_XML一覧 + tracelog_XML概要'
    $trOnlyXmlRow = Get-TableRow $sTrace['tracelog_XML一覧']
    Assert-Equal '1' $trOnlyXmlRow['ErrorFlag(★重要)'] 'trace のみ: ErrorFlag 抽出'
    Assert-Equal '10.3.193.122' $trOnlyXmlRow['IP アドレス'] 'trace のみ: task 未選択でもファイル名から IP アドレスを保持'

    [void](& $analyzer -ZipPath $secZip -OutputPath $report -Section access)
    Test-WorkbookStructure $report
    $sAccess = Read-Report $report
    Assert-Equal 2 $sAccess.Count 'access のみ: accesslog一覧 + accesslog概要'
    Assert-Equal '1' (Get-TableRow $sAccess['accesslog一覧'])['CA_ERRORFLG'] 'access のみ: CA_ERRORFLG 抽出'

    [void](& $analyzer -ZipPath $secZip -OutputPath $report -Section core, mwaccess, access)
    Test-WorkbookStructure $report
    $sNoTask = Read-Report $report
    $noTaskFileRows = Get-TableRows $sNoTask['対象ファイル']
    $noTaskAccRow = @($noTaskFileRows | Where-Object { $_['zip 内のパス'] -like '*access_log.log' })[0]
    Assert-Equal $true ($noTaskAccRow['ログ形式'].StartsWith('アクセスログ')) 'task 未選択・mwaccess 選択時も対象ファイルに access_log 形式を表示'
    Assert-Equal '' $noTaskAccRow['エラー件数'] 'エラー解析対象外の access_log はエラー件数を空欄にする'
    $nextRowText = ($sNoTask['サマリー'].row | Where-Object { $_.FirstChild.InnerText -eq '次に確認すること' }).c[1].InnerText
    Assert-Equal $false ($nextRowText.Contains('ECS突合せ')) 'task 未選択時は未出力のタスク負荷分散・ECS突合せへ誘導しない'
    Assert-Equal $true ($nextRowText.Contains('accesslog一覧')) 'task 未選択時の 4xx/5xx 誘導先は accesslog一覧'
    Assert-Equal $true ($nextRowText.Contains('accesslog概要') -and $nextRowText.Contains('CA_ERRORFLG が異常な行')) '4xx/5xx の集計とフラグ別一覧の対象を区別'

    [void](& $analyzer -ZipPath $secZip -OutputPath $report -Section all)
    Test-WorkbookStructure $report
    $sAll = Read-Report $report
    Assert-Equal $true ($sAll.ContainsKey('サマリー') -and $sAll.ContainsKey('GC分析') -and $sAll.ContainsKey('タスク負荷分散') -and $sAll.ContainsKey('MWアクセス集計') -and $sAll.ContainsKey('SQL一覧') -and $sAll.ContainsKey('tracelog_XML一覧') -and $sAll.ContainsKey('accesslog一覧')) '-Section all は全 7 カテゴリ (GC 含む) を出力'

    [void](& $analyzer -ZipPath $secZip -OutputPath $report -Section all -GcLog:$false)
    $sAllNoGc = Read-Report $report
    Assert-Equal $true ($sAllNoGc.ContainsKey('サマリー') -and -not $sAllNoGc.ContainsKey('GC分析') -and $sAllNoGc.ContainsKey('MWアクセス集計')) '-Section all -GcLog:$false は GC 以外の 6 カテゴリを出力'

    # 6) 境界ケース: 対象ファイルが 0 件のカテゴリを単独選択しても 0 シートの壊れた xlsx にならないこと
    $emptyCatZip = Join-Path $caseDir 'empty-cat.zip'
    New-LogZip $emptyCatZip @{ 'front/logs/api/app.log' = '2026-12-02 10:00:00,000 INFO [app] (t) ok' }
    [void](& $analyzer -ZipPath $emptyCatZip -OutputPath $report -Section mwaccess)
    Test-WorkbookStructure $report
    Assert-Equal $true (Read-Report $report).ContainsKey('MWアクセス集計') 'access_log 0 件での mwaccess 単独選択も有効なブックを出力'
    [void](& $analyzer -ZipPath $emptyCatZip -OutputPath $report -Section task)
    Test-WorkbookStructure $report
    Assert-Equal $true (Read-Report $report).ContainsKey('タスク負荷分散') 'tracelog/access_log 0 件での task 単独選択も有効なブックを出力'
    [void](& $analyzer -ZipPath $emptyCatZip -OutputPath $report -Section core, mwaccess)
    $httpNoMw = Get-OverviewText (Read-Report $report)['サマリー'] 'HTTP 応答'
    Assert-Equal $true $httpNoMw.StartsWith('出力対象にミドルウェアの access_log (mid/<ECSタスクID>/access_log*) がないため') "access_log がない場合の HTTP 応答 (実際: $httpNoMw)"

    # 末尾が区切り文字の -OutputPath は、まだないフォルダーでもフォルダーの指定とみなす (".xlsx" という名前のファイルにしない)
    $slashDir = Join-Path $caseDir 'new-out'
    $slashReport = @(& $analyzer -ZipPath $emptyCatZip -OutputPath ($slashDir + [IO.Path]::DirectorySeparatorChar) -Section core -PassThru) | Select-Object -Last 1
    Assert-Equal $slashDir $slashReport.DirectoryName '末尾が区切り文字の -OutputPath は出力先フォルダー'
    Assert-Equal $true ($slashReport.Name -like 'LogReport_api_front_*.xlsx') '末尾が区切り文字の -OutputPath は自動のファイル名'

    # 7) 異常系: 不正な -Section 値・空指定・0 カテゴリになる組み合わせはエラー
    Assert-Fails { & $analyzer -ZipPath $secZip -OutputPath $report -Section unknown } '-Section には'
    Assert-Fails { & $analyzer -ZipPath $secZip -OutputPath $report -Section '' } '-Section には'
    Assert-Fails { & $analyzer -ZipPath $secZip -OutputPath $report -Section gc -GcLog:$false } '出力するカテゴリが 1 つも選択されていません'

    # 8) GUI のカテゴリ選択・説明表示・XML 形式連動・Get-RunRequest の動作検証
    if ([Environment]::OSVersion.Platform -eq [PlatformID]::Win32NT) {
    Add-Type -AssemblyName System.Windows.Forms, System.Drawing
    $guiSrc = [IO.File]::ReadAllText((Join-Path $toolRoot 'Invoke-LogAnalysisGui.ps1'), [Text.Encoding]::UTF8)
    $guiBootIdx = $guiSrc.IndexOf('#region ---------- 起動 ----------')
    $guiDefs = [regex]::Replace($guiSrc.Substring(0, $guiBootIdx), '(?s)^.*?Add-Type -AssemblyName System\.IO\.Compression\.FileSystem', '')
    $guiDefs = $guiDefs.Replace('$PSScriptRoot', ("'" + $toolRoot.Replace("'", "''") + "'"))
    $guiTestScript = {
        param($Defs, $RootDir, $ZipFile, $OutDir)
        . (Join-Path $RootDir 'LogArchive.ps1')
        Invoke-Expression $Defs
        $form = New-MainForm $ZipFile
        try {
            $script:Ui.OutBox.Text = $OutDir
            $form.CreateControl()
            $form.PerformLayout()
            $wa = [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea
            if ($form.Width -gt $wa.Width -or $form.Height -gt $wa.Height) {
                throw "GUI が作業領域に収まりません ($($form.Width)x$($form.Height) > $($wa.Width)x$($wa.Height))"
            }
            if ($script:Ui.SectionChecks.Count -ne 8) { throw "GUI カテゴリチェック数が 8 ではありません ($($script:Ui.SectionChecks.Count))" }
            foreach ($sec in $OutputSections) {
                $descCtrl = @($form.Controls.Find(('SectionDesc_' + $sec.Id), $true))
                if ($descCtrl.Count -ne 1 -or [string]::IsNullOrWhiteSpace($descCtrl[0].Text)) { throw "GUI 説明ラベル不足 ($($sec.Id))" }
                $cntText = $script:Ui.SectionCounts[$sec.Id].Text
                if ($sec.Id -eq 'heapleak' -and $cntText -ne '対象: 0 ファイル') { throw "採取ファイルがない場合の件数が不正です ($cntText)" }
                if (-not $cntText.Contains('対象:')) { throw "GUI ファイル件数未反映 ($($sec.Id): $cntText)" }
            }
            # 基本レポートのファイル数は、エラー抽出の対象外の MW access_log の数を内訳で示す (件数の定義は変えない: 全 6 ファイル)
            $coreCnt = $script:Ui.SectionCounts['core'].Text
            if ($coreCnt -ne '対象: 6 ファイル (うち access_log 1 はエラー抽出の対象外)') { throw "GUI 基本レポートのファイル数の内訳が想定外です ($coreCnt)" }
            $reqAll = Get-RunRequest
            $ordinary = @($OutputSections | Where-Object Id -ne 'heapleak' | ForEach-Object Id)
            if ((@($reqAll.Sections | Sort-Object) -join ',') -ne (@($ordinary | Sort-Object) -join ',')) {
                throw "全選択でもメモリリーク調査は明示的に選択する必要があります ($($reqAll.Sections -join ','))"
            }

            Set-AllSectionChecks $false
            if ($script:Ui.TraceXmlPanel.Enabled -or $script:Ui.AccessXmlPanel.Enabled) { throw '未選択時に XML 形式パネルが無効化されていません' }
            $script:Ui.SectionChecks['core'].Checked = $true
            $script:Ui.SectionChecks['mwaccess'].Checked = $true
            Update-TargetCount
            $reqSub = Get-RunRequest
            if (($reqSub.Sections -join ',') -ne 'core,mwaccess') { throw "部分選択時の Sections 不一致 ($($reqSub.Sections -join ','))" }
            if ($reqSub.TraceSelected -or $reqSub.AccessSelected) { throw '未選択の XML カテゴリが有効になっています' }
            $script:Ui.TraceXmlRaw.Checked = $true
            $script:Ui.SectionChecks['trace'].Checked = $true
            Update-TargetCount
            if (-not $script:Ui.TraceXmlPanel.Enabled) { throw 'trace 再選択時に XML 形式パネルが有効化されていません' }
            $reqTrace = Get-RunRequest
            if ($reqTrace.TraceXmlMode -ne 'Raw') { throw "TraceXmlMode 不一致 ($($reqTrace.TraceXmlMode))" }
            # 対象期間の開始時刻: 既定はログを読み込んだあとのダイアログで確認 (チェックあり)。外すと確認しない
            if ($reqTrace.AskStartTime -ne $true) { throw '対象期間の開始時刻の確認の既定がチェックありではありません' }
            if ($script:Ui.AskStart.Text -ne 'ログを読み込んだあとに、対象期間の開始時刻を確認・変更する') { throw "開始時刻の確認チェックの文言が想定外です ($($script:Ui.AskStart.Text))" }
            if ($script:StartTimeDialog -isnot [scriptblock] -or $script:StartTimeDialog.Ast.ParamBlock.Parameters.Count -ne 3) { throw '開始時刻のダイアログ (-StartTimeSelector に渡すスクリプトブロック) の引数が 3 つ (既定の開始時刻・終了時刻・ログの最初の時刻) ではありません' }
            $script:Ui.AskStart.Checked = $false
            if ((Get-RunRequest).AskStartTime -ne $false) { throw '開始時刻の確認のチェックを外しても AskStartTime が false になりません' }
            $script:Ui.AskStart.Checked = $true
            # 一覧の出力上限: 既定は全件 (0)。候補ごとに推定行数と処理時間の目安を表示する
            if ($reqTrace.MaxTraceXmlRows -ne 0 -or $reqTrace.MaxAccessRows -ne 0) { throw "出力上限の既定が全件 (0) ではありません ($($reqTrace.MaxTraceXmlRows) / $($reqTrace.MaxAccessRows))" }
            $limText = [string]$script:Ui.TraceXmlLimit.SelectedItem
            if (-not $limText.StartsWith('全件 (異常 約 ')) { throw "tracelog_XML一覧 の出力上限の表示が想定外です ($limText)" }
            if (-not $script:Ui.TraceXmlLimitNote.Text.Contains('対象 1 ファイル・XML 候補 約 1 行のうち、フラグが異常で一覧に出力する行は約 ') -or -not $script:Ui.TraceXmlLimitNote.Text.Contains('全ファイル走査済みの候補行数')) { throw "推定の説明が想定外です ($($script:Ui.TraceXmlLimitNote.Text))" }
            Set-ListLimitItems $script:Ui.AccessXmlLimit @([pscustomobject]@{ Limit = [long]0; Text = '全件' }, [pscustomobject]@{ Limit = [long]10000; Text = '10,000 行まで' }) 10000
            $reqLim = Get-RunRequest
            if ($reqLim.MaxAccessRows -ne 10000) { throw "選んだ出力上限が Get-RunRequest に反映されていません ($($reqLim.MaxAccessRows))" }
            # Update-TaskUnitLabel は端数の vCPU / GiB を 3 桁までに丸めて表示する (1000 -> 0.977、8192 -> 8)
            $unitLbl = New-Object System.Windows.Forms.Label
            $unitBox = New-Object System.Windows.Forms.TextBox
            $unitBox.Tag = @{ Name = 'vCPU'; Text = '' }
            $unitBox.Text = '1000'
            Update-TaskUnitLabel $unitBox
            if ($unitBox.Tag.Text -ne '0.977 vCPU') { throw "Update-TaskUnitLabel(1000) が想定外です ($($unitBox.Tag.Text))" }
            $unitBox.Text = '8192'
            Update-TaskUnitLabel $unitBox
            if ($unitBox.Tag.Text -ne '8 vCPU') { throw "Update-TaskUnitLabel(8192) が想定外です ($($unitBox.Tag.Text))" }
            $unitBox.Dispose(); $unitLbl.Dispose()
            # GcRuleBox の相対パスを ToolRoot 基準で解決する (カレントディレクトリに依存しない)
            $relRuleName = 'tmp-gui-rule-' + [guid]::NewGuid().ToString('N') + '.json'
            $relRuleFull = Join-Path $ToolRoot $relRuleName
            $prevCwd = (Get-Location).Path
            try {
                [IO.File]::WriteAllText($relRuleFull, '{"P99WarnMs": 450}', [Text.UTF8Encoding]::new($false))
                Set-Location $OutDir
                $script:Ui.SectionChecks['gc'].Checked = $true
                $script:Ui.GcRuleBox.Text = $relRuleName
                $reqRule = Get-RunRequest
                if ($null -eq $reqRule -or $reqRule.GcRuleFile -ne $relRuleFull) { throw "GcRuleBox の相対パス解決に失敗しました ($($reqRule.GcRuleFile))" }
            }
            finally {
                Set-Location $prevCwd
                $script:Ui.GcRuleBox.Text = ''
                if (Test-Path -LiteralPath $relRuleFull) { Remove-Item -LiteralPath $relRuleFull -Force }
            }
        }
        finally {
            $form.Dispose()
            if ($script:Ui.ContainsKey('OwnedFonts')) {
                foreach ($f in $script:Ui.OwnedFonts) { if ($null -ne $f) { $f.Dispose() } }
            }
        }

        # 画面の大きさ (タスクバーを除いた範囲) が違っても、下端のボタンまで収まり、文字が途中で切れないこと。解析がエラーで終わり、状態の表示が長くなった場合も収まること
        function Get-ClippedText($Parent) {
            foreach ($c in $Parent.Controls) {
                if (($c -is [System.Windows.Forms.Label] -or $c -is [System.Windows.Forms.ButtonBase]) -and $c.Text.Length -gt 0) {
                    $need = $c.GetPreferredSize([System.Drawing.Size]::new($c.Width, 0))
                    if ($need.Width -gt $c.Width -or $need.Height -gt $c.Height -or $c.Right -gt $Parent.ClientSize.Width -or $c.Bottom -gt $Parent.ClientSize.Height) { $c.Text }
                }
                Get-ClippedText $c
            }
        }
        foreach ($size in @('1024x720', '1280x672', '1366x720', '1920x1040')) {
            $areaWidth, $areaHeight = $size.Split('x') | ForEach-Object { [int]$_ }
            $form = New-MainForm $ZipFile ([System.Drawing.Rectangle]::new(0, 0, $areaWidth, $areaHeight))
            try {
                # テストする PC の画面より大きいフォームは、.NET が画面の大きさまで縮めるため、文字切れは確認しない
                $need = $form.GetPreferredSize([System.Drawing.Size]::Empty)
                if ($form.Width -ge $need.Width -and $form.Height -ge $need.Height) {
                    $clipped = @(Get-ClippedText $form)
                    if ($clipped.Count -gt 0) { throw "GUI の文字が途中で切れています (作業領域 $size): $($clipped -join ' / ')" }
                }
                foreach ($message in @('', ('エラーの内容 ' * 60))) {
                    $script:State.LastResult = $null
                    if ($message.Length -gt 0) { $script:State.LastResult = [pscustomobject]@{ Success = $false; Report = $null; Elapsed = [TimeSpan]::Zero; WarningCount = 0; Message = $message } }
                    Update-StatusArea
                    $need = $form.GetPreferredSize([System.Drawing.Size]::Empty)
                    if ($need.Width -gt $areaWidth -or $need.Height -gt $areaHeight) { throw "GUI が作業領域に収まりません ($($need.Width)x$($need.Height) > $size。エラーの内容 $($message.Length) 文字)" }
                }
            }
            finally {
                $script:State.LastResult = $null
                $form.Dispose()
                foreach ($f in $script:Ui.OwnedFonts) { if ($null -ne $f) { $f.Dispose() } }
            }
        }
    }
    & $guiTestScript $guiDefs $toolRoot $secZip $caseDir
    } else { Write-Host 'GUI のカテゴリ操作テストは Windows のみ実行します。' }

    # ------------------------------------------------------------------
    # 不具合の修正の確認
    # ------------------------------------------------------------------
    # 処理時間の表示: 丸めた後の値で桁を繰り上げる (「約 60 分」「約 1 時間 60 分」にしない)
    Assert-Equal '約 10 分' (Format-ListSeconds 600) '時間の表示: 10 分'
    Assert-Equal '約 1 時間 0 分' (Format-ListSeconds 3590) '時間の表示: 3,590 秒は約 1 時間'
    Assert-Equal '約 2 時間 0 分' (Format-ListSeconds 7190) '時間の表示: 7,190 秒は約 2 時間'

    # 概要シート: 大文字・小文字だけが違うフラグの値 (TRUE / true) は別の列で、時間帯別の件数もそれぞれの列に数える
    $flagCaseZip = Join-Path $caseDir 'flag-case.zip'
    New-LogZip $flagCaseZip ([ordered]@{
        'front/logs/esys/accesslog-10.0.0.1' = "2026-12-03 10:00:00.000,<log><CA_ERRORFLG>TRUE</CA_ERRORFLG></log>`n2026-12-03 10:00:01.000,<log><CA_ERRORFLG>TRUE</CA_ERRORFLG></log>`n2026-12-03 10:00:02.000,<log><CA_ERRORFLG>true</CA_ERRORFLG></log>`n"
    })
    [void](& $analyzer -ZipPath $flagCaseZip -OutputPath $report -Section access)
    $fcRows = @((Get-SheetRows (Read-Report $report)['accesslog概要']).ToArray())
    $fcHdr = @($fcRows | Where-Object { $_['A'] -eq '時間帯 (開始)' })[0]
    $fcData = $fcRows[[array]::IndexOf($fcRows, $fcHdr) + 1]
    $fcCols = [Collections.Generic.Dictionary[string,string]]::new([StringComparer]::Ordinal)
    foreach ($k in $fcHdr.Keys) { $fcCols[$fcHdr[$k]] = $k }
    Assert-Equal '2' $fcData[$fcCols['CA_ERRORFLG=TRUE']] '概要: CA_ERRORFLG=TRUE の列は 2 件'
    Assert-Equal '1' $fcData[$fcCols['CA_ERRORFLG=true']] '概要: CA_ERRORFLG=true の列は 1 件 (TRUE の列と混ぜない)'

    # タスク負荷分散: JMeter の User-Agent の /healthcheck へのリクエストは、MW アクセス集計を選んだかどうかに関係なく同じ件数で数える
    $jmZip = Join-Path $caseDir 'jmeter-health.zip'
    New-LogZip $jmZip ([ordered]@{
        'front/logs/api/mid/0123456789abcdef0123456789abcdef/access_log.log' = "10.0.0.1 - - [03/Dec/2026:10:00:00 +0900] `"GET /healthcheck HTTP/1.1`" 200 10 `"-`" `"Apache-HttpClient/4.5.14 (Java/21)`"`n10.0.0.1 - - [03/Dec/2026:10:00:01 +0900] `"GET /api HTTP/1.1`" 200 10 `"-`" `"Apache-HttpClient/4.5.14 (Java/21)`"`n10.0.0.2 - - [03/Dec/2026:10:00:02 +0900] `"GET /healthcheck HTTP/1.1`" 200 10 `"-`" `"curl/8.0`"`n"
    })
    $jmCounts = @()
    foreach ($secs in @(@('task'), @('task', 'mwaccess'))) {
        [void](& $analyzer -ZipPath $jmZip -OutputPath $report -Section $secs)
        $jmRow = @((Get-SheetRows (Read-Report $report)['タスク負荷分散']).ToArray() | Where-Object { $_['D'] -eq 'api' -and $_['E'] -like 'access_log*' })[0]
        $jmCounts += $jmRow['H']
    }
    Assert-Equal '2,2' ($jmCounts -join ',') 'タスク負荷分散: JMeter の /healthcheck はリクエスト (curl の /healthcheck はヘルスチェック)。MW アクセス集計の選択に関係なく同じ'

    # ECS サービス名: 大文字・小文字だけが違うフォルダー (API / api) は、分析・一覧シートでも同じサービスとして集計する
    $svcCaseZip = Join-Path $caseDir 'service-case-analysis.zip'
    New-LogZip $svcCaseZip ([ordered]@{
        'front/logs/API/app1.log' = "2026-12-03 10:00:00,000 ERROR [app] (t) same error 1`n"
        'front/logs/api/app2.log' = "2026-12-03 10:01:00,000 ERROR [app] (t) same error 2`n"
    })
    [void](& $analyzer -ZipPath $svcCaseZip -OutputPath $report -Section core)
    $svcRows = Get-TableRows (Read-Report $report)['AP_エラー分析']
    Assert-Equal 1 $svcRows.Length 'ECS サービス名の大文字・小文字: 分析シートは 1 種類にまとめる'
    Assert-Equal '2' $svcRows[0]['件数'] 'ECS サービス名の大文字・小文字: 2 件'
    Assert-Equal 'API' $svcRows[0]['ECS サービス'] 'ECS サービス名の大文字・小文字: zip 内で最初に現れた表記'

    # ------------------------------------------------------------------
    # 高速化の処理 (C#) と PowerShell の処理の一致: 同じ zip を両方の処理で解析し、生成した xlsx の内容 (生成日時を除く) が一致することを確認する
    #   XML の取り出し・展開 (属性・名前空間・CDATA・実体参照・不正な XML・複数のルート・項目数の上限など)、一覧の行の書き出し、
    #   access_log の 1 行ごとの集計 (時刻・タイムゾーン・IP・ステータス・ヘルスチェック・JMeter の判定) を含む
    # ------------------------------------------------------------------
    function Get-ReportParts([string]$Path) {
        # xlsx の各部品の文字列 (サマリーの生成日時は実行ごとに異なるため除く)
        $zip = [IO.Compression.ZipFile]::OpenRead($Path)
        try {
            $parts = [ordered]@{}
            foreach ($entry in @($zip.Entries | Sort-Object FullName)) {
                $reader = [IO.StreamReader]::new($entry.Open(), [Text.UTF8Encoding]::new($false))
                try { $parts[$entry.FullName] = [regex]::Replace($reader.ReadToEnd(), '生成日時: \d{4}/\d{2}/\d{2} \d{2}:\d{2}:\d{2}', '生成日時: -') }
                finally { $reader.Dispose() }
            }
            return $parts
        }
        finally { $zip.Dispose() }
    }
    function Assert-SameReport([string]$Fast, [string]$Slow, [string]$Label) {
        $a = Get-ReportParts $Fast
        $b = Get-ReportParts $Slow
        Assert-Equal (($b.Keys | ForEach-Object { $_ }) -join ',') (($a.Keys | ForEach-Object { $_ }) -join ',') "$Label の部品の構成"
        foreach ($k in $b.Keys) {
            if ($a[$k] -cne $b[$k]) {
                $i = 0
                $max = [Math]::Min($a[$k].Length, $b[$k].Length)
                while ($i -lt $max -and $a[$k][$i] -ceq $b[$k][$i]) { $i++ }
                $from = [Math]::Max(0, $i - 80)
                throw ("{0}: {1} が一致しません (位置 {2}) C#: [{3}] / PowerShell: [{4}]" -f $Label, $k, $i, $a[$k].Substring($from, [Math]::Min(200, $a[$k].Length - $from)), $b[$k].Substring($from, [Math]::Min(200, $b[$k].Length - $from)))
            }
        }
    }
    function Invoke-BothModes([string]$Zip, [string]$Label, [hashtable]$Extra = @{}) {
        $fastOut = Join-Path $caseDir ('equiv-fast-' + [guid]::NewGuid().ToString('N') + '.xlsx')
        $slowOut = Join-Path $caseDir ('equiv-slow-' + [guid]::NewGuid().ToString('N') + '.xlsx')
        $p1 = @{ ZipPath = $Zip; OutputPath = $fastOut; WarningAction = 'SilentlyContinue'; Verbose = $true } + $Extra
        $p2 = @{ ZipPath = $Zip; OutputPath = $slowOut; WarningAction = 'SilentlyContinue'; Verbose = $true } + $Extra
        $hadPrevFastEnv = Test-Path Env:\LOGANALYSIS_DISABLE_FAST
        $prevFastEnv = if ($hadPrevFastEnv) { $env:LOGANALYSIS_DISABLE_FAST } else { $null }
        try {
            Remove-Item Env:\LOGANALYSIS_DISABLE_FAST -ErrorAction SilentlyContinue
            $out1 = (& $analyzer @p1 4>&1 6>&1 | Out-String -Width 4096)
            Assert-Equal $false $out1.Contains('高速化の処理 (C#) を使用できない') "$Label (C#): 高速化の処理を使用 ($out1)"
            Assert-Equal $true $out1.Contains('FastPath: enabled (') "$Label (C#): Verbose で C# 経路の有効化を確認 ($out1)"
            $env:LOGANALYSIS_DISABLE_FAST = '1'
            $out2 = (& $analyzer @p2 4>&1 6>&1 | Out-String -Width 4096)
            Assert-Equal $true $out2.Contains('FastPath: disabled (') "$Label (PS): Verbose で PowerShell 経路への切替を確認 ($out2)"
        }
        finally {
            if ($hadPrevFastEnv) { $env:LOGANALYSIS_DISABLE_FAST = $prevFastEnv }
            else { Remove-Item Env:\LOGANALYSIS_DISABLE_FAST -ErrorAction SilentlyContinue }
        }
        Assert-SameReport $fastOut $slowOut $Label
    }

    $xmlLines = [Text.StringBuilder]::new()
    $traceLines = [Text.StringBuilder]::new()
    $ts = [datetime]'2026-12-03 10:00:00'
    $cases = @(
        '<IPADDRESS>10.0.0.1</IPADDRESS><USER>u01</USER><CA_ERRORFLG>0</CA_ERRORFLG>',
        ' INFO [access] <log id="A1" xmlns="urn:x" xmlns:p="urn:p"><user>u</user><request method="GET"><url>/a</url></request><status>200</status></log>',
        ',<ns:log xmlns:ns="urn:x"><ns:status>404</ns:status><ns:CA_ERRORFLG>1</ns:CA_ERRORFLG></ns:log>',
        ',<log><msg><![CDATA[a < b & c]]></msg><CA_ERRORFLG><![CDATA[ 1 ]]></CA_ERRORFLG></log>',
        ',<log><msg>a &amp; b &lt; c</msg><x>&#x41;&#66;</x><q>a & b</q><status>302</status></log>',
        ',<log><q>&nbsp;</q><status>200</status><CA_ERRORFLG>9</CA_ERRORFLG></log>',
        ',<log><a>1</a><b>2</log>',
        ',<?xml version="1.0"?><!DOCTYPE log><log><status>503</status></log>',
        ',<log><empty/><e2 a="1"/><status/></log>',
        ',<log><item>1</item><item>2</item><item>3</item><CA_ERRORFLG>TRUE</CA_ERRORFLG></log>',
        ',<log>text<child>c</child>tail<CA_ERRORFLG>true</CA_ERRORFLG></log>',
        ',<log status="200"><status>500</status></log>',
        ',<log><response status="201"/><httpStatusCode>201</httpStatusCode></log>',
        (',<log><big>' + ('x' * 9000) + '</big><CA_ERRORFLG>00</CA_ERRORFLG></log>'),
        (',<log>' + ((0..320 | ForEach-Object { '<f{0}>{0}</f{0}>' -f $_ }) -join '') + '</log>'),
        ",<log>`n`t<user>  multi  line  </user>`n  <CA_ERRORFLG>ok</CA_ERRORFLG>`n</log>",
        ',<log><status>404</status></log> trailing   text',
        ',,<log><CA_ERRORFLG>0</CA_ERRORFLG><x><CA_ERRORFLG>1</CA_ERRORFLG></x></log>,',
        ',<log><名前>値</名前><CA_ERRORFLG>-</CA_ERRORFLG></log>',
        ',<a><status>200</status></a><b><status>200</status></b>',
        ',List<String> <log><status>200</status></log>',
        ',<log><statusCode>abc</statusCode></log>',
        ',<log><r1 status="4041"/></log>',
        ',plain text without xml',
        # フラグの正常値 (0 を表す十進数・符号付きの 0) と異常値 (0 以外の小数・数字以外を含む値・不完全な小数)
        ',<log><CA_ERRORFLG>0.0</CA_ERRORFLG></log>',
        ',<log><CA_ERRORFLG>-0</CA_ERRORFLG></log>',
        ',<log><CA_ERRORFLG>+0.00</CA_ERRORFLG></log>',
        ',<log><CA_ERRORFLG>0.10</CA_ERRORFLG></log>',
        ',<log><CA_ERRORFLG>00a</CA_ERRORFLG></log>',
        ',<log><CA_ERRORFLG>.0</CA_ERRORFLG></log>',
        ',<log><CA_ERRORFLG>0.</CA_ERRORFLG></log>',
        ",<log><CA_ERRORFLG>0.0</CA_ERRORFLG><x><CA_ERRORFLG>0.5</CA_ERRORFLG></x></log>"
    )
    for ($i = 0; $i -lt $cases.Length; $i++) {
        $t = $ts.AddSeconds($i).ToString('yyyy-MM-dd HH:mm:ss.fff')
        [void]$xmlLines.AppendLine($t + $cases[$i])
        [void]$traceLines.AppendLine($t + ',No MainBean,,c.e.I,CA Dump!!' + $cases[$i].Replace('CA_ERRORFLG', 'ErrorFlag'))
    }
    [void]$xmlLines.AppendLine('<log><CA_ERRORFLG>1</CA_ERRORFLG></log>')
    [void]$traceLines.AppendLine('<CA><ErrorFlag>none</ErrorFlag></CA>')
    $acc = [Text.StringBuilder]::new()
    $accLines = @(
        '10.0.0.1 - - [03/Dec/2026:10:00:00 +0900] "GET /a HTTP/1.1" 200 123 "-" "Mozilla/5.0"',
        '10.0.0.1 - - [03/Dec/2026:10:00:00 +0900] "GET /a HTTP/1.1" 404 123 "-" "Mozilla/5.0"',
        '10.0.0.2 - - [03/Dec/2026:10:00:01 +0900] "POST /api HTTP/1.1" 200 10 "-" "Apache-HttpClient/4.5.14 (Java/21)"',
        '10.0.0.2 - - [03/Dec/2026:10:00:02 +0900] "GET /healthcheck HTTP/1.1" 200 10 "-" "Apache-HttpClient/4.5.14 (Java/21)"',
        '10.0.0.3 - - [03/Dec/2026:10:00:03 +0900] "GET /healthcheck HTTP/1.1" 200 10 "-" "ELB-HealthChecker/2.0"',
        '10.0.0.4 - - [03/Dec/2026:10:00:04 +0900] "GET /app/healthcheck?x=1 HTTP/1.1" 503 10 "-" "curl/8.0"',
        '10.0.0.5 - - [03/Dec/2026:10:00:05 +0900] "GET /a HTTP/1.1" - 123',
        '10.0.0.6 - - [03/Dec/2026:10:00:06 +0900] "-" 400 -',
        '::1 - - [03/Dec/2026:10:00:07 +0900] "GET /v6 HTTP/1.1" 200 1 "-" "JMeter/5.6"',
        '10.0.0.7, 10.0.0.8 - - [03/Dec/2026:10:00:08 +0900] "GET /xff HTTP/1.1" 500 1',
        '2026-12-03 10:00:09 10.0.0.9 "GET /iso HTTP/1.1" 301 0',
        '10.0.0.1 - - [31/Feb/2026:10:00:10 +0900] "GET /bad-date HTTP/1.1" 200 0',
        '10.0.0.1 - - [03/Foo/2026:10:00:11 +0900] "GET /bad-month HTTP/1.1" 200 0',
        '10.0.0.1 - - [03/Dec/2026:10:00:12 +09:00] "GET /zone HTTP/1.1" 200 0',
        '10.0.0.1 - - [03/Dec/2026:10:00:13.123 Z] "GET /frac HTTP/1.1" 200 0',
        '',
        '   ',
        '[::1] - - [03/Dec/2026:10:00:14 +0900] "GET /bracket HTTP/1.1" 200 0',
        'no timestamp line'
    )
    foreach ($l in $accLines) { [void]$acc.AppendLine($l) }
    for ($i = 0; $i -lt 400; $i++) {
        [void]$acc.AppendLine(('10.1.{0}.{1} - - [03/Dec/2026:{2:00}:{3:00}:{4:00} +0900] "GET /p{5} HTTP/1.1" {6} 1 "-" "Apache-HttpClient/4.5"' -f ($i % 7), ($i % 251), (11 + [int][Math]::Floor($i / 120)), ([int][Math]::Floor($i / 2) % 60), ($i % 60), ($i % 5), @(200, 200, 404, 500, 302)[$i % 5]))
    }
    # XML の 1 件の上限: 閉じない XML は 3,000 行で区切り、200,000 文字を超えた時点で区切る (区切った後の XML の行は、それぞれ 1 件になる)
    $limitSb = [Text.StringBuilder]::new()
    [void]$limitSb.AppendLine('2026-12-03 10:30:00.000,No MainBean,,c.e.I,CA Dump!!,<log><open>')
    for ($i = 0; $i -lt 3003; $i++) { [void]$limitSb.AppendLine('<item>' + $i + '</item>') }
    [void]$limitSb.AppendLine('2026-12-03 10:31:00.000,No MainBean,,c.e.I,CA Dump!!,<log><big>' + ('y' * 210000) + '</big>')
    [void]$limitSb.AppendLine('next line of the big entry <x>1</x>')
    [void]$limitSb.AppendLine('2026-12-03 10:32:00.000,No MainBean,,c.e.I,CA Dump!!,<log><status>200</status></log>')
    $equivZip = Join-Path $caseDir 'equivalence.zip'
    New-LogZip $equivZip ([ordered]@{
        'front/logs/esys/accesslog-10.3.193.122' = $xmlLines.ToString()
        'front/logs/esys/tracelog-10.3.193.122' = $traceLines.ToString()
        'front/logs/esys/accesslog-10.3.193.124' = $limitSb.ToString()
        'front/logs/esys/tracelog-10.3.193.124' = $limitSb.ToString()
        'front/logs/esys/mid/0123456789abcdef0123456789abcdef/access_log.log' = $acc.ToString()
        'front/logs/esys/mid/fedcba9876543210fedcba9876543210/access_log.2026-12-03.log' = $acc.ToString().Replace('10.0.0.', '10.0.9.')
    })
    Invoke-BothModes $equivZip 'C# と PowerShell の一致 (XML・access_log・既定のカテゴリ)' @{ SearchText = @('healthcheck', 'CA_ERRORFLG') }
    Invoke-BothModes $equivZip 'C# と PowerShell の一致 (XML は文字列のまま)' @{ TraceXmlMode = 'Raw'; AccessXmlMode = 'Raw'; MaxAccessRows = 5; MaxTraceXmlRows = 7 }
    Invoke-BothModes $equivZip 'C# と PowerShell の一致 (タスク負荷のみ)' @{ Section = 'task' }
    Invoke-BothModes $equivZip 'C# と PowerShell の一致 (MW アクセス集計のみ)' @{ Section = 'mwaccess' }
    Invoke-BothModes $featZip 'C# と PowerShell の一致 (features.zip)' @{ Section = 'all' }
    Invoke-BothModes $featZip 'C# と PowerShell の一致 (対象期間の開始時刻を変更)' @{ Section = 'all'; AnalysisStart = [datetime]'2026-12-02 05:00:27' }
    Invoke-BothModes $taskZip 'C# と PowerShell の一致 (task.zip)'
    Invoke-BothModes $zipPath 'C# と PowerShell の一致 (logs.zip)' @{ GcLog = $true; SearchText = 'NEEDLE'; MaxDetailRows = 1 }
    # 正規表現にできない複数の検索語 (大文字・小文字を区別せず、大文字・小文字のある全角文字を含む): C# は一致しない行を先に除き、PowerShell は全行で Write-HitRecord を呼ぶ
    Invoke-BothModes $equivZip 'C# と PowerShell の一致 (全角英字を含む複数の検索語)' @{ SearchText = @('ＨＥＡＬＴＨＣＨＥＣＫ', 'ca_errorflg', 'ｖ６') }

    # MW アクセスは 1 時間でまとめた件数を、開始時刻より前の分まで含めない。
    # 14:10 と 14:20 は同じ 14 時台。開始 14:18 なら 14:20 と 14:25 だけが残る。
    $mwCutZip = Join-Path $caseDir 'mw-minute-window.zip'
    New-LogZip $mwCutZip @{
        'front/logs/api/mid/taskmw/access_log.log' = @'
10.1.1.1 - - [03/Dec/2026:14:10:00 +0900] "GET /a HTTP/1.1" 200 10
10.1.1.1 - - [03/Dec/2026:14:17:40 +0900] "GET /a HTTP/1.1" 200 10
10.1.1.1 - - [03/Dec/2026:14:18:40 +0900] "GET /a HTTP/1.1" 200 10
10.1.1.1 - - [03/Dec/2026:14:20:00 +0900] "GET /a HTTP/1.1" 200 10
10.1.1.2 - - [03/Dec/2026:14:10:30 +0900] "GET /health HTTP/1.1" 200 2 "-" "ELB-HealthChecker/2.0"
10.1.1.2 - - [03/Dec/2026:14:25:00 +0900] "GET /health HTTP/1.1" 200 2 "-" "ELB-HealthChecker/2.0"
'@
    }
    [void](& $analyzer -ZipPath $mwCutZip -OutputPath $report -Section core, mwaccess -AnalysisStart '2026-12-03 14:18')
    $mwCut = Read-Report $report
    $mwCutOut = ($mwCut['サマリー'].row | Where-Object { $_.FirstChild.InnerText -eq '対象期間外 (集計から除外)' }).c[1].InnerText
    Assert-Equal 'MW アクセス (リクエスト) 3 件' $mwCutOut 'MWアクセス: 同じ時間帯でも開始時刻より前の分は除外 (30 秒以降もその分のまま)'
    $mwCutRows = @((Get-SheetRows $mwCut['MWアクセス集計']).ToArray())
    $mwCutNormal = @($mwCutRows | Where-Object { $_['A'] -eq '通常リクエスト' })[0]
    $mwCutHealth = @($mwCutRows | Where-Object { $_['A'] -eq 'ヘルスチェック' })[0]
    $mwCutTotal = @($mwCutRows | Where-Object { $_['A'] -eq '合計' })[0]
    Assert-Equal '2' $mwCutNormal['B'] 'MWアクセス: 14:18:40 と 14:20 の通常リクエストを数える (14:17:40 は前の分)'
    Assert-Equal '1' $mwCutHealth['B'] 'MWアクセス: 14:25 のヘルスチェックだけを数える'
    Assert-Equal '3' $mwCutTotal['B'] 'MWアクセス: 時間帯をまたがない除外後の合計'
    $mwCutFirst = [datetime]::FromOADate([double]$mwCutNormal['L']).ToString('yyyy/MM/dd HH:mm:ss')
    Assert-Equal '2026/12/03 14:18:40' $mwCutFirst 'MWアクセス: 残した分の初回時刻は 14:18:40 (14:17:40 は含めない)'
    $mwCutHealthFirst = [datetime]::FromOADate([double]$mwCutHealth['L']).ToString('yyyy/MM/dd HH:mm:ss')
    Assert-Equal '2026/12/03 14:25:00' $mwCutHealthFirst 'MWアクセス: ヘルスチェックの初回時刻は 14:25'
    Invoke-BothModes $mwCutZip 'C# と PowerShell の一致 (MW アクセスの分単位の対象期間)' @{ Section = @('core', 'mwaccess'); AnalysisStart = [datetime]'2026-12-03 14:18' }

    # ------------------------------------------------------------------
    # レビュー指摘の修正の確認
    # ------------------------------------------------------------------
    # (1) 対象期間の境界をまたぐ MW エラーの 1 行マージ: 終了日の 0:00 より前に始まったスタックトレースは、0:00 以降に続く at 行も含めて全体を除く
    $mgZip = Join-Path $caseDir 'merge-window.zip'
    New-LogZip $mgZip ([ordered]@{
        'front/logs/api/mid/0123456789abcdef0123456789abcdef/server.log' = @'
2026-12-02 23:59:59,900 ERROR [stderr] (default task-1) java.lang.IllegalStateException: boundary trace
2026-12-03 00:00:00,000 ERROR [stderr] (default task-2) java.lang.IllegalArgumentException: midnight trace
2026-12-03 00:00:00,100 ERROR [stderr] (default task-1)     at sample.Boundary.run(Boundary.java:1)
2026-12-03 00:00:00,100 ERROR [stderr] (default task-2)     at sample.Midnight.run(Midnight.java:2)
2026-12-03 00:00:00,100 ERROR [stderr] (default task-1)     at sample.Boundary.main(Boundary.java:9)
2026-12-03 10:00:00,100 ERROR [stderr] (default task-3) java.lang.IllegalStateException: Order not found
2026-12-03 10:00:00,100 ERROR [stderr] (default task-3)     at com.example.OrderService.find(OrderService.java:42)
2026-12-03 10:00:00,101 ERROR [stderr] (default task-3)     at com.example.OrderController.get(OrderController.java:17)
2026-12-03 10:00:00,101 ERROR [stderr] (default task-3) Caused by: java.sql.SQLException: ORA-00001: unique constraint violated
2026-12-03 10:00:00,101 ERROR [stderr] (default task-3)     ... 45 more
'@
    })
    [void](& $analyzer -ZipPath $mgZip -OutputPath $report -Section core)
    $mg = Read-Report $report
    $mgSum = $mg['サマリー']
    Assert-Equal '2' ($mgSum.row | Where-Object { $_.FirstChild.InnerText -eq '合計' }).c[4].InnerText '期間境界の 1 行マージ: MW エラーは期間内に始まった 2 件 (前日に始まったトレースを件数に含めない)'
    Assert-Equal 'MW エラー (マージ前の行) 3 件' ($mgSum.row | Where-Object { $_.FirstChild.InnerText -eq '対象期間外 (集計から除外)' }).c[1].InnerText '期間境界の 1 行マージ: 対象期間外は除いたトレースのマージ前の行数 (先頭行 + 0:00 以降の at 行 2 行)'
    $mgMerged = Get-TableRows $mg['MW_エラー一覧(マージ後)']
    Assert-Equal 2 $mgMerged.Length '期間境界の 1 行マージ: マージ後の一覧は 2 件'
    Assert-Equal 0 @($mgMerged | Where-Object { $_['エラーの内容 (先頭行)'].TrimStart().StartsWith('at ') }).Count '期間境界の 1 行マージ: at 行で始まるエラーを作らない'
    $mgMidnight = @($mgMerged | Where-Object { $_['エラーの内容 (先頭行)'].Contains('midnight trace') })
    Assert-Equal 1 $mgMidnight.Count '期間境界の 1 行マージ: 終了日の 0:00 ちょうどに始まるトレースは残す'
    Assert-Equal '2' $mgMidnight[0]['まとめた行数'] '期間境界の 1 行マージ: 0:00 ちょうどのトレースは 1 件 (2 行)'
    Assert-Equal '5' (@($mgMerged | Where-Object { $_['エラーの内容 (先頭行)'].Contains('Order not found') })[0]['まとめた行数']) '期間をまたがない 5 行のスタックトレースは 1 件'
    $mgAnalysisTotal = 0
    foreach ($row in (Get-TableRows $mg['MW_エラー分析(マージ後)'])) { $mgAnalysisTotal += [int]$row['件数'] }
    Assert-Equal 2 $mgAnalysisTotal '期間境界の 1 行マージ: サマリーの MW エラーと分析シートの件数の合計が一致'
    $mgRaw = Get-TableRows $mg['MW_エラー一覧(マージ前)']
    Assert-Equal 7 $mgRaw.Length '期間境界の 1 行マージ: マージ前の一覧は期間内に始まったトレースの 7 行'
    Assert-Equal 0 @($mgRaw | Where-Object { $_['エラーの内容 (メッセージ)'].Contains('Boundary') -or $_['エラーの内容 (メッセージ)'].Contains('boundary') }).Count '期間境界の 1 行マージ: 除いたトレースの行はマージ前の一覧にも出さない'
    Assert-Equal $true ((Get-CellText $mg['MW_エラー一覧(マージ前)'] 'A2').Contains('7 行')) '期間境界の 1 行マージ: マージ前の行数の注記とマージ前の一覧の行数が一致'
    $mgFileRows = Get-TableRows $mg['対象ファイル']
    $mgFile = @($mgFileRows | Where-Object { $_['zip 内のパス'].EndsWith('server.log') })[0]
    Assert-Equal '2,7,3' (($mgFile['エラー件数'], $mgFile['エラー行数(マージ前)'], $mgFile['対象期間外(除外件数)']) -join ',') '期間境界の 1 行マージ: 対象ファイルのエラー件数・マージ前の行数・対象期間外'

    # (2) <ErrorFlag> / <CA_ERRORFLG> の 0 を表す十進数 (0.0・-0 など) は正常、0 以外の小数 (0.1)・数字以外を含む値 (00a) は異常。
    #     概要シートの「異常」列は一覧の赤強調と同じ判定 (false だけの時間帯は 0 件)。C# と PowerShell の判定は同じ
    $flZip = Join-Path $caseDir 'flag-zero.zip'
    $flTrace = @(
        '2026-12-03 09:00:00,000,No MainBean,,c.e.I,CA Dump!!,<CA><InfraHeader><ErrorFlag>false</ErrorFlag></InfraHeader></CA>',
        '2026-12-03 09:00:01,000,No MainBean,,c.e.I,CA Dump!!,<CA><InfraHeader><ErrorFlag>false</ErrorFlag></InfraHeader></CA>',
        '2026-12-03 10:00:00,000,No MainBean,,c.e.I,CA Dump!!,<CA><InfraHeader><ErrorFlag>0.0</ErrorFlag></InfraHeader></CA>',
        '2026-12-03 10:00:01,000,No MainBean,,c.e.I,CA Dump!!,<CA><InfraHeader><ErrorFlag>0.1</ErrorFlag></InfraHeader></CA>',
        '2026-12-03 10:00:02,000,No MainBean,,c.e.I,CA Dump!!,<CA><InfraHeader><ErrorFlag>-0</ErrorFlag></InfraHeader></CA>',
        '2026-12-03 10:00:03,000,No MainBean,,c.e.I,CA Dump!!,<CA><InfraHeader><ErrorFlag>00a</ErrorFlag></InfraHeader></CA>',
        '2026-12-03 10:00:04,000,No MainBean,,c.e.I,CA Dump!!,<CA><InfraHeader><ErrorFlag>+0</ErrorFlag></InfraHeader></CA>',
        '2026-12-03 10:00:05,000,No MainBean,,c.e.I,CA Dump!!,<CA><InfraHeader><ErrorFlag>00.0</ErrorFlag></InfraHeader></CA>'
    ) -join "`n"
    $flAccess = @(
        '2026-12-03 10:00:00.000,<log><CA_ERRORFLG>0.00</CA_ERRORFLG></log>',
        '2026-12-03 10:00:01.000,<log><CA_ERRORFLG>-0.0</CA_ERRORFLG></log>',
        '2026-12-03 10:00:02.000,<log><CA_ERRORFLG>1</CA_ERRORFLG></log>',
        '2026-12-03 10:00:03.000,<log><CA_ERRORFLG>true</CA_ERRORFLG></log>'
    ) -join "`n"
    New-LogZip $flZip ([ordered]@{ 'front/logs/esys/tracelog-10.3.193.122' = $flTrace; 'front/logs/esys/accesslog-10.3.193.122' = $flAccess })
    foreach ($mode in 'Raw', 'Expand') {
        [void](& $analyzer -ZipPath $flZip -OutputPath $report -Section trace, access -TraceXmlMode $mode -AccessXmlMode $mode)
        $fl = Read-Report $report
        # 一覧に出力するのは異常 (正常値以外) の行だけ: ErrorFlag の false・0.0・-0・+0・00.0 は出力しない、0.1・00a は出力する
        Assert-Equal 2 @($fl['tracelog_XML一覧'].row | Where-Object { [int]$_.r -gt 4 }).Count "フラグ ($mode): tracelog_XML一覧は 0.1・00a の 2 行だけ"
        $flTxStyles = @(5..6 | ForEach-Object { (Get-TableCellStyles $fl['tracelog_XML一覧'] $_)['ErrorFlag(★重要)'] }) -join ','
        Assert-Equal '39,39' $flTxStyles "フラグ ($mode): 一覧の ErrorFlag は 0.1・00a (異常、赤強調 39)"
        Assert-Equal '0.1,00a' ((5..6 | ForEach-Object { (Get-TableRow $fl['tracelog_XML一覧'] $_)['ErrorFlag(★重要)'] }) -join ',') "フラグ ($mode): 一覧の ErrorFlag の値"
        # CA_ERRORFLG の 0.00・-0.0 は出力しない、1・true は出力する
        Assert-Equal 2 @($fl['accesslog一覧'].row | Where-Object { [int]$_.r -gt 4 }).Count "フラグ ($mode): accesslog一覧は 1・true の 2 行だけ"
        $flAxStyles = @(5..6 | ForEach-Object { (Get-TableCellStyles $fl['accesslog一覧'] $_)['CA_ERRORFLG'] }) -join ','
        Assert-Equal '39,39' $flAxStyles "フラグ ($mode): 一覧の CA_ERRORFLG は 1・true (異常、赤強調 39)"
        Assert-Equal $true ((Get-CellText $fl['tracelog_XML一覧'] 'A2').Contains('ErrorFlag が異常な 2 件のみ出力')) "フラグ ($mode): 一覧の注記の異常件数"
        Assert-Equal $true ((Get-CellText $fl['tracelog_XML一覧'] 'A2').Contains('XML 全 8 行 (正常な 6 行は出力しません)')) "フラグ ($mode): 一覧の注記の全件数"
        Assert-Equal $true ((Get-CellText $fl['accesslog一覧'] 'A2').Contains('XML 全 4 行 (正常な 2 行は出力しません)')) "フラグ ($mode): accesslog 一覧の注記の全件数"
    }
    $flOv = @((Get-SheetRows $fl['tracelog_XML概要']).ToArray())
    $flVal = @{}
    foreach ($row in ($flOv | Where-Object { $_['D'] -eq '正常' -or $_['D'] -eq '異常' })) { $flVal[$row['A']] = $row['B'] + '/' + $row['D'] }
    Assert-Equal '1/正常,1/異常,1/正常,1/異常,2/正常' ((@('0.0', '0.1', '-0', '00a', 'false') | ForEach-Object { $flVal[$_] }) -join ',') 'フラグの概要: 値ごとの判定'
    $flHdr = @($flOv | Where-Object { $_['A'] -eq '時間帯 (開始)' })[0]
    $flCols = @{}
    foreach ($k in $flHdr.Keys) { $flCols[$flHdr[$k].Replace("`n", '')] = $k }
    Assert-Equal $true $flCols.ContainsKey('異常(正常値以外)') ('フラグの概要: 異常の列の見出しは正常値の定義と同じ範囲 (実際: ' + (@($flCols.Keys) -join ' | ') + ')')
    $flH09 = @($flOv | Where-Object { $_['A'] -match '^[0-9.]+$' -and [double]$_['A'] -eq ([datetime]'2026-12-03 09:00').ToOADate() })[0]
    $flH10 = @($flOv | Where-Object { $_['A'] -match '^[0-9.]+$' -and [double]$_['A'] -eq ([datetime]'2026-12-03 10:00').ToOADate() })[0]
    Assert-Equal '2' $flH09[$flCols['ErrorFlag=false']] 'フラグの概要: false だけの時間帯の ErrorFlag=false の件数'
    Assert-Equal '0' $flH09[$flCols['異常(正常値以外)']] 'フラグの概要: false だけの時間帯の異常は 0 件'
    Assert-Equal '2' $flH10[$flCols['異常(正常値以外)']] 'フラグの概要: 0.1・00a の時間帯の異常は 2 件'
    Assert-Equal $true ((Get-CellText $fl['tracelog_XML概要'] 'A3').Contains('0・00・0.0・-0 など')) 'フラグの概要: 注記に正常値の定義'
    Invoke-BothModes $flZip 'C# と PowerShell の一致 (フラグの正常値の判定)' @{ Section = @('trace', 'access') }

    # (3) accesslog 一覧だけを選んだ場合も、HTTP 応答状況 (サマリーと同じ表・同じ数値) を accesslog概要シートに出力する
    [void](& $analyzer -ZipPath $zipPath -OutputPath $report -Section access)
    $httpAcc = Read-Report $report
    Assert-Equal $false $httpAcc.ContainsKey('サマリー') 'access のみ: サマリーは出力しない'
    Test-HttpSummary $httpAcc['accesslog概要']
    [void](& $analyzer -ZipPath $zipPath -OutputPath $report -Section all -WarningAction SilentlyContinue)
    $httpAll = Read-Report $report
    Test-HttpSummary $httpAll['サマリー']
    Test-HttpSummary $httpAll['accesslog概要']
    [void](& $analyzer -ZipPath $zipPath -OutputPath $report -Section core)
    $httpCore = Read-Report $report
    Assert-Equal $false ($httpCore['サマリー'].InnerText.Contains('HTTP 合計') -or $httpCore.ContainsKey('accesslog概要')) 'core のみ: accesslog の XML は解析せず HTTP 応答状況を出さない'
    Assert-Equal $true ($OutputSections | Where-Object { $_.Id -eq 'access' }).Sheets.Contains('accesslog概要 (HTTP 応答状況を含む)') 'access カテゴリの説明は実際に出るシートと一致'

    # (4) タスク負荷: 偏りの比は均等配分 (各時刻の稼働タスクで均等に分けた件数) で割った値、タスク負荷時間帯は時間帯の最大 ÷ 平均。
    #     稼働時間が違う 2 タスク (A: 10:00～10:59 に 150 件、B: 10:30～10:59 に 30 件) では、均等配分との比 (1.25 / 0.5) と単純平均との比 (1.67 / 0.33) が異なる。
    #     5xx はヘルスチェック (ELB-HealthChecker・/healthcheck) を除き、JMeter の /healthcheck は含める
    $taskA = 'aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa'; $taskB = 'bbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbb'; $taskC = 'cccccccccccccccccccccccccccccccc'
    $trA = [Text.StringBuilder]::new(); $trB = [Text.StringBuilder]::new()
    for ($m = 0; $m -lt 60; $m++) {
        $na = 2; if ($m -ge 30) { $na = 3 }
        for ($k = 0; $k -lt $na; $k++) { [void]$trA.AppendLine(('10.0.0.1 - - [03/Dec/2026:10:{0:00}:{1:00} +0900] "GET /api HTTP/1.1" 200 10 "-" "Apache-HttpClient/4.5"' -f $m, $k)) }
        if ($m -ge 30) { [void]$trB.AppendLine(('10.0.0.2 - - [03/Dec/2026:10:{0:00}:00 +0900] "GET /api HTTP/1.1" 200 10 "-" "Apache-HttpClient/4.5"' -f $m)) }
    }
    $trC = @(
        '10.0.0.9 - - [03/Dec/2026:10:00:00 +0900] "GET /health HTTP/1.1" 500 1 "-" "ELB-HealthChecker/2.0"',
        '10.0.0.9 - - [03/Dec/2026:10:00:01 +0900] "GET /healthcheck HTTP/1.1" 500 1 "-" "curl/8.0"',
        '10.0.0.9 - - [03/Dec/2026:10:00:02 +0900] "GET /healthcheck HTTP/1.1" 500 1 "-" "Apache-HttpClient/4.5"',
        '10.0.0.9 - - [03/Dec/2026:10:00:03 +0900] "GET /api HTTP/1.1" 500 1 "-" "Mozilla/5.0"',
        '10.0.0.9 - - [03/Dec/2026:10:00:04 +0900] "GET /api HTTP/1.1" 200 1 "-" "Mozilla/5.0"'
    ) -join "`n"
    $trZip = Join-Path $caseDir 'task-ratio.zip'
    New-LogZip $trZip ([ordered]@{
        "front/logs/api/mid/$taskA/access_log.log" = $trA.ToString()
        "front/logs/api/mid/$taskB/access_log.log" = $trB.ToString()
        "front/logs/web/mid/$taskC/access_log.log" = $trC
    })
    [void](& $analyzer -ZipPath $trZip -OutputPath $report)
    $tr = Read-Report $report
    $trSumRows = @((Get-SheetRows $tr['サマリー']).ToArray())
    $trSumHdr = @($trSumRows | Where-Object { $_['C'] -eq '集計元' -and $_['D'] -eq 'タスク数' })[0]
    Assert-Equal '偏り (最大 ÷ 均等配分)' $trSumHdr['G'].Replace("`n", '') 'サマリー: タスク負荷の偏りの見出しは均等配分との比'
    $trSumApi = @($trSumRows | Where-Object { $_['B'] -eq 'api' -and "$($_['C'])".StartsWith('access_log') })[0]
    Assert-Equal 1.25 ([math]::Round([double]$trSumApi['G'], 4)) 'サマリー: 偏りは均等配分との比の最大 (単純平均との比 1.67 ではない)'
    $trAnRows = @((Get-SheetRows $tr['タスク負荷分散']).ToArray())
    $trAnHdr = @($trAnRows | Where-Object { $_['A'] -eq 'No' -and $_['B'] -eq '判定' })[0]
    Assert-Equal '偏り (最大 ÷ 均等配分)|偏り (最小 ÷ 均等配分)|5xx (access_log)ヘルスチェック除く' (($trAnHdr['M'], $trAnHdr['N'], $trAnHdr['P']) -join '|').Replace("`n", '') 'タスク負荷分散: 偏り・5xx の見出し'
    $trAnApi = @($trAnRows | Where-Object { $_['D'] -eq 'api' -and "$($_['E'])".StartsWith('access_log') })[0]
    Assert-Equal '90|1.25|0.5' ('{0}|{1}|{2}' -f $trAnApi['I'], [math]::Round([double]$trAnApi['M'], 4), [math]::Round([double]$trAnApi['N'], 4)) 'タスク負荷分散: 1 タスク平均 90 件に対し、偏りは均等配分との比 (1.25 / 0.5)'
    $trHrRows = @((Get-SheetRows $tr['タスク負荷時間帯']).ToArray())
    $trHrSec = [array]::IndexOf($trHrRows, @($trHrRows | Where-Object { "$($_['A'])".StartsWith('■ front / api') })[0])
    $trHrHdr = $trHrRows[$trHrSec + 1]
    $trHrCol = @($trHrHdr.Keys | Where-Object { $trHrHdr[$_].Replace("`n", '') -eq '偏り (最大 ÷ 時間帯の平均)' })
    Assert-Equal 1 $trHrCol.Length 'タスク負荷時間帯: 偏りの見出しは時間帯の最大 ÷ 平均'
    $trHr10 = @($trHrRows | Select-Object -Skip ($trHrSec + 2) | Where-Object { $_['A'] -match '^[0-9.]+$' -and [double]$_['A'] -eq ([datetime]'2026-12-03 10:00').ToOADate() })[0]
    Assert-Equal 1.6667 ([math]::Round([double]$trHr10[$trHrCol[0]], 4)) 'タスク負荷時間帯: 10 時台は最大 150 件 ÷ 平均 90 件'
    $trAnWeb = @($trAnRows | Where-Object { $_['D'] -eq 'web' -and "$($_['E'])".StartsWith('access_log') })[0]
    Assert-Equal '3|2' ('{0}|{1}' -f $trAnWeb['H'], $trAnWeb['P']) 'タスク負荷分散: ELB と /healthcheck の 500 はリクエスト・5xx に含めず、JMeter の /healthcheck と通常リクエストの 500 は含める'
    $trAnSec = "$(@($trAnRows | Where-Object { "$($_['A'])".StartsWith('■ サービス別の負荷分散の状況') })[0]['A'])"
    Assert-Equal $true ($trAnSec.Contains('ヘルスチェックを除いた') -and $trAnSec.Contains('MWアクセス集計')) "タスク負荷分散: 5xx の列の直上の注記 (実際: $trAnSec)"
    $trWebFinding = @($trAnRows | Where-Object { $_['D'] -eq 'web' -and "$($_['F'])".Contains('access_log のリクエスト数と 4xx・5xx は') })
    Assert-Equal 1 $trWebFinding.Count 'タスク負荷分散: 所見に access_log の計数の基準'
    Assert-Equal $true ($trWebFinding[0]['F'].Contains('/healthcheck の行は除く') -and $trWebFinding[0]['F'].Contains('JMeter の User-Agent の /healthcheck はリクエストに含める')) 'タスク負荷分散: 計数の基準に /healthcheck と JMeter の扱い'
    $trMwHealth = @((Get-SheetRows $tr['MWアクセス集計']).ToArray() | Where-Object { $_['A'] -eq 'ヘルスチェック' })[0]
    Assert-Equal '2' $trMwHealth['H'] 'MWアクセス集計: ヘルスチェックの区分の 5xx に ELB と /healthcheck の 500 が入る'

    # (5) サマリー: 対象ファイル数のうち読み込んだファイル数・行数と、カテゴリの対象外で読み込みを省略したファイル数 (対象ファイルシートの注記と同じ)
    $fcText = ($sCore['サマリー'].row | Where-Object { $_.FirstChild.InnerText -eq '対象ファイル数 / 総行数' }).c[1].InnerText
    Assert-Equal '6 ファイル (読み込み 5 ファイル・9 行、選択したカテゴリの対象外のため読み込みを省略 1 ファイル (処理区分「スキップ」))' $fcText 'サマリー: 対象ファイル数の内訳 (core のみでは MW の access_log を読み込まない)'
    Assert-Equal $true ((Get-CellText $sCore['対象ファイル'] 'A2').Contains($fcText)) '対象ファイルシートの注記とサマリーのファイル数が一致'

    # (6) サマリーの GC の状況: 所見の列は所見の件数 (1 JVM に重大の所見が 2 件 → 重大 2 件。総合評価の「重大 N 個」は JVM の個数)
    $gcCritZip = Join-Path $caseDir 'gc-crit.zip'
    New-LogZip $gcCritZip @{
        'front/logs/api/mid/0123456789abcdef0123456789abcdef/gc.log' = @'
[2026-12-03T10:00:00.000+0900][0.000s][info][gc] Using G1
[2026-12-03T10:00:01.000+0900][1.000s][info][gc] GC(1) Pause Young (Normal) (G1 Evacuation Pause) 80M->64M(100M) 1500.0ms
[2026-12-03T10:00:30.000+0900][30.000s][info][gc] GC(2) Pause Full (G1 Compaction Pause) 95M->70M(100M) 300.0ms
[2026-12-03T10:10:00.000+0900][600.000s][info][gc] GC(3) Pause Young (Normal) (G1 Evacuation Pause) 80M->60M(100M) 10.0ms
'@
    }
    [void](& $analyzer -ZipPath $gcCritZip -OutputPath $report -Section core, gc)
    $gcCrit = Read-Report $report
    $gcSumRows = @((Get-SheetRows $gcCrit['サマリー']).ToArray())
    $gcHdrIdx = [array]::IndexOf($gcSumRows, @($gcSumRows | Where-Object { $_['C'] -eq 'JVM 数' })[0])
    Assert-Equal '所見の件数(重大 / 警告)' $gcSumRows[$gcHdrIdx]['H'].Replace("`n", '') 'サマリーの GC の状況: 見出しは所見の件数'
    Assert-Equal '2 / 0' $gcSumRows[$gcHdrIdx + 1]['H'] 'サマリーの GC の状況: 重大の所見 2 件 (長い停止・Full GC)'
    Assert-Equal $true ((Get-OverviewText $gcCrit['サマリー'] 'GC').Contains('重大 1 個')) 'サマリーの総合評価: 重大の JVM は 1 個 (所見の件数とは単位が違う)'

    # (7) 正規表現にできない複数の検索語: 全角英字を大文字・小文字を区別せずに検索し、一致した文字列は今と同じ
    $fwZip = Join-Path $caseDir 'search-fullwidth.zip'
    New-LogZip $fwZip @{ 'front/logs/api/app.log' = "2026-12-03 10:00:00,000 INFO [app] (t) ｈｅａｌｔｈ ok`n2026-12-03 10:00:01,000 INFO [app] (t) other line`n2026-12-03 10:00:02,000 INFO [app] (t) ZZZ marker`n" }
    [void](& $analyzer -ZipPath $fwZip -OutputPath $report -Section core -SearchText 'ＨＥＡＬＴＨ', 'zzz')
    $fwHits = Get-TableRows (Read-Report $report)['検索結果']
    Assert-Equal 'ＨＥＡＬＴＨ|zzz' (($fwHits | ForEach-Object { $_['一致した検索文字列'] }) -join '|') '全角英字を含む複数の検索語: 一致した行と一致した文字列'
    Invoke-BothModes $fwZip 'C# と PowerShell の一致 (全角英字の検索語)' @{ Section = 'core'; SearchText = @('ＨＥＡＬＴＨ', 'zzz') }

    # ------------------------------------------------------------------
    # (8) B1〜B8 / E1〜E4 / I1〜I3 / P1〜P3 / R1〜R9 追加回帰テスト
    # ------------------------------------------------------------------
    function Assert-MustThrow([scriptblock]$Action, [string]$Label, [string]$ExpectedSubstr = '') {
        $thrown = $null
        try { & $Action } catch { $thrown = $_.Exception.Message }
        Assert-Equal $true ($null -ne $thrown) "$Label : 例外が発生すること"
        if ($ExpectedSubstr.Length -gt 0) {
            Assert-Equal $true $thrown.Contains($ExpectedSubstr) "$Label : 例外メッセージに '$ExpectedSubstr' を含む (実際: $thrown)"
        }
    }

    # B1: -CalibrationPath と ZIP / 出力レポート (明示・相対・暗黙 .xlsx) / 作業フォルダー / 管理ファイル / 既存ディレクトリの衝突を無条件拒否
    $b1Dir = Join-Path $caseDir 'b1'
    [void][IO.Directory]::CreateDirectory($b1Dir)
    $b1Zip999 = Join-Path $b1Dir 'b1-999.zip'
    $b1Zip1000 = Join-Path $b1Dir 'b1-1000.zip'
    $b1Sb = [Text.StringBuilder]::new()
    for ($i = 0; $i -lt 999; $i++) { [void]$b1Sb.AppendLine(('2026-12-03 10:00:{0:D2}.000,<log><CA_ERRORFLG>1</CA_ERRORFLG><id>{1}</id></log>' -f ($i % 60), $i)) }
    New-LogZip $b1Zip999 @{ 'front/logs/api/accesslog-1' = $b1Sb.ToString() }
    [void]$b1Sb.AppendLine('2026-12-03 10:00:59.000,<log><CA_ERRORFLG>1</CA_ERRORFLG><id>999</id></log>')
    New-LogZip $b1Zip1000 @{ 'front/logs/api/accesslog-1' = $b1Sb.ToString() }
    $b1Hash999 = (Get-FileHash -LiteralPath $b1Zip999 -Algorithm SHA256).Hash
    $b1Hash1000 = (Get-FileHash -LiteralPath $b1Zip1000 -Algorithm SHA256).Hash
    $b1Out = Join-Path $b1Dir 'rep.xlsx'
    $b1OutNoExt = Join-Path $b1Dir 'rep'
    $b1Work = Join-Path $b1Dir 'wk'
    [IO.File]::WriteAllText($b1Out, 'KEEP-OUT', [Text.Encoding]::UTF8)
    $b1OutHash = (Get-FileHash -LiteralPath $b1Out -Algorithm SHA256).Hash
    foreach ($pair in @(@($b1Zip999, $b1Hash999, '999行'), @($b1Zip1000, $b1Hash1000, '1000行'))) {
        $zp = $pair[0]; $zh = $pair[1]; $tag = $pair[2]
        Assert-MustThrow { & $analyzer -ZipPath $zp -OutputPath $b1Out -WorkPath $b1Work -Section access -CalibrationPath $zp } "B1 ($tag): Cal==Zip" '-CalibrationPath'
        Assert-MustThrow { & $analyzer -ZipPath $zp -OutputPath $b1Out -WorkPath $b1Work -Section access -CalibrationPath $b1Out } "B1 ($tag): Cal==Out" '-CalibrationPath'
        Assert-MustThrow { & $analyzer -ZipPath $zp -OutputPath $b1OutNoExt -WorkPath $b1Work -Section access -CalibrationPath $b1Out } "B1 ($tag): Cal==Out(暗黙.xlsx)" '-CalibrationPath'
        Assert-MustThrow { & $analyzer -ZipPath $zp -OutputPath $b1Out -WorkPath $b1Work -Section access -CalibrationPath $b1Dir } "B1 ($tag): Cal==Dir" '-CalibrationPath'
        Assert-MustThrow { & $analyzer -ZipPath $zp -OutputPath $b1Out -WorkPath $b1Work -Section access -CalibrationPath $b1Work } "B1 ($tag): Cal==WorkDir" '-CalibrationPath'
        Assert-MustThrow { & $analyzer -ZipPath $zp -OutputPath $b1Out -WorkPath $b1Work -Section access -CalibrationPath (Join-Path $b1Work 'signature.txt') } "B1 ($tag): Cal==signature.txt" '-CalibrationPath'
        Assert-MustThrow { & $analyzer -ZipPath $zp -OutputPath $b1Out -WorkPath $b1Work -Section access -CalibrationPath (Join-Path $b1Work '.loganalysis.lock') } "B1 ($tag): Cal==.loganalysis.lock" '-CalibrationPath'
        Assert-MustThrow { & $analyzer -ZipPath $zp -OutputPath $b1Out -WorkPath $b1Work -Section access -CalibrationPath (Join-Path $b1Work '000001.ckpt') } "B1 ($tag): Cal==000001.ckpt" '-CalibrationPath'
        Assert-Equal $zh (Get-FileHash -LiteralPath $zp -Algorithm SHA256).Hash "B1 ($tag): ZIP 不変"
        Assert-Equal $b1OutHash (Get-FileHash -LiteralPath $b1Out -Algorithm SHA256).Hash "B1 ($tag): 既存出力ファイル不変"
    }
    Push-Location $b1Dir
    try {
        Assert-MustThrow { & $analyzer -ZipPath '.\b1-1000.zip' -OutputPath '.\rep.xlsx' -WorkPath '.\wk' -Section access -CalibrationPath '.\sub\..\rep.xlsx' } 'B1: 相対パス正規化衝突' '-CalibrationPath'
    }
    finally { Pop-Location }
    $b1CalOk = Join-Path $b1Dir 'cal-ok.json'
    [void](& $analyzer -ZipPath $b1Zip1000 -OutputPath $b1Out -WorkPath $b1Work -Section access -CalibrationPath $b1CalOk)
    Assert-Equal $b1Hash1000 (Get-FileHash -LiteralPath $b1Zip1000 -Algorithm SHA256).Hash 'B1 (正常): ZIP 無傷'
    Assert-Equal $true ((Read-Report $b1Out).ContainsKey('accesslog一覧')) 'B1 (正常): XLSX 正常'
    Assert-Equal ([long]1000) (Read-ListCalibration $b1CalOk)['access|Expand'].Rows 'B1 (正常): JSON 保存'

    # B2: 同サイズ・同 mtime で内容だけ差し替えた ZIP で古いチェックポイントを再利用しない (SHA-256)
    $b2Zip = Join-Path $caseDir 'b2-same-meta.zip'
    $b2Work = Join-Path $caseDir 'b2-work'
    $b2Out1 = Join-Path $caseDir 'b2-1.xlsx'
    $b2Out2 = Join-Path $caseDir 'b2-2.xlsx'
    $b2Out3 = Join-Path $caseDir 'b2-3.xlsx'
    function New-StoredZip([string]$Path, [string]$EntryName, [string]$Body, [datetime]$UtcTime) {
        if ([IO.File]::Exists($Path)) { [IO.File]::Delete($Path) }
        $z = [IO.Compression.ZipFile]::Open($Path, [IO.Compression.ZipArchiveMode]::Create)
        try {
            $e = $z.CreateEntry($EntryName, [IO.Compression.CompressionLevel]::NoCompression)
            $e.LastWriteTime = [datetimeoffset]::new($UtcTime)
            $bytes = [Text.UTF8Encoding]::new($false).GetBytes($Body)
            $s = $e.Open()
            try { $s.Write($bytes, 0, $bytes.Length) } finally { $s.Dispose() }
        }
        finally { $z.Dispose() }
        [IO.File]::SetLastWriteTimeUtc($Path, $UtcTime)
    }
    $b2Ts = [datetime]::new(2026, 12, 3, 12, 0, 0, [DateTimeKind]::Utc)
    New-StoredZip $b2Zip 'front/logs/api/app.log' "2026-12-03 10:00:00,000 ERROR [app] (t) message A`n" $b2Ts
    $b2Len1 = ([IO.FileInfo]$b2Zip).Length
    [void](& $analyzer -ZipPath $b2Zip -OutputPath $b2Out1 -WorkPath $b2Work -Section core -KeepWork)
    $b2R1 = Get-TableRows (Read-Report $b2Out1)['AP_エラー一覧']
    Assert-Equal $true $b2R1[0]['エラーの内容 (メッセージ)'].Contains('message A') 'B2: 初回は message A'
    # 同じ ZIP で -OutputPath / -MaxDetailRows を変えた場合は再開する
    $b2ResumeHost = (& $analyzer -ZipPath $b2Zip -OutputPath $b2Out2 -WorkPath $b2Work -Section core -MaxDetailRows 50 -KeepWork 6>&1 | Out-String -Width 4096)
    Assert-Equal $true $b2ResumeHost.Contains('再開') "B2: 同一 ZIP は -OutputPath/-MaxDetailRows 変更でも再開 ($b2ResumeHost)"
    # 同サイズ・同 mtime で内容だけ message B に差し替え
    New-StoredZip $b2Zip 'front/logs/api/app.log' "2026-12-03 10:00:00,000 ERROR [app] (t) message B`n" $b2Ts
    Assert-Equal $b2Len1 ([IO.FileInfo]$b2Zip).Length 'B2 前提: ZIP バイト長が完全一致'
    Assert-Equal $b2Ts.Ticks ([IO.FileInfo]$b2Zip).LastWriteTimeUtc.Ticks 'B2 前提: ZIP mtime が完全一致'
    [void](& $analyzer -ZipPath $b2Zip -OutputPath $b2Out3 -WorkPath $b2Work -Section core)
    $b2R3 = Get-TableRows (Read-Report $b2Out3)['AP_エラー一覧']
    Assert-Equal $true $b2R3[0]['エラーの内容 (メッセージ)'].Contains('message B') "B2: 差替後は message B を反映 (実際: $($b2R3[0]['エラーの内容 (メッセージ)']))"

    # B3: フラグ内部キーと表示名の衝突 (単一値 "0 / ok"・複数値 0+ok・リテラル "(値なし)"・値なし)
    $b3Zip = Join-Path $caseDir 'b3-flag-key.zip'
    $b3Ax = @(
        '2026-12-03 10:00:00.000,<log><CA_ERRORFLG>0 / ok</CA_ERRORFLG></log>',
        '2026-12-03 10:00:01.000,<log><CA_ERRORFLG>0</CA_ERRORFLG><CA_ERRORFLG>ok</CA_ERRORFLG></log>',
        '2026-12-03 10:00:02.000,<log><CA_ERRORFLG>(値なし)</CA_ERRORFLG></log>',
        '2026-12-03 10:00:03.000,<log><other>x</other></log>'
    ) -join "`n"
    $b3Tx = @(
        '2026-12-03 10:00:00.000,<CA><ErrorFlag>0 / ok</ErrorFlag></CA>',
        '2026-12-03 10:00:01.000,<CA><ErrorFlag>0</ErrorFlag><ErrorFlag>ok</ErrorFlag></CA>',
        '2026-12-03 10:00:02.000,<CA><ErrorFlag>(値なし)</ErrorFlag></CA>',
        '2026-12-03 10:00:03.000,<CA><other>x</other></CA>'
    ) -join "`n"
    New-LogZip $b3Zip @{ 'front/logs/api/accesslog-1' = $b3Ax; 'front/logs/api/tracelog-1' = $b3Tx }
    foreach ($mode in 'Raw', 'Expand') {
        $b3Out = Join-Path $caseDir "b3-$mode.xlsx"
        [void](& $analyzer -ZipPath $b3Zip -OutputPath $b3Out -Section trace, access -TraceXmlMode $mode -AccessXmlMode $mode -MaxTraceXmlRows 1 -MaxAccessRows 1)
        $b3Rep = Read-Report $b3Out
        foreach ($sn in 'accesslog概要', 'tracelog_XML概要') {
            $rows = @((Get-SheetRows $b3Rep[$sn]).ToArray() | Where-Object { $_['D'] -eq '正常' -or $_['D'] -eq '異常' })
            Assert-Equal 4 $rows.Length "B3 ($mode/$sn): 4 種類が衝突せず分離"
            $byLbl = @{}
            foreach ($rw in $rows) { $byLbl[$rw['A']] = $rw['B'] + '/' + $rw['D'] }
            Assert-Equal '1/正常' $byLbl['(値なし)'] "B3 ($mode/$sn): 欠落は正常"
            Assert-Equal '1/異常' $byLbl['"(値なし)" (実値)'] "B3 ($mode/$sn): リテラル (値なし) は異常"
            Assert-Equal '1/異常' $byLbl['0 / ok (単一値)'] "B3 ($mode/$sn): 単一値 '0 / ok' は異常"
            Assert-Equal '1/正常' $byLbl['0 / ok (複数値)'] "B3 ($mode/$sn): 複数値 0 + ok は正常"
            $hdr = @((Get-SheetRows $b3Rep[$sn]).ToArray() | Where-Object { $_['A'] -eq '時間帯 (開始)' })[0]
            $abnCol = @($hdr.Keys | Where-Object { $hdr[$_].Replace("`n", '') -eq '異常(正常値以外)' })[0]
            $h10 = @((Get-SheetRows $b3Rep[$sn]).ToArray() | Where-Object { $_['A'] -match '^[0-9.]+$' })[0]
            Assert-Equal '2' $h10[$abnCol] "B3 ($mode/$sn): 時間帯別の異常件数は 2 件"
        }
        Invoke-BothModes $b3Zip "B3 C#/PS 一致 ($mode)" @{ Section = @('trace', 'access'); TraceXmlMode = $mode; AccessXmlMode = $mode; MaxTraceXmlRows = 1; MaxAccessRows = 1 }
    }

    # B4: XML コメント・他要素 CDATA・PI の中の偽フラグタグを無視し、実タグの CDATA・名前空間・破損 XML のコメント除外を処理
    $b4Zip = Join-Path $caseDir 'b4-xml-flag.zip'
    $b4Ax = @(
        '2026-12-03 10:00:00.000,<log><!-- <CA_ERRORFLG>1</CA_ERRORFLG> --><ok>1</ok></log>',
        '2026-12-03 10:00:01.000,<log><msg><![CDATA[<CA_ERRORFLG>1</CA_ERRORFLG>]]></msg></log>',
        '2026-12-03 10:00:02.000,<log><?pi <CA_ERRORFLG>1</CA_ERRORFLG> ?><ok>1</ok></log>',
        '2026-12-03 10:00:03.000,<log><CA_ERRORFLG><![CDATA[ 1 ]]></CA_ERRORFLG></log>',
        '2026-12-03 10:00:04.000,<log><!-- <CA_ERRORFLG>1</CA_ERRORFLG> --><broken>x</log>',
        '2026-12-03 10:00:05.000,<log><CA_ERRORFLG>0</CA_ERRORFLG></log>'
    ) -join "`n"
    $b4Tx = @(
        '2026-12-03 10:00:00.000,<CA><!-- <ErrorFlag>1</ErrorFlag> --><ok>1</ok></CA>',
        '2026-12-03 10:00:01.000,<CA><msg><![CDATA[<ErrorFlag>1</ErrorFlag>]]></msg></CA>',
        '2026-12-03 10:00:02.000,<CA><?pi <ErrorFlag>1</ErrorFlag> ?><ok>1</ok></CA>',
        '2026-12-03 10:00:03.000,<CA><ErrorFlag><![CDATA[ 1 ]]></ErrorFlag></CA>',
        '2026-12-03 10:00:04.000,<CA><!-- <ErrorFlag>1</ErrorFlag> --><broken>x</CA>',
        '2026-12-03 10:00:05.000,<CA><ErrorFlag>0</ErrorFlag></CA>'
    ) -join "`n"
    New-LogZip $b4Zip @{ 'front/logs/api/accesslog-1' = $b4Ax; 'front/logs/api/tracelog-1' = $b4Tx }
    foreach ($mode in 'Raw', 'Expand') {
        $b4Out = Join-Path $caseDir "b4-$mode.xlsx"
        [void](& $analyzer -ZipPath $b4Zip -OutputPath $b4Out -Section trace, access -TraceXmlMode $mode -AccessXmlMode $mode)
        $b4Rep = Read-Report $b4Out
        $axRowsB4 = Get-TableRows $b4Rep['accesslog一覧']
        $txRowsB4 = Get-TableRows $b4Rep['tracelog_XML一覧']
        $axVals = @(foreach ($rr in $axRowsB4) { if ($rr.ContainsKey('CA_ERRORFLG')) { $rr['CA_ERRORFLG'] } else { '' } }) -join ','
        $txVals = @(foreach ($rr in $txRowsB4) { if ($rr.ContainsKey('ErrorFlag(★重要)')) { $rr['ErrorFlag(★重要)'] } else { '' } }) -join ','
        # 偽タグ (コメント・他要素の CDATA・PI の中) の行はフラグなし (= 0 と同じ扱い) で、CA_ERRORFLG=0 の行とともに一覧に出力しない。実タグ (CDATA の 1) の行だけを出力する
        Assert-Equal '1' $axVals "B4 ($mode): accesslog 実タグのみ抽出 (一覧は CA_ERRORFLG が 0 以外の 1 行)"
        Assert-Equal '1' $txVals "B4 ($mode): tracelog 実タグのみ抽出 (一覧は ErrorFlag が 0 以外の 1 行)"
        Invoke-BothModes $b4Zip "B4 C#/PS 一致 ($mode)" @{ Section = @('trace', 'access'); TraceXmlMode = $mode; AccessXmlMode = $mode }
    }

    # B5: access_log 内のタイムゾーン混在 (+0900/+0800)・同値表記 (+0900/+09:00)・不正日付行のゾーン無視・TRACE 継承・再開
    $b5Zip = Join-Path $caseDir 'b5-tz.zip'
    $b5Mixed = @(
        '10.0.0.1 - - [31/Feb/2026:09:00:00 -0500] "GET /bad HTTP/1.1" 200 1 "-" "Mozilla/5.0"',
        '10.0.0.1 - - [03/Dec/2026:10:00:00 +0900] "GET /a HTTP/1.1" 200 1 "-" "Mozilla/5.0"',
        '10.0.0.1 - - [03/Dec/2026:10:01:00 +0800] "GET /b HTTP/1.1" 200 1 "-" "Mozilla/5.0"'
    ) -join "`n"
    $b5Equiv = @(
        '10.0.0.1 - - [31/Feb/2026:09:00:00 -0500] "GET /bad HTTP/1.1" 200 1 "-" "Mozilla/5.0"',
        '10.0.0.1 - - [03/Dec/2026:10:00:00 +0900] "GET /a HTTP/1.1" 200 1 "-" "Mozilla/5.0"',
        '10.0.0.1 - - [03/Dec/2026:10:01:00 +09:00] "GET /b HTTP/1.1" 200 1 "-" "Mozilla/5.0"'
    ) -join "`n"
    $b5Trace = "2026-12-03 10:00:00,000 INFO ApiAuthInterceptor RequestHeaders ok`n2026-12-03 10:01:00,000 INFO ApiAuthInterceptor RequestHeaders ok`n"
    New-LogZip $b5Zip ([ordered]@{
        'front/logs/svcmix/mid/t1/access_log.log' = $b5Mixed
        'front/logs/svcmix/tracelog-10.0.0.1'     = $b5Trace
        'front/logs/svceq/mid/t2/access_log.log'  = $b5Equiv
        'front/logs/svceq/tracelog-10.0.0.2'      = $b5Trace
    })
    $b5Work = Join-Path $caseDir 'b5-work'
    $b5Out1 = Join-Path $caseDir 'b5-1.xlsx'
    $b5Out2 = Join-Path $caseDir 'b5-2.xlsx'
    [void](& $analyzer -ZipPath $b5Zip -OutputPath $b5Out1 -WorkPath $b5Work -Section task -KeepWork)
    [void](& $analyzer -ZipPath $b5Zip -OutputPath $b5Out2 -WorkPath $b5Work -Section task)
    foreach ($bo in $b5Out1, $b5Out2) {
        $ecs = (Read-Report $bo)['ECS突合せ']
        $ecsNote = Get-CellText $ecs 'A2'
        Assert-Equal $true $ecsNote.Contains('混在') "B5: 混在注記 ($ecsNote)"
        $ecsRows = @((Get-SheetRows $ecs).ToArray())
        $pkMixAcc = @($ecsRows | Where-Object { $_['D'] -eq 'svcmix' -and "$($_['E'])".StartsWith('access_log') -and $_['B'] -eq '1' })[0]
        $pkMixTr  = @($ecsRows | Where-Object { $_['D'] -eq 'svcmix' -and "$($_['E'])".StartsWith('tracelog') -and $_['B'] -eq '1' })[0]
        $pkEqAcc  = @($ecsRows | Where-Object { $_['D'] -eq 'svceq' -and "$($_['E'])".StartsWith('access_log') -and $_['B'] -eq '1' })[0]
        $pkEqTr   = @($ecsRows | Where-Object { $_['D'] -eq 'svceq' -and "$($_['E'])".StartsWith('tracelog') -and $_['B'] -eq '1' })[0]
        $hasUtc = { param($rw) $rw.ContainsKey('I') -and -not [string]::IsNullOrEmpty([string]$rw['I']) }
        Assert-Equal $false (& $hasUtc $pkMixAcc) "B5: 混在 access_log の UTC は空欄 (実際: [$($pkMixAcc['I'])])"
        Assert-Equal $false (& $hasUtc $pkMixTr)  "B5: 混在サービスから継承した tracelog の UTC も空欄 (実際: [$($pkMixTr['I'])])"
        Assert-Equal $true  (& $hasUtc $pkEqAcc)  'B5: +0900 と +09:00 は同値単一オフセットで UTC 算出 (不正日付 -0500 無視)'
        Assert-Equal ([Math]::Round(([datetime]'2026-12-03 01:00').ToOADate(), 8)) ([Math]::Round([double]$pkEqAcc['I'], 8)) 'B5: +0900/+09:00 の UTC 換算時刻は 01:00'
        Assert-Equal $true  (& $hasUtc $pkEqTr)   'B5: 同値オフセットは tracelog へも継承'
    }
    Invoke-BothModes $b5Zip 'B5 C#/PS 一致' @{ Section = 'task' }

    # B6: SQL 正規化で引用符付き識別子・コメント内の数字を保持し、リテラルと IN リストのみ正規化
    $b6Zip = Join-Path $caseDir 'b6-sql.zip'
    $b6Log = @(
        '2026-12-03 10:00:00,000 DEBUG [org.hibernate.SQL] (t) select * from "sales-2024" where id = 1 and code in (''a'', ''b'') /* keep 123 */',
        '2026-12-03 10:00:01,000 DEBUG [org.hibernate.SQL] (t) select * from "sales-2024" where id = 2 and code in (''c'', ''d'', ''e'') /* keep 123 */',
        '2026-12-03 10:00:02,000 DEBUG [org.hibernate.SQL] (t) select * from "sales-2025" where id = 3 and code in (''x'', ''y'') /* keep 123 */',
        '2026-12-03 10:00:03,000 DEBUG [org.hibernate.SQL] (t) select * from [sales-2024] where id = 10',
        '2026-12-03 10:00:04,000 DEBUG [org.hibernate.SQL] (t) select * from [sales-2025] where id = 20',
        '2026-12-03 10:00:05,000 DEBUG [org.hibernate.SQL] (t) select * from `sales-2024` where "a""2024" = 1',
        '2026-12-03 10:00:06,000 DEBUG [org.hibernate.SQL] (t) select * from `sales-2025` where "a""2025" = 2'
    ) -join "`n"
    New-LogZip $b6Zip @{ 'front/logs/api/app.log' = $b6Log }
    $b6Out = Join-Path $caseDir 'b6.xlsx'
    [void](& $analyzer -ZipPath $b6Zip -OutputPath $b6Out -Section sql)
    $b6Rows = Get-TableRows (Read-Report $b6Out)['SQL集計']
    Assert-Equal 6 $b6Rows.Length "B6: 引用識別子 2024/2025 が別グループになり、同一識別子のリテラル差のみ集約 (実際: $($b6Rows.Length))"
    Assert-Equal '2' $b6Rows[0]['出力回数'] 'B6: "sales-2024" の 2 件は集約'

    # B7: Get-PeakText が終了日 0:00 起点 (1440 の約数でない -BucketMinutes 7 で 00:00 と 00:06 が同一バケット)
    $b7Zip = Join-Path $caseDir 'b7-peak.zip'
    $b7Log = @(
        '2026-12-03 00:00:10,000 ERROR [app] (t) boom',
        '2026-12-03 00:06:50,000 ERROR [app] (t) boom',
        '2026-12-03 00:07:05,000 ERROR [app] (t) boom'
    ) -join "`n"
    New-LogZip $b7Zip @{ 'front/logs/api/app.log' = $b7Log }
    $b7Out = Join-Path $caseDir 'b7.xlsx'
    [void](& $analyzer -ZipPath $b7Zip -OutputPath $b7Out -Section core -BucketMinutes 7)
    $b7An = Get-TableRows (Read-Report $b7Out)['AP_エラー分析']
    Assert-Equal '2026/12/03 00:00 (2件)' $b7An[0]['最多発生時間帯(7 分単位)'] 'B7: -BucketMinutes 7 は 0:00 起点で 00:00 と 00:06 を同一区間'

    # B8: -TraceXmlMode / -AccessXmlMode の大文字・小文字を正準化し、表記違いで再開・同一出力
    $b8Work = Join-Path $caseDir 'b8-work'
    $b8Out1 = Join-Path $caseDir 'b8-1.xlsx'
    $b8Out2 = Join-Path $caseDir 'b8-2.xlsx'
    $b8Out3 = Join-Path $caseDir 'b8-3.xlsx'
    [void](& $analyzer -ZipPath $b4Zip -OutputPath $b8Out1 -WorkPath $b8Work -Section trace, access -TraceXmlMode expand -AccessXmlMode EXPAND -KeepWork)
    $b8Host2 = (& $analyzer -ZipPath $b4Zip -OutputPath $b8Out2 -WorkPath $b8Work -Section trace, access -TraceXmlMode Expand -AccessXmlMode Expand -KeepWork 6>&1 | Out-String -Width 4096)
    Assert-Equal $true $b8Host2.Contains('再開') "B8: expand/EXPAND と Expand で再開 ($b8Host2)"
    Assert-SameReport $b8Out1 $b8Out2 'B8: expand/EXPAND と Expand で同一レポート'
    $b8Host3 = (& $analyzer -ZipPath $b4Zip -OutputPath $b8Out3 -WorkPath $b8Work -Section trace, access -TraceXmlMode raw -AccessXmlMode RAW 6>&1 | Out-String -Width 4096)
    Assert-Equal $false $b8Host3.Contains('再開') 'B8: Expand -> raw 切替時は再解析'
    Assert-Equal $true ((Get-CellText (Read-Report $b8Out1)['accesslog一覧'] 'A2').Contains('XML を Excel 表に展開')) 'B8: expand が展開扱い'
    Assert-Equal $true ((Get-CellText (Read-Report $b8Out3)['accesslog一覧'] 'A2').Contains('XML は文字列のまま')) 'B8: raw が文字列扱い'

    # E1/E2: 大文字小文字差サービス (API/api) の GC 期間外減算 & access_log の '|' 含有 IP トークン
    $e12Zip = Join-Path $caseDir 'e12.zip'
    $e1GcPrev = "[2026-12-02T10:00:00.000+0900][0.000s][info][gc] Using G1`n[2026-12-02T10:00:01.000+0900][1.000s][info][gc] GC(1) Pause Young (Normal) (G1 Evacuation Pause) 50M->20M(100M) 5.0ms`n"
    $e1GcCurr = "[2026-12-03T10:00:00.000+0900][0.000s][info][gc] Using G1`n[2026-12-03T10:00:01.000+0900][1.000s][info][gc] GC(1) Pause Young (Normal) (G1 Evacuation Pause) 50M->20M(100M) 5.0ms`n"
    $e2Acc = "10.0.0.1|proxy - - [03/Dec/2026:10:00:00 +0900] `"GET /ok HTTP/1.1`" 200 10 `"-`" `"Mozilla/5.0`"`n"
    $e12Entries = [System.Collections.Generic.Dictionary[string,object]]::new([System.StringComparer]::Ordinal)
    $e12Entries.Add('front/logs/API/mid/current/gc.log', $e1GcPrev)
    $e12Entries.Add('front/logs/api/mid/current/gc.log', $e1GcCurr)
    $e12Entries.Add('front/logs/API/mid/current/access_log.log', $e2Acc)
    New-LogZip $e12Zip $e12Entries
    $e12Out = Join-Path $caseDir 'e12.xlsx'
    [void](& $analyzer -ZipPath $e12Zip -OutputPath $e12Out -Section core, gc, mwaccess)
    $e12Rep = Read-Report $e12Out
    $e12Files = Get-TableRows $e12Rep['対象ファイル']
    $e12ByZip = [System.Collections.Generic.Dictionary[string,object]]::new([System.StringComparer]::Ordinal)
    foreach ($fr in $e12Files) { $e12ByZip[$fr['zip 内のパス']] = $fr }
    Assert-Equal '0' $e12ByZip['front/logs/API/mid/current/gc.log']['GCイベント数'] 'E1: 前日 GC ファイル (API) の GCイベント数は 0 (別ファイルから減算しない)'
    Assert-Equal '1' $e12ByZip['front/logs/api/mid/current/gc.log']['GCイベント数'] 'E1: 当日 GC ファイル (api) の GCイベント数は 1'
    $e12Det = Get-TableRows $e12Rep['MWアクセス_詳細集計']
    Assert-Equal '10.0.0.1|proxy' $e12Det[0]['送信元IPアドレス'] 'E2: | を含む送信元トークンが破損しない'
    Assert-Equal '200' $e12Det[0]['ステータスコード'] 'E2: | を含んでもステータスコードが正常'
    Invoke-BothModes $e12Zip 'E1/E2 C#/PS 一致' @{ Section = @('core', 'gc', 'mwaccess') }

    # I1: Save-ListCalibration の並行書き込み保存・破損 JSON 保護・ロックタイムアウト
    $i1Dir = Join-Path $caseDir 'i1'
    [void][IO.Directory]::CreateDirectory($i1Dir)
    $i1Cal = Join-Path $i1Dir 'cal.json'
    $psExe = (Get-Process -Id $PID).Path
    $laPath = Join-Path $toolRoot 'LogArchive.ps1'
    # -WindowStyle は Windows でだけ使える (Linux / macOS の PowerShell 7 では指定するとエラーになる)
    $i1Sp = @{}
    if ($PSVersionTable.PSVersion.Major -le 5 -or $IsWindows) { $i1Sp.WindowStyle = 'Hidden' }
    $j1 = Start-Process -FilePath $psExe -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-Command', ". '$laPath'; for (`$i=0; `$i -lt 5; `$i++) { Save-ListCalibration '$i1Cal' ('kA|' + `$i) 0.1 0.02 1000 }") -PassThru @i1Sp
    $j2 = Start-Process -FilePath $psExe -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-Command', ". '$laPath'; for (`$i=0; `$i -lt 5; `$i++) { Save-ListCalibration '$i1Cal' ('kB|' + `$i) 0.2 0.03 2000 }") -PassThru @i1Sp
    $j1.WaitForExit(); $j2.WaitForExit()
    Assert-Equal 0 $j1.ExitCode 'I1: 子プロセス 1 正常終了'
    Assert-Equal 0 $j2.ExitCode 'I1: 子プロセス 2 正常終了'
    $i1Data = Read-ListCalibration $i1Cal
    Assert-Equal 10 $i1Data.Count "I1: 並行 2 プロセスの 10 キーすべて保持 (実際: $($i1Data.Count))"
    $i1Bad = Join-Path $i1Dir 'bad.json'
    [IO.File]::WriteAllText($i1Bad, '{broken json', [Text.Encoding]::UTF8)
    $i1Warn = @(Save-ListCalibration $i1Bad 'trace|Expand' 0.3 0.05 1500 3>&1)
    Assert-Equal '{broken json' ([IO.File]::ReadAllText($i1Bad, [Text.Encoding]::UTF8)) 'I1: 破損 JSON を上書き破棄しない'
    Assert-Equal $true ($i1Warn.Count -gt 0) 'I1: 破損 JSON で警告を出力'
    $i1LockPath = $i1Cal + '.lock'
    $heldLock = [IO.FileStream]::new($i1LockPath, [IO.FileMode]::OpenOrCreate, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
    try {
        $i1LockWarn = @(Save-ListCalibration $i1Cal 'kC|0' 0.5 0.05 1000 -LockTimeoutMs 150 3>&1)
        Assert-Equal $true ($i1LockWarn.Count -gt 0) 'I1: ロック競合タイムアウトで例外を投げず警告'
    }
    finally { $heldLock.Dispose() }

    # I2 & P3: Measure-ListRows の Eof+未読外挿・HasDensity 判定・gzip 展開長 & Get-ListFileSamples の厳密ストリーム予算
    $i2EofUnread = Measure-ListRows @(
        [pscustomobject]@{ Size = 100.0; ReadBytes = 100; Rows = 2; Eof = $true; IsGz = $false },
        [pscustomobject]@{ Size = 100.0; ReadBytes = 0;   Rows = 0; Eof = $false; IsGz = $false }
    )
    Assert-Equal ([long]4) $i2EofUnread.Rows 'I2: Eof ファイルの密度で未読ファイルを外挿'
    Assert-Equal $true $i2EofUnread.HasDensity 'I2: HasDensity=$true'
    Assert-Equal $false $i2EofUnread.Exact 'I2: 未読ありは Exact=$false'
    $i2Zero = Measure-ListRows @([pscustomobject]@{ Size = 100.0; ReadBytes = 100; Rows = 0; Eof = $true; IsGz = $false })
    Assert-Equal $true ($i2Zero.HasDensity -and $i2Zero.Density -eq 0.0) 'I2: 実測 0 行は HasDensity=$true, Density=0'
    $i2NoData = Measure-ListRows @([pscustomobject]@{ Size = 100.0; ReadBytes = 0; Rows = 0; Eof = $false; IsGz = $false })
    Assert-Equal $false $i2NoData.HasDensity 'I2: 0 バイト読込は HasDensity=$false'
    Assert-Equal '根拠不足 (未読あり)' (Format-ListRowBasis $i2NoData).Label 'R4: 根拠不足ラベル'
    $i2GzEof = Measure-ListRows @([pscustomobject]@{ Size = 800.0; ReadBytes = 123; Rows = 3; Eof = $true; IsGz = $true })
    Assert-Equal ([long]123) $i2GzEof.Bytes 'I2: gzip 全読時は仮定倍率ではなく実際の展開後サイズ'
    # 圧縮率が高く、既に展開したバイト数が .gz の仮定サイズを上回る場合。
    $i2GzPartial = Measure-ListRows @([pscustomobject]@{ Size = 80.0; ReadBytes = 800; StreamBytes = 805; Rows = 20; FlagRows = 9; Eof = $false; IsGz = $true })
    Assert-Equal '805,20,9' (($i2GzPartial.Bytes, $i2GzPartial.Rows, $i2GzPartial.FlagRows) -join ',') 'gzip の途中読取で実際に読んだバイト数・候補行数・異常行数を下回らない'
    $p3Zip = Join-Path $caseDir 'p3-budget.zip'
    New-LogZip $p3Zip ([ordered]@{
        'front/logs/api/accesslog-1'    = ("2026-12-03 10:00:00.000,<a/>`n" + ('x' * 400) + "`n")
        'front/logs/api/accesslog-2'    = ''
        'front/logs/api/accesslog-3'    = '2026-12-03 10:00:00.000,<b/>'
        'front/logs/api/accesslog-4.gz' = ("2026-12-03 10:00:00.000,<c/>`n" + ('y' * 400) + "`n")
    })
    $p3Zr = [IO.Compression.ZipFile]::OpenRead($p3Zip)
    try {
        $p3Budget = 120L
        $p3Samples = Get-ListFileSamples -Entries @($p3Zr.Entries) -SamplePerFile 64 -SampleBudget $p3Budget
        $p3TotalStream = [long]0
        foreach ($ps in $p3Samples) { $p3TotalStream += [long]$ps.StreamBytes }
        Assert-Equal $true ($p3TotalStream -le $p3Budget) "P3: StreamBytes 合計 ($p3TotalStream) <= Budget ($p3Budget)"
    }
    finally { $p3Zr.Dispose() }

    # I3: 親プロセスの LOGANALYSIS_DISABLE_FAST 値 (未設定 / '1' / 'other') が Invoke-BothModes 後に復元される
    foreach ($val in @($null, '1', 'other')) {
        if ($null -eq $val) { Remove-Item Env:\LOGANALYSIS_DISABLE_FAST -ErrorAction SilentlyContinue }
        else { $env:LOGANALYSIS_DISABLE_FAST = $val }
        try {
            Invoke-BothModes $fwZip "I3 親環境変数復元 ($val)" @{ Section = 'core'; SearchText = @('zzz') }
            if ($null -eq $val) { Assert-Equal $false (Test-Path Env:\LOGANALYSIS_DISABLE_FAST) 'I3: 未設定へ復元' }
            else { Assert-Equal $val $env:LOGANALYSIS_DISABLE_FAST "I3: '$val' へ復元" }
        }
        finally { Remove-Item Env:\LOGANALYSIS_DISABLE_FAST -ErrorAction SilentlyContinue }
    }

    # P2: MWアクセス_詳細集計 の top-K 境界 (K=1 / K=3 / 全件) と C#/PS 一致
    $p2Zip = Join-Path $caseDir 'p2-mw.zip'
    $p2Sb = [Text.StringBuilder]::new()
    foreach ($h in 12, 10, 11) {
        foreach ($ip in '10.0.0.3', '10.0.0.1', '10.0.0.2') {
            [void]$p2Sb.AppendLine(('{0} - - [03/Dec/2026:{1:D2}:00:00 +0900] "GET /a HTTP/1.1" 200 1 "-" "Mozilla/5.0"' -f $ip, $h))
            [void]$p2Sb.AppendLine(('{0} - - [03/Dec/2026:{1:D2}:00:01 +0900] "GET /a HTTP/1.1" 200 1 "-" "Apache-HttpClient/4.5"' -f $ip, $h))
        }
    }
    New-LogZip $p2Zip @{ 'front/logs/api/mid/t1/access_log.log' = $p2Sb.ToString() }
    foreach ($kLim in 1, 3, 50) {
        $p2Out = Join-Path $caseDir "p2-$kLim.xlsx"
        [void](& $analyzer -ZipPath $p2Zip -OutputPath $p2Out -Section mwaccess -MaxMwAccessRows $kLim)
        $p2Rows = Get-TableRows (Read-Report $p2Out)['MWアクセス_詳細集計']
        Assert-Equal ([Math]::Min(18, $kLim)) $p2Rows.Length "P2 (K=$kLim): 出力行数"
        Assert-Equal 'JMeter' $p2Rows[0]['リクエスト区分'] "P2 (K=$kLim): 先頭は JMeter"
        Assert-Equal '10.0.0.1' $p2Rows[0]['送信元IPアドレス'] "P2 (K=$kLim): 先頭 IP は 10.0.0.1"
        if ($kLim -lt 18) {
            Assert-Equal $true ((Get-CellText (Read-Report $p2Out)['MWアクセス_詳細集計'] 'A2').Contains('18 行のうち')) "P2 (K=$kLim): 注記の総行数は 18"
        }
        Invoke-BothModes $p2Zip "P2 C#/PS 一致 (K=$kLim)" @{ Section = 'mwaccess'; MaxMwAccessRows = $kLim }
    }

    # R1 & R8: HTTP 1xx/ステータス不明の表現 & ELB-HealthChecker vs curl /healthcheck の 503 区別
    $r1Zip = Join-Path $caseDir 'r1-http.zip'
    $r1Acc = @(
        '10.0.0.1 - - [03/Dec/2026:10:00:00 +0900] "GET /ok HTTP/1.1" 200 10 "-" "Apache-HttpClient/4.5"',
        '10.0.0.1 - - [03/Dec/2026:10:00:01 +0900] "GET /ws HTTP/1.1" 101 0 "-" "Apache-HttpClient/4.5"',
        '10.0.0.1 - - [03/Dec/2026:10:00:02 +0900] "GET /broken HTTP/1.1" - 0 "-" "Apache-HttpClient/4.5"',
        '10.0.0.2 - - [03/Dec/2026:10:00:03 +0900] "GET /healthcheck HTTP/1.1" 503 0 "-" "curl/8.0"'
    ) -join "`n"
    New-LogZip $r1Zip @{ 'front/logs/api/mid/t1/access_log.log' = $r1Acc }
    $r1Out = Join-Path $caseDir 'r1.xlsx'
    [void](& $analyzer -ZipPath $r1Zip -OutputPath $r1Out -Section core, mwaccess)
    $r1Sum = (Read-Report $r1Out)['サマリー']
    $r1Http = Get-OverviewText $r1Sum 'HTTP 応答'
    Assert-Equal $true (Get-OverviewText $r1Sum '総合評価').Contains('抽出対象のログがありません') 'MW access_log だけの ZIP ではエラー 0 件と断定しない'
    Assert-Equal $true (Get-OverviewText $r1Sum 'エラーと警告').Contains('access_log') '抽出できない理由を説明'
    Assert-Equal $false $r1Http.Contains('すべてのリクエストが成功') '区分の違うリクエストを混同しない'
    Assert-Equal $false $r1Http.Contains('すべて 2xx / 3xx で応答しています') "R1: 1xx/不明混在時に全成功と断定しない ($r1Http)"
    Assert-Equal $true ($r1Http.Contains('1xx 1 件') -and $r1Http.Contains('ステータス不明 1 件')) "R1: 1xx とステータス不明の内訳 ($r1Http)"
    Assert-Equal $false $r1Http.Contains('ELB がタスクを異常と判定した可能性') "R8: curl /healthcheck のみの 503 で ELB 異常判定と書かない ($r1Http)"
    Assert-Equal $true $r1Http.Contains('送信元は ELB-HealthChecker ではありません') "R8: 非 ELB の明示 ($r1Http)"
    Assert-Equal $true $r1Sum.InnerText.Contains('その他・不明 (1xx・ステータス不明) が 2 件') 'R1: サマリー MW 表にその他・不明の脚注'
    Invoke-BothModes $r1Zip 'R1/R8 C#/PS 一致' @{ Section = @('core', 'mwaccess') }

    # R2: 対象期間内に測定記録のない GC JVM を「評価不可」とし、-%/- ms を出さない (再起動のみは警告のまま)
    $r2Zip = Join-Path $caseDir 'r2-gc.zip'
    New-LogZip $r2Zip ([ordered]@{
        'front/logs/api/mid/task-prev/gc.log'    = "[2026-12-02T10:00:00.000+0900][0.000s][info][gc] Using G1`n[2026-12-02T10:00:01.000+0900][1.000s][info][gc] GC(1) Pause Young (Normal) (G1 Evacuation Pause) 50M->20M(100M) 5.0ms`n"
        'front/logs/api/mid/task-cfg/gc.log'     = "[2026-12-03T10:00:00.000+0900][0.000s][info][gc] Using G1`n[2026-12-03T10:00:00.001+0900][0.001s][info][gc,init] Version: 17.0.10`n"
        'front/logs/api/mid/task-restart/gc.log' = "[2026-12-03T10:00:00.000+0900][100.000s][info][gc] Using G1`n[2026-12-03T10:05:00.000+0900][1.000s][info][gc] Using G1`n"
        'front/logs/api/mid/task-good/gc.log'    = "[2026-12-03T10:00:00.000+0900][0.000s][info][gc] Using G1`n[2026-12-03T10:00:01.000+0900][1.000s][info][gc] GC(1) Pause Young (Normal) (G1 Evacuation Pause) 40M->20M(200M) 5.0ms`n[2026-12-03T10:10:01.000+0900][601.000s][info][gc] GC(2) Pause Young (Normal) (G1 Evacuation Pause) 45M->21M(200M) 6.0ms`n"
    })
    $r2Out = Join-Path $caseDir 'r2.xlsx'
    [void](& $analyzer -ZipPath $r2Zip -OutputPath $r2Out -Section core, gc)
    $r2Rep = Read-Report $r2Out
    $r2An = @{}
    foreach ($rw in (Get-TableRows $r2Rep['GC分析'])) { $r2An[$rw['ECS タスクID']] = $rw['総合評価'] }
    Assert-Equal '評価不可' $r2An['task-prev'] 'R2: 前日のみの GC は評価不可'
    Assert-Equal '評価不可' $r2An['task-cfg'] 'R2: 設定のみの GC は評価不可'
    Assert-Equal '警告'     $r2An['task-restart'] 'R2: 再起動のみの JVM は警告'
    Assert-Equal '良好'     $r2An['task-good'] 'R2: 正常測定ありは良好'
    $r2Finds = Get-TableRows $r2Rep['GC所見']
    Assert-Equal $false (@($r2Finds | Where-Object { $_['状況 (詳細な説明)'].Contains('-%') -or $_['状況 (詳細な説明)'].Contains('- ms') }).Count -gt 0) 'R2: GC所見に -% や - ms を含まない'
    $r2GcOv = Get-OverviewText $r2Rep['サマリー'] 'GC'
    Assert-Equal $true $r2GcOv.Contains('評価不可 2 個') "R2: サマリー GC 総合評価に評価不可 2 個 ($r2GcOv)"

    # R3: スキップされた未読ファイルを「時刻なし」「最後まで読んでいます」と誤記しない
    $r3TimeNote = Get-OverviewText $sCore['サマリー'] '時刻の範囲'
    $r3ReadNote = Get-OverviewText $sCore['サマリー'] '読み込み'
    Assert-Equal $true ($r3TimeNote.Contains('5 / 5 です') -and $r3TimeNote.Contains('読み込みを省略した 1 ファイル')) "R3: スキップ分を分母から除外 ($r3TimeNote)"
    Assert-Equal $false $r3TimeNote.Contains('時刻のない 1 ファイル') "R3: スキップを時刻なしと呼ばない ($r3TimeNote)"
    Assert-Equal $true $r3ReadNote.Contains('読み込みを省略した 1 ファイルは未読') "R3: 未読を明記 ($r3ReadNote)"

    # R5 & R7 & E4: サマリー ■ 解析条件の customHeight/ht 設定 & ECS突合せ / タスク負荷グラフ の「均等配分との比」
    $r5InCond = $false
    $r5CondRows = New-Object System.Collections.Generic.List[object]
    foreach ($xr in $tr['サマリー'].row) {
        $aText = if ($null -ne $xr.FirstChild) { $xr.FirstChild.InnerText } else { '' }
        if ($aText -eq '■ 解析条件') { $r5InCond = $true; continue }
        if ($aText.StartsWith('■ ')) { $r5InCond = $false; continue }
        if ($r5InCond -and $aText -in @('対象期間', 'MW エラーの 1 行マージ', 'タスク負荷分散')) { $r5CondRows.Add($xr) }
    }
    Assert-Equal 3 $r5CondRows.Count 'R5: 解析条件の長文行 3 件を取得'
    foreach ($cr in $r5CondRows) {
        Assert-Equal '1' $cr.GetAttribute('customHeight') "R5: $($cr.FirstChild.InnerText) に customHeight=1"
        Assert-Equal $true ([double]$cr.GetAttribute('ht') -ge 33.0) "R5: $($cr.FirstChild.InnerText) の ht >= 33pt (実際: $($cr.GetAttribute('ht')))"
    }
    $r7EcsText = $tr['ECS突合せ'].InnerText
    Assert-Equal $true $r7EcsText.Contains("均等配分`nとの比") 'R7: ECS突合せ の見出しは「均等配分との比」'
    Assert-Equal $false $r7EcsText.Contains("平均`nとの比") 'R7: ECS突合せ に「平均との比」が残っていない'
    Assert-Equal $true $r7EcsText.Contains('最大 ÷ 平均') 'R7: ピーク表の「最大 ÷ 平均」は維持'
    $r7ChText = $tr['タスク負荷グラフ'].InnerText
    Assert-Equal $true $r7ChText.Contains("均等配分`nとの比") 'E4: タスク負荷グラフ の見出しも「均等配分との比」'

    # GCグラフ: 各グラフ直下に「読み取れること」「評価」を配置し、プルダウン連動 (INDEX)・条件付き書式・しきい値整合・欠測時の評価不可を検証する
    $leakLines = [System.Collections.Generic.List[string]]::new()
    $leakLines.Add('[2026-12-03T06:00:00.000+0900][0.000s][info][gc] Using G1')
    $leakLines.Add('[2026-12-03T06:00:00.001+0900][0.001s][info][gc,init] Heap Max Capacity: 1024M')
    for ($li = 0; $li -lt 15; $li++) {
        $lt = ([datetime]'2026-12-03T06:00:00').AddMinutes($li * 15).ToString('yyyy-MM-ddTHH:mm:ss.000')
        $oldA = 100 + $li * 30
        $oldB = $oldA - 20
        $totA = $oldA + 10
        $totB = $totA + 80
        $upS = $li * 900 + 1
        $leakLines.Add("[$lt+0900][${upS}.000s][info][gc,start] GC($li) Pause Young (Normal) (G1 Evacuation Pause)")
        $leakLines.Add("[$lt+0900][${upS}.005s][info][gc,heap ] GC($li) Eden regions: 80->0(100)")
        $leakLines.Add("[$lt+0900][${upS}.006s][info][gc,heap ] GC($li) Survivor regions: 10->10(20)")
        $leakLines.Add("[$lt+0900][${upS}.007s][info][gc,heap ] GC($li) Old regions: ${oldB}->${oldA}")
        $leakLines.Add("[$lt+0900][${upS}.008s][info][gc,heap ] GC($li) Humongous regions: 0->0")
        $leakLines.Add("[$lt+0900][${upS}.010s][info][gc      ] GC($li) Pause Young (Normal) (G1 Evacuation Pause) ${totB}M->${totA}M(1024M) 10.0ms")
    }
    $gcChartZip = Join-Path $caseDir 'gc-chart-eval.zip'
    New-LogZip $gcChartZip ([ordered]@{
        'front/logs/api/mid/task-crit/gc.log' = (@(
            '[2026-12-03T10:00:00.000+0900][0.000s][info][gc] Using G1'
            '[2026-12-03T10:00:00.001+0900][0.001s][info][gc,init] Heap Region Size: 1M'
            '[2026-12-03T10:00:00.002+0900][0.002s][info][gc,init] Heap Max Capacity: 1000M'
            '[2026-12-03T10:00:01.000+0900][1.000s][info][gc,start] GC(0) Pause Young (Normal) (G1 Humongous Allocation)'
            '[2026-12-03T10:00:01.050+0900][1.050s][info][gc,heap ] GC(0) Eden regions: 80->0(100)'
            '[2026-12-03T10:00:01.051+0900][1.051s][info][gc,heap ] GC(0) Survivor regions: 10->10(20)'
            '[2026-12-03T10:00:01.052+0900][1.052s][info][gc,heap ] GC(0) Old regions: 580->600'
            '[2026-12-03T10:00:01.053+0900][1.053s][info][gc,heap ] GC(0) Humongous regions: 260->260'
            '[2026-12-03T10:00:01.054+0900][1.054s][info][gc,metaspace] GC(0) Metaspace: 50000K(60000K)->50000K(60000K) NonClass: 45000K(50000K)->45000K(50000K) Class: 5000K(10000K)->5000K(10000K)'
            '[2026-12-03T10:00:01.060+0900][1.060s][info][gc      ] GC(0) Pause Young (Normal) (G1 Humongous Allocation) 950M->870M(1000M) 60.0ms'
            '[2026-12-03T10:00:01.061+0900][1.061s][info][gc,cpu  ] GC(0) User=0.02s Sys=0.01s Real=0.06s'
            '[2026-12-03T10:00:02.000+0900][2.000s][info][gc,start] GC(1) Pause Young (Normal) (G1 Evacuation Pause)'
            '[2026-12-03T10:00:02.060+0900][2.060s][info][gc      ] GC(1) Pause Young (Normal) (G1 Evacuation Pause) 960M->880M(1000M) 80.0ms'
            '[2026-12-03T10:00:02.061+0900][2.061s][info][gc,cpu  ] GC(1) User=0.02s Sys=0.01s Real=0.08s'
            '[2026-12-03T10:00:05.000+0900][5.000s][info][gc,start] GC(2) Pause Full (Last ditch collection)'
            '[2026-12-03T10:00:06.200+0900][6.200s][info][gc,metaspace] GC(2) Metaspace: 95000K(100000K)->95000K(100000K) NonClass: 85000K(90000K)->85000K(90000K) Class: 10000K(10000K)->10000K(10000K)'
            '[2026-12-03T10:00:06.201+0900][6.201s][info][gc      ] GC(2) Pause Full (Last ditch collection) 990M->890M(1000M) 1200.0ms'
            '[2026-12-03T10:00:06.202+0900][6.202s][info][gc,cpu  ] GC(2) User=0.50s Sys=0.30s Real=1.20s'
        ) -join "`n") + "`n"
        'front/logs/api/mid/task-good/gc.log' = (@(
            '[2026-12-03T10:00:00.000+0900][0.000s][info][gc] Using G1'
            '[2026-12-03T10:00:00.001+0900][0.001s][info][gc,init] Heap Region Size: 1M'
            '[2026-12-03T10:00:00.002+0900][0.002s][info][gc,init] Heap Max Capacity: 1000M'
            '[2026-12-03T10:00:01.000+0900][1.000s][info][gc,start] GC(0) Pause Young (Normal) (G1 Evacuation Pause)'
            '[2026-12-03T10:00:01.005+0900][1.005s][info][gc,heap ] GC(0) Eden regions: 100->0(200)'
            '[2026-12-03T10:00:01.006+0900][1.006s][info][gc,heap ] GC(0) Survivor regions: 10->10(20)'
            '[2026-12-03T10:00:01.007+0900][1.007s][info][gc,heap ] GC(0) Old regions: 100->105'
            '[2026-12-03T10:00:01.008+0900][1.008s][info][gc,heap ] GC(0) Humongous regions: 0->0'
            '[2026-12-03T10:00:01.009+0900][1.009s][info][gc,metaspace] GC(0) Metaspace: 40000K(48000K)->40000K(48000K) NonClass: 35000K(42000K)->35000K(42000K) Class: 5000K(6000K)->5000K(6000K)'
            '[2026-12-03T10:00:01.010+0900][1.010s][info][gc      ] GC(0) Pause Young (Normal) (G1 Evacuation Pause) 210M->115M(1000M) 10.0ms'
            '[2026-12-03T10:00:01.011+0900][1.011s][info][gc,cpu  ] GC(0) User=0.03s Sys=0.00s Real=0.01s'
            '[2026-12-03T10:06:01.000+0900][361.000s][info][gc,start] GC(1) Pause Young (Normal) (G1 Evacuation Pause)'
            '[2026-12-03T10:06:01.005+0900][361.005s][info][gc,heap ] GC(1) Eden regions: 110->0(200)'
            '[2026-12-03T10:06:01.006+0900][361.006s][info][gc,heap ] GC(1) Survivor regions: 10->10(20)'
            '[2026-12-03T10:06:01.007+0900][361.007s][info][gc,heap ] GC(1) Old regions: 105->108'
            '[2026-12-03T10:06:01.008+0900][361.008s][info][gc,heap ] GC(1) Humongous regions: 0->0'
            '[2026-12-03T10:06:01.009+0900][361.009s][info][gc,metaspace] GC(1) Metaspace: 40000K(48000K)->40000K(48000K) NonClass: 35000K(42000K)->35000K(42000K) Class: 5000K(6000K)->5000K(6000K)'
            '[2026-12-03T10:06:01.010+0900][361.010s][info][gc      ] GC(1) Pause Young (Normal) (G1 Evacuation Pause) 225M->118M(1000M) 12.0ms'
            '[2026-12-03T10:06:01.011+0900][361.011s][info][gc,cpu  ] GC(1) User=0.04s Sys=0.00s Real=0.01s'
        ) -join "`n") + "`n"
        'front/logs/api/mid/task-minimal/gc.log' = "[2026-12-03T10:00:01.000+0900][1.000s][info][gc] GC(0) Pause Young (Normal) (G1 Evacuation Pause) 50M->20M(200M) 5.0ms`n"
        'front/logs/api/mid/task-restart/gc.log' = "[2026-12-03T10:00:00.000+0900][100.000s][info][gc] Using G1`n[2026-12-03T10:05:00.000+0900][1.000s][info][gc] Using G1`n"
        'front/logs/api/mid/task-parallel/gc.log' = (@(
            '[2026-12-03T10:00:00.000+0900][0.000s][info][gc] Using Parallel'
            '[2026-12-03T10:00:01.000+0900][1.000s][info][gc] GC(0) Pause Full (Ergonomics) 120M->60M(500M) 150.0ms'
            '[2026-12-03T10:20:01.000+0900][1201.000s][info][gc] GC(1) Pause Young (Allocation Failure) 180M->70M(500M) 15.0ms'
        ) -join "`n") + "`n"
        'front/logs/api/mid/task-leak/gc.log' = ($leakLines.ToArray() -join "`n") + "`n"
    })
    $gcChartOut = Join-Path $caseDir 'gc-chart-eval.xlsx'
    [void](& $analyzer -ZipPath $gcChartZip -OutputPath $gcChartOut -Section gc)
    Test-WorkbookStructure $gcChartOut
    $gcZipRead = [IO.Compression.ZipFile]::OpenRead($gcChartOut)
    try {
        $gcParts = @{}
        foreach ($ent in $gcZipRead.Entries) {
            $stR = $ent.Open()
            try { $xd = [xml]::new(); $xd.Load($stR); $gcParts[$ent.FullName] = $xd } finally { $stR.Dispose() }
        }
    }
    finally { $gcZipRead.Dispose() }
    $gcChartSheetDef = @($gcParts['xl/workbook.xml'].workbook.sheets.sheet | Where-Object { $_.GetAttribute('name') -eq 'GCグラフ' })[0]
    $gcWsXml = $gcParts["xl/worksheets/sheet$($gcChartSheetDef.GetAttribute('sheetId')).xml"].worksheet
    $gcSd = $gcWsXml.sheetData
    $gcDrwXml = $gcParts['xl/drawings/drawing1.xml']
    $gcAnchNodes = @($gcDrwXml.SelectNodes('//*[local-name()="twoCellAnchor"]'))
    Assert-Equal 10 $gcAnchNodes.Count 'GCグラフ: 10 のグラフアンカーが存在'
    $gcMergeSet = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    foreach ($mc in @($gcWsXml.mergeCells.mergeCell)) { [void]$gcMergeSet.Add($mc.GetAttribute('ref')) }
    for ($gk = 0; $gk -lt 10; $gk++) {
        $an = $gcAnchNodes[$gk]
        $toRow = [int]$an.SelectSingleNode('*[local-name()="to"]/*[local-name()="row"]').InnerText
        $fromCol = [int]$an.SelectSingleNode('*[local-name()="from"]/*[local-name()="col"]').InnerText
        $readRow = $toRow + 1
        $evalRow = $toRow + 2
        $isRight = ($fromCol -eq 12)
        $lblCol = if ($isRight) { 'M' } else { 'A' }
        $lblEnd = if ($isRight) { 'N' } else { 'B' }
        $valCol = if ($isRight) { 'O' } else { 'C' }
        $detCol = if ($isRight) { 'P' } else { 'D' }
        $endCol = if ($isRight) { 'X' } else { 'L' }
        Assert-Equal '読み取れること' (Get-CellText $gcSd "$lblCol$readRow") "GCグラフ[$gk]: グラフ直下に読み取れることラベル"
        Assert-Equal '評価' (Get-CellText $gcSd "$lblCol$evalRow") "GCグラフ[$gk]: グラフ直下に評価ラベル"
        Assert-Equal $true $gcMergeSet.Contains("${lblCol}${readRow}:${lblEnd}${readRow}") "GCグラフ[$gk]: 読み取りラベル結合"
        Assert-Equal $true $gcMergeSet.Contains("${valCol}${readRow}:${endCol}${readRow}") "GCグラフ[$gk]: 読み取り本文結合"
        Assert-Equal $true $gcMergeSet.Contains("${lblCol}${evalRow}:${lblEnd}${evalRow}") "GCグラフ[$gk]: 評価ラベル結合"
        Assert-Equal $true $gcMergeSet.Contains("${detCol}${evalRow}:${endCol}${evalRow}") "GCグラフ[$gk]: 評価詳細結合"
        $readRowNode = @($gcSd.row | Where-Object { $_.r -eq [string]$readRow })[0]
        $evalRowNode = @($gcSd.row | Where-Object { $_.r -eq [string]$evalRow })[0]
        Assert-Equal '1' $readRowNode.GetAttribute('customHeight') "GCグラフ[$gk]: 読み取り行 customHeight=1"
        Assert-Equal '1' $evalRowNode.GetAttribute('customHeight') "GCグラフ[$gk]: 評価行 customHeight=1"
        Assert-Equal $true ([double]$readRowNode.GetAttribute('ht') -ge 20.0) "GCグラフ[$gk]: 読み取り行高さ >= 20pt"
        Assert-Equal $true ([double]$evalRowNode.GetAttribute('ht') -ge 20.0) "GCグラフ[$gk]: 評価行高さ >= 20pt"
        $readCell = @($readRowNode.c | Where-Object { $_.r -eq "$valCol$readRow" })[0]
        $badgeCell = @($evalRowNode.c | Where-Object { $_.r -eq "$valCol$evalRow" })[0]
        $detCell = @($evalRowNode.c | Where-Object { $_.r -eq "$detCol$evalRow" })[0]
        $readF = $readCell.SelectSingleNode('*[local-name()="f"]').InnerText
        $readV = $readCell.SelectSingleNode('*[local-name()="v"]').InnerText
        $badgeF = $badgeCell.SelectSingleNode('*[local-name()="f"]').InnerText
        $badgeV = $badgeCell.SelectSingleNode('*[local-name()="v"]').InnerText
        $detF = $detCell.SelectSingleNode('*[local-name()="f"]').InnerText
        $detV = $detCell.SelectSingleNode('*[local-name()="v"]').InnerText
        Assert-Equal $true ($readF -like "*INDEX(*GcJvmNo-1)*10+$($gk + 1))*") "GCグラフ[$gk]: 読み取り INDEX 数式 ($readF)"
        Assert-Equal $true ($badgeF -like "*INDEX(*GcJvmNo-1)*10+$($gk + 1))*") "GCグラフ[$gk]: 評価バッジ INDEX 数式 ($badgeF)"
        Assert-Equal $true ($detF -like "*INDEX(*GcJvmNo-1)*10+$($gk + 1))*") "GCグラフ[$gk]: 評価詳細 INDEX 数式 ($detF)"
        Assert-Equal $true ($readV.Length -gt 0 -and $badgeV.Length -gt 0 -and $detV.Length -gt 0) "GCグラフ[$gk]: キャッシュ値あり"
    }
    Assert-Equal '4' $gcParts['xl/styles.xml'].styleSheet.dxfs.GetAttribute('count') 'GCグラフ: styles.xml に dxf 4 件'
    $gcCfNode = $gcWsXml.SelectSingleNode('*[local-name()="conditionalFormatting"]')
    Assert-Equal $true ($null -ne $gcCfNode -and $gcCfNode.GetAttribute('sqref') -eq 'C24 O24 C45 O45 C66 O66 C87 O87 C108 O108') 'GCグラフ: 10 の評価バッジに条件付き書式'

    # 参照表 (■ グラフ別の読み取り・評価一覧) の全 JVM × 10 グラフを検証
    $gcAnMap = @{}
    $gcRepSheets = Read-Report $gcChartOut
    foreach ($rw in (Get-TableRows $gcRepSheets['GC分析'])) { $gcAnMap[$rw['ECS タスクID']] = $rw['総合評価'] }
    $rankMap = @{ '評価不可' = -1; '良好' = 0; '注意' = 1; '警告' = 2; '重大' = 3 }
    $evalMap = @{}
    $inEvalTbl = $false
    foreach ($xr in $gcSd.row) {
        $aTxt = if ($null -ne $xr.FirstChild) { $xr.FirstChild.InnerText } else { '' }
        if ($aTxt -like '■ グラフ別の読み取り・評価一覧*') { $inEvalTbl = $true; continue }
        if (-not $inEvalTbl -or $aTxt -eq 'No') { continue }
        $byCol = @{}
        foreach ($cc in $xr.c) { $byCol[($cc.r -replace '\d+$')] = $cc.InnerText }
        $taskKey = ($byCol['B'] -split ' / ')[-1]
        if (-not $evalMap.ContainsKey($taskKey)) { $evalMap[$taskKey] = [System.Collections.Generic.List[object]]::new() }
        $evalMap[$taskKey].Add([pscustomobject]@{ Title = $byCol['F']; Badge = $byCol['I']; Reading = $byCol['J']; Eval = $byCol['R'] })
        foreach ($txt in @($byCol['J'], $byCol['R'])) {
            Assert-Equal $false ($txt.Contains('- ms') -or $txt.Contains('-%') -or $txt.Contains('- MB') -or $txt.Contains('- 秒') -or $txt.Contains('-0.0')) "GCグラフ[$taskKey / $($byCol['F'])]: 欠測記号・-0.0 なし ($txt)"
        }
        Assert-Equal $true ($rankMap[$byCol['I']] -le $rankMap[$gcAnMap[$taskKey]]) "GCグラフ[$taskKey / $($byCol['F'])]: 評価 ($($byCol['I'])) <= 総合評価 ($($gcAnMap[$taskKey]))"
    }
    Assert-Equal 6 $evalMap.Count 'GCグラフ: 参照表に 6 JVM 分を出力'
    Assert-Equal '重大,重大,重大,重大,重大,良好,重大,警告,警告,重大' ((@($evalMap['task-crit'] | ForEach-Object { $_.Badge })) -join ',') 'GCグラフ: task-crit の 10 グラフ評価'
    Assert-Equal '良好,良好,良好,良好,良好,良好,良好,良好,良好,良好' ((@($evalMap['task-good'] | ForEach-Object { $_.Badge })) -join ',') 'GCグラフ: task-good の 10 グラフ評価'
    Assert-Equal '良好,評価不可,良好,良好,評価不可,評価不可,評価不可,評価不可,良好,良好' ((@($evalMap['task-minimal'] | ForEach-Object { $_.Badge })) -join ',') 'GCグラフ: task-minimal (単発・最小ログ) の 10 グラフ評価'
    Assert-Equal '評価不可,評価不可,評価不可,評価不可,評価不可,評価不可,評価不可,評価不可,評価不可,評価不可' ((@($evalMap['task-restart'] | ForEach-Object { $_.Badge })) -join ',') 'GCグラフ: task-restart (再起動のみ) は全 10 グラフ評価不可'
    Assert-Equal $true $evalMap['task-restart'][0].Reading.Contains('再起動') 'GCグラフ: task-restart のヒープ欄に再起動の注記'
    Assert-Equal '注意' $evalMap['task-parallel'][2].Badge 'GCグラフ: Parallel GC 短期 Full GC の停止時間評価は注意'
    Assert-Equal '注意' $evalMap['task-parallel'][3].Badge 'GCグラフ: Parallel GC 短期 Full GC の回数評価は注意'
    Assert-Equal '注意' $evalMap['task-parallel'][9].Badge 'GCグラフ: Parallel GC の Full GC (生存データ少) は目標超過・退避失敗・Full GC のグラフで注意'
    Assert-Equal $true $evalMap['task-crit'][8].Reading.Contains('P99 1,200.0 ms') "GCグラフ: task-crit の停止時間の分布に P99 ($($evalMap['task-crit'][8].Reading))"
    Assert-Equal '重大' $evalMap['task-leak'][0].Badge 'GCグラフ: task-leak のヒープ使用量で増加傾向 (24h 以内 90% 到達) を重大判定'
    Assert-Equal '重大' $evalMap['task-leak'][1].Badge 'GCグラフ: task-leak の領域別使用量で Old 増加傾向を連動判定'
    # 初期表示 JVM (task-crit) のキャッシュ値が参照表と一致する
    $c24Node = $gcSd.SelectSingleNode('*[local-name()="row" and @r="24"]/*[local-name()="c" and @r="C24"]/*[local-name()="v"]')
    $c23Node = $gcSd.SelectSingleNode('*[local-name()="row" and @r="23"]/*[local-name()="c" and @r="C23"]/*[local-name()="v"]')
    Assert-Equal '重大' $c24Node.InnerText 'GCグラフ: 初期表示 C24 バッジが task-crit (重大)'
    Assert-Equal $evalMap['task-crit'][0].Reading $c23Node.InnerText 'GCグラフ: 初期表示 C23 読み取り値が参照表と一致'
    Invoke-BothModes $gcChartZip 'GCグラフ評価 C#/PS 一致' @{ Section = @('gc') }

    # J21: OpenJDK 21 (Red Hat build) G1 の統合ログ (JBoss EAP 8.1 既定のデコレーター time,uptimemillis) の詳細分析:
    # Full GC (Phase 1～4)・Humongous・退避失敗 (Evacuation Failure: Allocation)・並行サイクル (Concurrent Mark / Rebuild)・Prepare Mixed・安全点、
    # access_log との突合せ、GC考察 / GC停止分析 / GC停止上位、-GcPauseTargetMs / -GcRuleFile、C# と PowerShell の一致
    # JDK 21 (Red Hat build) G1 統合ログ: JBoss EAP 8.1 既定のデコレーター (time,uptimemillis) の合成ログ
    $j21 = [System.Collections.Generic.List[string]]::new()
    $j21T0 = [datetime]'2026-12-03T10:00:00'
    $j21Ts = { param([double]$Sec) '[{0}+0900][{1}ms] ' -f $j21T0.AddSeconds($Sec).ToString('yyyy-MM-ddTHH:mm:ss.fff'), [long][Math]::Round($Sec * 1000) }
    $j21Add = { param([double]$Sec, [string]$Msg) $j21.Add((& $j21Ts $Sec) + $Msg) }
    $j21Pause = {
        param([int]$Id, [double]$Sec, [string]$Kind, [int]$Hb, [int]$Ha, [double]$Ms, [string]$Extra = '')
        & $j21Add $Sec ("GC($Id) Pause $Kind")
        & $j21Add ($Sec + 0.0001) ("GC($Id) Using 2 workers of 2 for evacuation")
        & $j21Add ($Sec + $Ms / 1000) ("GC($Id)   Pre Evacuate Collection Set: 0.1ms")
        & $j21Add ($Sec + $Ms / 1000) ("GC($Id)   Merge Heap Roots: 0.2ms")
        & $j21Add ($Sec + $Ms / 1000) ("GC($Id)   Evacuate Collection Set: {0:0.0}ms" -f ($Ms * 0.8))
        & $j21Add ($Sec + $Ms / 1000) ("GC($Id)   Post Evacuate Collection Set: 0.5ms")
        & $j21Add ($Sec + $Ms / 1000) ("GC($Id)   Other: 0.2ms")
        & $j21Add ($Sec + $Ms / 1000) ("GC($Id) Eden regions: 100->0(100)")
        & $j21Add ($Sec + $Ms / 1000) ("GC($Id) Survivor regions: 10->10(13)")
        & $j21Add ($Sec + $Ms / 1000) ("GC($Id) Old regions: {0}->{1}" -f ($Hb - 110), ($Ha - 10))
        & $j21Add ($Sec + $Ms / 1000) ("GC($Id) Humongous regions: 0->0")
        & $j21Add ($Sec + $Ms / 1000) ("GC($Id) Metaspace: 81920K(82432K)->81920K(82432K) NonClass: 72000K(72300K)->72000K(72300K) Class: 9920K(10132K)->9920K(10132K)")
        & $j21Add ($Sec + $Ms / 1000) ("GC($Id) Pause $Kind$Extra {0}M->{1}M(1024M) {2:0.000}ms" -f $Hb, $Ha, $Ms)
        & $j21Add ($Sec + $Ms / 1000) ("GC($Id) User=0.02s Sys=0.00s Real={0:0.00}s" -f ($Ms / 1000))
    }
    foreach ($hl in 'Using G1', 'Version: 21.0.5+11-LTS (release)', 'CPUs: 4 total, 2 available', 'Memory: 7821M', 'Large Page Support: Disabled',
        'NUMA Support: Disabled', 'Compressed Oops: Enabled (Zero based)', 'Heap Region Size: 1M', 'Heap Min Capacity: 512M', 'Heap Initial Capacity: 512M',
        'Heap Max Capacity: 1G', 'Pre-touch: Disabled', 'Parallel Workers: 2', 'Concurrent Workers: 1', 'Concurrent Refinement Workers: 2', 'Periodic GC: Disabled') {
        & $j21Add 0.1 $hl
    }
    for ($gi = 0; $gi -lt 6; $gi++) { & $j21Pause $gi (30 + $gi * 30) 'Young (Normal) (G1 Evacuation Pause)' (300 + $gi * 20) (200 + $gi * 20) (10 + $gi) }
    & $j21Pause 6 200 'Young (Concurrent Start) (G1 Humongous Allocation)' 600 450 25
    & $j21Add 200.03 'GC(7) Concurrent Mark Cycle'
    & $j21Add 200.03 'GC(7) Concurrent Clear Claimed Marks'
    & $j21Add 200.031 'GC(7) Concurrent Clear Claimed Marks 0.010ms'
    & $j21Add 200.031 'GC(7) Concurrent Mark (200.031s)'
    # (並行マーキングのワーカー数は並行サイクルの GC ID (7) に出力される。同じ GC ID の Remark の停止のワーカー数ではない)
    & $j21Add 200.032 'GC(7) Using 1 workers of 1 for marking'
    & $j21Add 200.531 'GC(7) Concurrent Mark (200.031s, 200.531s) 500.000ms'
    & $j21Add 200.6 'GC(7) Pause Remark'
    & $j21Add 200.606 'GC(7) Pause Remark 470M->460M(1024M) 6.000ms'
    & $j21Add 200.606 'GC(7) User=0.01s Sys=0.00s Real=0.01s'
    & $j21Add 200.61 'GC(7) Concurrent Rebuild Remembered Sets and Scrub Regions'
    & $j21Add 200.81 'GC(7) Concurrent Rebuild Remembered Sets and Scrub Regions 200.000ms'
    & $j21Add 200.82 'GC(7) Pause Cleanup'
    & $j21Add 200.8205 'GC(7) Pause Cleanup 460M->460M(1024M) 0.500ms'
    & $j21Add 200.8205 'GC(7) User=0.00s Sys=0.00s Real=0.00s'
    & $j21Add 200.83 'GC(7) Concurrent Cleanup for Next Mark'
    & $j21Add 200.84 'GC(7) Concurrent Cleanup for Next Mark 10.000ms'
    & $j21Add 200.84 'GC(7) Concurrent Mark Cycle 810.000ms'
    & $j21Pause 8 230 'Young (Prepare Mixed) (G1 Evacuation Pause)' 520 430 15
    & $j21Pause 9 240 'Young (Mixed) (G1 Evacuation Pause)' 470 360 30
    & $j21Pause 10 250 'Young (Mixed) (G1 Evacuation Pause)' 400 310 40
    & $j21Add 299.5 'Safepoint "G1CollectForAllocation", Time since last: 1000000000 ns, Reaching safepoint: 150000000 ns, Cleanup: 10000 ns, At safepoint: 350000000 ns, Total: 500000000 ns'
    & $j21Pause 11 300 'Young (Normal) (G1 Evacuation Pause)' 1000 990 350 ' (Evacuation Failure: Allocation)'
    & $j21Add 301 'GC(12) Pause Full (G1 Compaction Pause)'
    & $j21Add 301 'GC(12) Phase 1: Mark live objects'
    & $j21Add 301.5 'GC(12) Phase 1: Mark live objects 500.000ms'
    & $j21Add 301.5 'GC(12) Phase 2: Prepare compaction'
    & $j21Add 301.7 'GC(12) Phase 2: Prepare compaction 200.000ms'
    & $j21Add 301.7 'GC(12) Phase 3: Adjust pointers'
    & $j21Add 301.9 'GC(12) Phase 3: Adjust pointers 200.000ms'
    & $j21Add 301.9 'GC(12) Phase 4: Compact heap'
    & $j21Add 302.2 'GC(12) Phase 4: Compact heap 300.000ms'
    & $j21Add 302.2 'GC(12) Eden regions: 0->0(51)'
    & $j21Add 302.2 'GC(12) Survivor regions: 0->0(13)'
    & $j21Add 302.2 'GC(12) Old regions: 1000->800'
    & $j21Add 302.2 'GC(12) Humongous regions: 10->0'
    & $j21Add 302.2 'GC(12) Metaspace: 81920K(82432K)->81920K(82432K) NonClass: 72000K(72300K)->72000K(72300K) Class: 9920K(10132K)->9920K(10132K)'
    & $j21Add 302.2 'GC(12) Pause Full (G1 Compaction Pause) 1010M->800M(1024M) 1200.000ms'
    & $j21Add 302.2 'GC(12) User=1.80s Sys=0.10s Real=1.20s'
    for ($gi = 13; $gi -lt 16; $gi++) { & $j21Pause $gi (330 + ($gi - 13) * 60) 'Young (Normal) (G1 Evacuation Pause)' 900 810 (20 + $gi) }
    $j21Log = ($j21 -join "`n") + "`n"
    # 同じ ECS タスクの access_log: GC の長い停止 (10:05) の分に 5xx が集中する
    $j21Acc = [System.Text.StringBuilder]::new()
    for ($am = 0; $am -lt 10; $am++) {
        for ($ak = 0; $ak -lt 20; $ak++) {
            $j21St = 200
            if ($am -eq 5 -and $ak -lt 8) { $j21St = 503 }
            [void]$j21Acc.AppendLine(('10.9.0.1 - - [03/Dec/2026:10:{0:00}:{1:00} +0900] "GET /api/items HTTP/1.1" {2} 12' -f $am, ($ak * 2), $j21St))
        }
    }
    $j21Zip = Join-Path $caseDir 'j21.zip'
    New-LogZip $j21Zip ([ordered]@{
        'front/logs/api/mid/task-j21/gc.log' = $j21Log
        'front/logs/api/mid/task-j21/access_log.log' = $j21Acc.ToString()
    })
    $j21Out = Join-Path $caseDir 'j21.xlsx'
    [void](& $analyzer -ZipPath $j21Zip -OutputPath $j21Out -Section gc, task)
    $j21Rep = Read-Report $j21Out
    foreach ($sn in 'GC考察', 'GC停止分析', 'GC停止上位') { Assert-Equal $true $j21Rep.ContainsKey($sn) "J21: $sn シートを出力" }
    $j21Gc = Get-TableRows $j21Rep['GC一覧']
    Assert-Equal 18 @($j21Gc | Where-Object { $_['ECS タスクID'] -eq 'task-j21' -and $_['区分'] -ne 'JVM 起動' }).Count 'J21: GC 18 件 (停止 17 + 並行サイクル 1)'
    $j21Remark = @($j21Gc | Where-Object { $_['種別'] -eq 'Pause Remark' })
    Assert-Equal 1 $j21Remark.Count 'J21: Pause Remark 1 件'
    Assert-Equal '' ([string]$j21Remark[0]['並列ワーカー数']) 'J21: 並行マーキングのワーカー数 (Using 1 workers of 1 for marking) を同じ GC ID の Remark の停止のワーカー数にしない'
    Assert-Equal '2' ([string]@($j21Gc | Where-Object { $_['種別'] -eq 'Pause Young (Normal)' })[0]['並列ワーカー数']) 'J21: 退避のワーカー数 (Using 2 workers of 2 for evacuation) は停止のワーカー数'
    $j21LongFind = @((Get-TableRows $j21Rep['GC所見']) | Where-Object { $_['項目'] -eq '停止時間が長い (Young / Mixed GC など)' })
    Assert-Equal 1 $j21LongFind.Count 'J21: 停止時間が長い (Full GC 以外の最大 350 ms) の所見'
    Assert-Equal $true $j21LongFind[0]['状況 (詳細な説明)'].Contains('G1 の停止時間の目標 200 ms (ツールの既定値') "J21: 停止時間の目標 (既定 200 ms) を超えた説明 ($($j21LongFind[0]['状況 (詳細な説明)']))"
    $j21Ins = @{}
    foreach ($r in (Get-TableRows $j21Rep['GC考察'])) { $j21Ins[$r['観点']] = $r }
    Assert-Equal 18 $j21Ins.Count 'J21: GC考察は 18 観点 (メモリリーク (GC 後ヒープの増加傾向) を含む)'
    Assert-Equal '評価不可' $j21Ins['メモリリーク (GC 後ヒープの増加傾向)']['判定'] 'J21: 1 時間未満の G1 ログはメモリリークの判定に必要な区間・期間が不足 (評価不可)'
    Assert-Equal $true $j21Ins['メモリリーク (GC 後ヒープの増加傾向)']['考察'].Contains('判定に必要な情報が不足しているため判定できません') 'J21: メモリリークを判定できない旨を考察に記載'
    Assert-Equal '警告' $j21Ins['停止時間の分布と目標']['判定'] 'J21: P99 1,200 ms (>= 500 ms) で停止時間の分布は警告'
    Assert-Equal $true $j21Ins['停止時間の分布と目標']['根拠 (GC ログの数値)'].Contains('P50 15.0 ms ／ P90 350.0 ms ／ P99 1,200.0 ms') "J21: 停止時間の P50 / P90 / P99 ($($j21Ins['停止時間の分布と目標']['根拠 (GC ログの数値)']))"
    Assert-Equal $true $j21Ins['停止時間の分布と目標']['根拠 (GC ログの数値)'].Contains('目標 200 ms 超過 2 回') 'J21: 目標 (G1 既定 200 ms) の超過 2 回'
    Assert-Equal $true $j21Ins['停止時間の分布と目標']['根拠 (GC ログの数値)'].Contains('目標を超えた停止の累計 1,550.0 ms') 'J21: 目標超過の累計停止時間'
    Assert-Equal $true $j21Ins['停止時間の分布と目標']['考察'].Contains('P99 は最大値と同じ') 'J21: 少数サンプルの P99 の説明'
    Assert-Equal $true $j21Ins['Full GC と Full GC 後のヒープ']['根拠 (GC ログの数値)'].Contains('正味の回収量 平均 210.0 MB') 'J21: 同じ Full GC 前後のヒープ差'
    Assert-Equal '重大' $j21Ins['Full GC と Full GC 後のヒープ']['判定'] 'J21: G1 の Full GC は重大'
    Assert-Equal $true $j21Ins['Full GC と Full GC 後のヒープ']['根拠 (GC ログの数値)'].Contains('マーク 500.0 ms (42%)') 'J21: Full GC の Phase 1 (マーク) の時間と割合'
    Assert-Equal $true $j21Ins['Full GC と Full GC 後のヒープ']['考察'].Contains('78.1%') 'J21: Full GC 後のヒープ (生存データ) 78.1% を考察に記載'
    Assert-Equal '重大' $j21Ins['退避失敗 (to-space exhausted / Evacuation Failure)']['判定'] 'J21: JDK 21 の Evacuation Failure: Allocation を退避失敗と判定'
    Assert-Equal '注意' $j21Ins['Humongous (巨大オブジェクト) の割り当て']['判定'] 'J21: Humongous Allocation の GC は注意'
    Assert-Equal '良好' $j21Ins['並行マーキング (並行サイクル)']['判定'] 'J21: 並行マーキングは完了 (良好)'
    Assert-Equal $true $j21Ins['並行マーキング (並行サイクル)']['根拠 (GC ログの数値)'].Contains('Concurrent Mark P50 500 ms') 'J21: Concurrent Mark の時間'
    Assert-Equal '評価不可' $j21Ins['Mixed GC 後のヒープの推移 (リークの指標)']['判定'] 'J21: Mixed GC の連続が 4 点未満は評価不可'
    Assert-Equal '注意' $j21Ins['安全点 (safepoint) の停止と到達時間 (TTSP)']['判定'] 'J21: TTSP 150 ms (>= 100 ms) は注意'
    Assert-Equal '注意' $j21Ins['GC の CPU 時間と並列度']['判定'] 'J21: 長い停止の実ワーカー数に対する並列度が低い'
    Assert-Equal $true $j21Ins['GC の CPU 時間と並列度']['根拠 (GC ログの数値)'].Contains('記録あり 1/2 回') 'J21: 実ワーカー数のない Full GC を並列度の評価から除外'
    Assert-Equal $true $j21Ins['ヒープの構成とサイジング']['根拠 (GC ログの数値)'].Contains('初期 512 MB') 'J21: gc,init の Heap Initial Capacity'
    Assert-Equal '注意' $j21Ins['access_log との突合せ (同じ ECS タスク・同じ区間)']['判定'] 'J21: GC 高負荷区間に 5xx が集中 (注意)'
    Assert-Equal $true $j21Ins['access_log との突合せ (同じ ECS タスク・同じ区間)']['根拠 (GC ログの数値)'].Contains('5xx 8 件 (40.00%)') 'J21: 突合せの 5xx 件数・割合'
    foreach ($r in $j21Ins.Values) {
        foreach ($col in '根拠 (GC ログの数値)', '判定のしきい値', '考察') {
            Assert-Equal $false ([string]::IsNullOrEmpty($r[$col])) "J21: GC考察 [$($r['観点'])] の $col あり"
            Assert-Equal $false ($r[$col].Contains('NaN') -or $r[$col].Contains('- ms') -or $r[$col].Contains('-%')) "J21: GC考察 [$($r['観点'])] に欠測記号なし ($($r[$col]))"
        }
    }
    $j21Ps = @{}
    foreach ($r in (Get-TableRows $j21Rep['GC停止分析'])) { $j21Ps[$r['種別']] = $r }
    $j21All = $j21Ps['全体 (すべての停止)']
    Assert-Equal '17,15,350,1200,1200,2' (($j21All['回数'], $j21All['P50(ms)'], $j21All['P90(ms)'], $j21All['P99(ms)'], $j21All['最大(ms)'], $j21All['目標超過(回)']) -join ',') 'J21: GC停止分析 全体の回数・P50・P90・P99・最大・目標超過'
    Assert-Equal '1200,1.55' (($j21All['P95 (ms)'], $j21All['目標超過の停止時間 合計 (秒)']) -join ',') 'J21: GC停止分析の P95 と目標超過の累計'
    Assert-Equal '2,13,0,0,1,0,1' ((@('分布 (回)10 ms 未満', '分布 (回)10～50', '分布 (回)50～100', '分布 (回)100～200', '分布 (回)200～500', '分布 (回)500～1,000', '分布 (回)1,000 ms 以上') | ForEach-Object { $j21All[$_] }) -join ',') 'J21: GC停止分析 全体の分布'
    Assert-Equal '1' $j21Ps['Pause Young (Prepare Mixed)']['回数'] 'J21: Prepare Mixed を種別として集計'
    Assert-Equal '2' $j21Ps['Pause Young (Mixed)']['回数'] 'J21: Mixed GC 2 回'
    Assert-Equal '350' $j21Ps['(再掲) 退避失敗 (to-space exhausted) を伴う停止']['最大(ms)'] 'J21: 退避失敗を伴う停止の再掲'
    Assert-Equal '25' $j21Ps['(再掲) Humongous 割り当てによる停止']['最大(ms)'] 'J21: Humongous 割り当てによる停止の再掲'
    Assert-Equal '500' $j21Ps['Concurrent Mark (停止しない処理の時間)']['最大(ms)'] 'J21: Concurrent Mark の時間'
    $j21Top = Get-TableRows $j21Rep['GC停止上位']
    Assert-Equal 17 $j21Top.Count 'J21: GC停止上位は停止 17 件 (上位 20 件以内)'
    Assert-Equal 'Pause Full,1200,500,200,200,300,6' (($j21Top[0]['種別'], $j21Top[0]['停止時間(ms)'], $j21Top[0]['Full GCマーク (ms)'], $j21Top[0]['Full GC準備 (ms)'], $j21Top[0]['Full GC 参照の更新 (ms)'], $j21Top[0]['Full GC コンパクション (ms)'], $j21Top[0]['目標の倍数']) -join ',') 'J21: GC停止上位 1 位は Full GC (Phase 1～4)'
    Assert-Equal '退避失敗' $j21Top[1]['フラグ'] 'J21: GC停止上位 2 位は退避失敗のフラグ'
    Assert-Equal '2' $j21Top[1]['実ワーカー数'] 'J21: 停止上位の実ワーカー数'
    $j21Gs = Get-SheetRows $j21Rep['GC時系列']
    $j21Hdr = @($j21Gs | Where-Object { @($_.Values | Where-Object { $_ -like '*P99*' }).Count -gt 0 })
    Assert-Equal $true ($j21Hdr.Count -gt 0) 'J21: GC時系列に P99 の列'
    Assert-Equal $true (@($j21Hdr[0].Values | Where-Object { $_ -like '*access_log*' -or $_ -like '*5xx*' }).Count -gt 0) 'J21: GC時系列に access_log (5xx) の列 (-Section task)'
    Invoke-BothModes $j21Zip 'J21 C#/PS 一致 (JDK 21 G1 統合ログ)' @{ Section = @('gc', 'task') }

    # 高負荷区間に 5xx があっても、比較区間にリクエストが記録されていなければ評価不可。
    $corrZip = Join-Path $caseDir 'gc-corr-no-baseline.zip'
    $hotAccess = (($j21Acc.ToString().Split([char]10)) | Where-Object { $_.Contains(':10:05:') }) -join [char]10
    New-LogZip $corrZip @{
        'front/logs/api/mid/task-j21/gc.log' = $j21Log
        'front/logs/api/mid/task-j21/access_log.log' = $hotAccess
    }
    $corrOut = Join-Path $caseDir 'gc-corr-no-baseline.xlsx'
    [void](& $analyzer -ZipPath $corrZip -OutputPath $corrOut -Section gc, task -GcBucketMinutes 1)
    $corrRep = Read-Report $corrOut
    $corrRow = (Get-TableRows $corrRep['GC考察']) | Where-Object { $_['観点'] -like 'access_log との突合せ*' }
    Assert-Equal '評価不可' $corrRow['判定'] '5xx の比較先にリクエストがない'
    Assert-Equal $true $corrRow['根拠 (GC ログの数値)'].Contains('5xx 8 件 (40.00%)') '5xx の比較先がない場合も高負荷側の測定値を表示'


    # 並行サイクルの開始行あり・終了行のみ・Undo Cycle を混ぜて Full GC との重なりを確認。
    $cycleZip = Join-Path $caseDir 'gc-cycle-bounds.zip'
    New-LogZip $cycleZip @{
        'front/logs/api/mid/cycles/gc.log' = @'
[2026-12-03T10:00:00.000+0900][0.000s][info][gc] Using G1
[2026-12-03T10:00:10.000+0900][10.000s][info][gc] GC(1) Concurrent Mark Cycle
[2026-12-03T10:00:12.000+0900][12.000s][info][gc] GC(2) Pause Full (G1 Compaction Pause) 200M->100M(1024M) 800ms
[2026-12-03T10:00:14.000+0900][14.000s][info][gc] GC(1) Concurrent Mark Cycle 4000ms
[2026-12-03T10:00:18.000+0900][18.000s][info][gc] GC(4) Pause Full (G1 Compaction Pause) 200M->110M(1024M) 800ms
[2026-12-03T10:00:20.000+0900][20.000s][info][gc] GC(3) Concurrent Mark Cycle 4000ms
[2026-12-03T10:00:20.000+0900][20.000s][info][gc] GC(5) Pause Full (G1 Compaction Pause) 200M->120M(1024M) 800ms
[2026-12-03T10:00:25.000+0900][25.000s][info][gc] GC(6) Concurrent Undo Cycle
[2026-12-03T10:00:26.000+0900][26.000s][info][gc] GC(7) Pause Full (G1 Compaction Pause) 100M->90M(1024M) 800ms
[2026-12-03T10:00:29.000+0900][29.000s][info][gc] GC(6) Concurrent Undo Cycle 4000ms
[2026-12-03T10:01:00.000+0900][0.000s][info][gc] Using G1
[2026-12-03T10:01:01.000+0900][1.000s][info][gc] GC(0) Pause Full (G1 Compaction Pause) 300M->300M(1024M) 800ms
'@
    }
    $cycleOut = Join-Path $caseDir 'gc-cycle-bounds.xlsx'
    [void](& $analyzer -ZipPath $cycleZip -OutputPath $cycleOut -Section gc)
    $cycleRep = Read-Report $cycleOut
    $cycleFull = (Get-TableRows $cycleRep['GC考察']) | Where-Object { $_['観点'] -eq 'Full GC と Full GC 後のヒープ' }
    Assert-Equal $true $cycleFull['根拠 (GC ログの数値)'].Contains('並行サイクルの途中の Full GC 2 回') '先行区間の復元、終了境界、Undo を区別'
    Assert-Equal $true $cycleFull['根拠 (GC ログの数値)'].Contains('使用量の減少なし 1 回') 'Full GC 前後で差がゼロの回数'
    # (100 → 110 → 120 MB の 3 回の Full GC。増加は 2 回)
    Assert-Equal $true $cycleFull['考察'].Contains('連続する 3 回の Full GC にわたって増え続けました (前回の Full GC 後より増加が 2 回連続)') 'Full GC 後のヒープ増加は再起動や途中の減少を越えてつなげない (Full GC の回数と増加の回数を区別)'
    Assert-Equal $true $cycleFull['判定のしきい値'].Contains('連続する 3 回以上の Full GC にわたって増加 (前回の Full GC 後より 2 回以上続けて増加): 警告') 'Full GC 後の増加のしきい値の説明'
    Invoke-BothModes $cycleZip 'G1 並行マーキングの終了区間' @{ Section = 'gc' }

    # J21: -GcPauseTargetMs で停止時間の目標を変更 (Full GC 1,200 ms だけが 1,000 ms を超える)
    $j21OutT = Join-Path $caseDir 'j21-target.xlsx'
    [void](& $analyzer -ZipPath $j21Zip -OutputPath $j21OutT -Section gc -GcPauseTargetMs 1000)
    $j21RepT = Read-Report $j21OutT
    $j21PsT = (Get-TableRows $j21RepT['GC停止分析'])[0]
    Assert-Equal '1000,1' (($j21PsT['目標(ms)'], $j21PsT['目標超過(回)']) -join ',') 'J21: -GcPauseTargetMs 1000 で目標と超過回数が変わる'
    Assert-Equal $true $j21PsT['停止時間の目標の根拠'].Contains('-GcPauseTargetMs') 'J21: 目標の根拠に指定値と記載'
    # 目標 1,000 ms では Full GC 以外の最大 350 ms は目標以内のため、GC所見・GCグラフに「目標を超えています」(既定値 200 ms との比較) と書かない
    $j21LongFindT = @((Get-TableRows $j21RepT['GC所見']) | Where-Object { $_['項目'] -eq '停止時間が長い (Young / Mixed GC など)' })[0]
    Assert-Equal $false ($j21LongFindT['状況 (詳細な説明)'].Contains('停止時間の目標') -or $j21LongFindT['状況 (詳細な説明)'].Contains('既定値 200 ms')) "J21: -GcPauseTargetMs 1000 では目標超過と書かない ($($j21LongFindT['状況 (詳細な説明)']))"
    # J21: -GcRuleFile でしきい値を変更 (TTSP の注意 100 → 200 ms で良好)・不明な項目は警告・負の値はエラー
    $j21Rule = Join-Path $caseDir 'gc-rules.json'
    [IO.File]::WriteAllText($j21Rule, '{ "TtspNoteMs": 200, "NoSuchRule": 1 }', [Text.UTF8Encoding]::new($true))
    $j21OutR = Join-Path $caseDir 'j21-rule.xlsx'
    $j21Warn = @(& $analyzer -ZipPath $j21Zip -OutputPath $j21OutR -Section gc -GcRuleFile $j21Rule 3>&1 | Where-Object { $_ -is [System.Management.Automation.WarningRecord] })
    Assert-Equal $true (@($j21Warn | Where-Object { $_.Message.Contains('NoSuchRule') }).Count -gt 0) 'J21: -GcRuleFile の不明な項目を警告'
    $j21RepR = Read-Report $j21OutR
    $j21InsRows = Get-TableRows $j21RepR['GC考察']
    $j21InsR = @($j21InsRows | Where-Object { $_['観点'] -like '安全点*' })[0]
    Assert-Equal '良好' $j21InsR['判定'] 'J21: -GcRuleFile の TtspNoteMs 200 で TTSP 150 ms は良好'
    Assert-Equal $true $j21InsR['判定のしきい値'].Contains('200 ms 以上: 注意') "J21: 変更したしきい値を表示 ($($j21InsR['判定のしきい値']))"
    [IO.File]::WriteAllText($j21Rule, '{ "P99WarnMs": -1 }', [Text.UTF8Encoding]::new($false))
    Assert-Fails { & $analyzer -ZipPath $j21Zip -OutputPath (Join-Path $caseDir 'j21-bad.xlsx') -Section gc -GcRuleFile $j21Rule } '0 以上の数値'
    [IO.File]::WriteAllText($j21Rule, '[1, 2]', [Text.UTF8Encoding]::new($false))
    Assert-Fails { & $analyzer -ZipPath $j21Zip -OutputPath (Join-Path $caseDir 'j21-bad.xlsx') -Section gc -GcRuleFile $j21Rule } '形式の JSON'

    # GC2: GC ログの数値・判定の修正 (C# と PowerShell の両方)
    #   dedup : JDK 8 G1 の [GC concurrent-string-deduplication, …] / [GC concurrent-mark-reset-for-overflow] を停止 (Young GC) として数えない
    #           (以前は 24 B の重複排除の量を GC 後のヒープ (0 MB)・停止時間 (0.0243 ms) とし、直後の割り当て量をヒープ全体にしていた)
    #   edge  : GC時系列の区間の GC スループットは、ログの期間との重なりが区間の半分 (最大 5 分) 以上の区間だけ求める
    #           (以前は区間の終わりの 10 ms 前の 50 ms の停止で 0% になり、GC考察の GC オーバーヘッドを警告にしていた)
    #   par / ser / j8 : ローテーションで Using … / CommandLine flags が残っていない GC ログの GC 方式を、ヒープの世代の名前から推定する
    #           (以前は GC 方式が「不明」になり、Parallel / Serial の通常の Full GC を「重大」と判定していた)
    #   par10 : Parallel の Full GC が 10 分に 1 回 (ちょうど) は「10 分に 1 回以上」で警告
    $gc2 = [ordered]@{}
    $gc2['front/logs/api/mid/dedup/gc.log'] = (@(
            '2026-12-03T10:00:05.000+0900: 5.000: [GC pause (G1 Evacuation Pause) (young), 0.0123456 secs]'
            '   [Parallel Time: 10.0 ms, GC Workers: 4]'
            '   [Eden: 100.0M(100.0M)->0.0B(100.0M) Survivors: 0.0B->10.0M Heap: 500.0M(1024.0M)->410.0M(1024.0M)]'
            ' [Times: user=0.04 sys=0.00, real=0.01 secs]'
            '2026-12-03T10:00:06.000+0900: 6.000: [GC concurrent-string-deduplication, 24.0B->0.0B(24.0B), avg 99.9%, 0.0000243 secs]'
            '2026-12-03T10:00:15.000+0900: 15.000: [GC pause (G1 Evacuation Pause) (young), 0.0123456 secs]'
            '   [Parallel Time: 10.0 ms, GC Workers: 4]'
            '   [Eden: 100.0M(100.0M)->0.0B(100.0M) Survivors: 10.0M->10.0M Heap: 510.0M(1024.0M)->420.0M(1024.0M)]'
            ' [Times: user=0.04 sys=0.00, real=0.01 secs]'
            '2026-12-03T10:00:16.000+0900: 16.000: [GC concurrent-mark-reset-for-overflow]'
            '2026-12-03T10:00:25.000+0900: 25.000: [GC pause (G1 Evacuation Pause) (young), 0.0123456 secs]'
            '   [Parallel Time: 10.0 ms, GC Workers: 4]'
            '   [Eden: 100.0M(100.0M)->0.0B(100.0M) Survivors: 10.0M->10.0M Heap: 520.0M(1024.0M)->430.0M(1024.0M)]'
            ' [Times: user=0.04 sys=0.00, real=0.01 secs]'
        ) -join "`n") + "`n"
    $gc2Edge = [System.Collections.Generic.List[string]]::new()
    $gc2Edge.Add('[2026-12-03T09:59:59.990+0900][100000ms] Using G1')
    $gc2Edge.Add('[2026-12-03T09:59:59.990+0900][100000ms] GC(1) Pause Young (Normal) (G1 Evacuation Pause) 500M->400M(1024M) 50.000ms')
    for ($gi = 0; $gi -lt 30; $gi++) {
        $gt = ([datetime]'2026-12-03T10:00:30').AddSeconds($gi * 30)
        $gc2Edge.Add(('[{0}+0900][{1}ms] GC({2}) Pause Young (Normal) (G1 Evacuation Pause) 500M->400M(1024M) 5.000ms' -f $gt.ToString('yyyy-MM-ddTHH:mm:ss.fff'), (130000 + $gi * 30000), ($gi + 2)))
    }
    $gc2['front/logs/api/mid/edge/gc.log'] = ($gc2Edge -join "`n") + "`n"
    $gc2['front/logs/api/mid/par/gc.log.3'] = (@(
            '[2026-12-03T10:00:01.000+0900][1000ms] GC(10) Pause Young (Allocation Failure)'
            '[2026-12-03T10:00:01.010+0900][1010ms] GC(10) PSYoungGen: 6144K(9216K)->512K(9216K) Eden: 6144K(8192K)->0K(8192K) From: 0K(1024K)->512K(1024K)'
            '[2026-12-03T10:00:01.010+0900][1010ms] GC(10) ParOldGen: 0K(20480K)->8K(20480K)'
            '[2026-12-03T10:00:01.010+0900][1010ms] GC(10) Pause Young (Allocation Failure) 6M->0M(29M) 10.000ms'
            '[2026-12-03T10:20:01.000+0900][1201000ms] GC(11) Pause Full (Ergonomics)'
            '[2026-12-03T10:20:01.150+0900][1201150ms] GC(11) PSYoungGen: 6144K(9216K)->0K(9216K) Eden: 6144K(8192K)->0K(8192K) From: 0K(1024K)->0K(1024K)'
            '[2026-12-03T10:20:01.150+0900][1201150ms] GC(11) ParOldGen: 18000K(20480K)->9000K(20480K)'
            '[2026-12-03T10:20:01.150+0900][1201150ms] GC(11) Pause Full (Ergonomics) 24M->9M(29M) 150.000ms'
        ) -join "`n") + "`n"
    $gc2['front/logs/api/mid/ser/gc.log.2'] = (@(
            '[2026-12-03T10:00:01.000+0900][1000ms] GC(10) Pause Young (Allocation Failure)'
            '[2026-12-03T10:00:01.010+0900][1010ms] GC(10) DefNew: 4416K(4928K)->512K(4928K) Eden: 4416K(4416K)->0K(4416K) From: 0K(512K)->512K(512K)'
            '[2026-12-03T10:00:01.010+0900][1010ms] GC(10) Tenured: 0K(10944K)->1234K(10944K)'
            '[2026-12-03T10:00:01.010+0900][1010ms] GC(10) Pause Young (Allocation Failure) 4M->1M(15M) 10.000ms'
            '[2026-12-03T10:20:01.000+0900][1201000ms] GC(11) Pause Full (Allocation Failure)'
            '[2026-12-03T10:20:01.150+0900][1201150ms] GC(11) Tenured: 9000K(10944K)->5000K(10944K)'
            '[2026-12-03T10:20:01.150+0900][1201150ms] GC(11) Pause Full (Allocation Failure) 13M->5M(15M) 150.000ms'
        ) -join "`n") + "`n"
    $gc2['front/logs/api/mid/j8/gc.log.1'] = (@(
            '2026-12-03T10:00:05.000+0900: 5.000: [GC (Allocation Failure) [PSYoungGen: 65536K->10720K(76288K)] 65536K->10728K(251392K), 0.0123456 secs] [Times: user=0.03 sys=0.01, real=0.01 secs]'
            '2026-12-03T10:20:05.000+0900: 1205.000: [Full GC (Ergonomics) [PSYoungGen: 10720K->0K(76288K)] [ParOldGen: 8K->10500K(175104K)] 10728K->10500K(251392K), [Metaspace: 3000K->3000K(1056768K)], 0.0500000 secs] [Times: user=0.10 sys=0.00, real=0.05 secs]'
        ) -join "`n") + "`n"
    $gc2['front/logs/api/mid/par10/gc.log.4'] = (@(
            '[2026-12-03T10:00:01.000+0900][1000ms] GC(20) Pause Full (Ergonomics)'
            '[2026-12-03T10:00:01.150+0900][1150ms] GC(20) PSYoungGen: 6144K(9216K)->0K(9216K) Eden: 6144K(8192K)->0K(8192K) From: 0K(1024K)->0K(1024K)'
            '[2026-12-03T10:00:01.150+0900][1150ms] GC(20) ParOldGen: 18000K(20480K)->9000K(20480K)'
            '[2026-12-03T10:00:01.150+0900][1150ms] GC(20) Pause Full (Ergonomics) 24M->9M(29M) 150.000ms'
            '[2026-12-03T10:20:01.000+0900][1201000ms] GC(21) Pause Full (Ergonomics)'
            '[2026-12-03T10:20:01.150+0900][1201150ms] GC(21) PSYoungGen: 6144K(9216K)->0K(9216K) Eden: 6144K(8192K)->0K(8192K) From: 0K(1024K)->0K(1024K)'
            '[2026-12-03T10:20:01.150+0900][1201150ms] GC(21) ParOldGen: 19000K(20480K)->10000K(20480K)'
            '[2026-12-03T10:20:01.150+0900][1201150ms] GC(21) Pause Full (Ergonomics) 24M->10M(29M) 150.000ms'
        ) -join "`n") + "`n"
    $gc2Zip = Join-Path $caseDir 'gc2.zip'
    New-LogZip $gc2Zip $gc2
    $gc2Out = Join-Path $caseDir 'gc2.xlsx'
    [void](& $analyzer -ZipPath $gc2Zip -OutputPath $gc2Out -Section gc -GcBucketMinutes 10 -AnalysisStart '2026-12-03 09:00')
    $gc2Rep = Read-Report $gc2Out
    $gc2An = @{}
    foreach ($r in (Get-TableRows $gc2Rep['GC分析'])) { $gc2An[$r['ECS タスクID']] = $r }
    Assert-Equal '3,3' (($gc2An['dedup']['GC 回数(停止)'], $gc2An['dedup']['Young GC']) -join ',') 'GC2: JDK 8 G1 の concurrent-string-deduplication・mark-reset-for-overflow の行を停止として数えない'
    Assert-Equal '410,10' (($gc2An['dedup']['GC 後ヒープ最小 (MB)'], $gc2An['dedup']['割り当て速度平均 (MB/秒)']) -join ',') 'GC2: 重複排除の量 (24 B) を GC 後のヒープ・割り当て量の起点にしない (100 MB / 10 秒)'
    $gc2EdgeRows = @((Get-TableRows $gc2Rep['GC時系列']) | Where-Object { $_['ECS タスクID'] -eq 'edge' })
    Assert-Equal 3 $gc2EdgeRows.Count 'GC2: edge の GC時系列は 09:50 / 10:00 / 10:10 の 3 区間'
    Assert-Equal '' ([string]$gc2EdgeRows[0]['GC スループット (%)']) 'GC2: ログの期間との重なりが 10 ms の最初の区間のスループットは求めない'
    Assert-Equal '50' ([string]$gc2EdgeRows[0]['平均停止(ms)']) 'GC2: 最初の区間の平均停止 (停止時間の分かる停止の平均)'
    Assert-Equal $true ([double]$gc2EdgeRows[1]['GC スループット (%)'] -gt 99 -and [double]$gc2EdgeRows[2]['GC スループット (%)'] -gt 99) 'GC2: 重なりが区間の半分 (最大 5 分) 以上の区間はスループットを求める'
    $gc2EdgeIns = @((Get-TableRows $gc2Rep['GC考察']) | Where-Object { $_['ECS タスクID'] -eq 'edge' -and $_['観点'] -like 'GC オーバーヘッド*' })[0]
    Assert-Equal '良好' $gc2EdgeIns['判定'] "GC2: 区間の端の短い重なりで GC オーバーヘッドを警告にしない ($($gc2EdgeIns['根拠 (GC ログの数値)']))"
    Assert-Equal 'Parallel GC,注意' (($gc2An['par']['GC 方式'], $gc2An['par']['総合評価']) -join ',') 'GC2: Using … のない統合ログの GC 方式を PSYoungGen / ParOldGen から推定 (Parallel の Full GC 1 回は注意)'
    Assert-Equal $true $gc2An['par']['JVM の設定(GC ログの先頭の情報)'].Contains('GC 方式 (世代名から推定): Parallel') 'GC2: 推定した GC 方式を JVM の設定に表示'
    Assert-Equal 'Serial GC,注意' (($gc2An['ser']['GC 方式'], $gc2An['ser']['総合評価']) -join ',') 'GC2: DefNew / Tenured から Serial GC と推定'
    Assert-Equal 'Parallel GC,注意' (($gc2An['j8']['GC 方式'], $gc2An['j8']['総合評価']) -join ',') 'GC2: CommandLine flags のない JDK 8 の GC ログの GC 方式を PSYoungGen から推定'
    Assert-Equal 'Parallel GC,警告' (($gc2An['par10']['GC 方式'], $gc2An['par10']['総合評価']) -join ',') 'GC2: Parallel の Full GC が 10 分に 1 回 (ちょうど) は警告'
    Invoke-BothModes $gc2Zip 'GC2 C#/PS 一致 (GC の数値・判定の修正)' @{ Section = @('gc'); GcBucketMinutes = 10; AnalysisStart = [datetime]'2026-12-03 09:00' }

    # GC3: timemillis と uptimemillis を両方出力する統合ログ (JVM はデコレーターを timemillis → uptimemillis の順に出力する) の時刻は timemillis から求める
    #      (以前は同じグループの最後の値 (uptimemillis) だけを読み、時刻を ZIP の更新日時から推定していた)
    $gc3T0 = [DateTimeOffset]::new([datetime]::SpecifyKind([datetime]'2026-12-03T10:00:01', [DateTimeKind]::Local)).ToUnixTimeMilliseconds()   # timemillis はローカル時刻に変換される
    $gc3Zip = Join-Path $caseDir 'gc3.zip'
    New-LogZip $gc3Zip @{
        'front/logs/api/mid/tmum/gc.log' = ("[{0}ms][1000ms][info][gc] GC(1) Pause Young (Normal) (G1 Evacuation Pause) 50M->20M(200M) 5.000ms`n[{1}ms][61000ms][info][gc] GC(2) Pause Young (Normal) (G1 Evacuation Pause) 60M->22M(200M) 6.000ms`n" -f $gc3T0, ($gc3T0 + 60000))
    }
    $gc3Out = Join-Path $caseDir 'gc3.xlsx'
    [void](& $analyzer -ZipPath $gc3Zip -OutputPath $gc3Out -Section gc)
    $gc3An = (Get-TableRows (Read-Report $gc3Out)['GC分析'])[0]
    Assert-Equal '2' $gc3An['GC 回数(停止)'] 'GC3: timemillis と uptimemillis の両方があるログの GC を数える'
    Assert-Equal ([datetime]'2026-12-03T10:00:01') ([datetime]::FromOADate([double]$gc3An['ログ開始'])) 'GC3: 時刻は timemillis (1970/01/01 からのミリ秒) から求める (ZIP の更新日時からの推定ではない)'
    Invoke-BothModes $gc3Zip 'GC3 C#/PS 一致 (timemillis + uptimemillis)' @{ Section = @('gc') }

    # LK: メモリリーク (GC 後ヒープの増加傾向) の判定。判定に必要な情報 (最後の JVM の起動以降に 10 分の区間 8 区間以上・2 時間以上) が
    #     不足する場合は「判定不可」、緩やかな増加の兆候があるのに情報が足りず判定できない場合は「注意」とし、その旨を GC分析・GC所見・
    #     GCグラフ・GC考察・サマリーに書く (以前は判定できない場合に何も書かず、GCグラフに「2 時間以上・8 点未満のため算出対象外」と誤記していた)
    $lkLog = {
        # Start から Minutes 分ごとの G1 の Young GC (Afters: GC 後のヒープ (MB)。MixedAt: Mixed GC にする番号。NoHeap: ヒープ使用量のない停止)
        param([datetime]$Start, [double]$Minutes, [double[]]$Afters, [int[]]$MixedAt = @(), [switch]$NoHeap, [double]$UpStart = 0)
        $l = [System.Collections.Generic.List[string]]::new()
        $l.Add(('[{0}+0900][{1:0.000}s][info][gc] Using G1' -f $Start.ToString('yyyy-MM-ddTHH:mm:ss.fff'), $UpStart))
        $l.Add(('[{0}+0900][{1:0.000}s][info][gc,init] Heap Max Capacity: 1024M' -f $Start.AddMilliseconds(1).ToString('yyyy-MM-ddTHH:mm:ss.fff'), ($UpStart + 0.001)))
        for ($i = 0; $i -lt $Afters.Count; $i++) {
            $t = $Start.AddMinutes($i * $Minutes + 0.5)
            $up = $UpStart + ($t - $Start).TotalSeconds
            $ts = $t.ToString('yyyy-MM-ddTHH:mm:ss.fff')
            if ($NoHeap) { $l.Add(('[{0}+0900][{1:0.000}s][info][gc] GC({2}) Pause Remark 3.000ms' -f $ts, $up, $i)); continue }
            $kind = 'Young (Normal)'
            if ($MixedAt -contains $i) { $kind = 'Young (Mixed)' }
            $l.Add(('[{0}+0900][{1:0.000}s][info][gc] GC({2}) Pause {3} (G1 Evacuation Pause) {4}M->{5}M(1024M) 5.000ms' -f $ts, $up, $i, $kind, ([int]$Afters[$i] + 100), [int]$Afters[$i]))
        }
        return $l.ToArray()
    }
    $lkT0 = [datetime]'2026-12-03T06:00:00'
    $lkRise = @(); for ($k = 0; $k -le 12; $k++) { $lkRise += 100 + $k * 5 }           # 1 時間で 100 → 160 MB (7 区間)
    $lkSlow = @(); for ($k = 0; $k -le 18; $k++) { $lkSlow += 200 + $k }               # 3 時間で 200 → 218 MB (しきい値 51.2 MB 未満・約 8.5 時間で到達するペース)
    $lkFlat3h = @(); for ($k = 0; $k -le 18; $k++) { $lkFlat3h += 200 + ($k % 2) }
    $lkSteep = @(); for ($k = 0; $k -le 18; $k++) { $lkSteep += 100 + $k * 20 }
    $lkRestart = (& $lkLog $lkT0 10 @(100, 110, 120, 130)) + (& $lkLog $lkT0.AddMinutes(150) 10 @(1, 2) -NoHeap)
    $lkZip = Join-Path $caseDir 'lk.zip'
    New-LogZip $lkZip ([ordered]@{
        'front/logs/api/mid/lk-rise/gc.log'    = ((& $lkLog $lkT0 5 $lkRise) -join "`n") + "`n"
        'front/logs/api/mid/lk-flat/gc.log'    = ((& $lkLog $lkT0 5 @(100, 101, 100, 100, 101, 100, 100, 101, 100, 100, 101)) -join "`n") + "`n"
        'front/logs/api/mid/lk-slow/gc.log'    = ((& $lkLog $lkT0 10 $lkSlow @(9)) -join "`n") + "`n"
        'front/logs/api/mid/lk-none/gc.log'    = ((& $lkLog $lkT0 10 $lkFlat3h @(9)) -join "`n") + "`n"
        'front/logs/api/mid/lk-leak/gc.log'    = ((& $lkLog $lkT0 10 $lkSteep) -join "`n") + "`n"
        'front/logs/api/mid/lk-noheap/gc.log'  = ((& $lkLog $lkT0 10 @(1, 2, 3, 4) -NoHeap) -join "`n") + "`n"
        'front/logs/api/mid/lk-restart/gc.log' = ($lkRestart -join "`n") + "`n"
    })
    $lkOut = Join-Path $caseDir 'lk.xlsx'
    [void](& $analyzer -ZipPath $lkZip -OutputPath $lkOut -Section core, gc)
    $lkRep = Read-Report $lkOut
    $lkAn = @{}
    foreach ($r in (Get-TableRows $lkRep['GC分析'])) { $lkAn[$r['ECS タスクID']] = $r }
    Assert-Equal '注意,注意 (増加の兆候あり・情報不足で判定不可)' (($lkAn['lk-rise']['総合評価'], $lkAn['lk-rise']['メモリリークの判定']) -join ',') 'LK: 1 時間で上昇 (暫定の回帰直線) は増加の兆候 (注意。判定に必要な情報が不足)'
    Assert-Equal '良好,判定不可 (情報不足)' (($lkAn['lk-flat']['総合評価'], $lkAn['lk-flat']['メモリリークの判定']) -join ',') 'LK: 1 時間未満・平坦は判定不可 (総合評価は変えない)'
    Assert-Equal '注意,注意 (増加の兆候あり・情報不足で判定不可)' (($lkAn['lk-slow']['総合評価'], $lkAn['lk-slow']['メモリリークの判定']) -join ',') 'LK: 3 時間の緩やかな上昇 (増加量がしきい値未満) は判定に必要な期間が不足 (注意)'
    Assert-Equal '良好,増加傾向なし' (($lkAn['lk-none']['総合評価'], $lkAn['lk-none']['メモリリークの判定']) -join ',') 'LK: 3 時間・平坦は増加傾向なし'
    Assert-Equal '重大,重大 (増加傾向あり)' (($lkAn['lk-leak']['総合評価'], $lkAn['lk-leak']['メモリリークの判定']) -join ',') 'LK: 3 時間で急上昇は増加傾向あり (従来どおり重大)'
    Assert-Equal '判定不可 (記録なし)' $lkAn['lk-noheap']['メモリリークの判定'] 'LK: GC 後のヒープ使用量のない GC ログは判定不可 (記録なし)'
    Assert-Equal '判定不可 (情報不足)' $lkAn['lk-restart']['メモリリークの判定'] 'LK: 再起動後に GC 後のヒープ使用量がない JVM は判定不可'
    $lkFind = @{}
    foreach ($r in (Get-TableRows $lkRep['GC所見'])) {
        if (-not $lkFind.ContainsKey($r['ECS タスクID'])) { $lkFind[$r['ECS タスクID']] = [System.Collections.Generic.List[object]]::new() }
        $lkFind[$r['ECS タスクID']].Add($r)
    }
    $lkSign = @($lkFind['lk-rise'] | Where-Object { $_['項目'] -eq 'ヒープ使用量の緩やかな増加 (メモリリークの判定に必要な情報が不足)' })
    Assert-Equal 1 $lkSign.Count 'LK: lk-rise の GC所見に「ヒープ使用量の緩やかな増加 (メモリリークの判定に必要な情報が不足)」'
    Assert-Equal '注意' $lkSign[0]['重要度'] 'LK: 増加の兆候の所見は注意'
    $lkSit = $lkSign[0]['状況 (詳細な説明)']
    Assert-Equal $true ($lkSit.Contains('判定に必要な情報が不足しているため判定できません') -and $lkSit.Contains('7 区間 (8 区間以上が必要)') -and $lkSit.Contains('メモリリークの兆候の可能性があります')) "LK: 判定できない理由と増加の兆候を状況に記載 ($lkSit)"
    Assert-Equal $true $lkSit.Contains('Old 領域を回収する GC (Full GC・Mixed GC・並行サイクル) の記録がない') 'LK: Old 領域の回収がない期間の増加は区別できない旨'
    Assert-Equal $true $lkSign[0]['推奨対応'].Contains('少なくとも約 2.2 時間') "LK: 判定に必要なログの時間 ($($lkSign[0]['推奨対応']))"
    $lkSlowSit = @($lkFind['lk-slow'] | Where-Object { $_['項目'] -like 'ヒープ使用量の緩やかな増加*' })[0]['状況 (詳細な説明)']
    Assert-Equal $true ($lkSlowSit.Contains('判定に必要な期間が不足') -and $lkSlowSit.Contains('約 8.5 時間の記録で増加量がメモリリークの判定のしきい値 51.2 MB')) "LK: 判定できる期間でも増加量がしきい値未満の緩やかな上昇 ($lkSlowSit)"
    Assert-Equal $false $lkSlowSit.Contains('Old 領域を回収する GC (Full GC・Mixed GC・並行サイクル) の記録がない') 'LK: Mixed GC がある期間には Old 領域の回収がない旨を書かない'
    $lkNg = @($lkFind['lk-flat'] | Where-Object { $_['項目'] -eq 'メモリリークの判定 (判定不可)' })
    Assert-Equal '情報' $lkNg[0]['重要度'] 'LK: 判定不可の所見は情報'
    Assert-Equal $true ($lkNg[0]['状況 (詳細な説明)'].Contains('判定に必要な情報が不足しているため判定できません') -and $lkNg[0]['状況 (詳細な説明)'].Contains('総合評価が良好でも、メモリリークがないとは言えません')) 'LK: 判定不可の理由と総合評価に含まれない旨'
    $lkStat = @($lkFind['lk-flat'] | Where-Object { $_['項目'] -eq 'GC の状況' })[0]['状況 (詳細な説明)']
    Assert-Equal $true $lkStat.Contains('ただし、メモリリーク (GC 直後のヒープ使用量の増加傾向) は、判定に必要な情報が不足しているため判定していません') "LK: 「大きな問題は見られません」に判定していない旨を添える ($lkStat)"
    Assert-Equal 0 @($lkFind['lk-none'] | Where-Object { $_['項目'] -like '*メモリリーク*' }).Count 'LK: 判定できて増加傾向がない場合は所見を出さない'
    $lkRs = @($lkFind['lk-restart'] | Where-Object { $_['項目'] -eq 'メモリリークの判定 (判定不可)' })[0]['状況 (詳細な説明)']
    Assert-Equal $true $lkRs.Contains('最後の JVM の再起動 (2026/12/03 08:30:00) 以降に GC 後のヒープ使用量の記録がない') "LK: 再起動後の記録がない理由 ($lkRs)"
    Assert-Equal $true (@($lkFind['lk-noheap'] | Where-Object { $_['項目'] -eq 'メモリリークの判定 (判定不可)' })[0]['状況 (詳細な説明)'].Contains('GC 後のヒープ使用量がないため判定できません')) 'LK: GC 後のヒープ使用量のない GC ログの理由'
    $lkIns = @{}
    foreach ($r in (Get-TableRows $lkRep['GC考察'])) { if ($r['観点'] -eq 'メモリリーク (GC 後ヒープの増加傾向)') { $lkIns[$r['ECS タスクID']] = $r['判定'] } }
    Assert-Equal '注意,評価不可,注意,良好,重大,評価不可,評価不可' ((@('lk-rise', 'lk-flat', 'lk-slow', 'lk-none', 'lk-leak', 'lk-noheap', 'lk-restart') | ForEach-Object { $lkIns[$_] }) -join ',') 'LK: GC考察のメモリリークの観点の判定'
    $lkChart = @{}
    $lkInTbl = $false
    foreach ($xr in $lkRep['GCグラフ'].row) {
        $byCol = @{}
        foreach ($cc in $xr.c) { $byCol[($cc.r -replace '\d+$')] = $cc.InnerText }
        if ($byCol['A'] -like '■ グラフ別の読み取り・評価一覧*') { $lkInTbl = $true; continue }
        if (-not $lkInTbl -or $byCol['A'] -eq 'No' -or $byCol['F'] -notlike 'ヒープ使用量*') { continue }
        $lkChart[($byCol['B'] -split ' / ')[-1]] = $byCol
    }
    Assert-Equal '注意' $lkChart['lk-rise']['I'] 'LK: GCグラフ (ヒープ使用量) の評価は増加の兆候で注意'
    Assert-Equal $true ($lkChart['lk-rise']['R'].Contains('判定に必要な情報が不足しているため判定できません') -and $lkChart['lk-rise']['R'].Contains('メモリリークの兆候の可能性があります')) 'LK: GCグラフの評価に判定できない旨と兆候'
    Assert-Equal $true $lkChart['lk-rise']['J'].Contains('区間数または期間が足りないため、メモリリークの判定には使わない暫定値です') 'LK: GCグラフの読み取りに暫定の回帰直線'
    Assert-Equal '良好' $lkChart['lk-flat']['I'] 'LK: 判定不可でもヒープ使用量のグラフ (生存データ量) の評価は変えない'
    Assert-Equal $true $lkChart['lk-flat']['R'].Contains('メモリリークの判定: 判定不可 (') "LK: GCグラフの評価に判定不可を明記 ($($lkChart['lk-flat']['R']))"
    Assert-Equal $false (($lkChart.Values | ForEach-Object { $_['J'] + $_['R'] }) -join '').Contains('8 点未満のため算出対象外') 'LK: 「2 時間以上・8 点未満」の誤記を出さない'
    $lkGcOv = Get-OverviewText $lkRep['サマリー'] 'GC'
    Assert-Equal $true $lkGcOv.Contains('メモリリーク (GC 後ヒープの増加傾向) の判定は、増加傾向あり 1 個、判定不可 (緩やかな増加の兆候あり) 2 個、判定不可 3 個です') "LK: サマリーにメモリリークの判定の内訳 ($lkGcOv)"
    Invoke-BothModes $lkZip 'LK C#/PS 一致 (メモリリークの判定)' @{ Section = @('core', 'gc') }
    # 対象期間 (既定はログの終了日の 0:00 から) の外に同じ JVM の稼働中の GC がある場合は、開始時刻を前にすると判定できる旨を案内する
    $lkWinZip = Join-Path $caseDir 'lk-win.zip'
    New-LogZip $lkWinZip @{ 'front/logs/api/mid/lk-win/gc.log' = ((& $lkLog ([datetime]'2026-12-02T22:00:00') 10 @(200, 201, 200, 201, 200, 201, 200, 201, 200, 201, 200, 201, 200, 201, 200, 201, 200, 201, 200)) -join "`n") + "`n" }
    $lkWinOut = Join-Path $caseDir 'lk-win.xlsx'
    [void](& $analyzer -ZipPath $lkWinZip -OutputPath $lkWinOut -Section gc)
    $lkWinRep = Read-Report $lkWinOut
    $lkWinFind = @((Get-TableRows $lkWinRep['GC所見']) | Where-Object { $_['項目'] -eq 'メモリリークの判定 (判定不可)' })
    Assert-Equal 1 $lkWinFind.Count 'LK: 対象期間 (00:00 以降の 1 時間) だけでは判定不可'
    Assert-Equal $true $lkWinFind[0]['推奨対応'].Contains('対象期間の開始時刻 (2026/12/03 00:00) より前の GC の記録 12 件は集計していません。開始時刻を前にすると') "LK: 開始時刻の変更の案内 ($($lkWinFind[0]['推奨対応']))"
    [void](& $analyzer -ZipPath $lkWinZip -OutputPath $lkWinOut -Section gc -AnalysisStart '2026-12-02 21:00')
    Assert-Equal '増加傾向なし' (Get-TableRows (Read-Report $lkWinOut)['GC分析'])[0]['メモリリークの判定'] 'LK: 開始時刻を前にすると判定できる (3 時間・平坦は増加傾向なし)'

    # 数値境界: 同じログから GC時系列・GC考察・ECS突合せの値を照合する。
    $numZip = Join-Path $caseDir 'numeric.zip'
    $numOut = Join-Path $caseDir 'numeric.xlsx'
    $numRules = Join-Path $caseDir 'numeric.json'
    [IO.File]::WriteAllText($numRules, '{"TargetExceedWarnPct":29,"PauseTargetMs":0.5,"MixedLiveMinPoints":1,"HeapResizeNoteCount":1.2}', [Text.Encoding]::UTF8)
    $numAccess = foreach ($minute in 0, 0, 0, 0, 6, 7, 30, 30, 30, 31, 31) {
        '10.0.0.1 - - [03/Dec/2026:00:{0:00}:10 +0900] "GET /x HTTP/1.1" {1} 10' -f $minute, $(if ($minute -eq 6) { 503 } else { 200 })
    }
    $numCpu = for ($i = 0; $i -lt 7; $i++) {
        # Real は秒単位に丸められる。49 ms は対象外、100 ms の 90% ちょうどは CPU 待ちに含めない。
        $prefix = '[2026-12-03T01:00:{0:00}.000+0900][info][gc] GC({0}) ' -f $i
        $prefix + 'Using 1 workers of 2 for evacuation'
        $prefix + 'Pause Young (Normal) (G1 Evacuation Pause) ' + $(if ($i -lt 3) { '49ms' } elseif ($i -lt 6) { '100ms' } else { '50ms' })
        $prefix + $(if ($i -ge 3 -and $i -lt 6) { 'User=0.09s Sys=0.00s Real=0.10s' } else { 'User=0.02s Sys=0.00s Real=0.05s' })
    }
    $numPct = for ($i = 0; $i -lt 100; $i++) {
        '[2026-12-03T02:{0:00}:{1:00}.000+0900][info][gc] GC({2}) Pause Young (Normal) {3}ms' -f [Math]::Floor($i / 60), ($i % 60), $i, $(if ($i -lt 29) { '0.501' } else { '0.500' })
    }
    # 1000 MB の 90% まで残り 720 MB、傾き 30 MB/時でちょうど 24 時間。
    $numTrend = 0..12 | ForEach-Object { 120 + 5 * $_ }
    New-LogZip $numZip ([ordered]@{
        'front/logs/api/mid/edge/access_log.log' = $numAccess -join "`n"
        'front/logs/swap/mid/old/access_log.log' = '10.0.0.1 - - [03/Dec/2026:03:01:00 +0900] "GET /x HTTP/1.1" 200 10'
        'front/logs/swap/mid/new/access_log.log' = '10.0.0.1 - - [03/Dec/2026:03:05:00 +0900] "GET /x HTTP/1.1" 200 10'
        'front/logs/api/mid/edge/gc.log' = @'
[2026-12-03T00:00:01.000+0900][info][gc] GC(0) Pause Young (Normal) 200M->100M(512M) 10ms
[2026-12-03T00:06:10.000+0900][info][gc] GC(1) Pause Young (Normal) 150M->90M(256M) 30ms
[2026-12-03T00:14:01.000+0900][info][gc] GC(2) Pause Young (Normal) 150M->80M(256M) 20ms
[2026-12-03T00:14:30.000+0900][info][gc] Using G1
[2026-12-03T00:28:30.000+0900][info][gc] GC(0) Pause Young (Normal) 80M->40M(128M) 5ms
'@
        'front/logs/api/mid/cpu/gc.log' = $numCpu -join "`n"
        'front/logs/api/mid/pct/gc.log' = $numPct -join "`n"
        'front/logs/api/mid/two/gc.log' = (& $lkLog $lkT0.AddSeconds(7) 10 $numTrend) -join "`n"
        'front/logs/api/mid/day/gc.log' = ((& $lkLog $lkT0 10 $numTrend) -join "`n").Replace('1024M', '1000M')
        'front/logs/api/mid/units/gc.log' = @'
CommandLine flags: -XX:+UseParallelGC -XX:MaxHeapSize=2g -XX:InitialHeapSize=512M
2026-12-03T03:00:00.000+0900: 1.000: [GC (Allocation Failure) 102400K->51200K(524288K), 0.0100000 secs]
2026-12-03T03:00:02.000+0900: 3.000: [GC (Allocation Failure) 102400K->51200K(1048576K), 0.0100000 secs]
'@
        # 単位の b 付き (-Xmx3gb / -Xms512mb / G1HeapRegionSize=4mb) と、同じファイルのリージョン数。
        # 使用後ヒープ 40 MB ÷ 使用リージョン 16 = 2.5 MB なので、推定は 2 MB になる。フラグの 4 MB を使うと Old 後は 12*4=48 MB、昇格は 8 MB。
        'front/logs/api/mid/flag/gc.log' = @'
[2026-12-03T05:00:00.000+0900][info][gc,init] CommandLine flags: -XX:+UseG1GC -Xmx3gb -Xms512mb -XX:G1HeapRegionSize=4mb
[2026-12-03T05:00:01.000+0900][info][gc] GC(1) Eden regions: 20->0
[2026-12-03T05:00:01.000+0900][info][gc] GC(1) Survivor regions: 0->4
[2026-12-03T05:00:01.000+0900][info][gc] GC(1) Old regions: 10->12
[2026-12-03T05:00:01.000+0900][info][gc] GC(1) Pause Young (Normal) (G1 Evacuation Pause) 80M->40M(512M) 10.000ms
'@
        'front/logs/api/mid/rewind/gc.log' = @'
[2026-12-03T04:00:01.000+0900][15.000s][info][gc] GC(0) Pause Young (Normal) 200M->100M(512M) 5ms
[2026-12-03T04:00:10.000+0900][10.000s][info][gc] GC(1) Pause Young (Normal) 300M->80M(512M) 5ms
[2026-12-03T04:00:11.000+0900][info][gc] Using G1
[2026-12-03T04:00:12.000+0900][1.000s][info][gc] GC(2) Pause Young (Normal) 150M->80M(512M) 5ms
'@
        'front/logs/api/mid/zero/gc.log' = @'
[2026-12-03T04:00:00.000+0900][info][gc] Using G1
[2026-12-03T04:00:01.000+0900][info][gc,phases] GC(0) Evacuate Collection Set: 0.0ms
[2026-12-03T04:00:01.000+0900][info][gc] GC(0) Pause Young (Normal) 0.000ms
[2026-12-03T04:00:02.000+0900][info][gc] GC(1) Pause Young (Mixed) 50M->20M(128M) 5.000ms
[2026-12-03T04:00:03.000+0900][info][gc] GC(2) Pause Young (Normal) 0.000ms
'@
    })
    $numParams = @{ Section = @('gc', 'task'); GcBucketMinutes = 7; TaskBucketMinutes = 7; GcRuleFile = $numRules }
    [void](& $analyzer -ZipPath $numZip -OutputPath $numOut @numParams)
    $numRep = Read-Report $numOut
    $numAn = @{}; $numIns = @{}
    foreach ($r in (Get-TableRows $numRep['GC分析'])) { $numAn[$r['ECS タスクID']] = $r }
    foreach ($r in (Get-TableRows $numRep['GC考察'])) { $numIns[$r['ECS タスクID'] + '/' + $r['観点']] = $r }
    $numSeries = @((Get-TableRows $numRep['GC時系列']) | Where-Object { $_['ECS タスクID'] -eq 'edge' })
    $numPeaks = @((Get-SheetRows $numRep['ECS突合せ']).ToArray() | Where-Object { $_['D'] -eq 'api' -and $_['E'] -like 'access_log*' -and $_['B'] -match '^[1-3]$' })
    Assert-Equal '00:00,00:07,00:14,00:21,00:28' (($numSeries | ForEach-Object { [datetime]::FromOADate([double]$_['開始時刻(7 分ごと)']).ToString('HH:mm') }) -join ',') 'GC時系列の 7 分区間は対象開始日の 0 時起点'
    Assert-Equal '2,30,5,1' (($numSeries[0]['GC 回数(停止)'], $numSeries[0]['停止時間P99 (ms)'], $numSeries[0]['access_logリクエスト数'], $numSeries[0]['access_log5xx']) -join ',') 'GC・パーセンタイル・5xx は同じ区間で集計'
    Assert-Equal '256' $numSeries[1]['ヒープ容量(MB)'] 'GC のない区間には縮小後の最終容量を引き継ぐ'
    Assert-Equal '' ([string]$numSeries[3]['ヒープ容量(MB)']) '同一区間内で再起動した JVM の以前の容量は引き継がない'
    Assert-Equal '4,2' (($numPeaks | ForEach-Object { $_['F'] }) -join ',') 'ピークの 30 分後は除き、31 分後は残す'
    Assert-Equal $true ([Math]::Abs([double]$numAn['two']['増加傾向(MB/時)'] - 30) -lt 1e-9) '最初と最後の区間の時刻差がちょうど 2 時間なら回帰を採用'
    Assert-Equal '重大 (増加傾向あり)' $numAn['day']['メモリリークの判定'] '最大ヒープの 90% にちょうど 24 時間で到達'
    Assert-Equal '2048' $numAn['units']['最大ヒープ(MB)'] 'MaxHeapSize の小文字 g を MB へ換算'
    Assert-Equal $true $numIns['units/ヒープの構成とサイジング']['根拠 (GC ログの数値)'].Contains('初期 512 MB') 'InitialHeapSize の単位 M'
    Assert-Equal '3072' $numAn['flag']['最大ヒープ(MB)'] '-Xmx3gb をバイトではなく 3 GiB として最大ヒープにする'
    Assert-Equal $true $numIns['flag/ヒープの構成とサイジング']['根拠 (GC ログの数値)'].Contains('初期 512 MB') '-Xms512mb を初期ヒープ 512 MB にする'
    $numFlagGc = @((Get-TableRows $numRep['GC一覧']) | Where-Object { $_['ECS タスクID'] -eq 'flag' -and $_['種別'] -eq 'Pause Young (Normal)' })
    Assert-Equal 1 $numFlagGc.Count 'フラグのリージョンサイズを使う GC が 1 件'
    Assert-Equal 48 ([double]$numFlagGc[0]['OldGC 後 (MB)']) 'G1HeapRegionSize=4mb で Old 12 リージョンは 48 MB (使用量からの推定 2 MB ではない)'
    Assert-Equal 8 ([double]$numFlagGc[0]['昇格量(MB)']) '昇格量は Old の増加 2 リージョン × 4 MB'
    Assert-Equal $true ([string]$numFlagGc[0]['備考']).Contains('リージョンサイズ 4') '備考のリージョンサイズはフラグの 4 MB'
    Assert-Equal '良好' $numIns['units/ヒープの構成とサイジング']['判定'] 'ヒープ変化 1 回はしきい値 1.2 回未満'
    Assert-Equal '警告' $numIns['pct/停止時間の分布と目標']['判定'] '目標超過 29/100 は 29% 以上'
    $numCpuRow = $numIns['cpu/GC の CPU 時間と並列度']
    Assert-Equal '良好' $numCpuRow['判定'] '50 ms 未満や CPU 時間が Real の 90% ちょうどの停止で誤警告しない'
    Assert-Equal $true $numCpuRow['根拠 (GC ログの数値)'].Contains('50 ms 以上の停止 4 回 (CPU 待ちの疑い 1 回)') '停止時間の境界と CPU 待ちの判定'
    Assert-Equal $true $numCpuRow['根拠 (GC ログの数値)'].Contains('平均 77.5% (記録あり 4/4 回)') '実ワーカー数で割った並列度の母集団'
    Assert-Equal $true $numIns['zero/種別ごとの停止時間']['考察'].Contains('倍率を算出できません') '平均 0 ms を分母にした架空の倍率を表示しない'
    Assert-Equal '評価不可' $numIns['zero/G1 のフェーズの内訳 (Young / Mixed GC)']['判定'] '停止時間の合計 0 ms でフェーズの割合は評価不可'
    Assert-Equal $true $numIns['pct/停止時間の分布と目標']['考察'].Contains('P99 は 0.501 ms で、目標 0.5 ms を超えています') '停止時間と目標の差を丸めで隠さない'
    Assert-Equal $true $numIns['pct/停止時間の分布と目標']['根拠 (GC ログの数値)'].Contains('目標 0.5 ms 超過 29 回') '小数のしきい値を整数に丸めず表示する'
    Assert-Equal '評価不可' $numIns['zero/Mixed GC 後のヒープの推移 (リークの指標)']['判定'] '最小点数の設定にかかわらず回帰不能なデータは評価不可'
    Assert-Equal '' ([string]$numAn['rewind']['割り当て速度平均 (MB/秒)']) '稼働時間が 5 秒巻き戻った場合は再起動をまたいで割り当て速度を求めない'
    Assert-Equal $true $numAn['rewind']['JVM の起動・再起動・停止'].Contains('再起動 2 回') '起動行に稼働時間がなくても次の GC を再度の巻き戻りにしない'
    $numSwap = @((Get-SheetRows $numRep['タスク負荷分散']).ToArray() | Where-Object { $_['D'] -eq 'swap' -and $_['E'] -like 'access_log*' })[0]
    Assert-Equal $true ($numSwap['B'] -like '判定不可*') '入れ替わりで同時に負荷を分けていないタスクは均等と判定しない'
    Invoke-BothModes $numZip '数値境界の C# と PowerShell の一致' $numParams

    # T09: 均等配分との比がちょうど 0.90 のタスクは「0.90 以下」でやや偏り (2 - 1.10 = 0.8999999999999999 の浮動小数点の誤差で外さない)
    $t09 = [ordered]@{}
    foreach ($t09Spec in @(@('taskA', 105), @('taskB', 105), @('taskC', 90))) {
        $t09Sb = [Text.StringBuilder]::new()
        for ($k = 0; $k -lt $t09Spec[1]; $k++) { [void]$t09Sb.AppendLine(('10.0.0.1 - - [03/Dec/2026:10:00:{0:00} +0900] "GET /api/x HTTP/1.1" 200 12' -f ($k % 60))) }
        $t09[('front/logs/api/mid/{0}/access_log.log' -f $t09Spec[0])] = $t09Sb.ToString()
    }
    $t09Zip = Join-Path $caseDir 't09.zip'
    New-LogZip $t09Zip $t09
    $t09Out = Join-Path $caseDir 't09.xlsx'
    [void](& $analyzer -ZipPath $t09Zip -OutputPath $t09Out -Section task)
    $t09Row = @((Get-SheetRows (Read-Report $t09Out)['タスク負荷分散']).ToArray() | Where-Object { $_['D'] -eq 'api' -and $_['E'] -like 'access_log*' })[0]
    Assert-Equal 'やや偏り,1.05,0.9' (($t09Row['B'], $t09Row['M'], $t09Row['N']) -join ',') 'T09: 均等配分との比の最小がちょうど 0.90 (90 ÷ 100) のサービスはやや偏り'

    # S1: 一覧の並べ替え (Get-TimeSortedRows。C# と PowerShell)。同時刻の行はファイル順・行番号順 (1 行マージ後・GC一覧は番号順)、時刻不明の行は末尾
    $s1Zip = Join-Path $caseDir 's1-ties.zip'
    New-LogZip $s1Zip ([ordered]@{
        'front/logs/api/app.log' = "2026-12-03 10:00:00,000 ERROR [app] (t) tie-a1`n2026-12-03 10:00:00,000 ERROR [app] (t) tie-a2`n2026-12-03 09:59:59,000 ERROR [app] (t) early-a3`n2026-12-03 10:00:00,000 DEBUG [sql] (t) SQL: select 1 from t where a = ?, 1`n2026-12-03 10:00:00,000 DEBUG [sql] (t) SQL: select 2 from t where a = ?, 2`n"
        'back/logs/api/app.log' = "2026-12-03 10:00:00,000 ERROR [app] (t) tie-b1`n2026-12-03 10:00:01,000 ERROR [app] (t) late-b2`n"
        'front/logs/api/mid/task1/server.log' = "2026-12-03 10:00:00,000 ERROR [stderr] (t1) java.lang.IllegalStateException: mw-1`n2026-12-03 10:00:00,000 ERROR [stderr] (t1)     at a.B.c(B.java:1)`n2026-12-03 10:00:00,000 ERROR [stderr] (t2) java.lang.IllegalArgumentException: mw-2`n"
        'front/logs/api/mid/task1/gc.log' = "[2026-12-03T10:00:00.000+0900][1.000s][info][gc] Using G1`n[2026-12-03T10:00:00.000+0900][1.000s][info][gc] GC(1) Pause Young (Normal) (G1 Evacuation Pause) 80M->64M(100M) 6.0ms`n[2026-12-03T10:00:00.000+0900][1.000s][info][gc] GC(2) Pause Young (Normal) (G1 Evacuation Pause) 70M->60M(100M) 7.0ms`n"
        'front/logs/esys/accesslog-10.0.0.1' = "<log><CA_ERRORFLG>1</CA_ERRORFLG></log>`n2026-12-03 10:00:00.000,<log><CA_ERRORFLG>0</CA_ERRORFLG></log>`n2026-12-03 10:00:00.000,<log><CA_ERRORFLG>1</CA_ERRORFLG></log>`n"
    })
    $s1Out = Join-Path $caseDir 's1-ties.xlsx'
    [void](& $analyzer -ZipPath $s1Zip -OutputPath $s1Out -Section all)
    $s1Rep = Read-Report $s1Out
    $s1Err = @((Get-TableRows $s1Rep['AP_エラー一覧']) | ForEach-Object { $_['エラーの内容 (メッセージ)'] })
    Assert-Equal 'early-a3,tie-a1,tie-a2,tie-b1,late-b2' ($s1Err -join ',') 'S1: AP_エラー一覧は時刻順、同時刻はファイル順・行番号順'
    $s1Gc = @((Get-TableRows $s1Rep['GC一覧']) | ForEach-Object { $_['GC ID'] })
    Assert-Equal '1,2' ((@($s1Gc | Where-Object { $_ }) ) -join ',') 'S1: GC一覧の同時刻の GC は記録順'
    Invoke-BothModes $s1Zip 'S1 C#/PS 一致 (同時刻・時刻不明の行の並び順)' @{ Section = 'all' }

    # S2: 1 行マージ後の MW_エラー一覧は、同時刻のまとまりを先頭の行番号順 (並べ替え用の番号) に並べる。
    # まとまりは登録 (確定) の順が先頭の行番号順と異なることがある: t1 のまとまり (1 行目) は開いたまま、t2 の 1 つ目のまとまり (3 行目) は
    # 同じスレッドの次の例外 (5 行目) で確定するため、登録順は B (3 行目) → A (1 行目) → C (5 行目) になる。
    # S1 は登録順と番号順が同じため、C# の番号順の並べ替え (Rows.TimeSorted の tieIndex) を検証できない。この入力で、C# 経路と PowerShell 経路の両方で確認する
    $s2Zip = Join-Path $caseDir 's2-merge-ties.zip'
    New-LogZip $s2Zip ([ordered]@{
        'front/logs/api/mid/task1/server.log' = (@(
            '2026-12-03 10:00:00,000 ERROR [stderr] (t1) java.lang.IllegalStateException: A-start',
            '2026-12-03 10:00:00,000 ERROR [stderr] (t1)     at a.A.m(A.java:1)',
            '2026-12-03 10:00:00,000 ERROR [stderr] (t2) java.lang.IllegalArgumentException: B-start',
            '2026-12-03 10:00:00,000 ERROR [stderr] (t2)     at b.B.m(B.java:2)',
            '2026-12-03 10:00:00,000 ERROR [stderr] (t2) java.lang.NullPointerException: C-start',
            '2026-12-03 10:00:00,000 ERROR [stderr] (t2)     at c.C.m(C.java:3)'
        ) -join "`n") + "`n"
    })
    $s2HadFastEnv = Test-Path Env:\LOGANALYSIS_DISABLE_FAST
    $s2PrevFastEnv = if ($s2HadFastEnv) { $env:LOGANALYSIS_DISABLE_FAST } else { $null }
    try {
        foreach ($s2Mode in 'cs', 'ps') {
            if ($s2Mode -eq 'ps') { $env:LOGANALYSIS_DISABLE_FAST = '1' } else { Remove-Item Env:\LOGANALYSIS_DISABLE_FAST -ErrorAction SilentlyContinue }
            $s2Out = Join-Path $caseDir ('s2-merge-ties-' + $s2Mode + '.xlsx')
            $s2Log = (& $analyzer -ZipPath $s2Zip -OutputPath $s2Out -Section core -Verbose 4>&1 6>&1 | Out-String -Width 4096)
            if ($s2Mode -eq 'ps') { Assert-Equal $true $s2Log.Contains('FastPath: disabled (') 'S2 (PS): PowerShell 経路で解析' }
            else { Assert-Equal $true $s2Log.Contains('FastPath: enabled (') 'S2 (C#): 高速化の処理 (C#) で解析' }
            $s2Rows = @((Get-TableRows (Read-Report $s2Out)['MW_エラー一覧(マージ後)']) | ForEach-Object { $_ })
            Assert-Equal '1,3,5' ((@($s2Rows | ForEach-Object { $_['行番号(開始)'] })) -join ',') ('S2 ({0}): MW_エラー一覧(マージ後) の同時刻のまとまりは先頭の行番号順' -f $s2Mode)
            Assert-Equal 'A-start,B-start,C-start' ((@($s2Rows | ForEach-Object { ([string]$_['エラーの内容 (先頭行)']) -replace '^.*: ', '' })) -join ',') ('S2 ({0}): MW_エラー一覧(マージ後) の同時刻のまとまりの並び (A → B → C)' -f $s2Mode)
        }
    }
    finally {
        if ($s2HadFastEnv) { $env:LOGANALYSIS_DISABLE_FAST = $s2PrevFastEnv }
        else { Remove-Item Env:\LOGANALYSIS_DISABLE_FAST -ErrorAction SilentlyContinue }
    }

    # G1: 画面の GC の詳細分析の設定 (停止時間の目標・GC停止上位の件数・判定ルールファイル) と、判定ルールファイルの読み取り (LogArchive.ps1 の Read-GcRuleFile)
    $g1Dir = Join-Path $caseDir 'g1'
    [void][IO.Directory]::CreateDirectory($g1Dir)
    $g1Rules = Get-GcDefaultRules
    Assert-Equal 25 $g1Rules.Count 'G1: 判定ルールの項目数 (25)'
    Assert-Equal 25 $GcRuleComments.Count 'G1: 判定ルールの項目の説明の数 (25)'
    Assert-Equal 200 $g1Rules['PauseTargetMs'] 'G1: PauseTargetMs の既定値'
    $g1Tmpl = Join-Path $g1Dir 'gc-rules.json'
    Write-GcRuleTemplate $g1Tmpl
    $g1TmplText = [IO.File]::ReadAllText($g1Tmpl, [Text.Encoding]::UTF8)
    $g1TmplLoad = Read-GcRuleFile $g1Tmpl
    Assert-Equal '' $g1TmplLoad.Error 'G1: ひな形を判定ルールファイルとして読み込める'
    Assert-Equal 25 $g1TmplLoad.Applied.Count 'G1: ひな形にすべての項目がある'
    $g1Same = $true
    foreach ($k in $g1Rules.Keys) { if ([double]$g1TmplLoad.Rules[$k] -ne [double]$g1Rules[$k]) { $g1Same = $false } }
    Assert-Equal $true $g1Same 'G1: ひな形の値は既定値と同じ'
    Assert-Equal $false ($g1TmplText.Contains("`r")) 'G1: ひな形は LF'
    $g1Bad = Join-Path $g1Dir 'bad.json'
    [IO.File]::WriteAllText($g1Bad, '{ "TtspNoteMs": 50, "NoSuch": 1, "P99WarnMs": -1 }', [Text.Encoding]::UTF8)
    Assert-Equal 'P99WarnMs の値 (-1) は 0 以上の数値で指定してください' (Read-GcRuleFile $g1Bad).Error 'G1: 負の値はエラー'
    [IO.File]::WriteAllText($g1Bad, '{ "TtspNoteMs": "abc" }', [Text.Encoding]::UTF8)
    Assert-Equal $true (Read-GcRuleFile $g1Bad).Error.Contains('TtspNoteMs の値 (abc) は 0 以上の数値') 'G1: 数値以外の値はエラー'
    [IO.File]::WriteAllText($g1Bad, '{ "TtspNoteMs": true }', [Text.Encoding]::UTF8)
    Assert-Equal $true (Read-GcRuleFile $g1Bad).Error.Contains('は 0 以上の数値で指定してください') 'G1: true / false はエラー'
    # PauseTargetMs の 0 は「自動」ではなく目標 0 ms (すべての停止が目標超過) になるため、0 より大きい値に限る (自動は項目を削除する)
    [IO.File]::WriteAllText($g1Bad, '{ "PauseTargetMs": 0 }', [Text.Encoding]::UTF8)
    Assert-Equal 'PauseTargetMs の値 (0) は 0 より大きい数値 (ms) で指定してください (自動にする場合は項目を削除してください)' (Read-GcRuleFile $g1Bad).Error 'G1: PauseTargetMs の 0 はエラー'
    [IO.File]::WriteAllText($g1Bad, '{ "PauseTargetMs": 0.5, "TtspNoteMs": 0 }', [Text.Encoding]::UTF8)
    Assert-Equal '' (Read-GcRuleFile $g1Bad).Error 'G1: PauseTargetMs の正の値・ほかの項目の 0 は使用できる'
    [IO.File]::WriteAllText($g1Bad, '{ broken', [Text.Encoding]::UTF8)
    Assert-Equal $true (Read-GcRuleFile $g1Bad).Error.StartsWith('JSON を読み取れません') 'G1: JSON の形式の誤りはエラー'
    [IO.File]::WriteAllText($g1Bad, '[1]', [Text.Encoding]::UTF8)
    Assert-Equal $true (Read-GcRuleFile $g1Bad).Error.Contains('形式の JSON で指定してください') 'G1: 配列はエラー'
    [IO.File]::WriteAllText($g1Bad, '[{"PauseTargetMs":50}]', [Text.Encoding]::UTF8)
    Assert-Equal $true (Read-GcRuleFile $g1Bad).Error.Contains('形式の JSON で指定してください') 'G1: オブジェクト 1 件だけの配列もエラー'
    Assert-Equal $true (Read-GcRuleFile (Join-Path $g1Dir 'none.json')).Error.StartsWith('ファイルが見つかりません') 'G1: ないファイルはエラー'
    Assert-Equal $true (Read-GcRuleFile $g1Dir).Error.StartsWith('ファイルではなくフォルダーが指定されています') 'G1: フォルダーはエラー'
    $g1Unk = Join-Path $g1Dir 'unknown.json'
    [IO.File]::WriteAllText($g1Unk, '{ "TtspNoteMs": 50, "NoSuch": 1 }', [Text.Encoding]::UTF8)
    $g1UnkLoad = Read-GcRuleFile $g1Unk
    Assert-Equal ',50,NoSuch' ((@($g1UnkLoad.Error) + @([string]$g1UnkLoad.Rules['TtspNoteMs']) + @($g1UnkLoad.Unknown -join ',')) -join ',') 'G1: 不明な項目は Unknown に入れて無視し、既知の項目は反映'
    Push-Location $g1Dir
    try { Assert-Equal '' (Read-GcRuleFile 'unknown.json').Error 'G1: 相対パスは PowerShell の現在の場所が基準' }
    finally { Pop-Location }

    # G1: 画面 (WinForms)。Linux では GUI を読み込まないため、Windows でのみ実行する
    if ([System.Environment]::OSVersion.Platform -eq [System.PlatformID]::Win32NT) {
        . ([scriptblock]::Create($guiDefs))
        $g1Form = New-MainForm $secZip
        try {
            $g1Form.CreateControl()
            $cfgDialog = New-ReportDialog $null
            try {
                $cfgDialog.CreateControl()
                $cfgDialog.PerformLayout()
                $cfgInputs = $cfgDialog.Tag.Inputs
                $cpuBox = ($cfgInputs | Where-Object { $_.Key -eq 'CpuUnits' })[0].Box
                Assert-Equal '8 vCPU' $cpuBox.Tag.Text 'GUI タスク CPU の換算'
                $cpuBox.Text = '2048'
                Assert-Equal '2 vCPU' $cpuBox.Tag.Text 'GUI タスク CPU の換算を再計算'
                $cfgField = ($cfgInputs | Where-Object { $_.Box.AccessibleName -eq 'inter-api back  CPU (vCPU)' }).Box
                Assert-Equal '0.996' $cfgField.Text 'GUI のバックコンテナの初期 vCPU'
                $cfgField.Text = '1.5'
                ($cfgInputs | Where-Object { $_.Key -eq 'Placement' }).Box.Text = 'テスト用の配置戦略'
                $cfgEdited = Get-ReportDialogConfiguration $cfgDialog
                Assert-Equal 1.5 $cfgEdited.Services['inter-api'].back.VCpu 'GUI 変更値を使用'
                Assert-Equal 0.996 $cfgEdited.Services['inter-api'].front.VCpu '他コンテナは独立'
                Assert-Equal 'テスト用の配置戦略' $cfgEdited.Placement 'GUI 共通設定を使用'
                $cfgField.Text = 'abc'
                Assert-Fails { Get-ReportDialogConfiguration $cfgDialog } '正の数値'
                Assert-Equal 1.5 $cfgEdited.Services['inter-api'].back.VCpu '入力エラーで確定済みの設定を変更しない'
            }
            finally { $cfgDialog.Dispose() }
            Assert-Equal $true ($script:Ui.GcSettingsPanel.Enabled) 'G1: 既定 (GC 分析あり) では GC の設定が有効'
            Assert-Equal '0,20,' ((@([string][int]$script:Ui.GcPauseTarget.Value) + @([string][int]$script:Ui.GcTopPauses.Value) + @($script:Ui.GcRuleBox.Text)) -join ',') 'G1: GC の設定の既定値 (目標 0・上位 20・ルールなし)'
            $script:Ui.SectionChecks['gc'].Checked = $false
            Update-TargetCount
            Assert-Equal $false ($script:Ui.GcSettingsPanel.Enabled) 'G1: GC 分析を外すと GC の設定が無効'
            $script:Ui.GcPauseTarget.Value = 300
            Assert-Equal $false ((Get-RunRequest).GcSelected) 'G1: GC 分析を外した場合は GC の設定を使わない'
            $script:Ui.SectionChecks['gc'].Checked = $true
            Update-TargetCount
            $g1Req = Get-RunRequest
            Assert-Equal 'True,300' ((@([string]$g1Req.GcSelected) + @([string]$g1Req.GcPauseTargetMs)) -join ',') 'G1: 停止時間の目標が Get-RunRequest に反映'
            $script:Ui.GcRuleBox.Text = '"' + $g1Bad + '"'
            $g1Msgs = [System.Collections.Generic.List[string]]::new()
            $g1OrigShow = ${function:Show-Message}
            function Show-Message { param([string]$Text, $Icon = $null) $g1Msgs.Add($Text) }
            try { $g1ReqBad = Get-RunRequest } finally { Set-Item -Path function:Show-Message -Value $g1OrigShow }
            Assert-Equal $true ($null -eq $g1ReqBad -and $g1Msgs.Count -eq 1 -and $g1Msgs[0].Contains('判定ルールファイルを使用できません')) 'G1: 不正な判定ルールファイルでは実行しない (引用符付きのパスも判定)'
            $script:Ui.GcRuleBox.Text = $g1Tmpl
            Assert-Equal $g1Tmpl (Get-RunRequest).GcRuleFile 'G1: 判定ルールファイルが Get-RunRequest に反映'
        }
        finally { $g1Form.Dispose() }
    }
    else { Write-Host 'G1: 画面の確認は Windows でのみ実行 (Linux)' }

    # 警告の内容 (メッセージ) は分析・一覧に全文を出す。8,000 文字を超えても「…(省略)」を付けない。エラーは従来どおり切り詰める。
    $warnFull = 'MWWARN-START-' + ('W' * 9000) + '-MWWARN-END'
    $apWarnFull = 'APWARN-START-' + ('A' * 1500) + '-APWARN-END'
    $errFull = 'ERR-START-' + ('E' * 1500) + '-ERR-END'
    $boundary = '境' * 32767
    $wide = ('続' * 32766) + [char]::ConvertFromUtf32(0x1F4CC) + ('行' * 33000) + '末尾'
    $multiline = '先頭' + ("`n警告の続き" * 25) + "`n最終行"
    $msgZip = Join-Path $caseDir 'warn-full.zip'
    New-LogZip $msgZip @{
        'front/logs/api/app.log' = "2026-12-03 10:00:00,000 WARN [app] (t) $apWarnFull`n2026-12-03 10:00:01,000 WARN [app] (t) $boundary`n"
        'front/logs/api/other.log' = '{"level":"WARN","timestamp":"2026-12-03T10:00:03.000","message":"JSON先頭\nJSON末尾","stack_trace":"別の項目"}'
        'front/logs/api/mid/task/server.log' = "2026-12-03 10:00:00,000 WARN [org.jboss] (t) $warnFull`n2026-12-03 10:00:01,000 ERROR [org.jboss] (t) $errFull`n2026-12-03 10:00:02,000 WARN [org.jboss] (t) $wide`n2026-12-03 10:00:03,000 WARN [org.jboss] (t) $multiline`n"
    }
    $msgPrevFast = $env:LOGANALYSIS_DISABLE_FAST
    $msgHadFast = Test-Path Env:\LOGANALYSIS_DISABLE_FAST
    try {
        foreach ($msgMode in @('fast', 'ps')) {
            if ($msgMode -eq 'ps') { $env:LOGANALYSIS_DISABLE_FAST = '1' }
            else { Remove-Item Env:\LOGANALYSIS_DISABLE_FAST -ErrorAction SilentlyContinue }
            $msgOut = Join-Path $caseDir "warn-full-$msgMode.xlsx"
            $msgWork = Join-Path $caseDir "warn-full-$msgMode-work"
            [void](& $analyzer -ZipPath $msgZip -OutputPath $msgOut -WorkPath $msgWork -Section core -WarningAction SilentlyContinue)
            $msgSheets = Read-Report $msgOut
            Assert-Equal $true (Get-CellText $msgSheets['MW_警告一覧'] 'A3').Contains('続き 2') '長文警告の続き列を案内'
            Assert-Equal $warnFull (Get-TableRow $msgSheets['MW_警告分析'])['警告の内容 (代表メッセージ)'] "警告全文 ($msgMode): MW_警告分析"
            Assert-Equal $warnFull (Get-TableRow $msgSheets['MW_警告一覧'])['警告の内容 (メッセージ)'] "警告全文 ($msgMode): MW_警告一覧"
            Assert-Equal $apWarnFull (Get-TableRow $msgSheets['AP_警告分析'])['警告の内容 (代表メッセージ)'] "警告全文 ($msgMode): AP_警告分析"
            Assert-Equal $apWarnFull (Get-TableRow $msgSheets['AP_警告一覧'])['警告の内容 (メッセージ)'] "警告全文 ($msgMode): AP_警告一覧"
            foreach ($kind in '分析', '一覧') {
                $header = if ($kind -eq '分析') { '警告の内容 (代表メッセージ)' } else { '警告の内容 (メッセージ)' }
                $record = Get-TableRow $msgSheets["MW_警告$kind"] 6
                $joined = $record[$header] + $record['警告の内容 (続き 2)'] + $record['警告の内容 (続き 3)']
                Assert-Equal $wide.Length $joined.Length "Excel 上限を超える警告の長さ ($msgMode / $kind)"
                Assert-Equal $wide $joined "サロゲートペアをまたぐ警告 ($msgMode / $kind)"
                Assert-Equal $multiline (Get-TableRow $msgSheets["MW_警告$kind"] 7)[$header] "複数行警告 ($msgMode / $kind)"
                Assert-Equal $boundary (Get-TableRow $msgSheets["AP_警告$kind"] 6)[$header] "上限ちょうど ($msgMode / $kind)"
                Assert-Equal "JSON先頭`nJSON末尾" (Get-TableRow $msgSheets["AP_警告$kind"] 7)[$header] "JSON の message 全体 ($msgMode / $kind)"
            }
            $msgErrAn = (Get-TableRow $msgSheets['MW_エラー分析(マージ後)'])['エラーの内容 (代表メッセージ: スタックトレースの先頭行)']
            $msgErrList = (Get-TableRow $msgSheets['MW_エラー一覧(マージ後)'])['エラーの内容 (先頭行)']
            Assert-Equal $true ($msgErrAn.EndsWith('…(省略)') -and -not $msgErrAn.Contains('-ERR-END')) "エラーは分析で切り詰める ($msgMode)"
            Assert-Equal $true ($msgErrList.EndsWith('…(省略)') -and -not $msgErrList.Contains('-ERR-END')) "エラーは一覧で切り詰める ($msgMode)"
        }
    }
    finally {
        if ($msgHadFast) { $env:LOGANALYSIS_DISABLE_FAST = $msgPrevFast }
        else { Remove-Item Env:\LOGANALYSIS_DISABLE_FAST -ErrorAction SilentlyContinue }
    }

    # 複数行の警告: 1 行目が同じなら続きの行が違っても同じ種類にまとめ (全文を本文にする前と同じ)、本文の末尾の空行は含めない。
    # JSON の message の前後の空白も除く。警告の続きの行に「例外が発生しました」がありエラーに変わった場合は、エラーの保持行数に戻す
    $grpZip = Join-Path $caseDir 'warn-group.zip'
    $grpErrCont = (1..30 | ForEach-Object { "続き$_" }) -join "`n"
    New-LogZip $grpZip @{
        'front/logs/api/mid/task/server.log' = "2026-12-03 10:00:00,000 WARN [org.jboss] (t) 同じ先頭行 1`n詳細 A`n`n2026-12-03 10:00:01,000 WARN [org.jboss] (t) 同じ先頭行 2`n詳細 B`n   `n2026-12-03 10:00:02,000 INFO [org.jboss] (t) end`n"
        'front/logs/api/app.log' = "2026-12-03 10:00:00,000 WARN [app] (t) 警告から変わるエラー`n$grpErrCont`n例外が発生しました`n後続1`n後続2`n2026-12-03 10:00:05,000 INFO [app] (t) end`n"
        'front/logs/api/json.log' = '{"level":"WARN","timestamp":"2026-12-03T10:00:03.000","message":"  JSON の警告\n  2 行目\n\n"}'
    }
    $grpOut = Join-Path $caseDir 'warn-group.xlsx'
    [void](& $analyzer -ZipPath $grpZip -OutputPath $grpOut -WorkPath (Join-Path $caseDir 'warn-group-work') -Section core -WarningAction SilentlyContinue)
    $grpSheets = Read-Report $grpOut
    $grpAn = Get-TableRows $grpSheets['MW_警告分析']
    Assert-Equal 1 $grpAn.Count '複数行警告: 1 行目が同じ警告は 1 種類'
    Assert-Equal '2' $grpAn[0]['件数'] '複数行警告: 件数'
    Assert-Equal "同じ先頭行 1`n詳細 A" $grpAn[0]['警告の内容 (代表メッセージ)'] '複数行警告: 代表メッセージは最初の警告の全文 (末尾の空行を除く)'
    $grpList = Get-TableRows $grpSheets['MW_警告一覧']
    Assert-Equal "同じ先頭行 2`n詳細 B" $grpList[1]['警告の内容 (メッセージ)'] '複数行警告: 一覧は発生ごとの全文 (末尾の空白行を除く)'
    $grpJson = Get-TableRows $grpSheets['AP_警告一覧']
    Assert-Equal "JSON の警告`n  2 行目" $grpJson[0]['警告の内容 (メッセージ)'] 'JSON の警告: message の前後の空白・空行を除く'
    $grpErr = Get-TableRows $grpSheets['AP_エラー一覧']
    Assert-Equal 1 $grpErr.Count '警告の続きの行の「例外が発生しました」でエラーにする'
    Assert-Equal '警告から変わるエラー' $grpErr[0]['エラーの内容 (メッセージ)'] '警告から変わったエラーの本文は 1 行目'
    $grpErrDetail = $grpErr[0]['詳細 (スタックトレース抜粋)※全文はセルを選択して確認']
    Assert-Equal $true $grpErrDetail.Contains('例外が発生しました') 'エラーに変えた行は保持行数を超えても残す'
    Assert-Equal $false $grpErrDetail.Contains('後続1') 'エラーに変えた後は、警告の本文として上限なしに行を集めない'

    # レポートの前提。サービス別・コンテナ別の補完、GC ログの優先、再開後の変更反映。
    $cfgZip = Join-Path $caseDir 'report-config.zip'
    $cfgPrefix = '[2026-12-02T10:00:00.000+0900][0.000s][info][gc,init] '
    $cfgPause = '[2026-12-02T10:00:06.000+0900][6.000s][info][gc] GC(0) Pause Young (Normal) (G1 Evacuation Pause) 512M->256M(1024M) 8.0ms'
    New-LogZip $cfgZip ([ordered]@{
        'front/logs/intra-api/mid/a/gc.log' = $cfgPause
        'back/logs/intra-api/mid/b/gc.log' = ("{0}Version: 17.0.10`n{0}CPUs: 8 total, 2 available`n{0}Memory: 4096M`n{0}Heap Initial Capacity: 512M`n{0}Heap Max Capacity: 2048M`n{0}Parallel Workers: 3`n{1}" -f $cfgPrefix, $cfgPause)
        'front/logs/sf-api/mid/c/gc.log' = ("{0}Heap Initial Capacity: 256M`n{1}" -f $cfgPrefix, $cfgPause)
        'back/logs/inter-api/mid/d/gc.log' = $cfgPause
        'front/logs/intra-web/mid/e/gc.log' = $cfgPause
        'front/logs/other/mid/f/gc.log' = $cfgPause
        'front/logs/intra-web/mid/startonly/gc.log' = ($cfgPrefix + 'Version: 21.0.1')
        'back/logs/intra-web/mid/g/gc.log' = $cfgPause.Replace('1024M', '6144M')
        'front/logs/intra-api/mid/a/server.log' = '2026-12-02 10:00:01,000 WARN [app] (t) JDBCConnectionException'
        'front/logs/intra-api/mid/a/access_log.log' = '192.0.2.1 - - [02/Dec/2026:10:00:07 +0900] "GET /api HTTP/1.1" 200 100 "-" "JMeter"'
    })
    $cfgParams = @{ ZipPath = $cfgZip; WorkPath = (Join-Path $caseDir 'config-work'); OutputPath = $report; Section = 'all'; KeepWork = $true }
    [void](& $analyzer @cfgParams)
    $cfgSheets = Read-Report $report
    $cfgJvm = @{}
    foreach ($rec in (Get-TableRows $cfgSheets['GC分析'])) { $cfgJvm[$rec['ECS タスクID']] = $rec }
    foreach ($id in 'a', 'c') { Assert-Equal '5460' $cfgJvm[$id]['最大ヒープ(MB)'] "INIT/MAX 5460m ($id)" }
    foreach ($id in 'd', 'e') { Assert-Equal '4096' $cfgJvm[$id]['最大ヒープ(MB)'] "INIT/MAX 4096m ($id)" }
    Assert-Equal '構成前提' $cfgJvm.a['最大ヒープの確認'] '構成からの補完を明記'
    Assert-Equal '2048' $cfgJvm.b['最大ヒープ(MB)'] 'ログの MAX 優先'
    Assert-Equal '17.0.10' $cfgJvm.b['Java バージョン'] 'ログの Java 優先'
    Assert-Equal '8 total, 2 available' $cfgJvm.b['CPU'] 'ログの CPU 優先'
    Assert-Equal '1024' $cfgJvm.f['最大ヒープ(MB)'] '対象外サービスは従来の推定'
    Assert-Equal '6144' $cfgJvm.g['最大ヒープ(MB)'] '構成の MAX を超える実測容量を優先'
    $cfgHeap = @{}
    foreach ($rec in (Get-TableRows $cfgSheets['GC考察'])) {
        if ($rec['観点'] -eq 'ヒープの構成とサイジング') { $cfgHeap[$rec['ECS タスクID']] = $rec }
    }
    Assert-Equal '評価不可' $cfgHeap.startonly['判定'] '起動情報だけで測定記録がない場合に構成前提だけで良好としない'
    Assert-Equal '注意' $cfgHeap.b['判定'] 'CPU 判定はログの利用可能 CPU 数を優先'
    Assert-Equal $true $cfgHeap.b['根拠 (GC ログの数値)'].Contains('4,096 MiB (GC ログ)') 'ログのメモリ優先'
    Assert-Equal $true $cfgHeap.c['根拠 (GC ログの数値)'].Contains('初期 256 MB') 'MAX 欠落時にも INIT はログを優先'
    foreach ($part in 'ラウンドロビン', 'AZ タスクバランシング', '8,192 ユニット (8 vCPU)', '16,384 MiB (16 GiB)', '3.711 vCPU', '0.996 vCPU', 'Red Hat build of OpenJDK 21', '-XX:MaxRAMPercentage は使用しない', '同じ Proxy エンドポイント', 'MySQL 8.4.7', 'ap-northeast-1', 'ライター (AZ3)', 'ap-northeast-3') {
        Assert-Equal $true $cfgSheets['サマリー'].InnerText.Contains($part) "サマリーの既定値 $part"
    }
    $edited = New-ReportConfiguration
    $edited.Services['intra-api'].front.InitMiB = 512
    $edited.Services['intra-api'].front.MaxMiB = 1024
    $edited.Services['intra-api'].front.VCpu = 1.25
    $edited.Services['intra-api'].CpuUnits = 6144
    $edited.Algorithm = '別の分配方式'
    $edited.Proxy = 'DB ごとに別のエンドポイント'
    $edited.Secondary = '別リージョン'
    [void](& $analyzer @cfgParams -ReportConfiguration $edited)
    $cfgSheets = Read-Report $report
    foreach ($sheetName in 'サマリー', 'タスク負荷分散', 'タスク負荷グラフ', 'ECS突合せ', 'MWアクセス集計') {
        Assert-Equal $true $cfgSheets[$sheetName].InnerText.Contains($edited.Algorithm) "変更した分配方式 ($sheetName)"
    }
    foreach ($sheetName in 'サマリー', 'MW_警告分析', 'MW_警告一覧', 'SQL集計', 'SQL一覧') {
        Assert-Equal $true $cfgSheets[$sheetName].InnerText.Contains($edited.Proxy) "変更した Proxy ($sheetName)"
        Assert-Equal $true $cfgSheets[$sheetName].InnerText.Contains($edited.Secondary) "変更した DB 構成 ($sheetName)"
    }
    Assert-Equal $true $cfgSheets['ECS突合せ'].InnerText.Contains('6,144 ユニット (6 vCPU)') '変更したタスク CPU'
    Assert-Equal $true $cfgSheets['GC考察'].InnerText.Contains('1.25 vCPU') '変更したコンテナ vCPU'
    $cfgRow = (Get-TableRows $cfgSheets['GC一覧']) | Where-Object { $_['ECS タスクID'] -eq 'a' }
    Assert-Equal '50' $cfgRow['使用率(GC 前, %)'] '再開時にも変更後の MAX を分母として計算'
    Assert-Equal $true $cfgSheets['GC所見'].InnerText.Contains('最大ヒープ 1,024 MB (構成前提)') 'GC 所見の補完元'
    # 解析条件・総合評価の文に、書式の置換漏れ ({0:N0} など) が残らないこと (タスク負荷分散の解析条件で -f の優先順位により置換されていなかった)
    $cfgSummaryText = $cfgSheets['サマリー'].InnerText
    Assert-Equal '' ([regex]::Match($cfgSummaryText, '\{\d+(?::[^{}]*)?\}').Value) 'サマリーに書式の置換漏れがない'
    Assert-Equal $true $cfgSummaryText.Contains('tracelog 0 ファイル (ファイル名の IP アドレスをタスクとし') 'タスク負荷分散の解析条件に件数を表示'
    Assert-Equal $true $cfgSummaryText.Contains('振り分け方式がラウンドロビンではないため') 'ラウンドロビン以外は均等配分との比較を参考値と明記'
    Assert-Equal $true $cfgSheets['GCグラフ'].InnerText.Contains('1,024 MB (構成前提)') 'GC グラフの補完元'
    $edited.Services['intra-api'].front.MaxMiB = 256
    Assert-Fails { Resolve-ReportConfiguration $edited } 'INIT は MAX 以下'
    $edited.Services['intra-api'].front.MaxMiB = 0
    Assert-Fails { Resolve-ReportConfiguration $edited } '正の整数'
    $edited.Proxy = ' '
    Assert-Fails { Resolve-ReportConfiguration $edited } 'RDS Proxy'

    # ------------------------------------------------------------------
    # 数値境界 (IEEE-754)・64 bit 精度・GC/タスク整合・XML 安全性の回帰検証
    # ------------------------------------------------------------------
    # 1. Measure-ListRows: FlagDensity を公開し、既読・未読混在時のフォールバック比率が密度比と一致すること
    $fdStats = Measure-ListRows @(
        [pscustomobject]@{ Rows = [long]10; FlagRows = [long]10; ReadBytes = [long]100; Size = 100.0; Eof = $true },
        [pscustomobject]@{ Rows = [long]100; FlagRows = [long]20; ReadBytes = [long]100; Size = 1000.0; Eof = $false }
    )
    Assert-Equal $true ([Math]::Abs($fdStats.FlagDensity - 0.2) -lt 1e-12) 'Measure-ListRows: FlagDensity は部分読込の異常行密度 0.2'
    Assert-Equal $true ([Math]::Abs(($fdStats.FlagDensity / $fdStats.Density) - 0.2) -lt 1e-12) 'Measure-ListRows: 密度比 FlagDensity/Density は 0.2 (既読の全数に歪められない)'

    # 2. GC 数値境界・フォーマット・論理性・精度の一括検証
    $auditGcZip = Join-Path $caseDir 'audit-gc.zip'
    # tp95: 150.3ms × 300 回 / 901,800ms = ちょうど 95.00% (IEEE-754 で 94.999999999999986 になり誤警告しない)
    $tp95Lines = [System.Text.StringBuilder]::new()
    [void]$tp95Lines.AppendLine('[2026-12-03T10:00:00.000+0900][0.000s][info][gc] Using G1')
    for ($i = 0; $i -lt 300; $i++) {
        $msOff = if ($i -lt 299) { $i * 3000 } else { 901800 }
        $dt = ([datetime]'2026-12-03 10:00:00').AddMilliseconds($msOff)
        [void]$tp95Lines.AppendLine(('[{0}+0900][{1:F3}s][info][gc] GC({2}) Pause Young (Normal) (G1 Evacuation Pause) 50M->20M(100M) 150.3ms' -f $dt.ToString('yyyy-MM-ddTHH:mm:ss.fff'), ($msOff / 1000.0), $i))
    }
    # cpu30: 20 回 × (User=0.10, Sys=0.03) -> Sys/User = 0.29999999999999993 (数学上ちょうど 0.30)
    $cpu30Lines = [System.Text.StringBuilder]::new()
    [void]$cpu30Lines.AppendLine('[2026-12-03T10:00:00.000+0900][0.000s][info][gc] Using G1')
    for ($i = 0; $i -lt 20; $i++) {
        $dt = ([datetime]'2026-12-03 10:00:01').AddSeconds($i)
        [void]$cpu30Lines.AppendLine(('[{0}+0900][{1}.000s][info][gc] GC({2}) Pause Young (Normal) (G1 Evacuation Pause) 50M->20M(100M) 10.0ms' -f $dt.ToString('yyyy-MM-ddTHH:mm:ss.fff'), ($i + 1), $i))
        [void]$cpu30Lines.AppendLine(('[{0}+0900][{1}.010s][info][gc,cpu] GC({2}) User=0.10s Sys=0.03s Real=0.10s' -f $dt.ToString('yyyy-MM-ddTHH:mm:ss.fff'), ($i + 1), $i))
    }
    # cpu10: 10 回 × (User=0.07, Sys=0.03) -> User+Sys = 0.9999999999999999 (数学上ちょうど 1.00)
    $cpu10Lines = [System.Text.StringBuilder]::new()
    [void]$cpu10Lines.AppendLine('[2026-12-03T10:00:00.000+0900][0.000s][info][gc] Using G1')
    for ($i = 0; $i -lt 10; $i++) {
        $dt = ([datetime]'2026-12-03 10:00:01').AddSeconds($i)
        [void]$cpu10Lines.AppendLine(('[{0}+0900][{1}.000s][info][gc] GC({2}) Pause Young (Normal) (G1 Evacuation Pause) 50M->20M(100M) 10.0ms' -f $dt.ToString('yyyy-MM-ddTHH:mm:ss.fff'), ($i + 1), $i))
        [void]$cpu10Lines.AppendLine(('[{0}+0900][{1}.010s][info][gc,cpu] GC({2}) User=0.07s Sys=0.03s Real=0.05s' -f $dt.ToString('yyyy-MM-ddTHH:mm:ss.fff'), ($i + 1), $i))
    }
    # meta12: JDK 11 形式 (コミット値なし -> MetaCMax=NaN) で 160 MB -> 192 MB (+32 MB, 1.2x)
    $meta12Log = @(
        '[2026-12-03T10:00:00.000+0900][0.000s][info][gc] Using G1'
        '[2026-12-03T10:00:01.000+0900][1.000s][info][gc,metaspace] GC(0) Metaspace: 163840K->163840K(262144K)'
        '[2026-12-03T10:00:01.010+0900][1.010s][info][gc] GC(0) Pause Young (Normal) (G1 Evacuation Pause) 50M->20M(100M) 10.0ms'
        '[2026-12-03T10:05:01.000+0900][301.000s][info][gc,metaspace] GC(1) Metaspace: 196608K->196608K(262144K)'
        '[2026-12-03T10:05:01.010+0900][301.010s][info][gc] GC(1) Pause Young (Normal) (G1 Evacuation Pause) 50M->20M(100M) 10.0ms'
    ) -join "`n"
    # corr3x: 高負荷 3/1000 (0.30%) vs その他 1/1000 (0.10%) -> ちょうど 3.0 倍 (oRate*3.0=0.30000000000000004 を回避) + HumMax なし (- MB 回避)
    $corr3xGc = @(
        '[2026-12-03T10:00:00.000+0900][0.000s][info][gc] Using G1'
        '[2026-12-03T10:01:00.000+0900][60.000s][info][gc] GC(0) Pause Young (Normal) (G1 Evacuation Pause) 50M->20M(100M) 500.0ms'
        '[2026-12-03T10:11:00.000+0900][660.000s][info][gc] GC(1) Pause Young (Normal) (G1 Evacuation Pause) 50M->20M(100M) 10.0ms'
    ) -join "`n"
    $corr3xAcc = [System.Text.StringBuilder]::new()
    for ($i = 0; $i -lt 1000; $i++) {
        $stCode = if ($i -lt 3) { 500 } else { 200 }
        [void]$corr3xAcc.AppendLine("10.0.0.1 - - [03/Dec/2026:10:01:00 +0900] `"GET /api HTTP/1.1`" $stCode 10 `"-`" `"Mozilla/5.0`"")
    }
    for ($i = 0; $i -lt 1000; $i++) {
        $stCode = if ($i -lt 1) { 500 } else { 200 }
        [void]$corr3xAcc.AppendLine("10.0.0.1 - - [03/Dec/2026:10:11:00 +0900] `"GET /api HTTP/1.1`" $stCode 10 `"-`" `"Mozilla/5.0`"")
    }
    # corrneg0: hRate=0%, oRate=1/25000=0.004% -> 差 -0.004 -> 丸め後 -0.00 ではなく 0.00
    $corrNeg0Gc = $corr3xGc
    $corrNeg0Acc = [System.Text.StringBuilder]::new()
    [void]$corrNeg0Acc.AppendLine('10.0.0.2 - - [03/Dec/2026:10:01:00 +0900] "GET /api HTTP/1.1" 200 10 "-" "Mozilla/5.0"')
    [void]$corrNeg0Acc.AppendLine('10.0.0.2 - - [03/Dec/2026:10:11:00 +0900] "GET /api HTTP/1.1" 500 10 "-" "Mozilla/5.0"')
    for ($i = 1; $i -lt 25000; $i++) { [void]$corrNeg0Acc.AppendLine('10.0.0.2 - - [03/Dec/2026:10:11:00 +0900] "GET /api HTTP/1.1" 200 10 "-" "Mozilla/5.0"') }
    # fullneg0: Full GC で 100000K->100010K -> 正味回収量 -0.00977 MB (丸め後 -0.0 ではなく 0.0)
    $fullNeg0Gc = @(
        '[2026-12-03T10:00:00.000+0900][0.000s][info][gc] Using Parallel'
        '[2026-12-03T10:01:00.000+0900][60.000s][info][gc] GC(0) Pause Full (Ergonomics) 100000K->100010K(200000K) 50.0ms'
    ) -join "`n"
    # postmix: MaxGCPauseMillis=0 無視 / .001ms 起点の Mixed GC 4 点 (double 精度劣化で 1 点目脱落しない) / 確保容量縮小で (変動あり) / HeapMaxEstimated で GC一覧の使用率補完
    $postMixGc = @(
        '[2026-12-03T10:00:00.001+0900][1.000s][info][gc,init] CommandLine flags: -XX:MaxGCPauseMillis=0'
        '[2026-12-03T10:00:00.001+0900][1.000s][info][gc] Using G1'
        '[2026-12-03T10:00:00.001+0900][1.001s][info][gc] GC(0) Pause Young (Mixed) (G1 Evacuation Pause) 300M->100M(500M) 10.0ms'
        '[2026-12-03T10:05:00.000+0900][301.000s][info][gc] GC(1) Pause Young (Normal) (G1 Evacuation Pause) 150M->110M(500M) 10.0ms'
        '[2026-12-03T10:10:00.001+0900][601.001s][info][gc] GC(2) Pause Young (Mixed) (G1 Evacuation Pause) 250M->120M(400M) 10.0ms'
        '[2026-12-03T10:15:00.000+0900][901.000s][info][gc] GC(3) Pause Young (Normal) (G1 Evacuation Pause) 180M->130M(400M) 10.0ms'
        '[2026-12-03T10:20:00.001+0900][1201.001s][info][gc] GC(4) Pause Young (Mixed) (G1 Evacuation Pause) 250M->140M(300M) 10.0ms'
        '[2026-12-03T10:25:00.000+0900][1501.000s][info][gc] GC(5) Pause Young (Normal) (G1 Evacuation Pause) 180M->150M(300M) 10.0ms'
        '[2026-12-03T10:30:00.001+0900][1801.001s][info][gc] GC(6) Pause Young (Mixed) (G1 Evacuation Pause) 250M->160M(300M) 10.0ms'
        '[2026-12-03T10:35:00.000+0900][2101.000s][info][gc] GC(7) Pause Young (Normal) (G1 Evacuation Pause) 180M->170M(300M) 10.0ms'
    ) -join "`n"
    # undo: Concurrent Undo Cycle のみで OldReclaim が 0 のまま (増加傾向ありだが Old 回収なしと注記)
    $undoLines = [System.Text.StringBuilder]::new()
    [void]$undoLines.AppendLine('[2026-12-03T10:00:00.000+0900][0.000s][info][gc] Using G1')
    [void]$undoLines.AppendLine('[2026-12-03T10:00:00.000+0900][0.000s][info][gc,init] Heap Max Capacity: 1000M')
    for ($i = 0; $i -lt 10; $i++) {
        $dt = ([datetime]'2026-12-03 10:00:00').AddMinutes($i * 15)
        $ha = 100 + $i * 10
        $hb = $ha + 40
        [void]$undoLines.AppendLine(('[{0}+0900][{1}.000s][info][gc] GC({2}) Pause Young (Normal) (G1 Evacuation Pause) {3}M->{4}M(1000M) 10.0ms' -f $dt.ToString('yyyy-MM-ddTHH:mm:ss.fff'), ($i * 900 + 1), ($i * 2), $hb, $ha))
        [void]$undoLines.AppendLine(('[{0}+0900][{1}.500s][info][gc] GC({2}) Concurrent Undo Cycle 5.0ms' -f $dt.AddSeconds(1).ToString('yyyy-MM-ddTHH:mm:ss.fff'), ($i * 900 + 2), ($i * 2 + 1)))
    }
    # zeromeas: 起動行のみで測定記録なし -> 退避失敗・Humongous・JVM の再起動はすべて「評価不可」
    $zeroMeasGc = "[2026-12-03T10:00:00.000+0900][0.000s][info][gc] Using G1`n"
    # warnp99: 停止 600ms (-GcPauseTargetMs 1000 で目標以内だが P99WarnMs=500 以上で警告、考察に理由記載)
    $warnP99Gc = @(
        '[2026-12-03T10:00:00.000+0900][0.000s][info][gc] Using G1'
        '[2026-12-03T10:01:00.000+0900][60.000s][info][gc] GC(0) Pause Young (Normal) (G1 Evacuation Pause) 50M->20M(100M) 600.0ms'
    ) -join "`n"
    # oh41: 10 分 (600,000ms) 区間で停止合計 246,000ms -> オーバーヘッドちょうど 41.00% (100 - 59.000000000000007 = 40.999999999999993 を回避)。全体スループットは 99% 超に保ち区間判定のみを検証
    $oh41Gc = @(
        '[2026-12-03T10:00:00.000+0900][0.000s][info][gc] Using G1'
        '[2026-12-03T10:01:00.000+0900][60.000s][info][gc] GC(0) Pause Young (Normal) (G1 Evacuation Pause) 50M->20M(100M) 123000.0ms'
        '[2026-12-03T10:06:00.000+0900][360.000s][info][gc] GC(1) Pause Young (Normal) (G1 Evacuation Pause) 50M->20M(100M) 123000.0ms'
        '[2026-12-03T22:00:00.000+0900][43200.000s][info][gc] GC(2) Pause Young (Normal) (G1 Evacuation Pause) 50M->20M(100M) 0.0ms'
    ) -join "`n"

    New-LogZip $auditGcZip ([ordered]@{
        'front/logs/api/mid/tp95/gc.log'       = $tp95Lines.ToString()
        'front/logs/api/mid/cpu30/gc.log'      = $cpu30Lines.ToString()
        'front/logs/api/mid/cpu10/gc.log'      = $cpu10Lines.ToString()
        'front/logs/api/mid/meta12/gc.log'     = $meta12Log
        'front/logs/api/mid/corr3x/gc.log'     = $corr3xGc
        'front/logs/api/mid/corr3x/access_log' = $corr3xAcc.ToString()
        'front/logs/api/mid/corrneg0/gc.log'   = $corrNeg0Gc
        'front/logs/api/mid/corrneg0/access_log' = $corrNeg0Acc.ToString()
        'front/logs/api/mid/fullneg0/gc.log'   = $fullNeg0Gc
        'front/logs/api/mid/postmix/gc.log'    = $postMixGc
        'front/logs/api/mid/undo/gc.log'       = $undoLines.ToString()
        'front/logs/api/mid/zeromeas/gc.log'   = $zeroMeasGc
        'front/logs/api/mid/warnp99/gc.log'    = $warnP99Gc
        'front/logs/api/mid/oh41/gc.log'       = $oh41Gc
    })
    $ohRulePath = Join-Path $caseDir 'audit-oh41-rule.json'
    [IO.File]::WriteAllText($ohRulePath, '{"BucketOverheadWarnPct": 41, "BucketOverheadNotePct": 41, "Corr5xxRatio": 3.0}', [Text.UTF8Encoding]::new($false))
    $auditGcOut = Join-Path $caseDir 'audit-gc.xlsx'
    [void](& $analyzer -ZipPath $auditGcZip -OutputPath $auditGcOut -Section gc, task -GcBucketMinutes 10 -GcRuleFile $ohRulePath)
    $agSheets = Read-Report $auditGcOut
    $agAn = @{}
    foreach ($rec in (Get-TableRows $agSheets['GC分析'])) { $agAn[$rec['ECS タスクID']] = $rec }
    $agIns = @{}
    foreach ($rec in (Get-TableRows $agSheets['GC考察'])) { $agIns[$rec['ECS タスクID'] + '|' + $rec['観点']] = $rec }
    $agFind = Get-TableRows $agSheets['GC所見']

    Assert-Equal '良好' $agAn['tp95']['総合評価'] 'Audit: スループットちょうど 95.00% (150.3ms × 300 / 901,800ms) は良好'
    Assert-Equal 1 @($agFind | Where-Object { $_['ECS タスクID'] -eq 'cpu30' -and $_['項目'] -eq 'GC のカーネル時間 (Sys) が大きい' }).Count 'Audit: Sys/User ちょうど 0.30 (0.03×20 / 0.10×20) でカーネル時間注意'
    Assert-Equal 1 @($agFind | Where-Object { $_['ECS タスクID'] -eq 'cpu10' -and $_['項目'] -eq 'GC のカーネル時間 (Sys) が大きい' }).Count 'Audit: User+Sys ちょうど 1.00 (10×0.10) でカーネル時間注意'
    Assert-Equal 1 @($agFind | Where-Object { $_['ECS タスクID'] -eq 'meta12' -and $_['項目'] -eq 'メタスペースの増加' }).Count 'Audit: メタスペース 160->192 MB (+32 MB, 1.2x) で増加注意'
    Assert-Equal $false $agIns['meta12|メタスペース']['根拠 (GC ログの数値)'].Contains('- MB') 'Audit: コミット未記録のメタスペースで「- MB」を出さない'
    Assert-Equal '注意' $agIns['corr3x|access_log との突合せ (同じ ECS タスク・同じ区間)']['判定'] 'Audit: 5xx 率比ちょうど 3.0 倍 (3/1000 vs 1/1000) で注意'
    Assert-Equal $false $agIns['corr3x|Humongous (巨大オブジェクト) の割り当て']['根拠 (GC ログの数値)'].Contains('- MB') 'Audit: HumMax 未記録で「- MB」を出さない'
    Assert-Equal $false $agIns['corrneg0|access_log との突合せ (同じ ECS タスク・同じ区間)']['根拠 (GC ログの数値)'].Contains('-0.00') 'Audit: 5xx 率差の微小負値が「-0.00」にならない'
    Assert-Equal $false $agIns['fullneg0|Full GC と Full GC 後のヒープ']['根拠 (GC ログの数値)'].Contains('-0.0') 'Audit: Full GC 正味回収量の微小負値が「-0.0」にならない'
    Assert-Equal '警告' $agIns['oh41|GC オーバーヘッド (停止時間の割合)']['判定'] 'Audit: 区間オーバーヘッドちょうど 41% (100 - 59) で警告'
    Assert-Equal $true $agIns['oh41|GC オーバーヘッド (停止時間の割合)']['根拠 (GC ログの数値)'].Contains('41% 以上の区間 1 / ') 'Audit: 区間オーバーヘッドちょうど 41% の区間数が 1'
    Assert-Equal $true $agIns['postmix|Mixed GC 後のヒープの推移 (リークの指標)']['根拠 (GC ログの数値)'].StartsWith('4 点') 'Audit: .001ms 起点の Mixed GC 1 点目が double 精度劣化で脱落せず 4 点揃う'
    Assert-Equal '200' $agIns['postmix|停止時間の分布と目標']['判定のしきい値'].Split(' ')[1] 'Audit: -XX:MaxGCPauseMillis=0 は無視され既定目標 200 ms を維持'
    $pmListRows = @((Get-TableRows $agSheets['GC一覧']) | Where-Object { $_['ECS タスクID'] -eq 'postmix' -and $_['GC ID'] -eq '0' })
    Assert-Equal '60' $pmListRows[0]['使用率(GC 前, %)'] 'Audit: HeapMaxEstimated (500M) でも GC一覧の使用率 (300/500=60%) を補完'
    Assert-Equal $true $agSheets['GCグラフ'].InnerText.Contains('確保済み容量 300～500 MB (変動あり)') 'Audit: 確保済み容量の縮小を「(拡張あり)」ではなく「(変動あり)」と表記'
    $undoLeak = @($agFind | Where-Object { $_['ECS タスクID'] -eq 'undo' -and $_['項目'] -eq 'ヒープ使用量の増加傾向 (メモリリークの可能性)' })
    Assert-Equal 1 $undoLeak.Count 'Audit: undo タスクの増加傾向を検出'
    Assert-Equal $true $undoLeak[0]['状況 (詳細な説明)'].Contains('Old 領域を回収する GC') 'Audit: Concurrent Undo Cycle のみでは Old 回収済みとみなさない'
    Assert-Equal '評価不可' $agIns['zeromeas|退避失敗 (to-space exhausted / Evacuation Failure)']['判定'] 'Audit: 測定記録なし JVM の退避失敗は評価不可'
    Assert-Equal '評価不可' $agIns['zeromeas|Humongous (巨大オブジェクト) の割り当て']['判定'] 'Audit: 測定記録なし JVM の Humongous は評価不可'
    Assert-Equal '評価不可' $agIns['zeromeas|JVM の再起動']['判定'] 'Audit: 測定記録なし JVM の再起動は評価不可'

    # PauseTargetMs (1000) > P99WarnMs (500) のとき、P99=600ms の考察に警告基準超過を明記
    $auditP99Out = Join-Path $caseDir 'audit-p99.xlsx'
    [void](& $analyzer -ZipPath $auditGcZip -OutputPath $auditP99Out -Section gc -GcPauseTargetMs 1000)
    $p99Ins = @{}
    foreach ($rec in (Get-TableRows (Read-Report $auditP99Out)['GC考察'])) { $p99Ins[$rec['ECS タスクID'] + '|' + $rec['観点']] = $rec }
    Assert-Equal '警告' $p99Ins['warnp99|停止時間の分布と目標']['判定'] 'Audit: PauseTargetMs=1000 でも P99=600ms >= P99WarnMs(500) は警告'
    Assert-Equal $true $p99Ins['warnp99|停止時間の分布と目標']['考察'].Contains('警告基準の 500 ms 以上') 'Audit: 目標以内でも警告基準超過の理由を考察に明記'

    # 3. C# / PowerShell 等価性: timenanos の 64 bit 精度とサロゲートペア境界の切り詰め
    $parityZip = Join-Path $caseDir 'audit-parity.zip'
    # 32,767 - " …(省略)".Length(7) = 32,760 文字で切り詰め -> 32,759 文字目から絵文字 (上位+下位サロゲート) を跨がせる
    $surrMsg = ('A' * 32759) + [char]::ConvertFromUtf32(0x1F600) + 'TAIL'
    $nanoGc = @(
        '[1796292000000000000ns][info][gc] Using G1'
        '[1796292001000000100ns][info][gc] GC(0) Pause Young (Normal) (G1 Evacuation Pause) 50M->20M(100M) 5.0ms'
        '[1796292002000000300ns][info][gc] GC(1) Pause Young (Normal) (G1 Evacuation Pause) 50M->20M(100M) 5.0ms'
    ) -join "`n"
    New-LogZip $parityZip ([ordered]@{
        'front/logs/api/app.log'          = ("2026-12-03 10:00:00,000 ERROR [app] (t) $surrMsg`n")
        'front/logs/api/mid/nano/gc.log'  = ($nanoGc + "`n")
    })
    Invoke-BothModes $parityZip 'Audit-Parity (timenanos 64-bit & surrogate truncation)' @{ Section = @('core', 'gc') }
    $parOut = Join-Path $caseDir 'audit-parity-check.xlsx'
    [void](& $analyzer -ZipPath $parityZip -OutputPath $parOut -Section core, gc)
    $parSheets = Read-Report $parOut
    $parErrMsg = (Get-TableRows $parSheets['AP_エラー一覧'])[0]['エラーの内容 (メッセージ)']
    $hasLoneHigh = $false
    for ($ci = 0; $ci -lt $parErrMsg.Length; $ci++) {
        if ([char]::IsHighSurrogate($parErrMsg[$ci]) -and ($ci + 1 -ge $parErrMsg.Length -or -not [char]::IsLowSurrogate($parErrMsg[$ci + 1]))) { $hasLoneHigh = $true }
    }
    Assert-Equal $false $hasLoneHigh 'Audit: 32,767 文字切り詰めで孤立サロゲートを生成しない'
    $nanoRows = @((Get-TableRows $parSheets['GC一覧']) | Where-Object { $_['ECS タスクID'] -eq 'nano' -and $_['GC ID'] -in @('0', '1') })
    $nanoT0 = [datetime]::FromOADate([double]$nanoRows[0]['発生時刻'])
    $nanoT1 = [datetime]::FromOADate([double]$nanoRows[1]['発生時刻'])
    $expT0 = [datetime]::new(621355968000000000L + 17962920010000001L, [System.DateTimeKind]::Utc).ToLocalTime()   # timenanos はローカル時刻に変換される
    $expT1 = [datetime]::new(621355968000000000L + 17962920020000003L, [System.DateTimeKind]::Utc).ToLocalTime()   # timenanos はローカル時刻に変換される
    Assert-Equal $true ([Math]::Abs($nanoT0.Ticks - $expT0.Ticks) -le 10) 'Audit: timenanos (1796292001000000100ns) の時刻精度維持'
    Assert-Equal $true ([Math]::Abs($nanoT1.Ticks - $expT1.Ticks) -le 10) 'Audit: timenanos (1796292002000000300ns) の時刻精度維持'

    # 4. タスク負荷: 13 タスクちょうど 1.3 倍境界 (時間帯強調 & ピーク優先度「高」)・ECS突合せ数式 M>N・期間外過去ログのゾーン/未解析非汚染・CPU/Mem 3桁丸め
    $auditTaskZip = Join-Path $caseDir 'audit-task.zip'
    $taskEntries = [ordered]@{}
    for ($ti = 0; $ti -lt 13; $ti++) {
        $tid = ('t{0:D2}' -f $ti)
        $sb = [System.Text.StringBuilder]::new()
        $peakCnt = if ($ti -eq 0) { 40 } else { 30 }
        for ($r = 0; $r -lt $peakCnt; $r++) { [void]$sb.AppendLine('10.0.0.1 - - [03/Dec/2026:10:00:00 +0900] "GET /api HTTP/1.1" 200 10 "-" "Mozilla/5.0"') }
        # 1 タスク平均 100 件以上を満たしつつ 10:00:00 (合計 400 件) をピーク 1 分に保つため、11:00～11:03 に各分 20 件 (合計 260 件/分) を追加
        for ($mm = 0; $mm -lt 4; $mm++) {
            for ($r = 0; $r -lt 20; $r++) { [void]$sb.AppendLine(('10.0.0.1 - - [03/Dec/2026:11:0{0}:00 +0900] "GET /api HTTP/1.1" 200 10 "-" "Mozilla/5.0"' -f $mm)) }
        }
        $taskEntries["front/logs/intra-api/mid/$tid/access_log"] = $sb.ToString()
    }
    # 期間外 (前日) のローテーション済み access_log に別タイムゾーン (+0000) と未解析行を混入
    $taskEntries['front/logs/intra-api/mid/t00/access_log.1'] = "10.0.0.1 - - [02/Dec/2026:10:00:00 +0000] `"GET /old HTTP/1.1`" 200 10 `"-`" `"Mozilla/5.0`"`nunparseable-old-line`n"
    New-LogZip $auditTaskZip $taskEntries
    $cfgRound = New-ReportConfiguration
    $cfgRound.Services['intra-api'].CpuUnits = 1000
    $cfgRound.Services['intra-api'].MemoryMiB = 1000
    $auditTaskOut = Join-Path $caseDir 'audit-task.xlsx'
    [void](& $analyzer -ZipPath $auditTaskZip -OutputPath $auditTaskOut -Section core, task -ReportConfiguration $cfgRound)
    $atSheets = Read-Report $auditTaskOut
    # タスク負荷時間帯: 10:00 の偏り列が強調スタイル (s != 11:00 の通常スタイル) になっていること
    $s10 = ''; $s11 = ''
    foreach ($hr in $atSheets['タスク負荷時間帯'].row) {
        $cells = @($hr.c)
        if ($cells.Count -lt 10) { continue }
        $firstV = $cells[0].InnerText
        if ($firstV -match '^\d+(\.\d+)?$') {
            $dtH = [datetime]::FromOADate([double]$firstV)
            if ($dtH.Hour -eq 10) { $s10 = $cells[$cells.Count - 1].GetAttribute('s') }
            elseif ($dtH.Hour -eq 11) { $s11 = $cells[$cells.Count - 1].GetAttribute('s') }
        }
    }
    Assert-Equal $true ($s10.Length -gt 0 -and $s11.Length -gt 0 -and $s10 -ne $s11) "Audit: タスク負荷時間帯の 10:00 (ratio=1.3 ちょうど) が強調スタイル ($s10 vs $s11)"
    # ECS突合せ: ピーク行の優先度が「高」、数式が M>N (M>=N ではない)、UTC 列あり (前日 +0000 で混在扱いにならない)、0.977 vCPU / 0.977 GiB 表示
    $ecsXml = $atSheets['ECS突合せ'].OuterXml
    Assert-Equal $true $ecsXml.Contains('M') 'Audit: ECS突合せが出力されている'
    Assert-Equal $true ($ecsXml.Contains('&gt;N') -and -not $ecsXml.Contains('&gt;=N')) 'Audit: ECS突合せの 1 タスク CPU 判定式は M>N (ちょうど目標は以内)'
    Assert-Equal $true $atSheets['ECS突合せ'].InnerText.Contains('0.977 vCPU') 'Audit: CPU 1000 ユニットを 0.977 vCPU と表示'
    Assert-Equal $true $atSheets['ECS突合せ'].InnerText.Contains('0.977 GiB') 'Audit: メモリ 1000 MiB を 0.977 GiB と表示'
    Assert-Equal $false $atSheets['ECS突合せ'].InnerText.Contains('0.9765625') 'Audit: 7 桁端数 (0.9765625) を表示しない'
    Assert-Equal $false $atSheets['ECS突合せ'].InnerText.Contains('複数の時差') 'Audit: 期間外ログの +0000 でタイムゾーン混在と誤認しない'
    $ecsRows = @((Get-SheetRows $atSheets['ECS突合せ']).ToArray())
    $peakCheckRow = @($ecsRows | Where-Object { $_['G'] -like 'サービス全体のピーク時*' })[0]
    Assert-Equal '高' $peakCheckRow['B'] 'Audit: ピーク時の比ちょうど 1.3 (40 / (400/13)) で ECS突合せの優先度が「高」'
    Assert-Equal $true $atSheets['サマリー'].InnerText.Contains('時刻を認識できない行は 0 行') 'Audit: 期間外 access_log の未解析行をサマリーに混ぜない'


    # ------------------------------------------------------------------
    # F-01: 時刻のみのログ (JBoss EAP コンソール形式) が日付をまたぐ場合の日付
    #   基準日がファイル名の日付 (開始側): 時刻が 12 時間以上戻ったら、その後の行を +1 日
    #   基準日が zip エントリの更新日 (終了側): ファイル全体のまたぎ回数を数え、またぐ前の行を前の日に戻す
    # RR-01: 統合 GC ログの timemillis / timenanos (UTC の経過時間) はローカル時刻に変換する (time デコレーターと同じ時刻になる)
    # ------------------------------------------------------------------
    function Get-TsErrList([string]$Out) {
        $sh = Read-Report $Out
        $list = New-Object System.Collections.Generic.List[string]
        foreach ($row in (Get-TableRows $sh['AP_エラー一覧'])) {
            $list.Add(('{0:yyyy/MM/dd HH:mm:ss} {1}' -f [datetime]::FromOADate([double]$row['発生時刻']), $row['エラーの内容 (メッセージ)']))
        }
        return ($list -join ' | ')
    }
    function Get-TsSummaryLine([string]$Text, [string]$Label) {
        $m = [regex]::Match($Text, '(?m)^' + [regex]::Escape($Label) + '\s*:\s*(.*)$')
        return $m.Groups[1].Value.Trim()
    }
    $tsLines = @(
        '23:58:00,000 ERROR [c.Foo] (t1) before-midnight'
        '23:59:30,000 ERROR [c.Foo] (t1) before-midnight2'
        '00:00:10,000 ERROR [c.Foo] (t1) after-midnight'
        '00:01:00,000 ERROR [c.Foo] (t1) after-midnight2'
    ) -join [string][char]10
    # 終了側: ファイル名に日付なし。zip エントリの更新日 2026-11-11 (New-LogZip) が最後の行の日付
    $tsEndZip = Join-Path $caseDir 'ts-end.zip'
    New-LogZip $tsEndZip ([ordered]@{ 'front/logs/api/server.log' = $tsLines + [string][char]10 })
    # 開始側: ファイル名の日付 2026-11-09 が最初の行の日付
    $tsStartZip = Join-Path $caseDir 'ts-start.zip'
    New-LogZip $tsStartZip ([ordered]@{ 'front/logs/api/server.log.2026-11-09' = $tsLines + [string][char]10 })
    # 終了側で 2 回日付をまたぐ
    $tsTwoZip = Join-Path $caseDir 'ts-two.zip'
    New-LogZip $tsTwoZip ([ordered]@{ 'front/logs/api/server.log' = (@(
        '23:00:00,000 ERROR [c.Foo] (t1) d1'
        '01:00:00,000 ERROR [c.Foo] (t1) d2'
        '23:30:00,000 ERROR [c.Foo] (t1) d2c'
        '00:30:00,000 ERROR [c.Foo] (t1) d3'
    ) -join [string][char]10) + [string][char]10 })
    $tsEndExpect = '2026/11/10 23:58:00 before-midnight | 2026/11/10 23:59:30 before-midnight2 | 2026/11/11 00:00:10 after-midnight | 2026/11/11 00:01:00 after-midnight2'
    $tsStartExpect = '2026/11/09 23:58:00 before-midnight | 2026/11/09 23:59:30 before-midnight2 | 2026/11/10 00:00:10 after-midnight | 2026/11/10 00:01:00 after-midnight2'
    $tsTwoExpect = '2026/11/09 23:00:00 d1 | 2026/11/10 01:00:00 d2 | 2026/11/10 23:30:00 d2c | 2026/11/11 00:30:00 d3'
    foreach ($tsCase in @(@('終了側', $tsEndZip, $tsEndExpect), @('開始側', $tsStartZip, $tsStartExpect), @('終了側 2 回', $tsTwoZip, $tsTwoExpect))) {
        foreach ($tsMode in @('Fast', 'Ps')) {
            if ($tsMode -eq 'Ps') { $env:LOGANALYSIS_DISABLE_FAST = '1' } else { Remove-Item Env:\LOGANALYSIS_DISABLE_FAST -ErrorAction SilentlyContinue }
            $tsOut = Join-Path $caseDir ('ts-' + $tsMode + '.xlsx')
            try { [void](& $analyzer -ZipPath $tsCase[1] -OutputPath $tsOut -AnalysisStart '2026-11-01 00:00' -WarningAction SilentlyContinue) }
            finally { Remove-Item Env:\LOGANALYSIS_DISABLE_FAST -ErrorAction SilentlyContinue }
            Assert-Equal $tsCase[2] (Get-TsErrList $tsOut) ('F-01 (' + $tsCase[0] + ', ' + $tsMode + '): 時刻のみのログの日付またぎ')
        }
        Invoke-BothModes $tsCase[1] ('F-01 C#/PS 一致 (' + $tsCase[0] + ')') @{ AnalysisStart = '2026-11-01 00:00' }
    }
    # 再開: 同じ WorkPath で再実行し、解析済みファイルを読み飛ばしても日付が変わらないこと (終了側・開始側)
    foreach ($tsCase in @(@('終了側', $tsEndZip, $tsEndExpect), @('開始側', $tsStartZip, $tsStartExpect))) {
        $tsWork = Join-Path $caseDir ('ts-resume-' + $tsCase[0])
        $tsOut = Join-Path $caseDir 'ts-resume.xlsx'
        [void](& $analyzer -ZipPath $tsCase[1] -OutputPath $tsOut -WorkPath $tsWork -KeepWork -AnalysisStart '2026-11-01 00:00' -WarningAction SilentlyContinue)
        $tsResumeText = (& $analyzer -ZipPath $tsCase[1] -OutputPath $tsOut -WorkPath $tsWork -KeepWork -AnalysisStart '2026-11-01 00:00' -WarningAction SilentlyContinue *>&1 | Out-String -Width 4096)
        Assert-Equal $true $tsResumeText.Contains('解析済み (読み飛ばし)') ('F-01 再開 (' + $tsCase[0] + '): 解析済みファイルを読み飛ばして再開する')
        Assert-Equal $tsCase[2] (Get-TsErrList $tsOut) ('F-01 再開 (' + $tsCase[0] + '): 再開後も日付またぎの補正が保たれる')
    }

    # RR-01: 同じ GC の内容を time デコレーターと timemillis / timenanos デコレーターで出力し、結果が一致すること
    $rrT0 = [datetime]'2026-12-02 08:00:00'
    $rrTime = [Text.StringBuilder]::new(); $rrMs = [Text.StringBuilder]::new(); $rrNs = [Text.StringBuilder]::new()
    for ($ri = 0; $ri -lt 40; $ri++) {
        $rrLt = $rrT0.AddMinutes(5 * $ri)
        $rrUtc = [DateTimeOffset]::new([datetime]::SpecifyKind($rrLt, [DateTimeKind]::Local)).ToUniversalTime()
        $rrId = 'GC(' + $ri + ') Pause Young (Normal) (G1 Evacuation Pause) 50M->20M(100M) 5.000ms'
        [void]$rrTime.AppendLine(('[' + $rrLt.ToString('yyyy-MM-ddTHH:mm:ss.fff') + '+0900][' + (1000 + 300000 * $ri) + 'ms][info][gc] ' + $rrId))
        [void]$rrMs.AppendLine(('[' + $rrUtc.ToUnixTimeMilliseconds() + 'ms][' + (1000 + 300000 * $ri) + 'ms][info][gc] ' + $rrId))
        [void]$rrNs.AppendLine(('[' + ($rrUtc.ToUnixTimeMilliseconds() * 1000000L) + 'ns][' + (1000 + 300000 * $ri) + 'ms][info][gc] ' + $rrId))
    }
    $rrOuts = @{}
    foreach ($rrKind in @('time', 'ms', 'ns')) {
        $rrZip = Join-Path $caseDir ('rr01-' + $rrKind + '.zip')
        $rrBody = switch ($rrKind) { 'time' { $rrTime.ToString() } 'ms' { $rrMs.ToString() } 'ns' { $rrNs.ToString() } }
        New-LogZip $rrZip ([ordered]@{ 'front/logs/api/mid/rrtask/gc.log' = $rrBody })
        $rrOuts[$rrKind] = Join-Path $caseDir ('rr01-' + $rrKind + '.xlsx')
        $rrText = (& $analyzer -ZipPath $rrZip -OutputPath $rrOuts[$rrKind] -Section gc -WarningAction SilentlyContinue *>&1 | Out-String -Width 4096)
        $rrAn = (Get-TableRows (Read-Report $rrOuts[$rrKind])['GC分析'])[0]
        Assert-Equal $rrT0 ([datetime]::FromOADate([double]$rrAn['ログ開始'])) ('RR-01 (' + $rrKind + '): GC ログの開始時刻はローカル時刻 2026/12/02 08:00:00')
        Assert-Equal 'なし' (Get-TsSummaryLine $rrText '対象期間外') ('RR-01 (' + $rrKind + '): 対象期間外の GC がない')
        Invoke-BothModes $rrZip ('RR-01 C#/PS 一致 (' + $rrKind + ')') @{ Section = @('gc') }
    }
    Assert-SameReport $rrOuts['time'] $rrOuts['ms'] 'RR-01: timemillis の結果は time デコレーターの結果と一致する'
    Assert-SameReport $rrOuts['time'] $rrOuts['ns'] 'RR-01: timenanos の結果は time デコレーターの結果と一致する'

    # ------------------------------------------------------------------
    # Comprehensive regression tests: B3, P1, P4, R1, R2, R4, R5, R6, R7, R8, R9, R10, GC jvm fast-skip, CLF JMeter, ECS CpuReserved
    # ------------------------------------------------------------------
    # B3: Pre-window access_log (+0800, unparsed, noStatus, old IP) must NOT pollute in-window (+0900, new IP) in C#, PS, or Resume
    $b3Zip = Join-Path $caseDir 'b3-window.zip'
    $b3Acc = [Text.StringBuilder]::new()
    [void]$b3Acc.AppendLine('broken-before-old-minute')
    for ($i = 0; $i -lt 50; $i++) {
        [void]$b3Acc.AppendLine(('10.9.9.9 - - [02/Dec/2026:10:00:{0:D2} +0800] "GET /old HTTP/1.1" 200 10 "-" "Mozilla/5.0"' -f ($i % 60)))
    }
    [void]$b3Acc.AppendLine('completely-unparsed-prewindow-line')
    [void]$b3Acc.AppendLine('10.9.9.9 - - [02/Dec/2026:10:01:00 +0800] "BROKEN-NO-STATUS')
    for ($i = 0; $i -lt 20; $i++) {
        [void]$b3Acc.AppendLine(('10.3.3.3 - - [03/Dec/2026:10:00:{0:D2} +0900] "GET /api HTTP/1.1" 200 10 "-" "Mozilla/5.0"' -f ($i % 60)))
    }
    # CLF line ending right after status code (no bytes/referer/UA) + JMeter line with /healthcheck + ELB healthcheck (R10)
    [void]$b3Acc.AppendLine('10.3.3.3 - - [03/Dec/2026:10:01:00 +0900] "GET /short HTTP/1.1" 200')
    [void]$b3Acc.AppendLine('10.3.3.3 - - [03/Dec/2026:10:01:05 +0900] "GET /healthcheck HTTP/1.1" 200 2 "-" "Apache-HttpClient/4.5.13"')
    [void]$b3Acc.AppendLine('10.3.3.3 - - [03/Dec/2026:10:01:10 +0900] "GET /healthcheck HTTP/1.1" 200 2 "-" "ELB-HealthChecker/2.0"')
    $b3TrNew = [Text.StringBuilder]::new()
    $b3TrOld = [Text.StringBuilder]::new()
    for ($i = 0; $i -lt 20; $i++) {
        [void]$b3TrNew.AppendLine(('2026-12-03 10:00:{0:D2},000 INFO [ApiAuthInterceptor] RequestHeaders ok' -f ($i % 60)))
        [void]$b3TrOld.AppendLine(('2026-12-03 10:02:{0:D2},000 INFO [ApiAuthInterceptor] RequestHeaders ok' -f ($i % 60)))
    }
    New-LogZip $b3Zip ([ordered]@{
        'front/logs/intra-api/mid/b3task0001/access_log' = $b3Acc.ToString()
        # 先頭の 3 行は最初の分に含めない。後から過去の行が来ても、最初に読めた時刻で別掲を判断する。
        'front/logs/intra-api/mid/b3task0001/access_log.1' = @'
broken-1

broken-2
broken-3
10.3.3.3 - - [03/Dec/2026:10:00:40 +0900] "GET /api HTTP/1.1" 503 10
10.9.9.9 - - [02/Dec/2026:10:00:00 +0800] "GET /old HTTP/1.1" 200 10
'@
        'front/logs/intra-api/tracelog-10.3.3.3'         = $b3TrNew.ToString()
        'front/logs/intra-api/tracelog-10.9.9.9'         = $b3TrOld.ToString()
    })
    Invoke-BothModes $b3Zip 'B3: C#/PS parity for per-minute access_log isolation' @{ Section = @('core', 'task', 'mwaccess') }
    $b3Work = Join-Path $caseDir 'b3-work'
    $b3Out1 = Join-Path $caseDir 'b3-1.xlsx'
    $b3Out2 = Join-Path $caseDir 'b3-2.xlsx'
    [void](& $analyzer -ZipPath $b3Zip -OutputPath $b3Out1 -WorkPath $b3Work -KeepWork -Section core, task, mwaccess)
    [void](& $analyzer -ZipPath $b3Zip -OutputPath $b3Out2 -WorkPath $b3Work -KeepWork -Section core, task, mwaccess)
    Assert-SameReport $b3Out1 $b3Out2 'B3: 再開後も同一結果'
    $b3Sheets = Read-Report $b3Out1
    Assert-Equal $true $b3Sheets['サマリー'].InnerText.Contains('時刻を認識できない行は 0 行で、リクエスト数に含めていません。HTTP ステータスを読み取れない行は 0 行です。') 'B3: 期間外の未解析・ステータスなし行が混入しない'
    Assert-Equal $true $b3Sheets['サマリー'].InnerText.Contains('ファイル先頭で時刻がない 3 行は、対象期間の未解析件数に含めていません') '最初の時刻が期間内のファイルだけ先頭行数を別掲'
    Assert-Equal $true $b3Sheets['ECS突合せ'].InnerText.Contains('タイムゾーン +0900') 'B3: 期間外 +0800 に汚染されず +0900 を維持'
    Assert-Equal $true $b3Sheets['ECS突合せ'].InnerText.Contains('CpuReserved, MemoryUtilized, MemoryReserved') 'ECS突合せ: Logs Insights クエリに CpuReserved/MemoryReserved を含む'
    $b3TaskRows = @((Get-SheetRows $b3Sheets['ECS突合せ']).ToArray() | Where-Object { $_['E'] -eq 'b3task0001' -and $_['F'] -eq '10.3.3.3' })
    Assert-Equal $true ($b3TaskRows.Count -ge 1) 'B3: 期間内 IP (10.3.3.3) のみでタスク対応付け (期間外 10.9.9.9 に汚染されない)'
    # R10: Task finding text includes JMeter /healthcheck exception
    Assert-Equal $true $b3Sheets['タスク負荷分散'].InnerText.Contains('ただし JMeter の User-Agent の /healthcheck はリクエストに含め、この件数には含めていません') 'R10: タスク所見に JMeter の /healthcheck 例外を明記'

    $b3Resume = (& $analyzer -ZipPath $b3Zip -OutputPath $b3Out2 -WorkPath $b3Work -KeepWork -Section core, task, mwaccess -AnalysisStart '2026-12-03 10:01' 6>&1 | Out-String)
    Assert-Equal $true $b3Resume.Contains('解析済み (読み飛ばし)') '期間だけ変更した場合は再開可能'
    $laterSummary = (Read-Report $b3Out2)['サマリー'].InnerText
    Assert-Equal $true $laterSummary.Contains('時刻を認識できない行は 0 行') '期間外に移った先頭行は未解析数に含めない'
    Assert-Equal $false $laterSummary.Contains('ファイル先頭で時刻がない') '期間外に移った先頭行は別掲もしない'

    $untimedZip = Join-Path $caseDir 'access-untimed.zip'
    New-LogZip $untimedZip ([ordered]@{
        'front/logs/api/mid/one/access_log' = "broken-1`n`nbroken-2`n"
        'front/logs/api/mid/one/access_log.1' = "10.3.3.3 - - [03/Dec/2026:14:18:40 +0900] `"GET /api HTTP/1.1`" 200 10`nbroken-3`n"
    })
    [void](& $analyzer -ZipPath $untimedZip -OutputPath $report -Section core, task -AnalysisStart '2026-12-03 14:18')
    $untimedSummary = (Read-Report $report)['サマリー'].InnerText
    Assert-Equal $true $untimedSummary.Contains('時刻を認識できない行は 3 行') '全行時刻なしの 2 行と直前の分に属する 1 行は報告する'
    Assert-Equal $false $untimedSummary.Contains('ファイル先頭で時刻がない') '全行時刻なしのファイルは別掲しない'

    # P1: ZIP Central Directory fingerprint invalidation on same-length/same-mtime 1-byte content change
    $p1Zip = Join-Path $caseDir 'p1-same-meta.zip'
    $p1Work = Join-Path $caseDir 'p1-work'
    $p1Out1 = Join-Path $caseDir 'p1-1.xlsx'
    $p1Out2 = Join-Path $caseDir 'p1-2.xlsx'
    function Write-StoredZip([string]$ZipPath, [string]$Body) {
        if ([IO.File]::Exists($ZipPath)) { [IO.File]::Delete($ZipPath) }
        $z = [IO.Compression.ZipFile]::Open($ZipPath, [IO.Compression.ZipArchiveMode]::Create)
        try {
            $e = $z.CreateEntry('front/logs/api/app.log', [IO.Compression.CompressionLevel]::NoCompression)
            $e.LastWriteTime = [DateTimeOffset]::new(2026, 12, 3, 10, 0, 0, [TimeSpan]::Zero)
            $bytes = [Text.Encoding]::UTF8.GetBytes($Body)
            $s = $e.Open()
            try { $s.Write($bytes, 0, $bytes.Length) } finally { $s.Dispose() }
        } finally { $z.Dispose() }
        [IO.File]::SetLastWriteTimeUtc($ZipPath, [datetime]::SpecifyKind([datetime]'2026-12-03 10:00:00', [DateTimeKind]::Utc))
    }
    Write-StoredZip $p1Zip "2026-12-03 10:00:00,000 ERROR [c.A] (t1) payload-AAAA`n"
    $p1Len1 = ([IO.FileInfo]::new($p1Zip)).Length
    [void](& $analyzer -ZipPath $p1Zip -OutputPath $p1Out1 -WorkPath $p1Work -KeepWork -Section core)
    $sigText = [IO.File]::ReadAllText((Join-Path $p1Work 'signature.txt'))
    Assert-Equal $true $sigText.Contains('zipCdSha256=') 'P1: signature.txt が zipCdSha256 を記録'
    Assert-Equal $false $sigText.Contains('zipSha256=') 'P1: 旧 zipSha256 を使わない'
    Write-StoredZip $p1Zip "2026-12-03 10:00:00,000 ERROR [c.A] (t1) payload-BBBB`n"
    $p1Len2 = ([IO.FileInfo]::new($p1Zip)).Length
    Assert-Equal $p1Len1 $p1Len2 'P1: 同一バイト長の ZIP を準備'
    $p1Run2 = (& $analyzer -ZipPath $p1Zip -OutputPath $p1Out2 -WorkPath $p1Work -KeepWork -Section core *>&1 | Out-String -Width 4096)
    Assert-Equal $false $p1Run2.Contains('解析済み (読み飛ばし)') 'P1: 同一サイズ・更新日時でも中身 1 バイト変更でチェックポイント無効化'
    Assert-Equal $true (Read-Report $p1Out2)['AP_エラー一覧'].InnerText.Contains('payload-BBBB') 'P1: 再解析後の最新内容が反映'

    # P4: Spill file cleanup even with -KeepWork, and Raw/Expand C#/PS parity
    $p4Zip = Join-Path $caseDir 'p4-xml.zip'
    $p4Work = Join-Path $caseDir 'p4-work'
    $p4Out = Join-Path $caseDir 'p4.xlsx'
    New-LogZip $p4Zip ([ordered]@{
        'front/logs/esys/tracelog-10.3.0.1' = "2026-12-03 10:00:02.000,CA Dump!!,<CA><ErrorFlag>1</ErrorFlag><Req>R2</Req></CA>`n2026-12-03 10:00:01.000,CA Dump!!,<CA><ErrorFlag>2</ErrorFlag><Req>R1</Req></CA>`n"
        'front/logs/esys/accesslog-10.3.0.1' = "2026-12-03 10:00:02.000,<R><CA_ERRORFLG>1</CA_ERRORFLG><ID>A2</ID></R>`n2026-12-03 10:00:01.000,<R><CA_ERRORFLG>9</CA_ERRORFLG><ID>A1</ID></R>`n"
    })
    Invoke-BothModes $p4Zip 'P4: Expand spill parity' @{ Section = @('trace', 'access'); TraceXmlMode = 'Expand'; AccessXmlMode = 'Expand' }
    Invoke-BothModes $p4Zip 'P4: Raw spill parity' @{ Section = @('trace', 'access'); TraceXmlMode = 'Raw'; AccessXmlMode = 'Raw' }
    [void](& $analyzer -ZipPath $p4Zip -OutputPath $p4Out -WorkPath $p4Work -KeepWork -Section trace, access)
    Assert-Equal 0 @(Get-ChildItem -LiteralPath $p4Work -Filter '*.spill' -Force -ErrorAction SilentlyContinue).Count 'P4: -KeepWork でも .spill 一時ファイルが残らない'
    $existingSpills = @('.xml-access.spill', '.xml-trace.spill')
    foreach ($name in $existingSpills) { [IO.File]::WriteAllText((Join-Path $p4Work $name), 'preserve') }
    foreach ($sections in @('trace,access', 'core')) {
        [void](& $analyzer -ZipPath $p4Zip -OutputPath $p4Out -WorkPath $p4Work -Section $sections)
        foreach ($name in $existingSpills) {
            Assert-Equal 'preserve' ([IO.File]::ReadAllText((Join-Path $p4Work $name))) "XML 出力の有無にかかわらず既存ファイルを保護 ($sections / $name)"
        }
        Assert-Equal 2 @(Get-ChildItem -LiteralPath $p4Work -Filter '*.spill' -Force).Count '今回作成した XML 一時ファイルだけ削除'
    }

    # R1: JMeter 100x200 + Normal 7x200 + 3x500 -> HTTP 応答 alert highlight, 総合評価 distinguishes JMeter=0 vs Normal=3, 次に確認すること includes MW
    $r1MwZip = Join-Path $caseDir 'r1-mw.zip'
    $r1AllOkZip = Join-Path $caseDir 'r1-allok.zip'
    $r1Sb = [Text.StringBuilder]::new()
    $r1OkSb = [Text.StringBuilder]::new()
    for ($i = 0; $i -lt 100; $i++) {
        $ln = '10.1.0.1 - - [03/Dec/2026:10:00:00 +0900] "GET /load HTTP/1.1" 200 10 "-" "Apache-HttpClient/4.5.13"'
        [void]$r1Sb.AppendLine($ln); [void]$r1OkSb.AppendLine($ln)
    }
    for ($i = 0; $i -lt 7; $i++) {
        $ln = '10.2.0.1 - - [03/Dec/2026:10:00:01 +0900] "GET /app HTTP/1.1" 200 10 "-" "Mozilla/5.0"'
        [void]$r1Sb.AppendLine($ln); [void]$r1OkSb.AppendLine($ln)
    }
    for ($i = 0; $i -lt 3; $i++) {
        [void]$r1Sb.AppendLine('10.2.0.1 - - [03/Dec/2026:10:00:02 +0900] "GET /app HTTP/1.1" 500 10 "-" "Mozilla/5.0"')
        [void]$r1OkSb.AppendLine('10.2.0.1 - - [03/Dec/2026:10:00:02 +0900] "GET /app HTTP/1.1" 200 10 "-" "Mozilla/5.0"')
    }
    New-LogZip $r1MwZip ([ordered]@{ 'front/logs/api/mid/t1/access_log' = $r1Sb.ToString() })
    New-LogZip $r1AllOkZip ([ordered]@{ 'front/logs/api/mid/t1/access_log' = $r1OkSb.ToString() })
    $r1MwOut = Join-Path $caseDir 'r1-mw.xlsx'
    $r1OkOut = Join-Path $caseDir 'r1-ok.xlsx'
    [void](& $analyzer -ZipPath $r1MwZip -OutputPath $r1MwOut -Section core, mwaccess)
    [void](& $analyzer -ZipPath $r1AllOkZip -OutputPath $r1OkOut -Section core, mwaccess)
    $r1MwSum = (Read-Report $r1MwOut)['サマリー']
    $r1OkSum = (Read-Report $r1OkOut)['サマリー']
    $r1Lead = Get-OverviewText $r1MwSum '総合評価'
    Assert-Equal $true ($r1Lead.Contains('JMeter に 5xx はありませんが、通常リクエストに 5xx 応答が 3 件')) "R1: 総合評価が JMeter 0 件と通常リクエスト 3 件を区別 (実際: $r1Lead)"
    $r1HttpRow = @($r1MwSum.row | Where-Object { $_.FirstChild.InnerText -eq 'HTTP 応答' })[0]
    $r1OkHttpRow = @($r1OkSum.row | Where-Object { $_.FirstChild.InnerText -eq 'HTTP 応答' })[0]
    Assert-Equal $true ($r1HttpRow.c[1].GetAttribute('s') -ne $r1OkHttpRow.c[1].GetAttribute('s')) 'R1: 通常リクエスト 5xx で HTTP 応答が強調スタイル (全 200 は非強調)'
    $r1Next = Get-OverviewText $r1MwSum '次に確認すること'
    Assert-Equal $true $r1Next.Contains('MWアクセス集計') "R1: 次に確認することに MW アクセス集計の案内を含む (実際: $r1Next)"

    # R4, R5, R6 + GC jvm fast-skip (no false SQL on Merge Heap Roots)
    $r456Zip = Join-Path $caseDir 'r456.zip'
    New-LogZip $r456Zip ([ordered]@{
        'front/logs/api/app.log' = @(
            '2026-12-03 10:00:01,000 ERROR [c.A] (t1) err1'
            '2026-12-03 10:00:02,000 ERROR [c.A] (t1) err2'
            '2026-12-03 10:00:03,000 INFO  [c.A] (t1) SELECT * FROM T WHERE ID = ?, 1'
            '2026-12-03 10:00:04,000 INFO  [c.A] (t1) SELECT * FROM T WHERE ID = ?'
        ) -join "`n"
        'front/logs/api/tracelog-10.0.0.1' = @(
            '2026-12-03 10:00:01.000,CA Dump!!,<CA><ErrorFlag>1</ErrorFlag><V>1</V></CA>'
            '2026-12-03 10:00:02.000,CA Dump!!,<CA><ErrorFlag>2</ErrorFlag><V>2</V></CA>'
        ) -join "`n"
        'front/logs/api/accesslog-10.0.0.1' = @(
            '2026-12-03 10:00:01.000,<R><CA_ERRORFLG>1</CA_ERRORFLG><V>1</V></R>'
            '2026-12-03 10:00:02.000,<R><CA_ERRORFLG>2</CA_ERRORFLG><V>2</V></R>'
        ) -join "`n"
        'front/logs/api/mid/gctask/gc.log' = @(
            '[2026-12-03T10:00:01.000+0900][1.000s][info][gc] Using G1'
            '[2026-12-03T10:00:02.000+0900][2.000s][info][gc,phases] GC(0)   Merge Heap Roots: 1.2ms'
            '[2026-12-03T10:00:02.005+0900][2.005s][info][gc] GC(0) Pause Young (Normal) (G1 Evacuation Pause) 50M->20M(512M) 5.0ms'
        ) -join "`n"
    })
    $r456Out = Join-Path $caseDir 'r456.xlsx'
    [void](& $analyzer -ZipPath $r456Zip -OutputPath $r456Out -Section core, sql, trace, access, gc -MaxDetailRows 1 -MaxSqlRows 1 -MaxTraceXmlRows 1 -MaxAccessRows 1)
    $r456 = Read-Report $r456Out
    # GC jvm fast-skip: "Merge Heap Roots" in gc.log must NOT be extracted as SQL
    Assert-Equal $false $r456['SQL一覧'].InnerText.Contains('Merge Heap Roots') 'GC fast-skip: gc.log の Merge Heap Roots を SQL 誤抽出しない'
    # R4: Truncation selection rule
    Assert-Equal $true (Get-CellText $r456['AP_エラー一覧'] 'A2').Contains('zip 内の並び順で先に見つかった 1 件を時刻順に並べています (上限に達した後に読み込んだファイル・行は含まれません)') 'R4: AP_エラー一覧の上限注意に選び方を明記'
    Assert-Equal $true (Get-CellText $r456['accesslog一覧'] 'A2').Contains('異常と判定した行のうち、zip 内の並び順で先に見つかった 1 件を時刻順に並べています (上限に達した後に読み込んだファイル・行は含まれません)') 'R4: accesslog一覧の上限注意に選び方を明記'
    Assert-Equal $true $r456['サマリー'].InnerText.Contains('zip 内の並び順で先に見つかった行 (XML の一覧では、異常と判定した行のうち先に見つかった行) を時刻順に並べています') 'R4: サマリーの一覧の上限に選び方を明記'
    # R5: No misleading "0 以外" in titles or Summary conditions
    Assert-Equal 'tracelog XML 一覧 (ErrorFlag が異常な行のみ)' (Get-CellText $r456['tracelog_XML一覧'] 'A1') 'R5: tracelog_XML一覧タイトルは異常な行のみ'
    Assert-Equal 'accesslog 一覧 (CA_ERRORFLG が異常な行のみ)' (Get-CellText $r456['accesslog一覧'] 'A1') 'R5: accesslog一覧タイトルは異常な行のみ'
    Assert-Equal $false $r456['サマリー'].InnerText.Contains('0 以外') 'R5: サマリーに「0 以外」の表記が残らない'
    # R6: SQL condition separates replaced vs unreplaced
    Assert-Equal $true $r456['サマリー'].InnerText.Contains('未置換の行は ? が残っており、そのまま実行できる形ではありません') 'R6: サマリー SQL 条件で未置換は実行不可と明記'

    # R2, R7, R8, R9: GC考察/GC所見/GCグラフ wording & thresholds
    $rGcZip = Join-Path $caseDir 'rgc-wording.zip'
    # Task 1 (r2r7): HeapMax=2048M, 6 points over 60m rising +8MB (SignFloor=10.24MB -> NOT a sign), 10 Young GCs at 0.5s (<100 -> NOT frequent)
    $sbR27 = [Text.StringBuilder]::new()
    [void]$sbR27.AppendLine('[2026-12-03T10:00:00.000+0900][1.000s][info][gc,init] Heap Max Capacity: 2048M')
    [void]$sbR27.AppendLine('[2026-12-03T10:00:00.000+0900][1.000s][info][gc] Using G1')
    $gid = 0
    for ($bi = 0; $bi -lt 6; $bi++) {
        $afterMb = [int](200 + [Math]::Round($bi * 1.6))
        $beforeMb = $afterMb + 50
        $dt = ([datetime]'2026-12-03 10:00:00').AddMinutes($bi * 10)
        $up = 10.0 + $bi * 600.0
        [void]$sbR27.AppendLine(('[{0}+0900][{1:0.000}s][info][gc] GC({2}) Pause Young (Normal) (G1 Evacuation Pause) {3}M->{4}M(1024M) 5.000ms' -f $dt.ToString('yyyy-MM-ddTHH:mm:ss.fff'), $up, $gid, $beforeMb, $afterMb))
        $gid++
    }
    # Add 4 quick young GCs 0.4s apart (total 10 Young GCs < 100, average interval still short if in last burst; make all 10 rapid in a separate task for pure <1s check)
    $sbR2Freq = [Text.StringBuilder]::new()
    [void]$sbR2Freq.AppendLine('[2026-12-03T10:00:00.000+0900][1.000s][info][gc] Using G1')
    for ($qi = 0; $qi -lt 10; $qi++) {
        $dt = ([datetime]'2026-12-03 10:00:01').AddMilliseconds($qi * 400)
        [void]$sbR2Freq.AppendLine(('[{0}+0900][{1:0.000}s][info][gc] GC({2}) Pause Young (Normal) (G1 Evacuation Pause) 50M->20M(512M) 5.000ms' -f $dt.ToString('yyyy-MM-ddTHH:mm:ss.fff'), (1.0 + $qi * 0.4), $qi))
    }
    # Task 3 (r8edge): starts at 10:04:00 -> 10:15:00; 10:00-10:10 bucket has 6 min overlap with 40s pause (~88.9% throughput < 90%)
    $sbR8 = [Text.StringBuilder]::new()
    [void]$sbR8.AppendLine('[2026-12-03T10:04:00.000+0900][1.000s][info][gc] Using G1')
    for ($pi = 0; $pi -lt 80; $pi++) {
        $dt = ([datetime]'2026-12-03 10:04:05').AddSeconds($pi * 4)
        [void]$sbR8.AppendLine(('[{0}+0900][{1:0.000}s][info][gc] GC({2}) Pause Young (Normal) (G1 Evacuation Pause) 80M->40M(512M) 500.000ms' -f $dt.ToString('yyyy-MM-ddTHH:mm:ss.fff'), (6.0 + $pi * 4), $pi))
    }
    [void]$sbR8.AppendLine('[2026-12-03T10:15:00.000+0900][661.000s][info][gc] GC(80) Pause Young (Normal) (G1 Evacuation Pause) 80M->40M(512M) 5.000ms')
    # Task 4 (r9live): HeapMax=500M, live data after GC = 400M (80%), Old = 275M (55%), Humongous = 125M
    $sbR9 = [Text.StringBuilder]::new()
    [void]$sbR9.AppendLine('[2026-12-03T10:00:00.000+0900][1.000s][info][gc,init] Heap Max Capacity: 500M')
    [void]$sbR9.AppendLine('[2026-12-03T10:00:00.000+0900][1.000s][info][gc,init] Heap Region Size: 1M')
    [void]$sbR9.AppendLine('[2026-12-03T10:00:00.000+0900][1.000s][info][gc] Using G1')
    [void]$sbR9.AppendLine('[2026-12-03T10:01:00.000+0900][61.000s][info][gc,heap] GC(0) Old regions: 275->275')
    [void]$sbR9.AppendLine('[2026-12-03T10:01:00.000+0900][61.000s][info][gc,heap] GC(0) Humongous regions: 125->125')
    [void]$sbR9.AppendLine('[2026-12-03T10:01:00.000+0900][61.000s][info][gc] GC(0) Pause Young (Normal) (G1 Evacuation Pause) 450M->400M(500M) 10.000ms')
    [void]$sbR9.AppendLine('[2026-12-03T10:11:00.000+0900][661.000s][info][gc,heap] GC(1) Old regions: 275->275')
    [void]$sbR9.AppendLine('[2026-12-03T10:11:00.000+0900][661.000s][info][gc,heap] GC(1) Humongous regions: 125->125')
    [void]$sbR9.AppendLine('[2026-12-03T10:11:00.000+0900][661.000s][info][gc] GC(1) Pause Young (Normal) (G1 Evacuation Pause) 450M->400M(500M) 10.000ms')
    New-LogZip $rGcZip ([ordered]@{
        'front/logs/api/mid/r2r7/gc.log'   = $sbR27.ToString()
        'front/logs/api/mid/r2freq/gc.log' = $sbR2Freq.ToString()
        'front/logs/api/mid/r8edge/gc.log' = $sbR8.ToString()
        'front/logs/api/mid/r9live/gc.log' = $sbR9.ToString()
    })
    $rGcOut = Join-Path $caseDir 'rgc-wording.xlsx'
    [void](& $analyzer -ZipPath $rGcZip -OutputPath $rGcOut -Section gc)
    $rGc = Read-Report $rGcOut
    $rGcIns = @{}
    foreach ($rec in (Get-TableRows $rGc['GC考察'])) { $rGcIns[$rec['ECS タスクID'] + '|' + $rec['観点']] = $rec }
    # R2: Young GC threshold includes 100 回以上, promotion includes 1 MB/秒以上, metaspace includes 32 MB 以上 and 再起動
    Assert-Equal $true $rGcIns['r2freq|割り当て速度・昇格 (Young 領域の使われ方)']['判定のしきい値'].Contains('100 回以上') 'R2: GC考察の Young GC しきい値に「100 回以上」を含む'
    Assert-Equal $true $rGcIns['r2freq|割り当て速度・昇格 (Young 領域の使われ方)']['判定のしきい値'].Contains('1 MB/秒以上') 'R2: GC考察の昇格しきい値に「1 MB/秒以上」を含む'
    Assert-Equal '良好' $rGcIns['r2freq|割り当て速度・昇格 (Young 領域の使われ方)']['判定'] 'R2: Young 10 回・0.4 秒間隔は 100 回未満のため注意にしない'
    Assert-Equal $true ($rGcIns['r2freq|メタスペース']['判定のしきい値'].Contains('32 MB 以上') -and $rGcIns['r2freq|メタスペース']['判定のしきい値'].Contains('再起動')) 'R2: GC考察のメタスペースしきい値に 32 MB 以上・再起動除外を含む'
    # R7: 2048 MB heap SignFloor = 10.24 MB, 8 MB rise is NOT a sign
    Assert-Equal $true $rGcIns['r2r7|メモリリーク (GC 後ヒープの増加傾向)']['判定のしきい値'].Contains('10.24 MB') 'R7: 2048 MB ヒープの兆候下限 10.24 MB を GC考察しきい値に表示'
    Assert-Equal '評価不可' $rGcIns['r2r7|メモリリーク (GC 後ヒープの増加傾向)']['判定'] 'R7: 8 MB 増加 (< 10.24 MB) は増加の兆候 (注意) にしない'
    # R8: Edge 6-min window throughput wording in GC所見 / GCグラフ (and header unchanged)
    $r8Find = @((Get-TableRows $rGc['GC所見']) | Where-Object { $_['ECS タスクID'] -eq 'r8edge' -and $_['項目'] -like '*スループット*' })
    Assert-Equal $true ($r8Find.Count -ge 1 -and $r8Find[0]['状況 (詳細な説明)'].Contains('6.0 分')) "R8: 端の 6 分区間スループットを 10 分間と書かず 6.0 分と明記 (実際: $($r8Find[0]['状況 (詳細な説明)']))"
    Assert-Equal $true ((Get-TableRows $rGc['GC分析'])[0].Contains('最低スループット(10 分間, %)')) 'R8: GC分析の列見出しは維持'
    # R9: Region chart evaluation compares live data 80% against 70%/85%, not Old 55%
    $r9ChartText = $rGc['GCグラフ'].InnerText
    Assert-Equal $true ($r9ChartText.Contains('生存データ量 (10 分ごとの GC 後ヒープの最小値のうち、最大の値) が最大ヒープの 80.0% と多くなっています (基準: 70% 以上で警告、85% 以上で重大)') -and $r9ChartText.Contains('Old 領域は最大 275.0 MB (最大ヒープの 55.0%)')) 'R9: GCグラフ領域評価で生存データ量 80% と Old 最大 55% を区別して表記'

    # 原因分類: 規則は上から順に調べて最初に一致したものを使うため、代表的なメッセージと分類の組で、順序や条件の崩れを検出する
    # (DB に接続できない障害と接続プールの枯渇、HTTP クライアントの接続プールの枯渇、ファイル名などに含まれるメッセージ ID に似た文字列、総称の例外など)
    $causeTable = @'
java.lang.ClassNotFoundException: jp.example.Missing => ライブラリ・モジュール不整合
java.lang.NoClassDefFoundError: jp/example/Foo => ライブラリ・モジュール不整合
javax.persistence.EntityNotFoundException: Unable to find jp.example.Order with id 12 => データ・リソース不存在
org.hibernate.ObjectNotFoundException: No row with the given identifier exists: [Order#1] => データ・リソース不存在
org.springframework.orm.ObjectRetrievalFailureException: Object of class [Order] with identifier [1]: not found => データ・リソース不存在
javax.persistence.NoResultException: No entity found for query => データ・リソース不存在
org.springframework.dao.EmptyResultDataAccessException: Incorrect result size: expected 1, actual 0 => データ・リソース不存在
org.springframework.dao.IncorrectResultSizeDataAccessException: Incorrect result size: expected 1, actual 2 => アプリケーション不具合(想定外データ)
javax.persistence.NonUniqueResultException: query did not return a unique result: 2 => アプリケーション不具合(想定外データ)
javax.ws.rs.NotFoundException: HTTP 404 Not Found => 連携先API クライアントエラー(4xx)
javax.ws.rs.NotFoundException: RESTEASY003210: Could not find resource for full path: http://x/y => 不正なリクエスト(URL・メソッド)
org.springframework.web.client.HttpClientErrorException$NotFound: 404 Not Found: [no body] => 連携先API クライアントエラー(4xx)
java.sql.SQLFeatureNotSupportedException: getObject is not supported => DB・SQLエラー(その他)
javax.transaction.NotSupportedException: BaseTransaction.checkTransactionState - ARJUNA016051 => トランザクション異常
javax.transaction.NotSupportedException: nested transaction not supported => トランザクション異常
javax.ws.rs.NotSupportedException: HTTP 415 Unsupported Media Type => 不正なリクエスト(URL・メソッド)
javax.ws.rs.NotAllowedException: RESTEASY003650: No resource method found for POST => 不正なリクエスト(URL・メソッド)
org.springframework.web.HttpRequestMethodNotSupportedException: Request method 'POST' not supported => 不正なリクエスト(URL・メソッド)
session timed out => セッション切れ・CSRF
jp.example.SessionTimeoutException: セッションがタイムアウトしました => セッション切れ・CSRF
セッションタイムアウトのためログイン画面へ遷移します => セッション切れ・CSRF
java.lang.IllegalStateException: UT000010: Session is invalid abc => セッション切れ・CSRF
java.net.SocketTimeoutException: Read timed out => タイムアウト
java.util.concurrent.TimeoutException => タイムアウト
トランザクションがタイムアウトしました => トランザクションタイムアウト
java.sql.SQLTransientConnectionException: HikariPool-1 - Connection is not available, request timed out after 30000ms. => DB接続プール枯渇
javax.resource.ResourceException: IJ000453: Unable to get managed connection for java:/DS|Caused by: javax.resource.ResourceException: IJ000655: No managed connections available within configured blocking timeout (30000 [ms]) => DB接続プール枯渇
javax.resource.ResourceException: IJ000453: Unable to get managed connection for java:/DS|Caused by: javax.resource.ResourceException: IJ031084: Unable to create connection|Caused by: org.postgresql.util.PSQLException: Connection to db.example:5432 refused. Check that the hostname and port are correct|Caused by: java.net.ConnectException: Connection refused => DB接続障害
org.springframework.jdbc.CannotGetJdbcConnectionException: Failed to obtain JDBC Connection|Caused by: com.mysql.cj.jdbc.exceptions.CommunicationsException: Communications link failure => DB接続障害
org.hibernate.exception.JDBCConnectionException: Unable to acquire JDBC Connection|Caused by: org.postgresql.util.PSQLException: The connection attempt failed.|Caused by: java.net.SocketTimeoutException: connect timed out => DB接続障害
java.sql.SQLTransientConnectionException: HikariPool-1 - Connection is not available, request timed out after 30000ms.|Caused by: java.sql.SQLNonTransientConnectionException: Could not connect to address=(host=x) => DB接続障害
org.postgresql.util.PSQLException: Connection to db.example:5432 refused. Check that the hostname and port are correct and that the postmaster is accepting TCP/IP connections. => DB接続障害
org.postgresql.util.PSQLException: FATAL: Timed-out waiting to acquire database connection => DB接続障害
org.postgresql.util.PSQLException: FATAL: sorry, too many clients already => DB接続障害
org.hibernate.exception.GenericJDBCException: Unable to acquire JDBC Connection => DB接続プール枯渇
データベース接続に失敗しました => DB接続障害
DB接続エラー: 接続できません => DB接続障害
org.postgresql.util.PSQLException: ERROR: canceling statement due to lock timeout => DBロック待ちタイムアウト
org.postgresql.util.PSQLException: ERROR: canceling statement due to statement timeout => SQL実行タイムアウト
org.postgresql.util.PSQLException: ERROR: canceling statement due to user request => SQL実行タイムアウト
org.postgresql.util.PSQLException: ERROR: deadlock detected => DBデッドロック
com.mysql.cj.jdbc.exceptions.MySQLTransactionRollbackException: Lock wait timeout exceeded; try restarting transaction => DBロック待ちタイムアウト
com.mysql.cj.jdbc.exceptions.MySQLTransactionRollbackException: Deadlock found when trying to get lock; try restarting transaction => DBデッドロック
ORA-17006: Invalid column name => DB・SQLエラー(その他)
ORA-17002: I/O error: Connection reset => DB接続障害
java.sql.SQLRecoverableException: Closed Connection => DB接続障害
org.springframework.dao.DataIntegrityViolationException: could not execute statement; Duplicate entry '1' for key => 一意制約違反
org.postgresql.util.PSQLException: ERROR: relation "orders" does not exist => SQL文法・DBオブジェクト不備
Salesforce への接続がタイムアウトしました: java.net.SocketTimeoutException: Read timed out => タイムアウト
jp.example.salesforce.SfClientException: 連携失敗|Caused by: java.net.ConnectException: Connection refused => 連携先への接続失敗
jp.example.salesforce.SfClientException: x|Caused by: java.lang.NullPointerException => NullPointerException
Salesforce API エラー: [{"message":"No such column","errorCode":"INVALID_FIELD"}] => Salesforce連携エラー
Salesforce 連携でエラーが発生しました => Salesforce連携エラー
[{"message":"Session expired or invalid","errorCode":"INVALID_SESSION_ID"}] => Salesforce認証エラー
SOQL の実行に失敗しました => Salesforce連携エラー
org.springframework.web.client.HttpClientErrorException$Unauthorized: 401 Unauthorized: [no body] => 認証エラー
org.springframework.web.client.HttpClientErrorException$TooManyRequests: 429 Too Many Requests => APIスロットリング(流量制限)
org.springframework.web.client.HttpServerErrorException$InternalServerError: 500 Internal Server Error => 連携先API サーバーエラー(5xx)
org.springframework.web.client.HttpServerErrorException$ServiceUnavailable: 503 Service Unavailable => 連携先への接続失敗
org.springframework.web.client.HttpServerErrorException$GatewayTimeout: 504 Gateway Timeout => タイムアウト
org.springframework.web.client.ResourceAccessException: I/O error on GET request for "http://x": Connection refused => 連携先への接続失敗
java.net.UnknownHostException: api.example.internal => 名前解決失敗
javax.net.ssl.SSLHandshakeException: PKIX path building failed => SSL/TLSエラー
java.io.IOException: Broken pipe => クライアント切断
java.net.SocketException: Connection reset => 連携先への接続失敗
software.amazon.awssdk.services.s3.model.S3Exception: Access Denied (Service: S3, Status Code: 403, Request ID: X) => AWS認証・権限エラー
com.amazonaws.services.s3.model.AmazonS3Exception: Access Denied (Service: Amazon S3; Status Code: 403; Error Code: AccessDenied; Request ID: X) => AWS認証・権限エラー
software.amazon.awssdk.services.sqs.model.SqsException: User: arn:aws:sts::1:assumed-role/x is not authorized to perform: sqs:SendMessage => AWS認証・権限エラー
software.amazon.awssdk.core.exception.SdkClientException: Unable to execute HTTP request: Connect to s3 timed out => AWSサービス呼び出しエラー
org.springframework.security.access.AccessDeniedException: Access is denied => 認可(権限)エラー
java.nio.file.AccessDeniedException: /tmp/x => ファイルI/Oエラー
java.io.FileNotFoundException: /tmp/a.csv (No such file or directory) => ファイルI/Oエラー
java.nio.file.NoSuchFileException: /tmp/x.csv => ファイルI/Oエラー
java.util.MissingResourceException: Can't find bundle for base name messages, locale ja => 設定不備
Could not resolve placeholder 'x.y' in value "${x.y}" => 設定不備
org.springframework.beans.factory.BeanCreationException: Error creating bean with name 'a' => 起動・デプロイ失敗
org.hibernate.LazyInitializationException: could not initialize proxy - no Session => Hibernateセッション・遅延ロード
HHH000104: firstResult/maxResults specified with collection fetch; applying in memory! => Hibernate性能警告
WFLYEJB0034: EJB Invocation failed on component X for method|java.lang.NullPointerException => NullPointerException
WFLYEJB0034: EJB Invocation failed on component X for method|jp.example.BizCheckException: 在庫がありません => EJB呼び出しエラー
UT005023: Exception handling request to /api/x => リクエスト処理中の未捕捉例外
ARJUNA012117: TransactionReaper::check timeout for TX 0:ffff => トランザクションタイムアウト
org.springframework.transaction.UnexpectedRollbackException: Transaction silently rolled back => トランザクション異常
javax.ejb.EJBTransactionRolledbackException: Transaction rolled back => トランザクション異常
java.lang.OutOfMemoryError: Java heap space => メモリ不足
java.lang.StackOverflowError => スタックオーバーフロー
jp.example.BusinessException: 在庫が不足しています => 業務エラー
対象データが存在しません id=1 => データ・リソース不存在
slow query detected: took 5300 ms => 処理遅延
java.lang.IllegalArgumentException: bad => 不正な引数・状態
java.util.NoSuchElementException: No value present => アプリケーション不具合(想定外データ)
org.springframework.web.bind.MethodArgumentNotValidException: Validation failed for argument [0] => 入力値検証エラー
com.fasterxml.jackson.core.JsonParseException: Unexpected character ('<') => リクエスト・電文形式不正
org.springframework.web.multipart.MaxUploadSizeExceededException: Maximum upload size exceeded => リクエストサイズ超過
java.util.concurrent.RejectedExecutionException: Task x rejected from y => スレッド・同時実行数枯渇
org.apache.http.conn.ConnectionPoolTimeoutException: Timeout waiting for connection from pool => HTTP接続プール枯渇
org.apache.http.NoHttpResponseException: api.example:443 failed to respond => 連携先への接続失敗
予期しないエラーが発生しました => リクエスト処理中の未捕捉例外
javax.transaction.RollbackException: ARJUNA016053: Could not commit transaction. => トランザクション異常
javax.transaction.RollbackException: ARJUNA016102: The transaction is not active! Uid is 0:ffff => トランザクション異常
WFLYCTL0348: Timeout after [300] seconds waiting for service container stability. Operation will roll back. => 起動・デプロイ失敗
input000001.csv の取込でエラー => 未分類の例外・エラー
output000010.csv を出力しました error=0 => 未分類の例外・エラー
jp.example.OrderNotFoundException => データ・リソース不存在
jp.example.OrderNotFoundException: 注文が見つかりません id=1 => データ・リソース不存在
java.sql.SQLIntegrityConstraintViolationException: Column 'x' cannot be null => DB制約違反
java.sql.SQLIntegrityConstraintViolationException: Duplicate entry '1' for key 'PRIMARY' => 一意制約違反
org.apache.ibatis.exceptions.TooManyResultsException: Expected one result (or null) to be returned by selectOne(), but found: 2 => アプリケーション不具合(想定外データ)
RESTEASY004655: Unable to invoke request: org.apache.http.conn.ConnectionPoolTimeoutException: Timeout waiting for connection from pool => HTTP接続プール枯渇
software.amazon.awssdk.core.exception.SdkClientException: Unable to execute HTTP request: Acquire operation took longer than the configured maximum time. => HTTP接続プール枯渇
org.apache.tomcat.jdbc.pool.PoolExhaustedException: [main] Timeout: Pool empty. Unable to fetch a connection in 30 seconds => DB接続プール枯渇
UT005013: An IOException occurred: java.io.IOException: UT000128: Remote peer closed connection before all data could be read => クライアント切断
UT005071: Undertow request failed HttpServerExchange{ GET /x}: java.util.concurrent.RejectedExecutionException: XNIO007007: Thread is terminating => スレッド・同時実行数枯渇
UT000020: Connection terminated as request was larger than 10485760 => リクエストサイズ超過
WFLYCTL0013: Operation ("deploy") failed => 起動・デプロイ失敗
MSC000001: Failed to start service jboss.deployment.unit.x => 起動・デプロイ失敗
HHH000342: Could not obtain connection to query metadata : Connection refused => 連携先への接続失敗
HHH000100: Fail-safe cleanup (collections) => 非推奨機能・設定
org.springframework.web.client.HttpClientErrorException$BadRequest: 400 Bad Request: [{"message":"x"}] => 連携先API クライアントエラー(4xx)
連携先 API 呼び出しエラー status=500 => 連携先API サーバーエラー(5xx)
CSRF トークンが一致しません => セッション切れ・CSRF
org.postgresql.util.PSQLException: FATAL: password authentication failed for user "app" => DB接続障害
org.postgresql.util.PSQLException: 接続試行は失敗しました。 => DB接続障害
db-master.example:5432 への接続が拒絶されました。ホスト名とポート番号が正しいことと、postmaster がTCP/IP接続を受け付けていることを確認してください。 => DB接続障害
Please reduce your request rate. (Service: Amazon S3; Status Code: 503; Error Code: SlowDown) => APIスロットリング(流量制限)
処理が slowdown しています 遅延 3 秒 => 処理遅延
java.lang.UnsupportedOperationException: x => アプリケーション不具合(想定外データ)
java.lang.NullPointerException: Cannot invoke "x" because "y" is null => NullPointerException
jp.example.FileNotFoundException: x => ファイルI/Oエラー
WFLYWELD0001 something => JBoss EAP ミドルウェア(その他)
UT010094: x => JBoss EAP ミドルウェア(その他)
例外が発生しました => 未分類の例外・エラー
処理中にエラーが発生しました => 未分類の例外・エラー
java.sql.SQLException: Closed Connection => DB接続障害
Remote peer closed connection => クライアント切断
開始しました => 未分類
'@
    $causeCases = @(foreach ($line in ($causeTable -split "`r?`n")) { $sep = $line.LastIndexOf(' => ', [StringComparison]::Ordinal); , @($line.Substring(0, $sep), $line.Substring($sep + 4)) })
    $causeLog = [Text.StringBuilder]::new()
    for ($i = 0; $i -lt $causeCases.Count; $i++) {
        [void]$causeLog.AppendLine(('2026-12-03 10:{0:00}:{1:00},000 ERROR [app.Case{2:000}] (t) {3}' -f [int][Math]::Floor($i / 60), ($i % 60), $i, $causeCases[$i][0]))
    }
    # 全角数字の日付で始まる行 (.NET の \d は全角の数字にも一致する) があっても、時刻のない行として読み、解析を続ける
    $wideLog = "2026-12-03 10:00:00,000 ERROR [app.Wide] (t) before`n２０２６-１２-０３ １０:００:０１,000 ERROR [app.Wide] (t) wide`n10:00:0２ wide`n2026-12-03 10:00:03,000 ERROR [app.Wide] (t) after`n"
    $wideAccess = "10.0.0.1 - - [０３/Dec/2026:10:00:00 +0900] `"GET /a HTTP/1.1`" 200 10 5`n10.0.0.1 - - [03/Dec/2026:10:00:01 +0900] `"GET /a HTTP/1.1`" 200 10 5`n"

    # GC: Mixed GC 後の増加の下限 (JVM ごとの値)・Full GC の原因の並び・GC 方式に合わせた対応・新しい JDK の行の形式
    $gcBase = [datetime]'2026-12-03 10:00:00'
    function Format-GcLine([datetime]$Time, [string]$Tag, [string]$Text) {
        return ('[{0:yyyy-MM-ddTHH:mm:ss.fff}+0900][{1:0.000}s][info][{2}] {3}' -f $Time, ($Time - $gcBase).TotalSeconds, $Tag, $Text)
    }
    function New-MixedGcLog([int]$HeapMb, [int]$Base, [int]$Rise, [int]$StepSec = 1200) {
        # StepSec 秒ごとに、並行サイクル → Mixed GC の連続 → Young GC。Mixed GC の終わりのヒープを期間中に Rise MB 増やす
        $lines = [Collections.Generic.List[string]]::new()
        $lines.Add((Format-GcLine $gcBase 'gc' 'Using G1'))
        $lines.Add((Format-GcLine $gcBase 'gc,init' ('Heap Max Capacity: {0}M' -f $HeapMb)))
        $id = 0
        for ($k = 0; $k -lt 9; $k++) {
            $after = [int][Math]::Round($Base + $Rise * $k / 8)
            foreach ($kind in 'Concurrent Start', 'Prepare Mixed', 'Mixed', 'Normal') {
                $v = if ($kind -eq 'Mixed') { $after } else { $Base + 20 }
                $lines.Add((Format-GcLine $gcBase.AddSeconds(300 + $StepSec * $k + 20 * ($id % 4)) 'gc' ('GC({0}) Pause Young ({1}) (G1 Evacuation Pause) {2}M->{3}M({4}M) 20.000ms' -f $id, $kind, ($Base + 60), $v, $HeapMb)))
                $id++
            }
        }
        return ($lines -join "`n") + "`n"
    }
    $gcParallel = [Collections.Generic.List[string]]::new()
    $gcParallel.Add((Format-GcLine $gcBase 'gc' 'Using Parallel'))
    $gcParallel.Add((Format-GcLine $gcBase 'gc,init' 'Heap Max Capacity: 1G'))
    $id = 0
    foreach ($cause in 'Metadata GC Threshold', 'System.gc()', 'System.gc()', 'Ergonomics', 'Ergonomics', 'Ergonomics') {
        $gcParallel.Add((Format-GcLine $gcBase.AddMinutes(1 + 5 * $id) 'gc' ('GC({0}) Pause Full ({1}) 700M->400M(1024M) 1200.000ms' -f $id, $cause)))
        $id++
    }
    $gcNew = [Collections.Generic.List[string]]::new()
    $gcNew.Add((Format-GcLine $gcBase 'gc' 'Using G1'))
    $id = 0
    foreach ($text in 'Reaching safepoint: 2000 ns, At safepoint: 300 ns, Total: 5000000 ns',                                                          # JDK 17
        'Reaching safepoint: 2000 ns, Cleanup: 10 ns, At safepoint: 300 ns, Total: 6000000 ns',                                                        # JDK 21
        'Reaching safepoint: 2000 ns, Cleanup: 10 ns, At safepoint: 300 ns, Leaving safepoint: 100 ns, Total: 7000000 ns',                              # JDK 21.0.8 以降
        'Reaching safepoint: 2000 ns, At safepoint: 300 ns, Leaving safepoint: 100 ns, Total: 8000000 ns, Threads: 10 runnable, 100 total') {
        $gcNew.Add((Format-GcLine $gcBase.AddMinutes(1 + $id) 'safepoint' ('Safepoint "G1CollectForAllocation", Time since last: 1000 ns, ' + $text)))
        $id++
    }
    foreach ($phase in 'Pre Evacuate Collection Set: 1.0ms', 'Merge Heap Roots: 2.0ms', 'Evacuate Collection Set: 30.0ms', 'Merge Optional Heap Roots: 3.0ms',
        'Evacuate Optional Collection Set: 20.0ms', 'Post Evacuate Collection Set: 4.0ms', 'Other: 5.0ms') {
        $gcNew.Add((Format-GcLine $gcBase.AddMinutes(10) 'gc,phases' ('GC(0)   ' + $phase)))
    }
    $id = 0
    foreach ($suffix in '', ' (Evacuation Failure: Pinned)', ' (Evacuation Failure: Allocation)', ' (Evacuation Failure: Allocation / Pinned)', ' (Evacuation Failure)') {
        $gcNew.Add((Format-GcLine $gcBase.AddMinutes(10 + $id) 'gc' ('GC({0}) Pause Young (Mixed) (G1 Evacuation Pause){1} 90M->50M(200M) 65.000ms' -f $id, $suffix)))
        $id++
    }
    $gcNew.Add((Format-GcLine $gcBase.AddMinutes(20) 'gc' 'GC(9) Pause Full (G1 Compaction Pause) 190M->150M(200M) 900.000ms'))
    $gcCms = 'CommandLine flags: -XX:MaxHeapSize=1073741824 -XX:+UseConcMarkSweepGC' + "`n" +
        '2026-12-03T10:01:00.000+0900: 60.000: [Full GC (Allocation Failure) 2026-12-03T10:01:00.000+0900: 60.000: [CMS: 600000K->500000K(700000K), 1.2000000 secs] 900000K->500000K(1000000K), [Metaspace: 50000K->50000K(1099776K)], 1.2000000 secs] [Times: user=1.20 sys=0.00, real=1.20 secs]' + "`n"
    # 5xx の集中: リクエスト数の割合と比べて判定する (2 タスクで均等な場合も、どちらかの 5xx の割合は必ず 50% 以上になる)
    function New-StatusAccessLog([string[]]$Status) {
        $sb = [Text.StringBuilder]::new()
        for ($i = 0; $i -lt $Status.Count; $i++) {
            [void]$sb.Append(('10.0.0.1 - - [03/Dec/2026:10:{0:00}:{1:00} +0900] "GET /a HTTP/1.1" {2} 10 5' -f [int][Math]::Floor($i / 60), ($i % 60), $Status[$i])).Append("`n")
        }
        return $sb.ToString()
    }
    # 同じ種類のメッセージの集約: 可変値 (UUID・16 進数・数字) だけが違うメッセージを 1 つにまとめ、例外クラス名と最後の Caused by を取り出す
    $normLines = [Collections.Generic.List[string]]::new()
    $normSec = 0
    foreach ($normMsg in '注文 12345 (3f2504e0-4f89-11d3-9a0c-0305e82c3301) の登録に失敗 session=9f86d081884c addr=0x7ffd01 code=ab12',
        '注文 7 (00000000-0000-0000-0000-000000000001) の登録に失敗 session=0123456789ab addr=0x1 code=9f00',
        '注文 １２ (AAAAAAAA-BBBB-CCCC-DDDD-EEEEEEEEEEEE) の登録に失敗 session=ffffffffffff addr=0xAB code=00ff') {
        $normLines.Add(('2026-12-03 11:00:{0:00},000 ERROR [app.Norm] (t) {1}' -f $normSec++, $normMsg))
    }
    foreach ($normId in 1, 22) {
        $normLines.Add(('2026-12-03 11:01:{0:00},000 ERROR [app.Cause] (t) Error in batch {1}: failed' -f $normSec++, $normId))
        $normLines.Add('jp.example.Outer$InnerException: outer Caused by: not a cause')
        $normLines.Add("`tat jp.example.Outer.run(Outer.java:1)")
        $normLines.Add('Caused by: java.io.IOException: first')
        $normLines.Add("`tat jp.example.Mid.run(Mid.java:2)")
        $normLines.Add(('  Caused by: java.net.ConnectException: Connection refused: host-{0}' -f $normId))
        $normLines.Add("`t... 12 more")
    }
    $fixZip = Join-Path $caseDir 'review-fixes.zip'
    New-LogZip $fixZip ([ordered]@{
        'front/logs/api/application.log'       = $causeLog.ToString()
        'front/logs/api/norm.log'              = ($normLines -join "`n") + "`n"
        'back/logs/api/wide.log'               = $wideLog
        'back/logs/api/mid/wide/access_log.log' = $wideAccess
        'front/logs/api/mid/mix08/gc.log'      = (New-MixedGcLog 2048 500 8 600)      # 24 時間以内に最大ヒープの 5% に達するペースでも、増加量が下限 (10.24 MB) 未満なら良好
        'front/logs/api/mid/mix16/gc.log'      = (New-MixedGcLog 2048 500 16)
        'front/logs/api/mid/mixsmall/gc.log'   = (New-MixedGcLog 200 100 6)
        'front/logs/api/mid/parallel/gc.log'   = ($gcParallel -join "`n") + "`n"
        'front/logs/api/mid/newjdk/gc.log'     = ($gcNew -join "`n") + "`n"
        'front/logs/api/mid/cms/gc.log'        = $gcCms
        'back/logs/even/mid/even1/access_log.log' = (New-StatusAccessLog (@('200') * 188 + @('500') * 52))
        'back/logs/even/mid/even2/access_log.log' = (New-StatusAccessLog (@('200') * 192 + @('500') * 48))
        'back/logs/skew/mid/skew1/access_log.log' = (New-StatusAccessLog (@('200') * 210 + @('500') * 30))
        'back/logs/skew/mid/skew2/access_log.log' = (New-StatusAccessLog (@('200') * 230 + @('500') * 10))
        'back/logs/codes/mid/code1/access_log.log' = (New-StatusAccessLog @(400..428))
        'back/logs/same/mid/same1/access_log.log' = (New-StatusAccessLog @('200', '200', '200'))      # すべてのタスクが同じ件数
        'back/logs/same/mid/same2/access_log.log' = (New-StatusAccessLog @('200', '200', '200'))
    })
    $fixArgs = @{ Section = @('core', 'gc', 'mwaccess', 'task') }
    Invoke-BothModes $fixZip '原因分類・全角数字・GC の修正' $fixArgs
    $fixOut = Join-Path $caseDir 'review-fixes.xlsx'
    [void](& $analyzer -ZipPath $fixZip -OutputPath $fixOut @fixArgs)
    $fix = Read-Report $fixOut
    $fixRows = @((Get-TableRows $fix['AP_エラー一覧']) | Where-Object { $_['ロガー'] -like 'app.Case*' } | Sort-Object { $_['ロガー'] })
    Assert-Equal $causeCases.Count $fixRows.Count '原因分類: 全メッセージを一覧に出力'
    $causeBad = @(for ($i = 0; $i -lt $causeCases.Count; $i++) {
            if ($fixRows[$i]['原因分類'] -cne $causeCases[$i][1]) { '[{0}] 期待値 {1} / 実際 {2}' -f $causeCases[$i][0], $causeCases[$i][1], $fixRows[$i]['原因分類'] }
        })
    Assert-Equal '' ($causeBad -join "`n") '原因分類: 代表的なメッセージの分類'
    $normRow = @((Get-TableRows $fix['AP_エラー分析']) | Where-Object { $_['ロガー'] -eq 'app.Norm' })
    Assert-Equal '1:3' ('{0}:{1}' -f $normRow.Count, $normRow[0]['件数']) 'UUID・16 進数・数字だけが違うメッセージを 1 種類にまとめる'
    $causeRow = @((Get-TableRows $fix['AP_エラー分析']) | Where-Object { $_['ロガー'] -eq 'app.Cause' })
    Assert-Equal '1:2' ('{0}:{1}' -f $causeRow.Count, $causeRow[0]['件数']) '番号だけが違う例外を 1 種類にまとめる'
    Assert-Equal $true ((@($causeRow[0].Values) -join '|').Contains(('jp.example.Outer$InnerException' + "`n" + '根本原因: java.net.ConnectException: Connection refused: host-1'))) '例外クラス名と、最後の Caused by の取り出し'
    $wideRows = @((Get-TableRows $fix['AP_エラー一覧']) | Where-Object { $_['ロガー'] -eq 'app.Wide' })
    Assert-Equal 2 $wideRows.Count '全角数字の日付の行は時刻のある行として扱わない'
    $fixIns = @{}
    foreach ($rec in (Get-TableRows $fix['GC考察'])) { $fixIns[$rec['ECS タスクID'] + '|' + $rec['観点']] = $rec }
    $mixView = 'Mixed GC 後のヒープの推移 (リークの指標)'
    Assert-Equal '良好,注意,注意' (@('mix08', 'mix16', 'mixsmall' | ForEach-Object { $fixIns["$_|$mixView"]['判定'] }) -join ',') 'I1: Mixed GC 後の増加は JVM ごとの下限以上の場合だけ注意'
    Assert-Equal $true ($fixIns["mix08|$mixView"]['判定のしきい値'].Contains('増加量 10.24 MB 以上') -and $fixIns["mix08|$mixView"]['考察'].Contains('10.24 MB 未満')) 'I1: 2,048 MB のヒープでは下限 10.24 MB を表示'
    Assert-Equal $true $fixIns["mixsmall|$mixView"]['判定のしきい値'].Contains('増加量 5 MB 以上') 'I1: 小さいヒープの下限は 5 MB のまま'
    $fullView = 'Full GC と Full GC 後のヒープ'
    Assert-Equal $true $fixIns["parallel|$fullView"]['根拠 (GC ログの数値)'].Contains('原因: Ergonomics 3 回、System.gc() 2 回、Metadata GC Threshold 1 回') 'Full GC の原因は回数の多い順'
    Assert-Equal 'False,False' (@('G1ReservePercent', 'CMSInitiating' | ForEach-Object { $fixIns["parallel|$fullView"]['確認・対応'].Contains($_) }) -join ',') 'Parallel GC に G1・CMS のオプションを案内しない'
    Assert-Equal 'False,True' (@('G1ReservePercent', 'CMSInitiatingOccupancyFraction' | ForEach-Object { $fixIns["cms|$fullView"]['確認・対応'].Contains($_) }) -join ',') 'CMS には CMS のオプションを案内'
    Assert-Equal $true $fixIns["newjdk|$fullView"]['確認・対応'].Contains('-XX:G1ReservePercent') 'G1 には G1 のオプションを案内'
    Assert-Equal $true $fixIns['newjdk|安全点 (safepoint) の停止と到達時間 (TTSP)']['根拠 (GC ログの数値)'].StartsWith('安全点 4 回・') '安全点: JDK 17 / 21 / 21.0.8 以降 / 最新の形式をすべて読み取る'
    $phaseText = $fixIns['newjdk|G1 のフェーズの内訳 (Young / Mixed GC)']['根拠 (GC ログの数値)']
    Assert-Equal $true ($phaseText.Contains('前処理 6.00 ms') -and $phaseText.Contains('(Evacuate Collection Set) 50.00 ms')) "Mixed GC の Optional のフェーズを合計に含める ($phaseText)"
    $evacView = '退避失敗 (to-space exhausted / Evacuation Failure)'
    Assert-Equal $true $fixIns["newjdk|$evacView"]['根拠 (GC ログの数値)'].StartsWith('退避失敗 3 回・') '固定リージョン (Pinned) だけの Evacuation Failure は空き不足の退避失敗に数えない'
    $err5Rows = @((Get-SheetRows $fix['ECS突合せ']).ToArray() | Where-Object { [string]$_['G'] -like '*5xx 応答*' })
    Assert-Equal '高:skew1,中:even1' (($err5Rows | ForEach-Object { '{0}:{1}' -f $_['B'], $_['E'] }) -join ',') 'ECS突合せ: 5xx の集中 (優先度「高」) は、リクエスト数の割合より多いタスクだけ'
    Assert-Equal $true ($err5Rows[0]['G'].Contains('(30 件、サービス全体の 5xx の 75.0%)。リクエスト数の割合 (50.0%) より多く、このタスクに集中しています') -and
        $err5Rows[1]['G'].Contains('(52 件、サービス全体の 5xx の 52.0%)。リクエスト数の割合 (50.0%) と大きな差はなく')) 'ECS突合せ: 5xx の割合とリクエスト数の割合を併記'
    $err5Text = $fix['タスク負荷分散'].InnerText
    Assert-Equal $true ($err5Text.Contains('5xx 応答 40 件 (リクエストの 8.33%) のうち 75% がタスク skew1') -and $err5Text.Contains('5xx 応答は 100 件 (リクエストの 20.83%) です。')) 'タスク負荷分散の所見: 均等な 5xx を「集中」と書かない'
    $sameRow = @((Get-SheetRows $fix['ECS突合せ']).ToArray() | Where-Object { $_['D'] -eq 'same' -and $_['E'] -like 'access_log*' -and $_['B'] -eq '1' })[0]
    Assert-Equal '3:same1,3:same2' ('{0}:{1},{2}:{3}' -f $sameRow['L'], $sameRow['M'], $sameRow['N'], $sameRow['O']) 'ECS突合せ: 全タスクが同じ件数のときも、最大と最小に同じタスクを表示しない'
    # GC分析の「主な所見」は、GC所見シートのその JVM の行 (重要度の高い順) の先頭 3 件と同じ (Windows PowerShell 5.1 でも同じ重要度の順序が変わらない)
    $fixFindings = Get-TableRows $fix['GC所見']
    foreach ($jvmRow in (Get-TableRows $fix['GC分析'])) {
        $top3 = @($fixFindings | Where-Object { $_['ECS タスクID'] -eq $jvmRow['ECS タスクID'] -and $_['重要度'] -ne '情報' } | Select-Object -First 3 | ForEach-Object { '[{0}] {1}' -f $_['重要度'], $_['項目'] })
        Assert-Equal ($top3 -join "`n") ([string]$jvmRow['主な所見 (詳細は GC所見シート)']) ('主な所見の順序 ({0})' -f $jvmRow['ECS タスクID'])
    }
    foreach ($mwSheet in 'MWアクセス_IP別', 'MWアクセス_時間帯別') {
        Assert-Equal $true (Get-CellText $fix[$mwSheet] 'A2').Contains('ステータスコードの列は件数の多い 25 種類です (全 31 種類の件数は「ステータスコード別内訳」列に出力)') "${mwSheet}: ステータスコードの列を省いた場合は注記する"
    }

    # 世代別 ZGC (JDK 21 以降の Y: / O: と Major / Minor Collection) の停止とサイクル、Shenandoah の並行サイクル (marking roots を二重に数えない)、
    # ZGC の統計表の行 (Memory: Page Cache …) を JVM の設定の Memory として扱わないこと、再起動で変わった設定の選び方、診断操作だけの Full GC の説明
    $zgcZip = Join-Path $caseDir 'zgc-shenandoah.zip'
    $gcAt = '[2026-11-11T10:00:0{0}.000+0900][{0}000ms] {1}'
    New-LogZip $zgcZip ([ordered]@{
            'front/logs/api/mid/restart/gc.log' = (@(($gcAt -f 1, 'Using G1'), ($gcAt -f 1, 'Heap Max Capacity: 4G'), ($gcAt -f 1, 'Parallel Workers: 4'),
                    ($gcAt -f 5, 'GC(0) Pause Young (Normal) (G1 Evacuation Pause) 300M->100M(4096M) 10.000ms')) -join "`n")
            # ローテーションした古いログ: 新しい gc.log より後に読み込まれるが、再起動前の JVM の設定なので使わない
            'front/logs/api/mid/restart/gc.log.0' = (@(($gcAt -f 1, 'Using G1'), ($gcAt -f 1, 'Heap Max Capacity: 2G'), ($gcAt -f 1, 'Parallel Workers: 4'),
                    ($gcAt -f 5, 'GC(0) Pause Young (Normal) (G1 Evacuation Pause) 300M->100M(2048M) 10.000ms')) -join "`n").Replace('T10:00:', 'T09:00:')
            'front/logs/api/mid/diag/gc.log' = (@(($gcAt -f 1, 'Using G1'), ($gcAt -f 1, 'Heap Max Capacity: 1G'),
                    ($gcAt -f 2, 'GC(0) Pause Full (Heap Inspection Initiated GC) 300M->120M(1024M) 60.000ms'), ($gcAt -f 2, 'GC(0) User=0.20s Sys=0.01s Real=0.06s'),
                    ($gcAt -f 4, 'GC(1) Pause Young (Normal) (G1 Evacuation Pause) 500M->130M(1024M) 4.000ms'), ($gcAt -f 4, 'GC(1) User=0.02s Sys=0.00s Real=0.00s'),
                    ($gcAt -f 6, 'GC(2) Pause Full (System.gc()) 200M->120M(1024M) 40.000ms')) -join "`n")
            'front/logs/api/mid/zgen/gc.log' = (@(($gcAt -f 1, 'Memory: 15573M'), ($gcAt -f 1, 'Using The Z Garbage Collector'), ($gcAt -f 2, 'GC(0) Major Collection (Warmup)'),
                    ($gcAt -f 2, '     Memory: Page Cache Hit L1                       51 / 54               49 / 60               49 / 60               49 / 60          ops/s'),
                    ($gcAt -f 2, 'GC(0) Y: Pause Mark Start (Major) 0.358ms'), ($gcAt -f 2, 'GC(0) Y: Concurrent Mark 3.344ms'), ($gcAt -f 3, 'GC(0) O: Pause Mark End 0.018ms'),
                    ($gcAt -f 3, 'GC(0) Major Collection (Warmup) 54M(11%)->12M(2%) 0.077s'), ($gcAt -f 4, 'GC(1) y: Pause Relocate Start 0.020ms'),
                    ($gcAt -f 4, 'GC(1) Minor Collection (Allocation Rate) 90M(18%)->14M(3%) 0.010s')) -join "`n")
            'front/logs/api/mid/shen/gc.log' = (@(($gcAt -f 1, 'Using Shenandoah'), ($gcAt -f 2, 'GC(0) Pause Init Mark (unload classes) 0.093ms'), ($gcAt -f 2, 'GC(0) Concurrent marking roots 1.232ms'),
                    ($gcAt -f 2, 'GC(0) Concurrent marking (unload classes) 3.415ms'), ($gcAt -f 3, 'GC(0) Pause Final Mark (unload classes) 0.300ms')) -join "`n")
        })
    Invoke-BothModes $zgcZip 'zgc-shenandoah' @{ Section = 'gc' }
    $zgcOut = Join-Path $caseDir 'zgc-shenandoah.xlsx'
    [void](& $analyzer -ZipPath $zgcZip -OutputPath $zgcOut -Section gc)
    $zgcRows = @{}
    foreach ($zr in (Get-TableRows (Read-Report $zgcOut)['GC分析'])) { $zgcRows[$zr['ECS タスクID']] = $zr }
    Assert-Equal '3,2' (($zgcRows['zgen']['GC 回数(停止)'], $zgcRows['zgen']['並行サイクル']) -join ',') '世代別 ZGC の停止とサイクルの回数'
    Assert-Equal '2,1' (($zgcRows['shen']['GC 回数(停止)'], $zgcRows['shen']['並行サイクル']) -join ',') 'Shenandoah の停止と並行サイクルの回数'
    $jvmInfoCol = 'JVM の設定(GC ログの先頭の情報)'
    Assert-Equal 'True,False' (@('Memory: 15573M', 'Page Cache' | ForEach-Object { $zgcRows['zgen'][$jvmInfoCol].Contains($_) }) -join ',') 'ZGC の統計表の Memory の行を JVM の設定にしない'
    Assert-Equal '4096' $zgcRows['restart']['最大ヒープ(MB)'] '再起動で設定が変わった場合は、最後に起動した JVM の最大ヒープ'
    Assert-Equal $true $zgcRows['restart'][$jvmInfoCol].Contains('※ JVM の再起動の前後で設定が変わっています。上は最後に起動した JVM の設定です (変更前: Heap Max Capacity: 2G)') ('再起動の前後で変わった設定だけを注記 ({0})' -f $zgcRows['restart'][$jvmInfoCol])
    Assert-Equal $false $zgcRows['diag'][$jvmInfoCol].Contains('設定が変わっています') '再起動していない JVM には注記しない'
    Assert-Equal 'Pause Full (Heap Inspection Initiated GC)' $zgcRows['diag']['最大停止の種別・原因'] '最大停止の種別と原因の書き方'
    $diagIns = @((Get-TableRows (Read-Report $zgcOut)['GC考察']) | Where-Object { $_['ECS タスクID'] -eq 'diag' -and $_['観点'] -eq $fullView })[0]
    Assert-Equal '注意' $diagIns['判定'] '診断操作・System.gc() だけの Full GC は注意'
    Assert-Equal $true $diagIns['考察'].StartsWith('Full GC は、すべて System.gc() またはヒープダンプ・jcmd などの診断操作によるもので、ヒープ不足によるものではありません。') '診断操作・System.gc() だけの Full GC をヒープ不足と書かない'
    # 並列度 = (0.20 + 0.01 + 0.02) 秒 ÷ 64 ms (Real は 0.01 秒単位に丸められるため、CPU 時間の記録がある停止の停止時間のほうが長ければそちらで割る)
    Assert-Equal $true (Read-Report $zgcOut)['GCグラフ'].InnerText.Contains('並列度 ((User + Sys) ÷ 停止時間) は約 3.6 倍') 'GCグラフの CPU 時間の並列度'

    # ------------------------------------------------------------------
    # 総合改善の回帰テスト:
    #   SQL BareComma (UPDATE SET / LIMIT), XML CDATA '&', IPv6 [::1] & Referer JMeter 分離,
    #   検索専用 access_log 時刻解析, 異常フラグ列の優先確保 (>20 種類),
    #   GC 再起動時の RegionMb リセット, CMS vs G1 Initial Mark, ZGC 並行時間, CPU ParCnt=0 の良好判定,
    #   GC解説の GcRuleNotes 反映, ECS突合せの N 列空欄ガード, および全項目の C#/PS 完全一致
    # ------------------------------------------------------------------
    $b6SqlLog = @(
        "2026-12-03 10:01:00,000 DEBUG [app.Dao] (t1) SQL: UPDATE users SET name = ?, age = 30"
        "2026-12-03 10:01:01,000 DEBUG [app.Dao] (t1) SQL: SELECT ?, col2 FROM items"
        "2026-12-03 10:01:02,000 DEBUG [app.Dao] (t1) SQL: SELECT * FROM items WHERE id = ? LIMIT 10, 20"
        "2026-12-03 10:01:03,000 DEBUG [app.Dao] (t1) SQL: SELECT * FROM orders WHERE a = ? AND b = ?, 'val1', 42"
    ) -join "`n"
    $b6XmlLines = [Text.StringBuilder]::new()
    [void]$b6XmlLines.AppendLine('2026-12-03 10:02:00,000 INFO [app.Trace] (t1) <Msg><ErrorFlag>1</ErrorFlag><Payload><![CDATA[a & b < c]]></Payload></Msg>')
    for ($zi = 1; $zi -le 21; $zi++) {
        $zVal = '0' * $zi
        [void]$b6XmlLines.AppendLine(("2026-12-03 10:02:{0:00},000 INFO [app.Trace] (t1) <Msg><ErrorFlag>{1}</ErrorFlag></Msg>" -f $zi, $zVal))
        [void]$b6XmlLines.AppendLine(("2026-12-03 10:02:{0:00},500 INFO [app.Trace] (t1) <Msg><ErrorFlag>{1}</ErrorFlag></Msg>" -f $zi, $zVal))
    }
    [void]$b6XmlLines.AppendLine('2026-12-03 10:02:50,000 INFO [app.Trace] (t1) <Msg><ErrorFlag>ERR_RARE</ErrorFlag></Msg>')
    $b6AccessLog = @(
        '[::1] - - [03/Dec/2026:10:05:00 +0900] "GET /api/v1 HTTP/1.1" 200 123 "-" "Mozilla/5.0"'
        '10.0.0.5 - - [03/Dec/2026:10:05:01 +0900] "GET /api/v2 HTTP/1.1" 200 456 "https://example.local/?ua=Apache-HttpClient/4.5" "Mozilla/5.0"'
        '10.0.0.6 - - [03/Dec/2026:10:05:02 +0900] "GET /api/v3 HTTP/1.1" 200 789 "-" "Apache-HttpClient/4.5"'
    ) -join "`n"
    $b6SearchLog = "10.9.9.9 - - [03/Dec/2026:10:15:00 +0900] `"GET /probe HTTP/1.1`" 200 10 `"-`" `"curl`" NEEDLE_B6`n"
    $b6GcRestart = @(
        '[2026-12-03T10:00:00.000+0900][1.000s][info][gc] Using G1'
        '[2026-12-03T10:00:00.000+0900][1.000s][info][gc,init] Heap Region Size: 1M'
        '[2026-12-03T10:00:00.000+0900][1.000s][info][gc,init] Heap Max Capacity: 512M'
        '[2026-12-03T10:01:00.000+0900][61.000s][info][gc,heap] GC(0) Old regions: 100->100'
        '[2026-12-03T10:01:00.000+0900][61.000s][info][gc] GC(0) Pause Young (Normal) (G1 Evacuation Pause) 150M->100M(512M) 10.000ms'
        '[2026-12-03T10:05:00.000+0900][1.000s][info][gc] Using G1'
        '[2026-12-03T10:05:00.000+0900][1.000s][info][gc,init] Heap Region Size: 4M'
        '[2026-12-03T10:05:00.000+0900][1.000s][info][gc,init] Heap Max Capacity: 1024M'
        '[2026-12-03T10:06:00.000+0900][61.000s][info][gc,heap] GC(0) Old regions: 50->50'
        '[2026-12-03T10:06:00.000+0900][61.000s][info][gc] GC(0) Pause Young (Normal) (G1 Evacuation Pause) 250M->200M(1024M) 12.000ms'
    ) -join "`n"
    $b6GcMisc = @(
        '[2026-12-03T10:00:00.000+0900][1.000s][info][gc] Using Concurrent Mark Sweep'
        '[2026-12-03T10:00:00.000+0900][1.000s][info][gc,init] Heap Max Capacity: 512M'
        '[2026-12-03T10:01:00.000+0900][61.000s][info][gc] GC(0) Pause Initial Mark 100M->100M(512M) 5.000ms'
        '[2026-12-03T10:01:00.000+0900][61.000s][info][gc] GC(0) User=0.01s Sys=0.00s Real=0.00s'
        '[2026-12-03T10:30:00.000+0900][1801.000s][info][gc] GC(1) Pause Young (Allocation Failure) 120M->80M(512M) 4.000ms'
        '[2026-12-03T10:30:00.000+0900][1801.000s][info][gc] GC(1) User=0.01s Sys=0.00s Real=0.00s'
    ) -join "`n"
    $b6GcZgc = @(
        '[2026-12-03T10:00:00.000+0900][1.000s][info][gc] Using The Z Garbage Collector'
        '[2026-12-03T10:00:00.000+0900][1.000s][info][gc,init] Min Capacity: 256M'
        '[2026-12-03T10:00:00.000+0900][1.000s][info][gc,init] Max Capacity: 512M'
        '[2026-12-03T10:01:00.000+0900][61.000s][info][gc] GC(0) Major Collection (Warmup) 200M(39%)->100M(20%) 0.077s'
    ) -join "`n"
    $b6Zip = Join-Path $caseDir 'batch6-fixes.zip'
    New-LogZip $b6Zip ([ordered]@{
        'front/logs/api/sql.log'                        = $b6SqlLog + "`n"
        'front/logs/api/tracelog-10.0.0.1.log'          = $b6XmlLines.ToString()
        'front/logs/api/mid/t1/access_log.log'          = $b6AccessLog + "`n"
        'front/logs/api/mid/gcrestart/gc.log'           = $b6GcRestart + "`n"
        'front/logs/api/mid/gcmisc/gc.log'              = $b6GcMisc + "`n"
        'front/logs/api/mid/gczgc/gc.log'               = $b6GcZgc + "`n"
        'extra/access_log'                              = $b6SearchLog
    })
    $b6Args = @{ Section = @('core', 'gc', 'sql', 'trace', 'mwaccess', 'task'); SearchText = @('NEEDLE_B6'); GcPauseTargetMs = 150 }
    Invoke-BothModes $b6Zip 'Batch6 総合改善 C#/PS 完全一致' $b6Args
    $b6Out = Join-Path $caseDir 'batch6-fixes.xlsx'
    [void](& $analyzer -ZipPath $b6Zip -OutputPath $b6Out @b6Args)
    $b6 = Read-Report $b6Out
    # SQL BareComma (UPDATE SET / SELECT list / LIMIT 誤置換防止 + 通常の置換)
    $b6SqlRows = Get-TableRows $b6['SQL一覧']
    Assert-Equal 4 $b6SqlRows.Count 'Batch6 SQL: 4 件すべて抽出'
    $sqlCol = 'SQL クエリ (置換済の行は実値を表示、未置換の行は ? が残ります)'
    Assert-Equal 'UPDATE users SET name = ?, age = 30' $b6SqlRows[0][$sqlCol] 'Batch6 SQL: UPDATE SET の複数列をバインド値と誤認しない'
    Assert-Equal 'SELECT ?, col2 FROM items' $b6SqlRows[1][$sqlCol] 'Batch6 SQL: SELECT リストのカンマをバインド値と誤認しない'
    Assert-Equal 'SELECT * FROM items WHERE id = ? LIMIT 10, 20' $b6SqlRows[2][$sqlCol] 'Batch6 SQL: LIMIT 10, 20 をバインド値と誤認しない'
    Assert-Equal "SELECT * FROM orders WHERE a = 'val1' AND b = '42'" $b6SqlRows[3][$sqlCol] 'Batch6 SQL: 通常のカンマ区切りパラメーターを置換'
    # XML CDATA '&' preservation & abnormal flag column reservation (>20 values)
    $b6TxRows = Get-TableRows $b6['tracelog_XML一覧']
    Assert-Equal 2 $b6TxRows.Count 'Batch6 XML: 異常 2 件 (1 と ERR_RARE) のみ一覧に出力'
    Assert-Equal 'a & b < c' $b6TxRows[0]['Payload'] 'Batch6 XML: CDATA 内の & と < を壊さず取り出す'
    Assert-Equal $true $b6['tracelog_XML概要'].InnerText.Contains('ERR_RARE') 'Batch6 XML概要: 正常値が 20 種類を超えても異常値 ERR_RARE の列を確保'
    $b6FlagTotRow = @((Get-SheetRows $b6['tracelog_XML概要']).ToArray() | Where-Object { $_['A'] -eq '合計' })[0]
    Assert-Equal '44' $b6FlagTotRow['B'] 'Batch6 XML概要: その他ありの集計で合計が二重計上されない (44 件)'
    # MW Access IPv6 [::1] & Referer JMeter isolation
    $b6IpRows = Get-TableRows $b6['MWアクセス_IP別']
    Assert-Equal $true (@($b6IpRows | Where-Object { $_['送信元IPアドレス'] -eq '::1' }).Count -eq 1) 'Batch6 MW: [::1] の角括弧を外して ::1 として集計'
    $b6MwSumRows = @((Get-SheetRows $b6['MWアクセス集計']).ToArray())
    $b6JmRow = @($b6MwSumRows | Where-Object { $_['A'] -eq 'JMeter' })[0]
    $b6NormRow = @($b6MwSumRows | Where-Object { $_['A'] -eq '通常リクエスト' })[0]
    Assert-Equal '1|2' ('{0}|{1}' -f $b6JmRow['B'], $b6NormRow['B']) 'Batch6 MW: Referer の Apache-HttpClient を JMeter に誤分類しない'
    # Search-only access_log timestamp
    $b6SearchRows = Get-TableRows $b6['検索結果']
    Assert-Equal 1 $b6SearchRows.Count 'Batch6 検索専用: access_log から 1 件一致'
    Assert-Equal ([datetime]'2026-12-03 10:15:00') ([datetime]::FromOADate([double]$b6SearchRows[0]['時刻(時刻のない行は直前のログの時刻)'])) 'Batch6 検索専用: access_log 形式の時刻を認識'
    # GC mid-file restart RegionMb reset (Run 2 Old = 50 * 4MB = 200MB)
    $b6GcList = Get-TableRows $b6['GC一覧']
    $b6Run2Row = @($b6GcList | Where-Object { $_['ECS タスクID'] -eq 'gcrestart' -and $_['区分'] -eq 'Young GC' })[1]
    Assert-Equal '200' $b6Run2Row['OldGC 後 (MB)'] 'Batch6 GC: ファイル内再起動後にリージョンサイズ (1M -> 4M) が切り替わる'
    # CMS Initial Mark -> 並行サイクルの停止 (Young GC ではない)
    $b6CmsInit = @($b6GcList | Where-Object { $_['ECS タスクID'] -eq 'gcmisc' -and $_['種別'] -eq 'Pause Initial Mark' })[0]
    Assert-Equal '並行サイクルの停止' $b6CmsInit['区分'] 'Batch6 GC: CMS の Initial Mark を Young GC ではなく並行サイクルの停止に分類'
    # ZGC optional duration (0.077s = 77ms)
    $b6ZgcRow = @($b6GcList | Where-Object { $_['ECS タスクID'] -eq 'gczgc' -and $_['区分'] -eq '並行サイクル' })[0]
    Assert-Equal '77' $b6ZgcRow['並行処理の時間 (ms)'] 'Batch6 GC: ZGC 並行サイクルの所要時間 (0.077s -> 77 ms) を記録'
    # GC考察 #13 CPU (ParCnt == 0 with CPU data -> 良好)
    $b6MiscCpu = @((Get-TableRows $b6['GC考察']) | Where-Object { $_['ECS タスクID'] -eq 'gcmisc' -and $_['観点'] -like '*CPU*' })[0]
    Assert-Equal '良好' $b6MiscCpu['判定'] 'Batch6 GC考察: 50ms 未満の停止のみの CPU 記録を評価不可ではなく良好と判定'
    # GC解説 GcRuleNotes
    Assert-Equal $true $b6['GC解説'].InnerText.Contains('PauseTargetMs = 150') 'Batch6 GC解説: -GcPauseTargetMs による変更しきい値をルール設定行に表示'
    # ECS突合せ blank-N guard
    Assert-Equal $true ($b6['ECS突合せ'].OuterXml.Contains('目標の CPU 使用率 (N 列) を入力してください') -and $b6['ECS突合せ'].OuterXml.Contains('&gt;N') -and -not $b6['ECS突合せ'].OuterXml.Contains('&gt;=N')) 'Batch6 ECS突合せ: N 列空欄時のガードと M>N 維持'

    # 配置スクリプトの構文・PowerShell 5.1 互換性・文字コード (UTF-8 BOM / bat の ASCII+CRLF) を検証する
    $ps7AstTypes = @('TernaryExpressionAst', 'PipelineChainAst')
    foreach ($rel in 'Invoke-LogAnalysis.ps1', 'Invoke-LogAnalysisGui.ps1', 'LogArchive.ps1', 'HeapLeakAnalysis.ps1', 'LogHeapArchive.ps1', 'tests/Test-LogAnalysis.ps1') {
        $full = Join-Path $toolRoot $rel
        $raw = [IO.File]::ReadAllBytes($full)
        Assert-Equal $true ($raw.Length -ge 3 -and $raw[0] -eq 0xEF -and $raw[1] -eq 0xBB -and $raw[2] -eq 0xBF) "$rel は UTF-8 (BOM 付き)"
        $tks = $null; $perrs = $null
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($full, [ref]$tks, [ref]$perrs)
        Assert-Equal 0 $perrs.Count "$rel の構文エラーなし"
        Assert-Equal 0 @($ast.FindAll({ param($n) $ps7AstTypes -contains $n.GetType().Name }, $true)).Count "$rel に PowerShell 7 専用構文なし"
        Assert-Equal 0 @($tks | Where-Object { $_.Kind -in @('QuestionQuestion', 'QuestionQuestionEquals') }).Count "$rel に ?? 演算子なし"
        # -f の書式が定数の文字列は、実行前に書式として正しいかを確認する ({ } をそのまま書くと、その行を実行したときに FormatException になる。
        # 画面の部品の作成など、Windows でしか実行しない行も Linux で検出するため)
        $fmtBad = New-Object System.Collections.Generic.List[string]
        $fmtArgs = [object[]]::new(64)
        for ($fi = 0; $fi -lt $fmtArgs.Length; $fi++) { $fmtArgs[$fi] = 1 }
        foreach ($fb in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.BinaryExpressionAst] -and $n.Operator -eq 'Format' }, $true)) {
            $fl = $fb.Left
            while ($fl -is [System.Management.Automation.Language.ParenExpressionAst] -and $fl.Pipeline.PipelineElements.Count -eq 1 -and
                $fl.Pipeline.PipelineElements[0] -is [System.Management.Automation.Language.CommandExpressionAst]) { $fl = $fl.Pipeline.PipelineElements[0].Expression }
            if ($fl -isnot [System.Management.Automation.Language.StringConstantExpressionAst]) { continue }
            try { [void][string]::Format([Globalization.CultureInfo]::InvariantCulture, $fl.Value, $fmtArgs) }
            catch { $fmtBad.Add(('{0} 行目' -f $fb.Extent.StartLineNumber)) }
        }
        Assert-Equal '' ($fmtBad -join ', ') "$rel の -f の書式 (定数) が正しい"
    }
    # 高速化の処理 (C#) は Windows PowerShell 5.1 (C# 5 のコンパイラー) でもコンパイルできること (C# 6 以降の構文を使うと、5.1 では
    # 高速化を使用できず標準の処理で解析するため、結果は同じでも遅くなる)。PowerShell 7 に含まれる Roslyn で C# 5 として確認する
    if ($PSVersionTable.PSVersion.Major -ge 7) {
        if ($null -eq ('Microsoft.CodeAnalysis.CSharp.CSharpParseOptions' -as [type])) { Add-Type -AssemblyName Microsoft.CodeAnalysis.CSharp }
        $csAst = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $toolRoot 'Invoke-LogAnalysis.ps1'), [ref]$null, [ref]$null)
        $csVar = $csAst.Find({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left.Extent.Text -eq '$FastSource' }, $false)
        $csText = $csVar.Right.Expression.Value
        $csOpt = [Microsoft.CodeAnalysis.CSharp.CSharpParseOptions]::new([Microsoft.CodeAnalysis.CSharp.LanguageVersion]::CSharp5)
        $csTree = [Microsoft.CodeAnalysis.CSharp.CSharpSyntaxTree]::ParseText($csText, $csOpt)
        $csRefs = [System.Collections.Generic.List[Microsoft.CodeAnalysis.MetadataReference]]::new()
        foreach ($asm in [AppDomain]::CurrentDomain.GetAssemblies()) {
            if (-not $asm.IsDynamic -and $asm.Location) { $csRefs.Add([Microsoft.CodeAnalysis.MetadataReference]::CreateFromFile($asm.Location)) }
        }
        $csComp = [Microsoft.CodeAnalysis.CSharp.CSharpCompilation]::Create('FastSourceCheck', [Microsoft.CodeAnalysis.SyntaxTree[]]@($csTree), $csRefs,
            [Microsoft.CodeAnalysis.CSharp.CSharpCompilationOptions]::new([Microsoft.CodeAnalysis.OutputKind]::DynamicallyLinkedLibrary))
        $csErr = @($csComp.GetDiagnostics() | Where-Object { $_.Severity -eq [Microsoft.CodeAnalysis.DiagnosticSeverity]::Error } | ForEach-Object { $_.ToString() })
        Assert-Equal '' ($csErr -join ' / ') '高速化の処理 (C#) を C# 5 としてコンパイルできる (Windows PowerShell 5.1)'
        # HeapLeakAnalyzer.cs も C# 5 (Windows PowerShell 5.1) でコンパイルできること
        $hlCsText = [IO.File]::ReadAllText((Join-Path $toolRoot 'HeapLeakAnalyzer.cs'), [Text.UTF8Encoding]::new($false))
        $hlCsTree = [Microsoft.CodeAnalysis.CSharp.CSharpSyntaxTree]::ParseText($hlCsText, $csOpt)
        $hlCsComp = [Microsoft.CodeAnalysis.CSharp.CSharpCompilation]::Create('HeapLeakCsCheck', [Microsoft.CodeAnalysis.SyntaxTree[]]@($hlCsTree), $csRefs,
            [Microsoft.CodeAnalysis.CSharp.CSharpCompilationOptions]::new([Microsoft.CodeAnalysis.OutputKind]::DynamicallyLinkedLibrary))
        $hlCsErr = @($hlCsComp.GetDiagnostics() | Where-Object { $_.Severity -eq [Microsoft.CodeAnalysis.DiagnosticSeverity]::Error } | ForEach-Object { $_.ToString() })
        Assert-Equal '' ($hlCsErr -join ' / ') 'HeapLeakAnalyzer.cs を C# 5 としてコンパイルできる (Windows PowerShell 5.1)'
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
