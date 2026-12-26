<#
.SYNOPSIS
    ログ調査ツール (Invoke-LogAnalysis.ps1) を画面から実行します。

.DESCRIPTION
    解析する zip ファイル、出力対象のコンテナと ECS サービス、出力する Excel ブックの内容 (シート構成)、出力先フォルダーを画面で選んで
    Invoke-LogAnalysis.ps1 を実行します。通常は、同じフォルダーの Invoke-LogAnalysis.bat をダブルクリックして起動します。

      - zip ファイルの [参照...] は、このスクリプトと同じフォルダーの input フォルダーを開きます。
        input フォルダーに zip ファイルが 1 つだけある場合は、その zip ファイルを選んだ状態で起動します。
      - zip ファイルを選ぶと、zip 内のログ (<front|back>/logs/<ECSサービス>/...) のファイル数を
        コンテナ・ECS サービスごとに表示します。出力対象とするコンテナと ECS サービスはチェックで選びます。
      - 「出力する Excel ブックの内容」では、出力するシート群 (通常の 7 カテゴリとメモリリーク調査) を説明と対象ファイル数を見ながらチェックで選びます
        (Invoke-LogAnalysis.ps1 の -Section。既定では通常の 7 カテゴリを選択。未選択のカテゴリは解析処理も省略して処理時間を短縮します)。
      - tracelog 抽出・XML と accesslog 一覧を選択している場合は、XML を Excel 表に列展開して出力するか、
        文字列のまま出力するかをそれぞれラジオボタンで選べます (Invoke-LogAnalysis.ps1 の -TraceXmlMode / -AccessXmlMode)。
        いずれを選んでも、tracelog の <ErrorFlag> と accesslog の <CA_ERRORFLG> は専用列に展開・強調表示します。
      - tracelog_XML一覧 / accesslog一覧 の出力上限 (既定: 全件) をそれぞれ選べます (Invoke-LogAnalysis.ps1 の -MaxTraceXmlRows / -MaxAccessRows)。
        候補ごとに、推定行数と処理時間の目安を表示します (Excel の上限 1,048,572 行を超える分は出力しません)。
        行数は対象ファイルの先頭部分の行の密度とファイルサイズから、時間は前回までの実測値 (なければ既定値) から推定します。
        tracelog_XML一覧には ErrorFlag が正常値以外の行だけ、accesslog一覧には CA_ERRORFLG が正常値以外の行だけを出力します。
        タグなし、空、0 を表す十進数、false / none / normal / ok / - は正常として扱います。出力上限と推定行数は異常行に対する値です。
        一覧の条件や出力上限にかかわらず、概要シート (ErrorFlag / CA_ERRORFLG の時間帯別件数分布) は正常な行を含む全件で集計します。
      - [実行] のあとに、サービスごとのタスク・コンテナ・ヒープの割り当てと、配置・Java・DB の前提を確認・変更できます。
        GC ログの設定値を優先し、不明な項目にこの設定を使用します (Invoke-LogAnalysis.ps1 の -ReportConfiguration)。
      - 「ログを読み込んだあとに、対象期間の開始時刻を確認・変更する」(既定: チェックあり) をチェックして実行すると、
        ログを読み込んで終了時刻 (出力対象のログのタイムスタンプの最大値。変更できません) が決まったあとに、開始時刻を確認・変更する
        ダイアログを表示します (Invoke-LogAnalysis.ps1 の -StartTimeSelector / -AnalysisStart)。既定の開始時刻はログの終了日の 0:00 です。
        通常ログは指定した開始時刻から終了時刻まで集計します。ヒープ採取ファイルの比較期間は変わりません。チェックを外すと、確認せずに既定で解析します。
      - 「GC 分析」では、GC の詳細分析の設定 (停止時間の目標 (ms)・GC停止上位の件数・判定ルールファイル (JSON)) を変更できます
        (Invoke-LogAnalysis.ps1 の -GcPauseTargetMs / -GcTopPauses / -GcRuleFile。既定値のままの項目は渡しません)。
        [ひな形を保存...] で、すべてのしきい値の項目と既定値を含む JSON ファイルを保存できます。
      - 出力先フォルダーの既定値は、このスクリプトと同じフォルダーの output フォルダーです。
        出力ファイル名は LogReport_<ECSサービス名>_<コンテナ名>_yyyyMMdd_HHmmss.xlsx が自動で付きます。

    解析の進行状況は、起動したコンソール画面に表示します。解析が終わると画面に戻り、続けて別の条件で解析できます。
    input / output フォルダーがない場合は起動時に作成します。

.PARAMETER ZipPath
    起動時に選んでおく zip ファイル。Invoke-LogAnalysis.bat に zip ファイルをドラッグ＆ドロップすると渡されます。

.EXAMPLE
    powershell -NoProfile -ExecutionPolicy Bypass -STA -File .\Invoke-LogAnalysisGui.ps1
#>
[CmdletBinding()]
param(
    [Parameter(Position = 0)]
    [string]$ZipPath
)

Set-StrictMode -Version 3.0
$ErrorActionPreference = 'Stop'

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

#region ---------- 定数・画面の状態 ----------

$AppTitle = 'ログ調査ツール'
$ToolRoot = $PSScriptRoot
$MainScript = Join-Path $ToolRoot 'Invoke-LogAnalysis.ps1'
$ArchiveScript = Join-Path $ToolRoot 'LogArchive.ps1'
$DefaultInputDir = Join-Path $ToolRoot 'input'      # zip ファイルを選ぶときに開くフォルダー
$DefaultOutputDir = Join-Path $ToolRoot 'output'    # 出力先フォルダーの既定値

$KnownServices = @('inter-api', 'intra-api', 'intra-web', 'sf-api')    # zip ファイルを選ぶ前に一覧に表示する ECS サービス

# 配色 (Invoke-LogAnalysis.ps1 が出力する Excel と同じモノトーン基調)
$ColorText = [System.Drawing.ColorTranslator]::FromHtml('#333333')
$ColorAccent = [System.Drawing.ColorTranslator]::FromHtml('#1A2B4C')
$ColorAlert = [System.Drawing.ColorTranslator]::FromHtml('#800020')
$ColorMuted = [System.Drawing.ColorTranslator]::FromHtml('#767676')
$ColorLine = [System.Drawing.ColorTranslator]::FromHtml('#D0D0D0')
$ColorCardLine = [System.Drawing.ColorTranslator]::FromHtml('#E6E6E6')
$ColorSheetLabel = [System.Drawing.ColorTranslator]::FromHtml('#4A5568')

$script:Ui = @{}               # 画面の部品
$script:State = @{
    Inventory     = $null      # 選んだ zip ファイル内のログのファイル数 (Get-ZipLogInventory の結果)
    ReportConfiguration = $null  # 前回確定したレポートの前提 (この画面を開いている間だけ保持)
    ListSamples   = $null      # 一覧の行数の推定用に読んだ tracelog / accesslog の情報 (Get-ZipListSamples の結果。zip ファイルを選び直すと読み直す)
    Populating    = $false     # ECS サービスの一覧を作り直している間は、チェックの変更を無視する
    Loading       = $false     # 画面を表示し終えるまでは、チェックの変更を無視する (一覧の作成中に途中の状態でイベントが発生するため)
    Request       = $null      # [実行] で確定した解析の条件
    LastResult    = $null      # 直前の解析の結果
    NoticePending = $false     # 画面に戻ったときに解析の結果をメッセージで知らせるか
}

#endregion

#region ---------- zip ファイル内のログの確認 ----------

function Get-TargetFileCount {
    # 選んだコンテナ × ECS サービスのログのファイル数 (Prefix で gc_ / trace_ / trace_any_ / access_ / mwaccess_ などを指定)
    param($Inventory, [string[]]$Containers, [string[]]$Services, [string]$Prefix = '')
    $n = 0
    foreach ($svc in $Inventory.Services) {
        if ($Services -notcontains $svc.Name) { continue }
        foreach ($c in $Containers) { $n += $svc[$Prefix + $c] }
    }
    return $n
}

function Get-RunTargetFileCount {
    param($Inventory, [string[]]$Containers, [string[]]$Services, [string[]]$Sections)
    $n = 0
    if (@($Sections | Where-Object { $_ -ne 'heapleak' }).Count -gt 0) {
        $n += Get-TargetFileCount $Inventory $Containers $Services
    }
    if ($Sections -contains 'heapleak') {
        $n += Get-TargetFileCount $Inventory $Containers $Services 'heapleak_'
    }
    return $n
}

function Get-SectionFileCount {
    # 出力カテゴリごとに該当するログのファイル数を返す
    param($Inventory, [string[]]$Containers, [string[]]$Services, [string]$SectionId)
    if ($null -eq $Inventory -or $Containers.Length -eq 0 -or $Services.Length -eq 0) { return 0 }
    if ($SectionId -eq 'core') { return (Get-TargetFileCount $Inventory $Containers $Services) }
    if ($SectionId -eq 'heapleak') { return (Get-TargetFileCount $Inventory $Containers $Services 'heapleak_') }
    if ($SectionId -eq 'gc') { return (Get-TargetFileCount $Inventory $Containers $Services 'gc_') }
    if ($SectionId -eq 'task') {
        return (Get-TargetFileCount $Inventory $Containers $Services 'trace_any_') + (Get-TargetFileCount $Inventory $Containers $Services 'mwaccess_')
    }
    if ($SectionId -eq 'mwaccess') { return (Get-TargetFileCount $Inventory $Containers $Services 'mwaccess_') }
    if ($SectionId -eq 'sql') {
        $allN = Get-TargetFileCount $Inventory $Containers $Services
        $mwN = Get-TargetFileCount $Inventory $Containers $Services 'mwaccess_'
        return [Math]::Max(0, $allN - $mwN)
    }
    if ($SectionId -eq 'trace') { return (Get-TargetFileCount $Inventory $Containers $Services 'trace_any_') }
    if ($SectionId -eq 'access') { return (Get-TargetFileCount $Inventory $Containers $Services 'access_') }
    return 0
}

#endregion

#region ---------- 共通処理 ----------

function Get-CleanPathText {
    # 入力欄のパスから前後の空白と引用符を除く (エクスプローラーの「パスのコピー」は "..." で囲まれるため)
    param([string]$Text)
    if ($null -eq $Text) { return '' }
    return $Text.Trim().Trim('"').Trim()
}

function ConvertTo-FullPath {
    # 入力欄のパスを絶対パスにする (相対パスはこのスクリプトのフォルダーが基準)。空欄・不正な形式の場合は $null
    param([string]$Text)
    $t = Get-CleanPathText $Text
    if ($t.Length -eq 0) { return $null }
    try {
        if (-not [System.IO.Path]::IsPathRooted($t)) { $t = [System.IO.Path]::Combine($ToolRoot, $t) }
        return [System.IO.Path]::GetFullPath($t)
    }
    catch {
        return $null
    }
}

function Test-SamePath {
    param([string]$A, [string]$B)
    if (Get-Command Test-SameFilePath -CommandType Function -ErrorAction SilentlyContinue) {
        return (Test-SameFilePath $A $B)
    }
    if ([string]::IsNullOrEmpty($A) -or [string]::IsNullOrEmpty($B)) { return $false }
    return [string]::Equals($A.TrimEnd('\', '/'), $B.TrimEnd('\', '/'), [System.StringComparison]::OrdinalIgnoreCase)
}

function Format-Elapsed {
    param([TimeSpan]$Span)
    return ('{0}:{1:mm\:ss}' -f [int][Math]::Floor($Span.TotalHours), $Span)
}

function Format-Count {
    param([int]$Count)
    if ($Count -gt 0) { return ('{0:N0}' -f $Count) }
    return '-'
}

function Set-ConsoleTitle {
    param([string]$Title)
    try { $Host.UI.RawUI.WindowTitle = $Title } catch { }
}

function Show-Message {
    # メッセージを表示する (画面を表示中は画面の中央に表示する)
    param([string]$Text, [System.Windows.Forms.MessageBoxIcon]$Icon = [System.Windows.Forms.MessageBoxIcon]::Warning)
    $owner = $script:Ui['Form']
    if ($null -ne $owner -and $owner.Visible) {
        [void][System.Windows.Forms.MessageBox]::Show($owner, $Text, $AppTitle, [System.Windows.Forms.MessageBoxButtons]::OK, $Icon)
    }
    else {
        [void][System.Windows.Forms.MessageBox]::Show($Text, $AppTitle, [System.Windows.Forms.MessageBoxButtons]::OK, $Icon)
    }
}

function Confirm-Message {
    # はい / いいえ で確認する。はい の場合は $true
    param([string]$Text, [System.Windows.Forms.MessageBoxIcon]$Icon = [System.Windows.Forms.MessageBoxIcon]::Question)
    $owner = $script:Ui['Form']
    $buttons = [System.Windows.Forms.MessageBoxButtons]::YesNo
    if ($null -ne $owner -and $owner.Visible) {
        $answer = [System.Windows.Forms.MessageBox]::Show($owner, $Text, $AppTitle, $buttons, $Icon)
    }
    else {
        $answer = [System.Windows.Forms.MessageBox]::Show($Text, $AppTitle, $buttons, $Icon)
    }
    return ($answer -eq [System.Windows.Forms.DialogResult]::Yes)
}

function Open-ShellItem {
    # ファイル・フォルダーを関連付けられたアプリケーション (xlsx は Excel、フォルダーはエクスプローラー) で開く
    param([string]$Path, [string]$Arguments = '')
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = $Path
    $psi.Arguments = $Arguments
    $psi.UseShellExecute = $true
    $proc = [System.Diagnostics.Process]::Start($psi)
    if ($null -ne $proc) { $proc.Dispose() }
}

#endregion

#region ---------- 画面の部品 ----------

function New-Label {
    param([string]$Text, [System.Drawing.Font]$Font = $null, $Color = $null, [int]$Top = 0, [int]$MaxWidth = 0)
    $l = New-Object System.Windows.Forms.Label
    $l.AutoSize = $true
    $l.Text = $Text
    if ($null -ne $Font) { $l.Font = $Font }
    if ($null -ne $Color) { $l.ForeColor = $Color }
    if ($MaxWidth -gt 0) { $l.MaximumSize = New-Object System.Drawing.Size($MaxWidth, 0) }   # 幅を超える文は折り返す
    $l.Margin = New-Object System.Windows.Forms.Padding(0, $Top, 0, 0)
    return $l
}

function New-Button {
    param([string]$Text, [string]$Name, [int]$MinWidth)
    $b = New-Object System.Windows.Forms.Button
    $b.Name = $Name
    $b.Text = $Text
    $b.AutoSize = $true
    $b.MinimumSize = New-Object System.Drawing.Size($MinWidth, $script:Ui.ButtonHeight)
    $b.UseVisualStyleBackColor = $true
    return $b
}

function New-Grid {
    # 行を上から順に追加していく表 (TableLayoutPanel)。$Columns は列ごとの幅 ('Auto' / '100%' / 数値 (ピクセル))
    param([object[]]$Columns, [string]$Name = '')
    $g = New-Object System.Windows.Forms.TableLayoutPanel
    $g.Name = $Name
    $g.AutoSize = $true
    $g.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $g.Margin = New-Object System.Windows.Forms.Padding(0)
    $g.ColumnCount = $Columns.Length
    foreach ($c in $Columns) {
        $spec = [string]$c
        if ($spec -eq 'Auto') { $style = New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::AutoSize) }
        elseif ($spec -eq '100%') { $style = New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, [single]100) }
        else { $style = New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Absolute, [single]$c) }
        [void]$g.ColumnStyles.Add($style)
    }
    return $g
}

function Add-GridRow {
    # 表の末尾に 1 行追加する。$Cells の各要素を左の列から配置する ($null の列は空ける)。-Span は 1 つ目の要素をすべての列にまたがって配置する
    param($Grid, [object[]]$Cells, [switch]$Span)
    $r = $Grid.RowCount
    $Grid.RowCount = $r + 1
    [void]$Grid.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))
    for ($i = 0; $i -lt $Cells.Length; $i++) {
        if ($null -ne $Cells[$i]) { $Grid.Controls.Add($Cells[$i], $i, $r) }
    }
    if ($Span) { $Grid.SetColumnSpan($Cells[0], $Grid.ColumnCount) }
}

function New-XmlModeRow {
    param([string]$Prefix, [string]$NoteText, [System.Drawing.Font]$SmallFont, [int]$Indent, [int]$Gap)
    $flow = New-Object System.Windows.Forms.FlowLayoutPanel
    $script:Ui[$Prefix + 'Panel'] = $flow
    $flow.Name = $Prefix + 'ModePanel'
    $flow.AutoSize = $true
    $flow.WrapContents = $false
    $flow.Margin = New-Object System.Windows.Forms.Padding($Indent, 1, 0, 1)
    $cap = New-Label 'XML 形式:' $SmallFont $ColorText
    $cap.Anchor = [System.Windows.Forms.AnchorStyles]::Left
    $cap.Margin = New-Object System.Windows.Forms.Padding(0, 2, $Gap, 0)
    $expand = New-Object System.Windows.Forms.RadioButton
    $script:Ui[$Prefix + 'Expand'] = $expand
    $expand.Name = $Prefix + 'ExpandRadio'
    $expand.Text = 'Excel 表に展開'
    $expand.Font = $SmallFont
    $expand.AutoSize = $true
    $expand.Checked = $true
    $expand.Margin = New-Object System.Windows.Forms.Padding(0, 0, $Gap, 0)
    $raw = New-Object System.Windows.Forms.RadioButton
    $script:Ui[$Prefix + 'Raw'] = $raw
    $raw.Name = $Prefix + 'RawRadio'
    $raw.Text = '文字列のまま (高速)'
    $raw.Font = $SmallFont
    $raw.AutoSize = $true
    $raw.Margin = New-Object System.Windows.Forms.Padding(0, 0, $Gap, 0)
    $note = New-Label $NoteText $SmallFont $ColorMuted
    $note.Anchor = [System.Windows.Forms.AnchorStyles]::Left
    $note.Margin = New-Object System.Windows.Forms.Padding(0, 2, 0, 0)
    $flow.Controls.Add($cap)
    $flow.Controls.Add($expand)
    $flow.Controls.Add($raw)
    $flow.Controls.Add($note)
    # XML 形式で 1 行あたりの処理時間が変わるため、処理時間の目安を更新する
    $expand.Add_CheckedChanged({ if (-not ($script:State.Populating -or $script:State.Loading)) { Update-ListEstimate -Force } })
    return $flow
}

function New-ListLimitRow {
    # 一覧 (tracelog_XML一覧 / accesslog一覧) の出力上限を選ぶ行 (候補ごとに推定行数と処理時間の目安を表示する)
    param([string]$Prefix, [string]$SheetName, [System.Drawing.Font]$SmallFont, [int]$Indent, [int]$Gap, [int]$Width)
    $grid = New-Grid @('100%') ($Prefix + 'LimitPanel')
    $script:Ui[$Prefix + 'LimitPanel'] = $grid
    $grid.Margin = New-Object System.Windows.Forms.Padding($Indent, 1, 0, 1)
    $flow = New-Object System.Windows.Forms.FlowLayoutPanel
    $flow.AutoSize = $true
    $flow.WrapContents = $false
    $flow.Margin = New-Object System.Windows.Forms.Padding(0)
    $cap = New-Label ($SheetName + ' の出力上限:') $SmallFont $ColorText
    $cap.Anchor = [System.Windows.Forms.AnchorStyles]::Left
    $cap.Margin = New-Object System.Windows.Forms.Padding(0, 4, $Gap, 0)
    $combo = New-Object System.Windows.Forms.ComboBox
    $script:Ui[$Prefix + 'Limit'] = $combo
    $combo.Name = $Prefix + 'LimitCombo'
    $combo.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    $combo.Font = $SmallFont
    $combo.Width = [Math]::Max(120, $Width - $cap.PreferredWidth - $Gap * 2)
    $combo.DropDownWidth = [Math]::Max($combo.Width, $SmallFont.Height * 30)
    $combo.Margin = New-Object System.Windows.Forms.Padding(0)
    $flow.Controls.Add($cap)
    $flow.Controls.Add($combo)
    Add-GridRow $grid @($flow)
    $note = New-Label '' $SmallFont $ColorMuted 0 $Width
    $script:Ui[$Prefix + 'LimitNote'] = $note
    $note.Name = $Prefix + 'LimitNote'
    $note.Margin = New-Object System.Windows.Forms.Padding(0, 1, 0, 0)
    Add-GridRow $grid @($note)
    Set-ListLimitItems $combo @([pscustomobject]@{ Limit = [long]0; Text = '全件' }) 0
    return $grid
}

function Set-ListLimitItems {
    # 出力上限の候補を設定し、前に選んでいた上限 (なければ全件) を選ぶ。Tag に候補の上限 (0 = 全件) を保存する
    param($Combo, [object[]]$Items, [long]$Selected)
    $Combo.BeginUpdate()
    try {
        $Combo.Items.Clear()
        $limits = New-Object long[] $Items.Length
        $sel = 0
        for ($i = 0; $i -lt $Items.Length; $i++) {
            [void]$Combo.Items.Add([string]$Items[$i].Text)
            $limits[$i] = [long]$Items[$i].Limit
            if ($limits[$i] -eq $Selected) { $sel = $i }
        }
        $Combo.Tag = $limits
        if ($Items.Length -gt 0) { $Combo.SelectedIndex = $sel }
    }
    finally { $Combo.EndUpdate() }
}

function Get-SelectedListLimit {
    # 選んでいる出力上限 (0 = 全件)
    param($Combo)
    if ($null -eq $Combo -or $Combo.SelectedIndex -lt 0 -or $null -eq $Combo.Tag) { return [long]0 }
    return [long]$Combo.Tag[$Combo.SelectedIndex]
}

function Update-ListEstimate {
    # 一覧の出力上限の候補ごとに、推定行数と処理時間の目安を表示する (コンテナ・ECS サービス・XML 形式の選択に合わせて更新)
    param([switch]$Force)
    $ui = $script:Ui
    if ($null -eq $ui.TraceXmlLimit -or $null -eq $ui.AccessXmlLimit) { return }
    $traceOn = [bool]$ui.SectionChecks['trace'].Checked
    $accessOn = [bool]$ui.SectionChecks['access'].Checked
    if (-not $Force -and -not $traceOn -and -not $accessOn) { return }
    $inv = $script:State.Inventory
    $conts = @(Get-CheckedContainers)
    $svcs = @(Get-CheckedServices)
    $traceMode = if ($ui.TraceXmlExpand.Checked) { 'Expand' } else { 'Raw' }
    $accessMode = if ($ui.AccessXmlExpand.Checked) { 'Expand' } else { 'Raw' }
    $calPath = Get-ListCalibrationPath $ToolRoot
    $calStamp = if ([IO.File]::Exists($calPath)) { [IO.File]::GetLastWriteTimeUtc($calPath).Ticks } else { 0L }
    $sig = ('{0}|{1}|{2}|{3}|{4}|{5}|{6}|{7}' -f $(if ($null -ne $inv) { $inv.Path + ':' + $inv.Stamp } else { '' }), ($conts -join ','), ($svcs -join ','), $traceOn, $accessOn, $traceMode, $accessMode, $calStamp)
    if (-not $Force -and $script:State.ContainsKey('ListEstSig') -and $script:State.ListEstSig -ceq $sig) { return }
    $script:State['ListEstSig'] = $sig

    if ($null -ne $inv -and $null -eq $script:State.ListSamples) {
        $ui.Form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
        try { $script:State.ListSamples = @(Get-ZipListSamples $inv.Path) }
        catch { $script:State.ListSamples = @() }
        finally { $ui.Form.Cursor = [System.Windows.Forms.Cursors]::Default }
    }
    if (-not $script:State.ContainsKey('ListCalStamp') -or $script:State.ListCalStamp -ne $calStamp) {
        $script:State['ListCalData'] = Read-ListCalibration $calPath
        $script:State['ListCalStamp'] = $calStamp
    }
    $cal = $script:State['ListCalData']
    foreach ($k in @(@{ Kind = 'trace'; Prefix = 'TraceXml'; Sheet = 'tracelog_XML一覧'; Enabled = $traceOn }, @{ Kind = 'access'; Prefix = 'AccessXml'; Sheet = 'accesslog一覧'; Enabled = $accessOn })) {
        if (-not $Force -and -not $k.Enabled) { continue }
        $combo = $ui[$k.Prefix + 'Limit']
        $noteLbl = $ui[$k.Prefix + 'LimitNote']
        $mode = 'Raw'
        if ($ui[$k.Prefix + 'Expand'].Checked) { $mode = 'Expand' }
        $prev = Get-SelectedListLimit $combo
        if ($null -eq $inv -or $null -eq $script:State.ListSamples -or $conts.Length -eq 0 -or $svcs.Length -eq 0) {
            $items = @($ListLimitCandidates | ForEach-Object {
                    $t = '全件'
                    if ($_ -gt 0) { $t = ('{0:N0} 行まで' -f $_) }
                    [pscustomobject]@{ Limit = [long]$_; Text = $t }
                })
            Set-ListLimitItems $combo $items $prev
            $noteLbl.Text = 'zip ファイルと出力対象を選ぶと、候補ごとに推定行数と処理時間の目安を表示します。'
            continue
        }
        $all = @($script:State.ListSamples | Where-Object { $_.Kind -eq $k.Kind })
        $sel = @($all | Where-Object { $conts -contains $_.Container -and $svcs -contains $_.Service })
        $allM = Measure-ListRows @($all | ForEach-Object { $_.Sample })
        $fallback = -1.0
        $fallbackRatio = 1.0
        if ($allM.HasDensity) {
            $fallback = $allM.Density
            if ($allM.Density -gt 0) { $fallbackRatio = $allM.FlagDensity / $allM.Density }
            else { $fallbackRatio = 0.0 }
        }
        $m = Measure-ListRows @($sel | ForEach-Object { $_.Sample }) $fallback $fallbackRatio
        $est = Get-ListTimeEstimate $k.Kind $mode $m.Rows $cal $ListLimitCandidates $m.FlagRows $m.HasDensity
        Set-ListLimitItems $combo $est.Items $prev
        if ($m.Files -eq 0) {
            $noteLbl.Text = '出力対象に該当するファイルがありません。'
            continue
        }
        $basis = Format-ListRowBasis $m
        if ($m.HasDensity) {
            $text = ('対象 {0:N0} ファイル・XML 候補 約 {1:N0} 行のうち、フラグが異常で一覧に出力する行は約 {3:N0} 行です ({2})。' -f $m.Files, $m.Rows, $basis.Label, $m.FlagRows) + $basis.Detail
            $text += ('処理時間の目安は、全候補行の読み込み・解析と、一覧への出力にかかる時間です (その他のログの解析時間は含みません)。根拠: {0}。' -f $est.Basis)
            if ($m.FlagRows -gt $ListExcelMaxRows) { $text += ('Excel の上限により {0:N0} 行を超える分は出力しません。' -f $ListExcelMaxRows) }
        } else {
            $text = ('対象 {0:N0} ファイル ({1})。' -f $m.Files, $basis.Label) + $basis.Detail
        }
        $noteLbl.Text = $text
    }
}

function New-GcSettingsPanel {
    # 「GC 分析」の下に表示する GC の詳細分析の設定: 停止時間の目標 (-GcPauseTargetMs)・GC停止上位の件数 (-GcTopPauses)・判定ルールファイル (-GcRuleFile)
    param([System.Drawing.Font]$SmallFont, [int]$Indent, [int]$Gap, [int]$Width)
    $em = $script:Ui.Em
    $grid = New-Grid @('100%') 'GcSettingsPanel'
    $script:Ui['GcSettingsPanel'] = $grid
    $grid.Margin = New-Object System.Windows.Forms.Padding($Indent, 2, 0, 1)
    if ($Width -gt 0) {
        $grid.MaximumSize = New-Object System.Drawing.Size($Width, 0)
        $grid.Width = $Width
    }
    $tips = New-Object System.Windows.Forms.ToolTip
    $script:Ui['GcToolTip'] = $tips
    $tips.AutoPopDelay = 20000
    $tips.InitialDelay = 400

    $row1 = New-Object System.Windows.Forms.FlowLayoutPanel
    $row1.AutoSize = $true
    $row1.WrapContents = $true
    if ($Width -gt 0) { $row1.MaximumSize = New-Object System.Drawing.Size($Width, 0) }
    $row1.Margin = New-Object System.Windows.Forms.Padding(0)
    $cap1 = New-Label '停止時間の目標 (ms):' $SmallFont $ColorText
    $cap1.Margin = New-Object System.Windows.Forms.Padding(0, 4, $Gap, 0)
    $target = New-Object System.Windows.Forms.NumericUpDown
    $script:Ui['GcPauseTarget'] = $target
    $target.Name = 'GcPauseTargetBox'
    $target.Font = $SmallFont
    $target.Minimum = 0
    $target.Maximum = 600000
    $target.DecimalPlaces = 0
    $target.ThousandsSeparator = $true
    $target.Value = 0
    $target.Width = $em * 5
    $target.Margin = New-Object System.Windows.Forms.Padding(0, 0, $Gap, 0)
    $note1 = New-Label '0 = 自動 (ルールファイル → GC ログ → 200 ms)' $SmallFont $ColorMuted
    $note1.Margin = New-Object System.Windows.Forms.Padding(0, 4, 0, 0)
    foreach ($c in @($cap1, $target, $note1)) { $row1.Controls.Add($c) }
    $tip1 = 'GC考察・GC停止分析・GCグラフで「目標超過」を判定する停止時間の目標 (ms)。正の指定値、判定ルールファイルの PauseTargetMs、GC ログの -XX:MaxGCPauseMillis、既定値 200 ms の順に適用します。'
    foreach ($c in @($cap1, $target, $note1)) { $tips.SetToolTip($c, $tip1) }
    Add-GridRow $grid @($row1)

    $row2 = New-Object System.Windows.Forms.FlowLayoutPanel
    $row2.AutoSize = $true
    $row2.WrapContents = $false
    $row2.Margin = New-Object System.Windows.Forms.Padding(0, 2, 0, 0)
    $cap2 = New-Label 'GC停止上位の件数:' $SmallFont $ColorText
    $cap2.Margin = New-Object System.Windows.Forms.Padding(0, 4, $Gap, 0)
    $top = New-Object System.Windows.Forms.NumericUpDown
    $script:Ui['GcTopPauses'] = $top
    $top.Name = 'GcTopPausesBox'
    $top.Font = $SmallFont
    $top.Minimum = 1
    $top.Maximum = 1000
    $top.DecimalPlaces = 0
    $top.ThousandsSeparator = $true
    $top.Value = 20
    $top.Width = $em * 5
    $top.Margin = New-Object System.Windows.Forms.Padding(0)
    foreach ($c in @($cap2, $top)) { $row2.Controls.Add($c) }
    $tip2 = 'GC停止上位シートに出力する、JVM ごとの停止時間の長い GC の件数 (1～1000。既定 20)'
    foreach ($c in @($cap2, $top)) { $tips.SetToolTip($c, $tip2) }
    Add-GridRow $grid @($row2)

    $row3 = New-Grid @('Auto', '100%', 'Auto', 'Auto', 'Auto') 'GcRuleFilePanel'
    $row3.Dock = [System.Windows.Forms.DockStyle]::Fill
    $row3.Margin = New-Object System.Windows.Forms.Padding(0, 2, 0, 0)
    $cap3 = New-Label '判定ルールファイル (JSON):' $SmallFont $ColorText
    $cap3.Anchor = [System.Windows.Forms.AnchorStyles]::Left
    $cap3.Margin = New-Object System.Windows.Forms.Padding(0, 0, $Gap, 0)
    $ruleBox = New-Object System.Windows.Forms.TextBox
    $script:Ui['GcRuleBox'] = $ruleBox
    $ruleBox.Name = 'GcRuleFileBox'
    $ruleBox.Font = $SmallFont
    $ruleBox.Anchor = [System.Windows.Forms.AnchorStyles]'Left, Right'
    $ruleBox.Margin = New-Object System.Windows.Forms.Padding(0, 0, $Gap, 0)
    $browse = New-Button '参照...' 'GcRuleBrowseButton' ($em * 4)
    $browse.Font = $SmallFont
    $browse.Margin = New-Object System.Windows.Forms.Padding(0, 0, $Gap, 0)
    $browse.Add_Click({ Select-GcRuleFile })
    $clear = New-Button 'クリア' 'GcRuleClearButton' ($em * 4)
    $clear.Font = $SmallFont
    $clear.Margin = New-Object System.Windows.Forms.Padding(0, 0, $Gap, 0)
    $clear.Add_Click({ $script:Ui.GcRuleBox.Text = '' })
    $tmpl = New-Button 'ひな形を保存...' 'GcRuleTemplateButton' ($em * 6)
    $tmpl.Font = $SmallFont
    $tmpl.Margin = New-Object System.Windows.Forms.Padding(0)
    $tmpl.Add_Click({ Save-GcRuleTemplate })
    $tip3 = ('GC考察の判定のしきい値を変更する JSON ファイル ({{ "項目名": 数値, ... }})。空欄なら既定値を使います。[ひな形を保存...] で、すべての項目 ({0} 項目) と既定値を書き出したファイルを作れます。' -f $GcRuleComments.Count)
    foreach ($c in @($cap3, $ruleBox, $browse)) { $tips.SetToolTip($c, $tip3) }
    $tips.SetToolTip($tmpl, 'すべてのしきい値の項目と既定値を含む JSON ファイルを保存します。値を書き換えて [参照...] で選ぶと、そのしきい値で判定します (変更しない項目は削除してもかまいません)。')
    Add-GridRow $row3 @($cap3, $ruleBox, $browse, $clear, $tmpl)
    Add-GridRow $grid @($row3)
    return $grid
}

function Select-GcRuleFile {
    $ui = $script:Ui
    $dlg = New-Object System.Windows.Forms.OpenFileDialog
    try {
        $dlg.Title = 'GC考察の判定ルールファイル (JSON) を選択'
        $dlg.Filter = 'JSON ファイル (*.json)|*.json|すべてのファイル (*.*)|*.*'
        $dlg.RestoreDirectory = $true
        $current = ConvertTo-FullPath (Get-CleanPathText $ui.GcRuleBox.Text)
        if ($null -ne $current -and [System.IO.File]::Exists($current)) {
            $dlg.InitialDirectory = [System.IO.Path]::GetDirectoryName($current)
            $dlg.FileName = [System.IO.Path]::GetFileName($current)
        }
        if ($dlg.ShowDialog($ui.Form) -eq [System.Windows.Forms.DialogResult]::OK) { $ui.GcRuleBox.Text = $dlg.FileName }
    }
    finally { $dlg.Dispose() }
}

function Save-GcRuleTemplate {
    # すべての項目と既定値を含む判定ルールファイルのひな形を保存する (保存したファイルは判定ルールファイルの欄に設定する)
    $ui = $script:Ui
    $dlg = New-Object System.Windows.Forms.SaveFileDialog
    try {
        $dlg.Title = 'GC考察の判定ルールファイルのひな形を保存'
        $dlg.Filter = 'JSON ファイル (*.json)|*.json|すべてのファイル (*.*)|*.*'
        $dlg.FileName = 'gc-rules.json'
        $dlg.RestoreDirectory = $true
        if ($dlg.ShowDialog($ui.Form) -ne [System.Windows.Forms.DialogResult]::OK) { return }
        try { Write-GcRuleTemplate $dlg.FileName }
        catch {
            Show-Message ("ひな形を保存できません。`n{0}`n`n{1}" -f $dlg.FileName, $_.Exception.GetBaseException().Message) ([System.Windows.Forms.MessageBoxIcon]::Error)
            return
        }
        $msg = ("ひな形を保存しました。`n{0}`n`n全 {1} 項目の既定値を書き出しました。各項目の意味は README.md または画面のツールチップを参照してください。`n`nこのファイルを判定ルールファイルに設定しますか？" -f $dlg.FileName, $GcRuleComments.Count)
        if (Confirm-Message $msg) { $ui.GcRuleBox.Text = $dlg.FileName }
    }
    finally { $dlg.Dispose() }
}

function Register-DropTarget {
    # ファイル・フォルダーを画面にドラッグ＆ドロップして選べるようにする (フォルダーは出力先、判定ルール欄への .json はルールファイル、その他は zip ファイル)
    param($Control)
    $Control.AllowDrop = $true
    $Control.Add_DragEnter({
            if ($_.Data.GetDataPresent([System.Windows.Forms.DataFormats]::FileDrop)) { $_.Effect = [System.Windows.Forms.DragDropEffects]::Copy }
        })
    $Control.Add_DragDrop({
            param($sender, $e)
            $paths = $e.Data.GetData([System.Windows.Forms.DataFormats]::FileDrop)
            if ($null -eq $paths -or $paths.Length -eq 0) { return }
            $p = [string]$paths[0]
            if ([System.IO.Directory]::Exists($p)) { $script:Ui.OutBox.Text = $p }
            elseif ($p.EndsWith('.json', [StringComparison]::OrdinalIgnoreCase) -and $null -ne $script:Ui.GcRuleBox -and
                ($sender -eq $script:Ui.GcRuleBox -or ($null -ne $script:Ui.GcSettingsPanel -and ($sender -eq $script:Ui.GcSettingsPanel -or $script:Ui.GcSettingsPanel.Contains($sender))))) {
                $script:Ui.GcRuleBox.Text = $p
            }
            else { $script:Ui.ZipBox.Text = $p }
        })
    foreach ($child in $Control.Controls) { Register-DropTarget $child }
}

#endregion

#region ---------- 画面の作成 ----------

function New-MainForm {
    # メイン画面を作る (部品は $script:Ui に保存する)。$WorkArea は画面を収める範囲 (既定は、タスクバーを除いた画面全体)
    param([string]$InitialZip, [System.Drawing.Rectangle]$WorkArea = [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea)
    $ui = $script:Ui

    $ownedFonts = New-Object System.Collections.Generic.List[System.Drawing.Font]
    $font = New-Object System.Drawing.Font('Meiryo UI', [single]9)
    if ($font.Name -ne 'Meiryo UI') {
        $font.Dispose()
        $font = [System.Drawing.SystemFonts]::MessageBoxFont
    }
    $ownedFonts.Add($font)
    $em = $font.Height                                   # 寸法の基準 (文字の高さ。画面の拡大率に合わせて大きくなる)
    $gap = [int][Math]::Ceiling($em * 0.35)
    $buttonWidth = $em * 6
    $colGap = [int][Math]::Ceiling($em * 1.2)
    $maxBodyWidth = [Math]::Max($em * 50, $WorkArea.Width - $em * 5)
    $leftWidth = [Math]::Min($em * 28, [int][Math]::Floor(($maxBodyWidth - $colGap) * 0.40))
    $rightWidth = [Math]::Min($em * 43, $maxBodyWidth - $colGap - $leftWidth)
    $totalWidth = $leftWidth + $colGap + $rightWidth
    $ui.Em = $em
    $ui.WorkHeight = $WorkArea.Height
    $ui.ButtonHeight = [int][Math]::Ceiling($em * 1.75)
    $fontBold = New-Object System.Drawing.Font($font, [System.Drawing.FontStyle]::Bold)
    $ownedFonts.Add($fontBold)
    $fontSmall = New-Object System.Drawing.Font($font.FontFamily, [single]([Math]::Max(7.5, $font.SizeInPoints - 0.75)), [System.Drawing.FontStyle]::Regular, [System.Drawing.GraphicsUnit]::Point)
    $ownedFonts.Add($fontSmall)
    $fontTitle = New-Object System.Drawing.Font($font.FontFamily, [single]($font.SizeInPoints * 1.35), [System.Drawing.FontStyle]::Bold, [System.Drawing.GraphicsUnit]::Point)
    $ownedFonts.Add($fontTitle)
    $ui.OwnedFonts = $ownedFonts

    $form = New-Object System.Windows.Forms.Form
    $form.Name = 'MainForm'
    $form.Text = $AppTitle
    $form.Font = $font
    $form.ForeColor = $ColorText
    $form.BackColor = [System.Drawing.Color]::White
    $form.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog
    $form.MaximizeBox = $false
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
    $form.AutoScaleMode = [System.Windows.Forms.AutoScaleMode]::None
    $form.AutoSize = $true
    $form.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $form.Padding = New-Object System.Windows.Forms.Padding($em, $gap, $em, $gap)
    $ui.Form = $form

    $root = New-Grid @($totalWidth) 'RootPanel'
    $root.Dock = [System.Windows.Forms.DockStyle]::Fill
    $form.Controls.Add($root)

    # ----- 見出し -----
    Add-GridRow $root @((New-Label $AppTitle $fontTitle $ColorAccent))
    Add-GridRow $root @((New-Label 'zip ファイル内のアプリケーションログ・ミドルウェアログを解析し、選択した内容のレポートを Excel (xlsx) に出力します。' $null $ColorMuted $gap $totalWidth))

    # ----- メイン 2 カラム (左: 入力・対象・出力先 / 右: 出力する Excel ブックの内容) -----
    $body = New-Grid @($leftWidth, $colGap, $rightWidth) 'BodyPanel'
    $body.Margin = New-Object System.Windows.Forms.Padding(0, $gap, 0, 0)
    $ui.Body = $body

    # ===== 左カラム =====
    $leftCol = New-Grid @(($leftWidth - $buttonWidth), $buttonWidth) 'LeftPanel'
    $ui.LeftColumn = $leftCol
    $leftCol.Anchor = [System.Windows.Forms.AnchorStyles]'Top, Left, Right'

    # ----- 1. 解析する zip ファイル -----
    Add-GridRow $leftCol @((New-Label '1. 解析する zip ファイル' $fontBold $ColorAccent $gap)) -Span
    $zipBox = New-Object System.Windows.Forms.TextBox
    $ui.ZipBox = $zipBox
    $zipBox.Name = 'ZipPathBox'
    $zipBox.Anchor = [System.Windows.Forms.AnchorStyles]'Left, Right'
    $zipBox.Margin = New-Object System.Windows.Forms.Padding(0, $gap, $gap, 0)
    $zipBrowse = New-Button '参照...' 'ZipBrowseButton' $buttonWidth
    $zipBrowse.Anchor = [System.Windows.Forms.AnchorStyles]'Left, Right'
    $zipBrowse.Margin = New-Object System.Windows.Forms.Padding(0, $gap, 0, 0)
    Add-GridRow $leftCol @($zipBox, $zipBrowse)
    $zipInfo = New-Label '' $fontSmall $ColorMuted $gap $leftWidth
    $ui.ZipInfo = $zipInfo
    $zipInfo.Name = 'ZipInfoLabel'
    Add-GridRow $leftCol @($zipInfo) -Span

    # ----- 2. 分析するログの対象 (コンテナ・ECS サービス) -----
    Add-GridRow $leftCol @((New-Label '2. 分析するログの対象 (コンテナ・ECS サービス)' $fontBold $ColorAccent $em)) -Span
    $svcLabel = New-Label 'ECS サービス' $font
    $labelWidth = $svcLabel.PreferredSize.Width + $gap
    $targets = New-Grid @($labelWidth, ($leftWidth - $labelWidth)) 'TargetPanel'      # 列の幅を数値で決めておく (自動では、折り返しの行数より高さが大きくなることがある)
    $targets.Dock = [System.Windows.Forms.DockStyle]::Fill
    $targets.Margin = New-Object System.Windows.Forms.Padding(0, $gap, 0, 0)

    $contLabel = New-Label 'コンテナ'
    $contLabel.Anchor = [System.Windows.Forms.AnchorStyles]::Left
    $contLabel.Margin = New-Object System.Windows.Forms.Padding(0, 0, $gap, 0)
    $contFlow = New-Object System.Windows.Forms.FlowLayoutPanel
    $contFlow.AutoSize = $true
    $contFlow.WrapContents = $true
    $contFlow.Margin = New-Object System.Windows.Forms.Padding(0)
    $ui.ContainerChecks = @{}
    foreach ($c in $KnownContainers) {
        $cb = New-Object System.Windows.Forms.CheckBox
        $cb.Name = 'Container_' + $c
        $cb.Text = $ContainerLabel[$c]
        $cb.Tag = $c
        $cb.AutoSize = $true
        $cb.Checked = $true
        $cb.Margin = New-Object System.Windows.Forms.Padding(0, 0, $em, 0)
        $cb.Add_CheckedChanged({ if (-not ($script:State.Populating -or $script:State.Loading)) { Update-TargetCount } })
        $contFlow.Controls.Add($cb)
        $ui.ContainerChecks[$c] = $cb
    }
    Add-GridRow $targets @($contLabel, $contFlow)

    $svcLabel.Anchor = [System.Windows.Forms.AnchorStyles]'Left, Top'
    $svcLabel.Margin = New-Object System.Windows.Forms.Padding(0, $gap, $gap, 0)
    $list = New-Object System.Windows.Forms.ListView
    $ui.ServiceList = $list
    $list.Name = 'ServiceList'
    $list.View = [System.Windows.Forms.View]::Details
    $list.CheckBoxes = $true
    $list.FullRowSelect = $true
    $list.MultiSelect = $false
    $list.HideSelection = $true
    $list.HeaderStyle = [System.Windows.Forms.ColumnHeaderStyle]::Nonclickable
    $list.Dock = [System.Windows.Forms.DockStyle]::Fill
    $list.Height = $em * 10                              # 画面が低い場合は Update-FormHeight で縮める
    $list.Margin = New-Object System.Windows.Forms.Padding(0, $gap, 0, 0)
    [void]$list.Columns.Add('サービス名', $em * 10)
    [void]$list.Columns.Add('front', $em * 4, [System.Windows.Forms.HorizontalAlignment]::Right)
    [void]$list.Columns.Add('back', $em * 4, [System.Windows.Forms.HorizontalAlignment]::Right)
    $list.Add_ItemChecked({ if (-not ($script:State.Populating -or $script:State.Loading)) { Update-TargetCount } })
    $list.Add_ClientSizeChanged({ Update-ServiceColumns })
    Add-GridRow $targets @($svcLabel, $list)

    $svcFlow = New-Object System.Windows.Forms.FlowLayoutPanel
    $svcFlow.AutoSize = $true
    $svcFlow.WrapContents = $true
    $svcFlow.Margin = New-Object System.Windows.Forms.Padding(0, $gap, 0, 0)
    $checkAll = New-Button 'すべて選択' 'CheckAllButton' ($em * 5)
    $checkAll.Margin = New-Object System.Windows.Forms.Padding(0, 0, $gap, 0)
    $checkAll.Add_Click({ Set-AllServiceChecks $true })
    $checkNone = New-Button 'すべて解除' 'CheckNoneButton' ($em * 5)
    $checkNone.Margin = New-Object System.Windows.Forms.Padding(0, 0, $gap, 0)
    $checkNone.Add_Click({ Set-AllServiceChecks $false })
    $listNote = New-Label '数字は対象のファイル数' $fontSmall $ColorMuted
    $listNote.Anchor = [System.Windows.Forms.AnchorStyles]::Left
    $svcFlow.Controls.Add($checkAll)
    $svcFlow.Controls.Add($checkNone)
    $svcFlow.Controls.Add($listNote)
    Add-GridRow $targets @($null, $svcFlow)

    Add-GridRow $leftCol @($targets) -Span

    $targetInfo = New-Label '' $null $ColorMuted $gap $leftWidth
    $ui.TargetInfo = $targetInfo
    $targetInfo.Name = 'TargetInfoLabel'
    Add-GridRow $leftCol @($targetInfo) -Span

    # ----- 3. 出力先フォルダー -----
    Add-GridRow $leftCol @((New-Label '3. 出力先フォルダー' $fontBold $ColorAccent $em)) -Span
    $outBox = New-Object System.Windows.Forms.TextBox
    $ui.OutBox = $outBox
    $outBox.Name = 'OutputFolderBox'
    $outBox.Anchor = [System.Windows.Forms.AnchorStyles]'Left, Right'
    $outBox.Margin = New-Object System.Windows.Forms.Padding(0, $gap, $gap, 0)
    $outBrowse = New-Button '参照...' 'OutputBrowseButton' $buttonWidth
    $outBrowse.Anchor = [System.Windows.Forms.AnchorStyles]'Left, Right'
    $outBrowse.Margin = New-Object System.Windows.Forms.Padding(0, $gap, 0, 0)
    Add-GridRow $leftCol @($outBox, $outBrowse)
    Add-GridRow $leftCol @((New-Label 'ファイル名は LogReport_<ECSサービス名>_<コンテナ名>_<実行日時>.xlsx が自動で付きます。' $fontSmall $ColorMuted $gap $leftWidth)) -Span

    # 対象期間の開始時刻 (既定はログの終了日の 0:00)。終了時刻はログを読み込むまで決まらないため、読み込み後のダイアログで確認・変更する
    $askStart = New-Object System.Windows.Forms.CheckBox
    $ui.AskStart = $askStart
    $askStart.Name = 'AskStartTimeCheck'
    $askStart.Text = 'ログを読み込んだあとに、対象期間の開始時刻を確認・変更する'
    $askStart.Font = $fontSmall
    $askStart.AutoSize = $true
    $askStart.Checked = $true
    $askStart.Margin = New-Object System.Windows.Forms.Padding(0, $em, 0, 0)
    Add-GridRow $leftCol @($askStart) -Span
    Add-GridRow $leftCol @((New-Label '対象期間は「開始時刻 ～ 終了時刻」です。終了時刻はログのタイムスタンプの最大値 (読み込み後に確定。変更不可)、開始時刻の既定はログの終了日の 0:00 です。チェックを外すと、確認せずに既定で解析します。' $fontSmall $ColorMuted 0 $leftWidth)) -Span

    # ===== 右カラム: 4. 出力する Excel ブックの内容 (シート構成の選択) =====
    $rightCol = New-Grid @($rightWidth) 'RightPanel'
    $ui.RightColumn = $rightCol
    $rightCol.Anchor = [System.Windows.Forms.AnchorStyles]'Top, Left, Right'

    Add-GridRow $rightCol @((New-Label '4. 出力する Excel ブックの内容 (シート構成の選択)' $fontBold $ColorAccent $gap))

    $secActionFlow = New-Object System.Windows.Forms.FlowLayoutPanel
    $secActionFlow.AutoSize = $true
    $secActionFlow.WrapContents = $false
    $secActionFlow.Margin = New-Object System.Windows.Forms.Padding(0, $gap, 0, 0)
    $secAllBtn = New-Button '通常項目をすべて選択' 'CheckAllSectionsButton' ($em * 5)
    $secAllBtn.Margin = New-Object System.Windows.Forms.Padding(0, 0, $gap, 0)
    $secAllBtn.Add_Click({ Set-AllSectionChecks $true })
    $secNoneBtn = New-Button 'すべて解除' 'CheckNoneSectionsButton' ($em * 5)
    $secNoneBtn.Margin = New-Object System.Windows.Forms.Padding(0, 0, $em, 0)
    $secNoneBtn.Add_Click({ Set-AllSectionChecks $false })
    $secSummary = New-Label '' $fontBold $ColorAccent
    $ui.SectionSummary = $secSummary
    $secSummary.Name = 'SectionSummaryLabel'
    $secSummary.Anchor = [System.Windows.Forms.AnchorStyles]::Left
    $secActionFlow.Controls.Add($secAllBtn)
    $secActionFlow.Controls.Add($secNoneBtn)
    $secActionFlow.Controls.Add($secSummary)
    Add-GridRow $rightCol @($secActionFlow)

    Add-GridRow $rightCol @((New-Label 'チェックした項目のシートを 1 つの Excel ブックに出力します。未選択の項目は解析も省略され、処理時間を短縮できます。' $fontSmall $ColorMuted 3 $rightWidth))

    $secScroll = New-Object System.Windows.Forms.Panel
    $ui.SectionScroll = $secScroll
    $secScroll.Name = 'SectionScrollPanel'
    $secScroll.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    $secScroll.BackColor = [System.Drawing.Color]::White
    $secScroll.AutoScroll = $true
    $secScroll.Width = $rightWidth
    $secScroll.Margin = New-Object System.Windows.Forms.Padding(0, $gap, 0, 0)

    $cardWidth = $rightWidth - [System.Windows.Forms.SystemInformation]::VerticalScrollBarWidth - 18
    $indent = [int][Math]::Ceiling($em * 1.25)
    $descWidth = $cardWidth - $indent - 6
    $secList = New-Grid @($cardWidth) 'SectionListPanel'
    $secList.Padding = New-Object System.Windows.Forms.Padding(6, 2, 4, 3)

    $ui.SectionChecks = @{}
    $ui.SectionCounts = @{}
    $secIdx = 0
    foreach ($sec in $OutputSections) {
        if ($secIdx -gt 0) {
            $sep = New-Object System.Windows.Forms.Label
            $sep.AutoSize = $false
            $sep.Height = 1
            $sep.BackColor = $ColorCardLine
            $sep.Dock = [System.Windows.Forms.DockStyle]::Fill
            $sep.Margin = New-Object System.Windows.Forms.Padding(2, 2, 2, 2)
            Add-GridRow $secList @($sep)
        }
        $secIdx++

        $hdr = New-Grid @('100%', 'Auto') ('SectionHeader_' + $sec.Id)
        $hdr.Dock = [System.Windows.Forms.DockStyle]::Fill
        $hdr.Margin = New-Object System.Windows.Forms.Padding(0)

        $cb = New-Object System.Windows.Forms.CheckBox
        $cb.Name = 'Section_' + $sec.Id
        $cb.Text = $sec.Label
        $cb.Font = $fontBold
        $cb.ForeColor = $ColorAccent
        $cb.Tag = $sec.Id
        $cb.AutoSize = $true
        $cb.Checked = [bool]$sec.DefaultGui
        $cb.Margin = New-Object System.Windows.Forms.Padding(0)
        $cb.Add_CheckedChanged({ if (-not ($script:State.Populating -or $script:State.Loading)) { Update-TargetCount } })
        $ui.SectionChecks[$sec.Id] = $cb

        $cntLbl = New-Label '' $fontSmall $ColorMuted
        $cntLbl.Name = 'SectionCount_' + $sec.Id
        $cntLbl.Anchor = [System.Windows.Forms.AnchorStyles]::Right
        $cntLbl.Margin = New-Object System.Windows.Forms.Padding($gap, 2, 2, 0)
        $ui.SectionCounts[$sec.Id] = $cntLbl

        Add-GridRow $hdr @($cb, $cntLbl)
        Add-GridRow $secList @($hdr)

        $sheetsLbl = New-Label ('出力シート: ' + $sec.Sheets) $fontSmall $ColorSheetLabel 0 $descWidth
        $sheetsLbl.Name = 'SectionSheets_' + $sec.Id
        $sheetsLbl.Margin = New-Object System.Windows.Forms.Padding($indent, 0, 0, 0)
        Add-GridRow $secList @($sheetsLbl)

        $descLbl = New-Label $sec.Description $fontSmall $ColorMuted 0 $descWidth
        $descLbl.Name = 'SectionDesc_' + $sec.Id
        $descLbl.Margin = New-Object System.Windows.Forms.Padding($indent, 1, 0, 0)
        Add-GridRow $secList @($descLbl)

        if ($sec.Id -eq 'trace') {
            Add-GridRow $secList @((New-XmlModeRow 'TraceXml' '※<ErrorFlag> は常に専用列に強調' $fontSmall $indent $gap))
            Add-GridRow $secList @((New-ListLimitRow 'TraceXml' 'tracelog_XML一覧' $fontSmall $indent $gap $descWidth))
        }
        elseif ($sec.Id -eq 'access') {
            Add-GridRow $secList @((New-XmlModeRow 'AccessXml' '※<CA_ERRORFLG> は常に列展開' $fontSmall $indent $gap))
            Add-GridRow $secList @((New-ListLimitRow 'AccessXml' 'accesslog一覧' $fontSmall $indent $gap $descWidth))
        }
        elseif ($sec.Id -eq 'heapleak') {
            $heapNote = New-Label '採取元メタデータがない場合は、同じ JVM・試験・採取条件の前後ファイルだけを入れてください。ヒープダンプには機密情報が含まれ得るため、管理された端末で扱ってください。' $fontSmall $ColorMuted 0 $descWidth
            $heapNote.Margin = New-Object System.Windows.Forms.Padding($indent, 1, 0, 0)
            Add-GridRow $secList @($heapNote)
        }
        elseif ($sec.Id -eq 'gc') {
            Add-GridRow $secList @((New-GcSettingsPanel $fontSmall $indent $gap $descWidth))
        }
    }

    $secScroll.Controls.Add($secList)
    $prefH = $secList.GetPreferredSize((New-Object System.Drawing.Size($cardWidth, 0))).Height + 8
    $ui.SectionHeight = [Math]::Min($prefH, [Math]::Max($em * 14, $WorkArea.Height - $em * 17))
    $secScroll.Height = $ui.SectionHeight                # 画面が低い場合は Update-FormHeight で縮める
    Add-GridRow $rightCol @($secScroll)

    Add-GridRow $body @($leftCol, $null, $rightCol)
    Add-GridRow $root @($body)

    # ----- 実行結果・ボタン -----
    $line = New-Object System.Windows.Forms.Label
    $line.AutoSize = $false
    $line.Height = 1
    $line.BackColor = $ColorLine
    $line.Dock = [System.Windows.Forms.DockStyle]::Fill
    $line.Margin = New-Object System.Windows.Forms.Padding(0, $gap, 0, $gap)
    Add-GridRow $root @($line)
    $status = New-Label '' $null $ColorMuted 0 $totalWidth
    $status.MaximumSize = New-Object System.Drawing.Size($totalWidth, ($em * 4))      # エラーの内容が長い場合は 4 行までにする (全文はメッセージとコンソール画面に表示する)
    $status.AutoEllipsis = $true
    $ui.Status = $status
    $status.Name = 'StatusLabel'
    Add-GridRow $root @($status)

    $buttons = New-Grid @('Auto', 'Auto', '100%', 'Auto', 'Auto') 'ButtonPanel'
    $buttons.Dock = [System.Windows.Forms.DockStyle]::Fill
    $buttons.Margin = New-Object System.Windows.Forms.Padding(0, $gap, 0, 0)
    $openReport = New-Button 'レポートを開く' 'OpenReportButton' $buttonWidth
    $ui.OpenReportButton = $openReport
    $openReport.Margin = New-Object System.Windows.Forms.Padding(0, 0, $gap, 0)
    $openReport.Add_Click({ Open-LastReport })
    $openFolder = New-Button '出力先を開く' 'OpenFolderButton' $buttonWidth
    $openFolder.Margin = New-Object System.Windows.Forms.Padding(0)
    $openFolder.Add_Click({ Open-OutputFolder })
    $run = New-Button '実行' 'RunButton' $buttonWidth
    $run.Font = $fontBold
    $run.Margin = New-Object System.Windows.Forms.Padding(0, 0, $gap, 0)
    $run.Add_Click({ Invoke-RunClick })
    $close = New-Button '閉じる' 'CloseButton' $buttonWidth
    $close.Margin = New-Object System.Windows.Forms.Padding(0)
    $close.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    Add-GridRow $buttons @($openReport, $openFolder, $null, $run, $close)
    Add-GridRow $root @($buttons)
    $form.CancelButton = $close

    # ----- 初期値・イベント -----
    $zipBox.Text = $InitialZip
    $outBox.Text = $DefaultOutputDir
    $zipBrowse.Add_Click({ Select-ZipFile })
    $outBrowse.Add_Click({ Select-OutputFolder })
    $zipBox.Add_TextChanged({ Update-Inventory })
    $form.Add_Shown({ Invoke-FormShown })
    Register-DropTarget $form
    Update-Inventory
    Update-StatusArea
    return $form
}

#endregion

#region ---------- 画面の更新 ----------

function Update-FormHeight {
    # 画面が作業領域に収まるように、スクロールできる部分 (出力内容の一覧・ECS サービスの一覧) の高さを決める。
    # 説明文の行数は、画面の幅・フォント・選択の状態で変わる。そのため、ほかの部分の高さは見積もらずに、配置した結果から求める
    $ui = $script:Ui
    $limit = $ui.WorkHeight - ($ui.Form.GetPreferredSize([System.Drawing.Size]::Empty).Height - $ui.Body.Height)     # 2 カラムの部分に使える高さ
    $ui.SectionScroll.Height = [Math]::Min($ui.SectionHeight, [Math]::Max($ui.Em * 8, $limit - ($ui.RightColumn.Height - $ui.SectionScroll.Height)))
    $ui.ServiceList.Height = [Math]::Min($ui.Em * 10, [Math]::Max($ui.Em * 3, $limit - ($ui.LeftColumn.Height - $ui.ServiceList.Height)))
}

function Update-Inventory {
    # zip ファイルの入力欄に合わせて、zip ファイル内のログの情報 (ECS サービスの一覧・ファイル数) を更新する
    $ui = $script:Ui
    $text = Get-CleanPathText $ui.ZipBox.Text
    $path = ConvertTo-FullPath $text
    $inv = $null
    $message = ''
    $color = $ColorMuted
    if ($text.Length -eq 0) {
        $message = '[参照...] から zip ファイルを選んでください (input フォルダーが開きます)。zip ファイルはこの画面にドラッグ＆ドロップしても選べます。'
    }
    elseif ($null -eq $path) {
        $message = 'パスの形式が正しくありません。'
        $color = $ColorAlert
    }
    elseif (-not [System.IO.File]::Exists($path)) {
        $message = 'ファイルが見つかりません。'
        $color = $ColorAlert
    }
    else {
        $fi = New-Object System.IO.FileInfo($path)
        $prev = $script:State.Inventory
        if ($null -ne $prev -and $prev.Path -eq $fi.FullName -and $prev.Length -eq $fi.Length -and $prev.Stamp -eq $fi.LastWriteTimeUtc.Ticks) {
            return    # 読み込み済みの zip ファイルから変わっていない
        }
        $ui.Form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
        try {
            $inv = Get-ZipLogInventory $fi.FullName
        }
        catch {
            $message = 'zip ファイルとして読み込めません: ' + $_.Exception.GetBaseException().Message.Trim()
            $color = $ColorAlert
        }
        finally {
            $ui.Form.Cursor = [System.Windows.Forms.Cursors]::Default
        }
    }
    if ($null -ne $inv) {
        if ($inv.Services.Length -eq 0) {
            $message = 'zip ファイル内に <front|back>/logs/<ECSサービス>/ の構造のログやヒープ診断ファイルが見つかりません。'
            $color = $ColorAlert
        }
        else {
            $total = $inv.Containers['front'] + $inv.Containers['back']
            $message = ('zip ファイル内のログ: ECS サービス {0} 件・{1:N0} ファイル (front {2:N0} / back {3:N0})' -f $inv.Services.Length, $total, $inv.Containers['front'], $inv.Containers['back'])
            $heapN = [int]$inv.HeapContainers['front'] + [int]$inv.HeapContainers['back']
            if ($heapN -gt 0) { $message += ('。ヒープ診断候補 {0:N0} ファイル (調査を選んだ場合のみ処理)' -f $heapN) }
            $otherPerf = [Math]::Max(0, [int]$inv.Excluded - $heapN)
            if ($otherPerf -gt 0) { $message += ('。その他 perf 除外 {0:N0} ファイル' -f $otherPerf) }
            $message += '。'
            $color = $ColorText
        }
    }
    $script:State.Inventory = $inv
    $script:State.ListSamples = $null
    $ui.ZipInfo.Text = $message
    $ui.ZipInfo.ForeColor = $color
    Update-ServiceList
}

function Update-ServiceList {
    # ECS サービスの一覧を、zip ファイル内のサービス (zip ファイルを読み込めていない場合は既知のサービス) で作り直す。
    # チェックの状態はサービス名ごとに引き継ぐ (新しく現れたサービスはチェックした状態にする)
    $list = $script:Ui.ServiceList
    $inv = $script:State.Inventory
    $checked = @{}
    foreach ($item in $list.Items) { $checked[[string]$item.Tag] = $item.Checked }
    $rows = New-Object System.Collections.Generic.List[object]
    if ($null -ne $inv) {
        foreach ($s in $inv.Services) { $rows.Add(@($s.Name, (Format-Count $s['front']), (Format-Count $s['back']))) }
    }
    else {
        $names = @($checked.Keys | Sort-Object)
        if ($names.Length -eq 0) { $names = $KnownServices }
        foreach ($n in $names) { $rows.Add(@($n, '', '')) }
    }
    $script:State.Populating = $true
    $list.BeginUpdate()
    try {
        $list.Items.Clear()
        foreach ($r in $rows) {
            $item = New-Object System.Windows.Forms.ListViewItem([string]$r[0])
            [void]$item.SubItems.Add([string]$r[1])
            [void]$item.SubItems.Add([string]$r[2])
            $item.Tag = [string]$r[0]
            $item.Checked = $true
            if ($checked.ContainsKey([string]$r[0])) { $item.Checked = $checked[[string]$r[0]] }
            [void]$list.Items.Add($item)
        }
    }
    finally {
        $list.EndUpdate()
        $script:State.Populating = $false
    }
    Update-ServiceColumns
    Update-TargetCount
}

function Update-ServiceColumns {
    # ECS サービス名の列を一覧の幅いっぱいに広げる (縦のスクロールバーの分は空けておく)
    $list = $script:Ui.ServiceList
    $w = $list.ClientSize.Width - [System.Windows.Forms.SystemInformation]::VerticalScrollBarWidth - $list.Columns[1].Width - $list.Columns[2].Width
    if ($w -gt $script:Ui.Em * 6) { $list.Columns[0].Width = $w }
}

function Set-AllServiceChecks {
    param([bool]$Checked)
    $script:State.Populating = $true
    try {
        foreach ($item in $script:Ui.ServiceList.Items) { $item.Checked = $Checked }
    }
    finally {
        $script:State.Populating = $false
    }
    Update-TargetCount
}

function Set-AllSectionChecks {
    param([bool]$Checked)
    $script:State.Populating = $true
    try {
        foreach ($sec in $OutputSections) {
            if ($Checked -and $sec.Id -eq 'heapleak') { continue } # ヒープ診断には明示的な選択が必要
            $script:Ui.SectionChecks[$sec.Id].Checked = $Checked
        }
    }
    finally {
        $script:State.Populating = $false
    }
    Update-TargetCount
}

function Get-CheckedContainers {
    foreach ($c in $KnownContainers) {
        if ($script:Ui.ContainerChecks[$c].Checked) { $c }
    }
}

function Get-CheckedServices {
    foreach ($item in $script:Ui.ServiceList.Items) {
        if ($null -ne $item -and $item.Checked) { [string]$item.Tag }
    }
}

function Get-CheckedSections {
    foreach ($sec in $OutputSections) {
        if ($script:Ui.SectionChecks[$sec.Id].Checked) { $sec.Id }
    }
}

function Update-TargetCount {
    # 選んだ出力対象・出力カテゴリに該当するログのファイル数と状態を更新する
    $ui = $script:Ui
    $inv = $script:State.Inventory
    $conts = @(Get-CheckedContainers)
    $svcs = @(Get-CheckedServices)
    $secs = @(Get-CheckedSections)
    if ($null -ne $inv) {
        # 行の更新ごとに全サービスを検索しない。件数は ZIP の目録から直接取得できる。
        $byName = @{}
        foreach ($svc in $inv.Services) { $byName[$svc.Name] = $svc }
        $includeLogs = @($secs | Where-Object { $_ -ne 'heapleak' }).Count -gt 0
        $includeHeap = $secs -contains 'heapleak'
        foreach ($item in $ui.ServiceList.Items) {
            $record = $byName[[string]$item.Tag]
            if ($null -eq $record) { continue }
            foreach ($c in 'front','back') {
                $count = 0
                if ($includeLogs) { $count += $record[$c] }
                if ($includeHeap) { $count += $record['heapleak_' + $c] }
                $column = if ($c -eq 'front') { 1 } else { 2 }
                $item.SubItems[$column].Text = Format-Count $count
            }
        }
    }
    $color = $ColorAlert
    if ($conts.Length -eq 0) {
        $text = 'コンテナを 1 つ以上選んでください。'
    }
    elseif ($svcs.Length -eq 0) {
        $text = 'ECS サービスを 1 つ以上選んでください。'
    }
    elseif ($null -eq $inv) {
        $text = '解析対象のファイル数は、zip ファイルを選ぶと表示します。'
        $color = $ColorMuted
    }
    elseif ($secs.Length -eq 0) {
        $text = '出力するカテゴリを 1 つ以上選んでください。'
    }
    else {
        $n = Get-RunTargetFileCount $inv $conts $svcs $secs
        if ($n -eq 0) {
            $text = '選んだコンテナ・サービス・出力カテゴリに該当するファイルがありません。'
        }
        else {
            $detail = @($conts | ForEach-Object { '{0} {1:N0}' -f $_, (Get-RunTargetFileCount $inv @($_) $svcs $secs) }) -join ' / '
            $text = ('解析対象: {0:N0} ファイル ({1})' -f $n, $detail)
            $color = $ColorAccent
        }
    }
    $ui.TargetInfo.Text = $text
    $ui.TargetInfo.ForeColor = $color

    # 出力カテゴリごとのチェック状態・対象ファイル数・連動コントロールを更新する
    if ($secs.Length -eq 0) {
        $ui.SectionSummary.Text = '出力する内容を 1 つ以上選んでください。'
        $ui.SectionSummary.ForeColor = $ColorAlert
    }
    else {
        $ui.SectionSummary.Text = ('選択中: {0} / {1} カテゴリ' -f $secs.Length, $OutputSections.Length)
        $ui.SectionSummary.ForeColor = $ColorAccent
    }
    $ui.TraceXmlPanel.Enabled = [bool]$ui.SectionChecks['trace'].Checked
    $ui.AccessXmlPanel.Enabled = [bool]$ui.SectionChecks['access'].Checked
    $ui.TraceXmlLimitPanel.Enabled = [bool]$ui.SectionChecks['trace'].Checked
    $ui.AccessXmlLimitPanel.Enabled = [bool]$ui.SectionChecks['access'].Checked
    $ui.GcSettingsPanel.Enabled = [bool]$ui.SectionChecks['gc'].Checked     # GC 分析を選んでいない場合は GC の設定を使わない
    Update-ListEstimate

    foreach ($sec in $OutputSections) {
        $cb = $ui.SectionChecks[$sec.Id]
        $cntLbl = $ui.SectionCounts[$sec.Id]
        if ($cb.Checked) { $cb.ForeColor = $ColorAccent } else { $cb.ForeColor = $ColorMuted }
        if ($null -eq $inv) {
            $cntLbl.Text = 'zip 選択後に件数表示'
            $cntLbl.ForeColor = $ColorMuted
        }
        elseif ($conts.Length -eq 0 -or $svcs.Length -eq 0) {
            $cntLbl.Text = '-'
            $cntLbl.ForeColor = $ColorMuted
        }
        else {
            $cn = Get-SectionFileCount $inv $conts $svcs $sec.Id
            if ($cn -eq 0) {
                $cntLbl.Text = '対象: 0 ファイル'
                $cntLbl.ForeColor = $ColorMuted
            }
            elseif ($sec.Id -eq 'task') {
                $tn = Get-TargetFileCount $inv $conts $svcs 'trace_any_'
                $mn = Get-TargetFileCount $inv $conts $svcs 'mwaccess_'
                $cntLbl.Text = ('対象: {0:N0} ファイル (trace {1:N0} / access_log {2:N0})' -f $cn, $tn, $mn)
                if ($cb.Checked) { $cntLbl.ForeColor = $ColorAccent } else { $cntLbl.ForeColor = $ColorMuted }
            }
            elseif ($sec.Id -eq 'trace') {
                $txn = Get-TargetFileCount $inv $conts $svcs 'trace_'
                $cntLbl.Text = ('対象: {0:N0} ファイル (XML 対象 {1:N0})' -f $cn, $txn)
                if ($cb.Checked) { $cntLbl.ForeColor = $ColorAccent } else { $cntLbl.ForeColor = $ColorMuted }
            }
            elseif ($sec.Id -eq 'core') {
                # ミドルウェアの access_log はエラー・警告の抽出の対象外 (基本レポートだけを選んだ場合は読み込まない)
                $mn = Get-TargetFileCount $inv $conts $svcs 'mwaccess_'
                $cntLbl.Text = ('対象: {0:N0} ファイル' -f $cn)
                if ($mn -gt 0) { $cntLbl.Text = ('対象: {0:N0} ファイル (うち access_log {1:N0} はエラー抽出の対象外)' -f $cn, $mn) }
                if ($cb.Checked) { $cntLbl.ForeColor = $ColorAccent } else { $cntLbl.ForeColor = $ColorMuted }
            }
            else {
                $cntLbl.Text = ('対象: {0:N0} ファイル' -f $cn)
                if ($cb.Checked) { $cntLbl.ForeColor = $ColorAccent } else { $cntLbl.ForeColor = $ColorMuted }
            }
        }
    }
    Update-FormHeight
}

function Update-StatusArea {
    # 直前の解析の結果を表示する
    $ui = $script:Ui
    $r = $script:State.LastResult
    if ($null -eq $r) {
        $ui.Status.Text = '[実行] を押すと解析を始めます。解析の進行状況はコンソール画面 (黒い画面) に表示されます。'
        $ui.Status.ForeColor = $ColorMuted
    }
    elseif ($r.Success) {
        $text = ('前回の解析: 完了 (所要時間 {0})  {1}' -f (Format-Elapsed $r.Elapsed), [System.IO.Path]::GetFileName($r.Report))
        if ($r.WarningCount -gt 0) { $text += ("`n警告が {0} 件あります。内容はコンソール画面で確認してください。" -f $r.WarningCount) }
        $ui.Status.Text = $text
        $ui.Status.ForeColor = $ColorAccent
    }
    elseif ($r.PSObject.Properties['Cancelled'] -and $r.Cancelled) {
        $ui.Status.Text = ('前回の解析: 中止しました (所要時間 {0})' -f (Format-Elapsed $r.Elapsed))
        $ui.Status.ForeColor = $ColorMuted
    }
    else {
        $msg = $r.Message
        if ($msg.Length -gt 300) { $msg = $msg.Substring(0, 300) + '…' }
        $ui.Status.Text = "前回の解析: エラーで終了しました。詳細はコンソール画面を確認してください。`n" + $msg
        $ui.Status.ForeColor = $ColorAlert
    }
    $ui.OpenReportButton.Enabled = ($null -ne $r -and $r.Success -and [System.IO.File]::Exists($r.Report))
    Update-FormHeight
}

#endregion

#region ---------- 画面の操作 ----------

function Select-ZipFile {
    $ui = $script:Ui
    $dlg = New-Object System.Windows.Forms.OpenFileDialog
    try {
        $dlg.Title = '解析する zip ファイルを選択'
        $dlg.Filter = 'zip ファイル (*.zip)|*.zip|すべてのファイル (*.*)|*.*'
        $dlg.RestoreDirectory = $true
        # 選んでいる zip ファイルがあればそのフォルダー、なければ input フォルダーを開く
        $dir = $DefaultInputDir
        $current = ConvertTo-FullPath $ui.ZipBox.Text
        if ($null -ne $current) {
            if ([System.IO.File]::Exists($current)) {
                $dir = [System.IO.Path]::GetDirectoryName($current)
                $dlg.FileName = [System.IO.Path]::GetFileName($current)
            }
            elseif ([System.IO.Directory]::Exists([System.IO.Path]::GetDirectoryName($current))) {
                $dir = [System.IO.Path]::GetDirectoryName($current)
            }
        }
        if (-not [System.IO.Directory]::Exists($dir)) { $dir = $ToolRoot }
        $dlg.InitialDirectory = $dir
        if ($dlg.ShowDialog($ui.Form) -eq [System.Windows.Forms.DialogResult]::OK) {
            $ui.ZipBox.Text = $dlg.FileName
        }
    }
    finally {
        $dlg.Dispose()
    }
}

function Select-OutputFolder {
    $ui = $script:Ui
    $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
    try {
        $dlg.Description = 'レポート (xlsx) の出力先フォルダーを選んでください。'
        $dlg.ShowNewFolderButton = $true
        $current = ConvertTo-FullPath $ui.OutBox.Text
        if ($null -ne $current -and [System.IO.Directory]::Exists($current)) { $dlg.SelectedPath = $current }
        elseif ([System.IO.Directory]::Exists($DefaultOutputDir)) { $dlg.SelectedPath = $DefaultOutputDir }
        if ($dlg.ShowDialog($ui.Form) -eq [System.Windows.Forms.DialogResult]::OK) {
            $ui.OutBox.Text = $dlg.SelectedPath
        }
    }
    finally {
        $dlg.Dispose()
    }
}

function Open-LastReport {
    $r = $script:State.LastResult
    if ($null -eq $r -or -not $r.Success) { return }
    if (-not [System.IO.File]::Exists($r.Report)) {
        Show-Message ("レポートが見つかりません。`n{0}" -f $r.Report)
        return
    }
    try {
        Open-ShellItem $r.Report
    }
    catch {
        Show-Message ("レポートを開けません。`n{0}`n`n{1}" -f $r.Report, $_.Exception.GetBaseException().Message) ([System.Windows.Forms.MessageBoxIcon]::Error)
    }
}

function Open-OutputFolder {
    $dir = ConvertTo-FullPath $script:Ui.OutBox.Text
    if ($null -eq $dir) {
        Show-Message '出力先フォルダーを指定してください。'
        return
    }
    if (-not [System.IO.Directory]::Exists($dir)) {
        Show-Message ("出力先フォルダーがまだありません。[実行] すると作成します。`n{0}" -f $dir) ([System.Windows.Forms.MessageBoxIcon]::Information)
        return
    }
    try {
        # 直前に出力したレポートがこのフォルダーにあれば、そのファイルを選んだ状態で開く
        $r = $script:State.LastResult
        if ($null -ne $r -and $r.Success -and [System.IO.File]::Exists($r.Report) -and (Test-SamePath ([System.IO.Path]::GetDirectoryName($r.Report)) $dir)) {
            Open-ShellItem 'explorer.exe' ('/select,"{0}"' -f $r.Report)
        }
        else {
            Open-ShellItem $dir
        }
    }
    catch {
        Show-Message ("出力先フォルダーを開けません。`n{0}`n`n{1}" -f $dir, $_.Exception.GetBaseException().Message) ([System.Windows.Forms.MessageBoxIcon]::Error)
    }
}

function Get-RunRequest {
    # 画面の入力内容を確認して解析の条件を返す。問題がある場合はメッセージを表示して $null を返す
    $ui = $script:Ui

    # ----- zip ファイル -----
    $zipText = Get-CleanPathText $ui.ZipBox.Text
    $zip = ConvertTo-FullPath $zipText
    $problem = $null
    if ($zipText.Length -eq 0) { $problem = '解析する zip ファイルを選んでください。' }
    elseif ($null -eq $zip) { $problem = "zip ファイルのパスの形式が正しくありません。`n$zipText" }
    elseif (-not [System.IO.File]::Exists($zip)) { $problem = "zip ファイルが見つかりません。`n$zip" }
    if ($null -ne $problem) {
        Show-Message $problem
        [void]$ui.ZipBox.Focus()
        return $null
    }
    Update-Inventory    # 選んだあとで zip ファイルが更新された場合に備えて確認し直す
    $inv = $script:State.Inventory
    if ($null -eq $inv -or $inv.Services.Length -eq 0) {
        Show-Message $ui.ZipInfo.Text
        return $null
    }

    # ----- 出力対象 -----
    $conts = @(Get-CheckedContainers)
    $svcs = @(Get-CheckedServices)
    $secs = @(Get-CheckedSections)
    if ($conts.Length -eq 0) { Show-Message 'コンテナを 1 つ以上選んでください。'; return $null }
    if ($svcs.Length -eq 0) { Show-Message 'ECS サービスを 1 つ以上選んでください。'; return $null }
    if ($secs.Length -eq 0) { Show-Message '出力する Excel ブックの内容を 1 つ以上選んでください。'; return $null }
    $count = Get-RunTargetFileCount $inv $conts $svcs $secs
    if ($count -eq 0) {
        Show-Message "選んだコンテナ・サービス・出力カテゴリに対象ファイルがありません。`nヒープ診断ファイルだけの zip では「メモリリーク調査」を選んでください。"
        return $null
    }
    $selectedHasFiles = $false
    foreach ($sid in $secs) {
        if ((Get-SectionFileCount $inv $conts $svcs $sid) -gt 0) { $selectedHasFiles = $true; break }
    }
    if (-not $selectedHasFiles) {
        if (-not (Confirm-Message "選択した出力内容に該当するログファイルがありません (空のシートが出力されます)。`nこのまま実行しますか？" ([System.Windows.Forms.MessageBoxIcon]::Warning))) {
            return $null
        }
    }

    # ----- GC の詳細分析の設定 (GC 分析を選んだ場合だけ。既定値のままなら Invoke-LogAnalysis.ps1 に渡さない) -----
    $gcSelected = ($secs -contains 'gc')
    $gcTarget = 0
    $gcTop = 20
    $gcRule = ''
    $gcRuleText = ''
    if ($gcSelected) {
        $gcTarget = [int]$ui.GcPauseTarget.Value
        $gcTop = [int]$ui.GcTopPauses.Value
        $gcRuleText = Get-CleanPathText $ui.GcRuleBox.Text
        if ($gcRuleText.Length -gt 0) {
            $gcRuleFull = ConvertTo-FullPath $gcRuleText
            if ($null -eq $gcRuleFull) { $gcRuleFull = $gcRuleText }
            $ruleLoad = Read-GcRuleFile $gcRuleFull
            if ($ruleLoad.Error.Length -gt 0) {
                Show-Message ('判定ルールファイルを使用できません。' + "`n" + $ruleLoad.Error + "`n`nGC 分析の「判定ルールファイル (JSON)」を確認するか、[クリア] で空欄にしてください。")
                [void]$ui.GcRuleBox.Focus()
                return $null
            }
            if ($ruleLoad.Unknown.Count -gt 0) {
                $msg = ('判定ルールファイルに、指定できない項目があります (無視して実行します): {0}' -f ($ruleLoad.Unknown -join ', ')) + "`n`n" + ('指定できる項目: {0}' -f (@($ruleLoad.Rules.Keys) -join ', ')) + "`n`nこのまま実行しますか？"
                if (-not (Confirm-Message $msg ([System.Windows.Forms.MessageBoxIcon]::Warning))) { [void]$ui.GcRuleBox.Focus(); return $null }
            }
            $gcRule = $ruleLoad.Path
        }
    }

    # ----- 出力先フォルダー (ない場合は作成する) -----
    $outText = Get-CleanPathText $ui.OutBox.Text
    $out = ConvertTo-FullPath $outText
    $problem = $null
    if ($outText.Length -eq 0) { $problem = '出力先フォルダーを指定してください。' }
    elseif ($null -eq $out) { $problem = "出力先フォルダーのパスの形式が正しくありません。`n$outText" }
    elseif ([System.IO.File]::Exists($out)) { $problem = "出力先にはフォルダーを指定してください (同じ名前のファイルがあります)。`n$out" }
    if ($null -ne $problem) {
        Show-Message $problem
        [void]$ui.OutBox.Focus()
        return $null
    }
    if (-not [System.IO.Directory]::Exists($out)) {
        if (-not (Test-SamePath $out $DefaultOutputDir)) {
            if (-not (Confirm-Message "出力先フォルダーがありません。作成しますか？`n$out")) { return $null }
        }
        try {
            [void][System.IO.Directory]::CreateDirectory($out)
        }
        catch {
            Show-Message ("出力先フォルダーを作成できません。`n{0}`n`n{1}" -f $out, $_.Exception.GetBaseException().Message) ([System.Windows.Forms.MessageBoxIcon]::Error)
            return $null
        }
    }

    # すべて選んだ場合は all を渡す (Invoke-LogAnalysis.ps1 を -Container / -Service を省略して実行した場合と同じ)
    $contParam = $conts
    $contText = $conts -join ', '
    if ($conts.Length -eq $KnownContainers.Length) {
        $contParam = @('all')
        $contText = 'すべて (' + $contText + ')'
    }
    $svcParam = $svcs
    $svcText = $svcs -join ', '
    if ($svcs.Length -eq $ui.ServiceList.Items.Count) {
        $svcParam = @('all')
        $svcText = 'すべて (' + $svcText + ')'
    }
    # 出力する Excel ブックの内容 (シート構成のカテゴリ)
    $secParam = $secs
    $secLabels = @($secs | ForEach-Object { $SectionById[$_].Label })
    $secText = $secLabels -join ', '
    # heapleak は all の既定範囲には含まれないため、選択した ID を明示する。
    $traceSelected = ($secs -contains 'trace')
    $accessSelected = ($secs -contains 'access')
    # tracelog / accesslog の XML 出力形式
    $traceXmlMode = 'Raw'
    $traceXmlText = '文字列のまま出力 (<ErrorFlag> のみ専用列に強調表示)'
    if ($ui.TraceXmlExpand.Checked) {
        $traceXmlMode = 'Expand'
        $traceXmlText = 'XML を Excel 表に展開 (<ErrorFlag> を強調表示)'
    }
    $accessXmlMode = 'Raw'
    $accessXmlText = '文字列のまま出力 (<CA_ERRORFLG> のみ Excel 表の列に展開)'
    if ($ui.AccessXmlExpand.Checked) {
        $accessXmlMode = 'Expand'
        $accessXmlText = 'XML を Excel 表に展開 (<CA_ERRORFLG> は専用列に展開)'
    }
    # tracelog_XML一覧 / accesslog一覧 の出力上限 (0 = 全件)
    $traceLimit = Get-SelectedListLimit $ui.TraceXmlLimit
    $accessLimit = Get-SelectedListLimit $ui.AccessXmlLimit
    $traceLimitText = '全件'
    if ($traceLimit -gt 0) { $traceLimitText = ('{0:N0} 行まで' -f $traceLimit) }
    $accessLimitText = '全件'
    if ($accessLimit -gt 0) { $accessLimitText = ('{0:N0} 行まで' -f $accessLimit) }
    if ($ui.TraceXmlLimit.SelectedIndex -ge 0) { $traceLimitText = [string]$ui.TraceXmlLimit.SelectedItem }
    if ($ui.AccessXmlLimit.SelectedIndex -ge 0) { $accessLimitText = [string]$ui.AccessXmlLimit.SelectedItem }
    return [pscustomobject]@{
        ReportConfiguration = $script:State.ReportConfiguration
        ZipPath = $zip; Containers = $contParam; Services = $svcParam; OutputDir = $out
        MaxTraceXmlRows = $traceLimit; TraceLimitText = $traceLimitText
        MaxAccessRows = $accessLimit; AccessLimitText = $accessLimitText
        ContainerText = $contText; ServiceText = $svcText; FileCount = $count
        Sections = $secParam; SectionText = $secText
        TraceSelected = $traceSelected; AccessSelected = $accessSelected
        TraceXmlMode = $traceXmlMode; TraceXmlText = $traceXmlText
        AccessXmlMode = $accessXmlMode; AccessXmlText = $accessXmlText
        AskStartTime = ([bool]$ui.AskStart.Checked -and (Get-TargetFileCount $inv $conts $svcs) -gt 0 -and @($secs | Where-Object { $_ -ne 'heapleak' }).Count -gt 0)
        GcSelected = $gcSelected; GcPauseTargetMs = $gcTarget; GcTopPauses = $gcTop; GcRuleFile = $gcRule
    }
}

function New-ReportInput {
    param($Editor, $Values, [string]$Key, [string]$Label)
    $box = New-Object System.Windows.Forms.TextBox
    $box.AccessibleName = $Label
    $box.Dock = [System.Windows.Forms.DockStyle]::Fill
    $box.Text = [string]$Values[$Key]
    $Editor.Inputs.Add(@{ Box = $box; Values = $Values; Key = $Key })
    return $box
}

function Get-ReportDialogConfiguration {
    param($Dialog)
    foreach ($field in $Dialog.Tag.Inputs) { $field.Values[$field.Key] = $field.Box.Text }
    return Resolve-ReportConfiguration $Dialog.Tag.Config
}

function Update-TaskUnitLabel {
    param($Box)
    $n = 0
    $Box.Tag.Text = ''
    if ([int]::TryParse($Box.Text, [ref]$n) -and $n -gt 0) {
        $Box.Tag.Text = ('{0} {1}' -f ($n / 1024).ToString('0.###', [System.Globalization.CultureInfo]::InvariantCulture), $Box.Tag.Name)
    }
}

function New-ReportDialog {
    param($Previous)
    $editor = @{
        Config = (Resolve-ReportConfiguration $Previous)
        Inputs = [System.Collections.Generic.List[object]]::new()
        Result = $null
    }
    $dialog = New-Object System.Windows.Forms.Form
    $dialog.Name = 'ReportDialog'
    $dialog.Tag = $editor
    $dialog.Text = 'レポート作成 － 評価・概要の前提'
    $dialog.Font = $script:Ui.Form.Font
    $dialog.BackColor = [System.Drawing.Color]::White
    $dialog.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
    $dialog.AutoScaleMode = [System.Windows.Forms.AutoScaleMode]::None
    $em = $script:Ui.Em
    $area = [System.Windows.Forms.Screen]::FromControl($script:Ui.Form).WorkingArea
    $dialog.ClientSize = [System.Drawing.Size]::new([Math]::Min($em * 54, $area.Width - 4 * $em), [Math]::Min($em * 46, $area.Height - 5 * $em))
    $scroll = New-Object System.Windows.Forms.Panel
    $scroll.Dock = [System.Windows.Forms.DockStyle]::Fill
    $scroll.AutoScroll = $true
    $dialog.Controls.Add($scroll)
    $buttons = New-Object System.Windows.Forms.FlowLayoutPanel
    $buttons.FlowDirection = [System.Windows.Forms.FlowDirection]::RightToLeft
    $buttons.Dock = [System.Windows.Forms.DockStyle]::Bottom
    $buttons.AutoSize = $true
    $dialog.Controls.Add($buttons)
    $ok = New-Button 'この内容で解析する' 'ReportOk' ($em * 9)
    $back = New-Button '戻る' 'ReportBack' ($em * 5)
    $back.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $buttons.Controls.Add($ok)
    $buttons.Controls.Add($back)
    $dialog.CancelButton = $back
    $dialog.AcceptButton = $ok
    $ok.Add_Click({
            $dlg = $this.FindForm()
            try { $dlg.Tag.Result = Get-ReportDialogConfiguration $dlg }
            catch {
                [void][System.Windows.Forms.MessageBox]::Show($dlg, $_.Exception.Message, 'レポートの前提', 'OK', 'Warning')
                return
            }
            $dlg.DialogResult = [System.Windows.Forms.DialogResult]::OK
        })

    $width = 50 * $em
    $grid = New-Grid @($width) 'ReportSettings'
    $grid.Location = [System.Drawing.Point]::new($em, [int]($em / 2))
    $grid.SuspendLayout()
    Add-GridRow $grid @((New-Label 'ログの値を優先し、不明な項目に以下の設定を使います。サービス名は ZIP 内のフォルダー名に合わせてください。' $null $ColorAccent 0 $width))
    $table = New-Grid @(($em * 14), ($em * 9), ($em * 9), ($em * 9), ($em * 9)) 'ServiceSettings'
    $header = @((New-Label 'ECS サービス' $null $ColorAccent))
    foreach ($id in $ReportServiceLabels.Keys) { $header += New-Label $ReportServiceLabels[$id] $null $ColorAccent }
    Add-GridRow $table $header
    $labels = [ordered]@{ Name = 'ログ内サービス名'; CpuUnits = 'タスク CPU (ユニット)'; MemoryMiB = 'タスクメモリ (MiB)' }
    foreach ($side in $KnownContainers) {
        $labels["$side.VCpu"] = "$side  CPU (vCPU)"
        $labels["$side.MemoryGiB"] = "$side  メモリ (GiB)"
        $labels["$side.InitMiB"] = "$side  ヒープ INIT (MiB)"
        $labels["$side.MaxMiB"] = "$side  ヒープ MAX (MiB)"
    }
    foreach ($item in $labels.Keys) {
        $cells = @((New-Label $labels[$item] $null $null 4))
        $path = $item.Split('.')
        foreach ($id in $ReportServiceLabels.Keys) {
            $values = $editor.Config.Services[$id]
            if ($path.Length -eq 2) { $values = $values[$path[0]] }
            $cells += New-ReportInput $editor $values $path[-1] "$id $($labels[$item])"
        }
        Add-GridRow $table $cells
        if ($item -in 'CpuUnits', 'MemoryMiB') {
            $unit = if ($item -eq 'CpuUnits') { 'vCPU' } else { 'GiB' }
            $converted = @($null)
            foreach ($box in $cells[1..$ReportServiceLabels.Count]) {
                $box.Tag = New-Label '' $null $ColorMuted
                $box.Tag.Name = $unit
                $box.Add_TextChanged({ Update-TaskUnitLabel $this })
                Update-TaskUnitLabel $box
                $converted += $box.Tag
            }
            Add-GridRow $table $converted
        }
    }
    Add-GridRow $grid @($table)
    Add-GridRow $grid @((New-Label '共通設定' $null $ColorAccent ([int]($em / 2))))
    $common = New-Grid @(($em * 14), ($em * 36)) 'SharedSettings'
    foreach ($key in $ReportFieldLabels.Keys) {
        $label = $ReportFieldLabels[$key]
        Add-GridRow $common @((New-Label $label $null $null 4), (New-ReportInput $editor $editor.Config $key $label))
    }
    Add-GridRow $grid @($common)
    $grid.ResumeLayout()
    $scroll.Controls.Add($grid)
    return $dialog
}

function Invoke-RunClick {
    $request = Get-RunRequest
    if ($null -eq $request) { return }
    $dialog = New-ReportDialog $request.ReportConfiguration
    try {
        if ($dialog.ShowDialog($script:Ui.Form) -ne [System.Windows.Forms.DialogResult]::OK) { return }
        $request.ReportConfiguration = $dialog.Tag.Result
        $script:State.ReportConfiguration = $dialog.Tag.Result
    }
    finally { $dialog.Dispose() }
    $script:State.Request = $request
    $script:Ui.Form.DialogResult = [System.Windows.Forms.DialogResult]::OK    # 画面を閉じて解析を始める
}

function Invoke-FormShown {
    $form = $script:Ui.Form
    # 一覧のチェックの変更を受け付け、表示し終えた状態で解析対象のファイル数を数え直す
    $script:State.Loading = $false
    Update-ServiceColumns
    Update-TargetCount
    # コンソール画面より前に表示する
    $form.TopMost = $true
    $form.TopMost = $false
    $form.Activate()
    if ($script:State.NoticePending) {
        $script:State.NoticePending = $false
        $form.Refresh()
        Show-RunNotice
    }
}

function Show-RunNotice {
    # 解析の結果をメッセージで知らせる (完了した場合は、レポートを開くか確認する)
    $r = $script:State.LastResult
    if ($null -eq $r) { return }
    if ($r.Success) {
        $text = ("解析が完了しました。(所要時間 {0})`n`n出力ファイル:`n{1}" -f (Format-Elapsed $r.Elapsed), $r.Report)
        if ($r.WarningCount -gt 0) { $text += ("`n`n※ 警告が {0} 件あります。内容はコンソール画面で確認してください。" -f $r.WarningCount) }
        $text += "`n`nレポートを開きますか？"
        if (Confirm-Message $text ([System.Windows.Forms.MessageBoxIcon]::Information)) { Open-LastReport }
    }
    elseif ($r.PSObject.Properties['Cancelled'] -and $r.Cancelled) {
        Show-Message "解析を中止しました。" ([System.Windows.Forms.MessageBoxIcon]::Information)
    }
    else {
        Show-Message ("解析中にエラーが発生しました。`n`n{0}`n`n詳細はコンソール画面を確認してください。" -f $r.Message) ([System.Windows.Forms.MessageBoxIcon]::Error)
    }
}

#endregion

#region ---------- 解析の実行 ----------

# 対象期間の開始時刻を確認・変更するダイアログ (Invoke-LogAnalysis.ps1 の -StartTimeSelector に渡す)。
#   ログを読み込んで終了時刻が決まったあとに呼び出される。引数: 既定の開始時刻 (ログの終了日の 0:00)・終了時刻 (変更不可)・
#   ログの最初のタイムスタンプ ($null あり)。戻り値: 採用する開始時刻 ([datetime])。中止した場合は $null (解析を中止する)
#   (別のスクリプトから呼ばれるため、この中では画面の部品や関数に依存せず、自分で完結させている)
$script:StartTimeDialog = {
    param([datetime]$DefaultStart, [datetime]$EndTime, $Earliest)
    $fmtFull = 'yyyy/MM/dd HH:mm:ss'
    $dlgFont = [System.Drawing.SystemFonts]::MessageBoxFont
    $dlg = New-Object System.Windows.Forms.Form
    try {
    $dlg.Name = 'StartTimeDialog'
    $dlg.Text = '対象期間の開始時刻'
    $dlg.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog
    $dlg.MaximizeBox = $false
    $dlg.MinimizeBox = $false
    $dlg.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
    $dlg.Font = $dlgFont
    $dlg.AutoScaleMode = [System.Windows.Forms.AutoScaleMode]::Font
    $dlg.TopMost = $true
    $em = $dlg.Font.Height
    $pad = $em
    $gap = [int][Math]::Ceiling($em * 0.5)
    $width = $em * 38

    $earliestText = '(時刻を特定できませんでした)'
    if ($null -ne $Earliest) { $earliestText = ([datetime]$Earliest).ToString($fmtFull) }
    $info = New-Object System.Windows.Forms.Label
    $info.Name = 'StartTimeInfo'
    $info.AutoSize = $true
    $info.MaximumSize = New-Object System.Drawing.Size($width, 0)
    $info.Location = New-Object System.Drawing.Point($pad, $pad)
    $info.Text = ("ログを読み込みました。解析する期間は「開始時刻 ～ 終了時刻」です。`n`n" +
        "終了時刻 : {0} (読み込んだ出力対象のログのタイムスタンプの最大値。変更できません)`n" +
        "ログの最初の時刻 : {1}`n" +
        "既定の開始時刻 : {2} (ログの終了日の 0:00)`n`n" +
        "開始時刻を変更すると、通常ログの集計期間が変わります。ヒープ採取ファイルの前後比較には影響しません。" +
        "終了日より前の日付も選べます (複数日の期間になります)。グラフの集計単位の区切りは 0:00 起点で、最初の区間は開始時刻を含む区間です。") -f $EndTime.ToString($fmtFull), $earliestText, $DefaultStart.ToString('yyyy/MM/dd HH:mm')
    $dlg.Controls.Add($info)

    $infoHeight = $info.GetPreferredSize((New-Object System.Drawing.Size($width, 0))).Height
    $top = $pad + $infoHeight + $em
    $pickFlow = New-Object System.Windows.Forms.FlowLayoutPanel
    $pickFlow.AutoSize = $true
    $pickFlow.WrapContents = $false
    $pickFlow.Location = New-Object System.Drawing.Point($pad, $top)
    $cap = New-Object System.Windows.Forms.Label
    $cap.Text = '開始時刻:'
    $cap.AutoSize = $true
    $cap.Margin = New-Object System.Windows.Forms.Padding(0, 4, $gap, 0)
    $datePick = New-Object System.Windows.Forms.DateTimePicker
    $datePick.Name = 'StartDatePicker'
    $datePick.Format = [System.Windows.Forms.DateTimePickerFormat]::Short
    $datePick.Width = $em * 9
    $datePick.Margin = New-Object System.Windows.Forms.Padding(0, 0, $gap, 0)
    $pickerMin = [datetime]'1753-01-01'
    $pickerMax = [datetime]'9998-12-31'
    $maxDate = $EndTime.Date
    if ($maxDate -lt $pickerMin) { $maxDate = $pickerMin }
    if ($maxDate -gt $pickerMax) { $maxDate = $pickerMax }
    $minDate = $DefaultStart.Date
    if ($null -ne $Earliest -and ([datetime]$Earliest).Date -lt $minDate) { $minDate = ([datetime]$Earliest).Date }
    if ($minDate -lt $pickerMin) { $minDate = $pickerMin }
    if ($minDate -gt $maxDate) { $minDate = $maxDate }
    $initDate = $DefaultStart.Date
    if ($initDate -lt $minDate) { $initDate = $minDate }
    if ($initDate -gt $maxDate) { $initDate = $maxDate }
    $datePick.MinDate = $minDate
    $datePick.MaxDate = $maxDate
    $datePick.Value = $initDate
    $timePick = New-Object System.Windows.Forms.DateTimePicker
    $timePick.Name = 'StartTimePicker'
    $timePick.Format = [System.Windows.Forms.DateTimePickerFormat]::Custom
    $timePick.CustomFormat = 'HH:mm'
    $timePick.ShowUpDown = $true
    $timePick.Width = $em * 5
    $timePick.Margin = New-Object System.Windows.Forms.Padding(0, 0, $gap, 0)
    $timePick.Value = [datetime]'2000-01-01 00:00'
    $reset = New-Object System.Windows.Forms.Button
    $reset.Name = 'StartTimeResetButton'
    $reset.Text = '既定 (終了日の 0:00) に戻す'
    $reset.AutoSize = $true
    $reset.Margin = New-Object System.Windows.Forms.Padding(0)
    foreach ($c in @($cap, $datePick, $timePick, $reset)) { $pickFlow.Controls.Add($c) }
    $dlg.Controls.Add($pickFlow)

    $pickSize = $pickFlow.GetPreferredSize([System.Drawing.Size]::Empty)
    $contentWidth = [Math]::Max($width, $pickSize.Width)
    $info.MaximumSize = New-Object System.Drawing.Size($contentWidth, 0)

    $resultTop = $top + $pickSize.Height + $gap
    $result = New-Object System.Windows.Forms.Label
    $result.Name = 'StartTimeResult'
    $result.AutoSize = $true
    $result.MaximumSize = New-Object System.Drawing.Size($contentWidth, 0)
    $result.Location = New-Object System.Drawing.Point($pad, $resultTop)
    $dlg.Controls.Add($result)

    $btnFlow = New-Object System.Windows.Forms.FlowLayoutPanel
    $btnFlow.AutoSize = $true
    $btnFlow.WrapContents = $false
    $ok = New-Object System.Windows.Forms.Button
    $ok.Name = 'StartTimeOkButton'
    $ok.Text = 'この開始時刻で解析する'
    $ok.AutoSize = $true
    $ok.Margin = New-Object System.Windows.Forms.Padding(0, 0, $em, 0)
    $cancel = New-Object System.Windows.Forms.Button
    $cancel.Name = 'StartTimeCancelButton'
    $cancel.Text = '解析を中止'
    $cancel.AutoSize = $true
    $cancel.Margin = New-Object System.Windows.Forms.Padding(0)
    $cancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $btnFlow.Controls.Add($ok)
    $btnFlow.Controls.Add($cancel)
    $btnSize = $btnFlow.GetPreferredSize([System.Drawing.Size]::Empty)
    $contentWidth = [Math]::Max($contentWidth, $btnSize.Width)
    $btnTop = $resultTop + $em * 2 + $gap
    $btnFlow.Location = New-Object System.Drawing.Point(($pad + [Math]::Max(0, [int](($contentWidth - $btnSize.Width) / 2))), $btnTop)
    $dlg.Controls.Add($btnFlow)
    $dlg.CancelButton = $cancel
    $dlg.AcceptButton = $ok
    $dlg.ClientSize = New-Object System.Drawing.Size(($contentWidth + $pad * 2), ($btnTop + $btnSize.Height + $pad))

    # 選んだ開始時刻 (分単位) を求める
    $getStart = {
        $d = $datePick.Value.Date
        $t = $timePick.Value
        return $d.AddHours($t.Hour).AddMinutes($t.Minute)
    }.GetNewClosure()
    $refresh = {
        $s = & $getStart
        if ($s -ge $EndTime -and $s -ne $DefaultStart) {
            $result.ForeColor = [System.Drawing.Color]::Firebrick
            $result.Text = ('開始時刻は終了時刻 ({0}) より前にしてください。' -f $EndTime.ToString($fmtFull))
        }
        else {
            $result.ForeColor = [System.Drawing.SystemColors]::ControlText
            $note = ''
            if ($s -ne $DefaultStart) { $note = ' (既定から変更)' }
            $result.Text = ('対象期間: {0} ～ {1}{2}' -f $s.ToString('yyyy/MM/dd HH:mm'), $EndTime.ToString($fmtFull), $note)
        }
    }.GetNewClosure()
    $datePick.Add_ValueChanged($refresh)
    $timePick.Add_ValueChanged($refresh)
    $reset.Add_Click({
            $datePick.Value = $initDate
            $timePick.Value = [datetime]'2000-01-01 00:00'
            & $refresh
        }.GetNewClosure())
    $ok.Add_Click({
            $s = & $getStart
            if ($s -ge $EndTime -and $s -ne $DefaultStart) {
                [void][System.Windows.Forms.MessageBox]::Show($dlg, ('開始時刻は終了時刻 ({0}) より前にしてください。' -f $EndTime.ToString($fmtFull)), '対象期間の開始時刻', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
                return
            }
            $dlg.DialogResult = [System.Windows.Forms.DialogResult]::OK
        }.GetNewClosure())
    & $refresh
    $answer = $null
    if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { $answer = & $getStart }
    return $answer
    }
    finally {
        $dlg.Dispose()
        if ($null -ne $dlgFont) { $dlgFont.Dispose() }
    }
}

function Invoke-AnalysisRun {
    # Invoke-LogAnalysis.ps1 を実行する (進行状況はコンソール画面に表示される)
    param($Request)
    $line = '=' * 78
    Write-Host ''
    Write-Host $line -ForegroundColor DarkCyan
    Write-Host ('解析を開始します ({0})' -f (Get-Date).ToString('yyyy/MM/dd HH:mm:ss')) -ForegroundColor Cyan
    Write-Host ('  zip ファイル     : {0}' -f $Request.ZipPath)
    Write-Host ('  コンテナ         : {0}' -f $Request.ContainerText)
    Write-Host ('  ECS サービス     : {0}' -f $Request.ServiceText)
    Write-Host ('  出力内容         : {0}' -f $Request.SectionText)
    if ($Request.TraceSelected) { Write-Host ('  tracelog XML     : {0} ／ 出力上限 {1}' -f $Request.TraceXmlText, $Request.TraceLimitText) }
    if ($Request.AccessSelected) { Write-Host ('  accesslog XML    : {0} ／ 出力上限 {1}' -f $Request.AccessXmlText, $Request.AccessLimitText) }
    Write-Host ('  出力先フォルダー : {0}' -f $Request.OutputDir)
    if ($Request.GcSelected) {
        $gcTargetText = '自動 (ルールファイル → GC ログ → 200 ms)'
        if ($Request.GcPauseTargetMs -gt 0) { $gcTargetText = ('{0:N0} ms' -f $Request.GcPauseTargetMs) }
        $gcRuleShown = '既定値'
        if ($Request.GcRuleFile.Length -gt 0) { $gcRuleShown = $Request.GcRuleFile }
        Write-Host ('  GC の設定        : 停止時間の目標 {0} ／ GC停止上位 {1:N0} 件 ／ 判定ルール {2}' -f $gcTargetText, $Request.GcTopPauses, $gcRuleShown)
    }
    if ($Request.AskStartTime) { Write-Host '  対象期間の開始   : ログを読み込んだあとに確認します (既定はログの終了日の 0:00)' }
    else { Write-Host '  対象期間の開始   : ログの終了日の 0:00 (既定)' }
    Write-Host $line -ForegroundColor DarkCyan
    Set-ConsoleTitle ('{0} - 解析中: {1}' -f $AppTitle, [System.IO.Path]::GetFileName($Request.ZipPath))

    $params = @{
        ZipPath    = $Request.ZipPath
        Container  = $Request.Containers
        Service    = $Request.Services
        Section    = $Request.Sections
        OutputPath = $Request.OutputDir
        ReportConfiguration = $Request.ReportConfiguration
        PassThru   = $true
    }
    if ($Request.AskStartTime) { $params['StartTimeSelector'] = $script:StartTimeDialog }
    if ($Request.TraceSelected) { $params['TraceXmlMode'] = $Request.TraceXmlMode; $params['MaxTraceXmlRows'] = [int]$Request.MaxTraceXmlRows }
    if ($Request.AccessSelected) { $params['AccessXmlMode'] = $Request.AccessXmlMode; $params['MaxAccessRows'] = [int]$Request.MaxAccessRows }
    if ($Request.GcSelected) {
        if ($Request.GcPauseTargetMs -gt 0) { $params['GcPauseTargetMs'] = [int]$Request.GcPauseTargetMs }
        if ($Request.GcTopPauses -ne 20) { $params['GcTopPauses'] = [int]$Request.GcTopPauses }
        if ($Request.GcRuleFile.Length -gt 0) { $params['GcRuleFile'] = $Request.GcRuleFile }
    }
    $result = [pscustomobject]@{ Success = $false; Cancelled = $false; Report = $null; Elapsed = [TimeSpan]::Zero; WarningCount = 0; Message = '' }
    $runWarnings = $null
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    try {
        $output = & $MainScript @params -WarningVariable runWarnings
        $report = @($output | Where-Object { $_ -is [System.IO.FileInfo] }) | Select-Object -Last 1
        if ($null -eq $report) { throw '出力したレポートのファイルを確認できませんでした。' }
        $result.Success = $true
        $result.Report = $report.FullName
    }
    catch {
        $msg = $_.Exception.Message
        $result.Message = $msg
        if ($Request.AskStartTime -and $msg -like '解析を中止しました*') {
            $result.Cancelled = $true
            Write-Host ''
            Write-Host $msg -ForegroundColor Yellow
        }
        else {
            Write-Host ''
            Write-Host ($_ | Out-String) -ForegroundColor Red
        }
    }
    finally {
        $watch.Stop()
        Write-Progress -Activity $AppTitle -Completed     # エラーで中断した場合に進行状況バーが残らないようにする
        Set-ConsoleTitle $AppTitle
    }
    $result.Elapsed = $watch.Elapsed
    if ($null -ne $runWarnings) { $result.WarningCount = @($runWarnings).Count }

    Write-Host ''
    if ($result.Success) {
        Write-Host ('解析が完了しました (所要時間 {0})。画面に戻ります。' -f (Format-Elapsed $result.Elapsed)) -ForegroundColor Green
    }
    elseif ($result.Cancelled) {
        Write-Host '解析を中止しました。画面に戻ります。' -ForegroundColor Yellow
    }
    else {
        Write-Host 'エラーで終了しました。画面に戻ります。' -ForegroundColor Red
    }
    $script:State.LastResult = $result
    $script:State.NoticePending = $true
}

#endregion

#region ---------- 起動 ----------

Set-ConsoleTitle $AppTitle
Write-Host $AppTitle -ForegroundColor Cyan
Write-Host '  画面で zip ファイル・出力対象・出力先フォルダーを選んで [実行] を押してください。'
Write-Host '  解析の進行状況はこのウィンドウに表示されます。画面を閉じると終了します。'

if (-not (Test-Path -LiteralPath $MainScript -PathType Leaf)) {
    $msg = "解析スクリプトが見つかりません。`n$MainScript`n`nこのスクリプトと同じフォルダーに Invoke-LogAnalysis.ps1 を置いてください。"
    Write-Host $msg -ForegroundColor Red
    Show-Message $msg ([System.Windows.Forms.MessageBoxIcon]::Error)
    exit 1
}
if (-not (Test-Path -LiteralPath $ArchiveScript -PathType Leaf)) {
    $msg = "共通スクリプトが見つかりません。`n$ArchiveScript`n`nこのスクリプトと同じフォルダーに LogArchive.ps1 を置いてください。"
    Write-Host $msg -ForegroundColor Red
    Show-Message $msg ([System.Windows.Forms.MessageBoxIcon]::Error)
    exit 1
}
. $ArchiveScript

# input / output フォルダーがなければ作成する (作成できない場合も画面は表示する)
foreach ($dir in @($DefaultInputDir, $DefaultOutputDir)) {
    if (-not [System.IO.Directory]::Exists($dir)) {
        try { [void][System.IO.Directory]::CreateDirectory($dir) }
        catch { Write-Warning ('フォルダーを作成できません: {0} ({1})' -f $dir, $_.Exception.GetBaseException().Message) }
    }
}

# 最初に選んでおく zip ファイル: bat にドラッグ＆ドロップされたファイル → input フォルダーにある唯一の zip ファイル
$initialZip = ''
if ((Get-CleanPathText $ZipPath).Length -gt 0) {
    $initialZip = Get-CleanPathText $ZipPath
    # コマンドプロンプトから相対パスで指定された場合は、カレントフォルダーを基準にする
    try { $initialZip = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($initialZip) } catch { }
}
elseif ([System.IO.Directory]::Exists($DefaultInputDir)) {
    try {
        $zips = @(Get-ChildItem -LiteralPath $DefaultInputDir -File | Where-Object { $_.Extension -eq '.zip' })
        if ($zips.Length -eq 1) { $initialZip = $zips[0].FullName }
    }
    catch {
        Write-Warning ('input フォルダーを参照できません: {0} ({1})' -f $DefaultInputDir, $_.Exception.GetBaseException().Message)
    }
}

[System.Windows.Forms.Application]::EnableVisualStyles()
# 画面の操作中に想定外のエラーが発生した場合も、メッセージを表示して画面を使い続けられるようにする
[System.Windows.Forms.Application]::add_ThreadException({
        param($s, $e)
        Write-Host ('画面の処理でエラーが発生しました: ' + $e.Exception.ToString()) -ForegroundColor Red
        Show-Message ("画面の処理でエラーが発生しました。`n`n" + $e.Exception.GetBaseException().Message) ([System.Windows.Forms.MessageBoxIcon]::Error)
    })

$form = New-MainForm $initialZip
try {
    # [実行] で画面を閉じたら解析し、終わったら画面に戻る。[閉じる] で終了する
    while ($true) {
        $script:State.Loading = $true      # 表示し終えるまで (Invoke-FormShown) はチェックの変更を無視する
        if ($form.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) { break }
        Invoke-AnalysisRun $script:State.Request
        Update-StatusArea
    }
}
finally {
    if ($script:Ui.ContainsKey('GcToolTip') -and $null -ne $script:Ui.GcToolTip) { $script:Ui.GcToolTip.Dispose() }
    $form.Dispose()
    if ($script:Ui.ContainsKey('OwnedFonts')) {
        foreach ($f in $script:Ui.OwnedFonts) { if ($null -ne $f) { $f.Dispose() } }
    }
}

#endregion
