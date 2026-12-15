# Test selection/counting on any platform and construct the actual controls on Windows.
$ErrorActionPreference = 'Stop'
$path = Join-Path (Split-Path $PSScriptRoot -Parent) 'Invoke-LogAnalysisGui.ps1'
$tokens = $null; $errors = $null
$ast = [System.Management.Automation.Language.Parser]::ParseFile($path, [ref]$tokens, [ref]$errors)
if ($errors.Count -ne 0) { throw ($errors -join [Environment]::NewLine) }
foreach ($name in @('Get-TargetFileCount','Get-RunTargetFileCount','Get-SectionFileCount','Set-AllSectionChecks')) {
    $node = $ast.Find({param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name}, $true)
    . ([scriptblock]::Create($node.Extent.Text))
}
function Update-TargetCount {}
function Assert-Equal($Expected, $Actual, [string]$Label) {
    if ($Expected -ne $Actual) { throw "${Label}: expected $Expected, got $Actual" }
}
$inv = @{ Services = @(@{Name='sf-api'; front=7; back=0; heapleak_front=2; heapleak_back=3}, @{Name='intra-web'; front=0; back=0; heapleak_front=0; heapleak_back=2}) }
Assert-Equal 7 (Get-RunTargetFileCount $inv @('front','back') @('sf-api') @('core')) 'skip heap when off'
Assert-Equal 12 (Get-RunTargetFileCount $inv @('front','back') @('sf-api') @('core','heapleak')) 'add independent counts when both on'
Assert-Equal 0 (Get-RunTargetFileCount $inv @('back') @('intra-web') @('core')) 'no valid ordinary input on a heap-only ZIP'
Assert-Equal 2 (Get-RunTargetFileCount $inv @('back') @('intra-web') @('heapleak')) 'heap-only ZIP with explicit opt-in'
Assert-Equal 0 (Get-SectionFileCount $inv @('front') @('intra-web') 'heapleak') 'container isolation'
Assert-Equal 3 (Get-SectionFileCount $inv @('back') @('sf-api') 'heapleak') 'service isolation'
$OutputSections = @(@{Id='core'}, @{Id='heapleak'})
$script:State = @{Populating=$false}
$script:Ui = @{SectionChecks=@{core=@{Checked=$false};heapleak=@{Checked=$false}}}
Set-AllSectionChecks $true
Assert-Equal $true $script:Ui.SectionChecks['core'].Checked 'bulk select ordinary sections'
Assert-Equal $false $script:Ui.SectionChecks['heapleak'].Checked 'bulk select does not opt in to heap'
$script:Ui.SectionChecks['heapleak'].Checked = $true
Set-AllSectionChecks $true
Assert-Equal $true $script:Ui.SectionChecks['heapleak'].Checked 'bulk select preserves explicit opt-in'
Set-AllSectionChecks $false
Assert-Equal $false $script:Ui.SectionChecks['heapleak'].Checked 'bulk clear resets diagnostic'
'GUI heap selections: OK'

if ([Environment]::OSVersion.Platform -eq [PlatformID]::Win32NT) {
    Add-Type -AssemblyName System.Windows.Forms, System.Drawing, System.IO.Compression, System.IO.Compression.FileSystem
    $root = Split-Path -Parent $PSScriptRoot
    $gui = [IO.File]::ReadAllText($path, [Text.Encoding]::UTF8)
    $boot = $gui.IndexOf('#region ---------- 起動 ----------', [StringComparison]::Ordinal)
    if ($boot -lt 0) { throw 'GUI bootstrap boundary not found.' }
    $defs = [regex]::Replace($gui.Substring(0, $boot), '(?s)^.*?Add-Type -AssemblyName System\.IO\.Compression\.FileSystem', '')
    $defs = $defs.Replace('$PSScriptRoot', ("'" + $root.Replace("'","''") + "'"))
    $dir = Join-Path ([IO.Path]::GetTempPath()) ('jml-gui-' + [guid]::NewGuid().ToString('N'))
    [void][IO.Directory]::CreateDirectory($dir)
    $form = $null
    try {
        $zipFile = Join-Path $dir 'captures.zip'
        $zip = [IO.Compression.ZipFile]::Open($zipFile, [IO.Compression.ZipArchiveMode]::Create)
        try {
            $name = 'back/logs/intra-web/mid/task1/perf/heap_histogram_before.txt'
            $zipEntry = $zip.CreateEntry($name)
            $w = [IO.StreamWriter]::new($zipEntry.Open())
            try { $w.WriteLine('GUI checks only the archive inventory') } finally { $w.Dispose() }
        } finally { $zip.Dispose() }
        . (Join-Path $root 'LogArchive.ps1')
        . ([scriptblock]::Create($defs))
        $script:Messages = [Collections.Generic.List[string]]::new()
        function Show-Message { param([string]$Text, $Icon = $null) $script:Messages.Add($Text) }
        $form = New-MainForm $zipFile
        $script:Ui.OutBox.Text = $dir
        $form.CreateControl()
        Assert-Equal 8 $script:Ui.SectionChecks.Count 'actual section controls'
        Assert-Equal $false $script:Ui.SectionChecks['heapleak'].Checked 'actual default off'
        if ($null -ne (Get-RunRequest)) { throw 'Heap-only ZIP should not start with diagnostic disabled.' }
        Set-AllSectionChecks $false
        $script:Ui.SectionChecks['heapleak'].Checked = $true
        Update-TargetCount
        $req = Get-RunRequest
        if ($null -eq $req -or ($req.Sections -join ',') -ne 'heapleak') {
            throw ('Actual diagnostic-only GUI request failed. ' + ($script:Messages -join ' / '))
        }
        'WinForms heap-only request: OK'
    } finally {
        if ($null -ne $form) { $form.Dispose() }
        [IO.Directory]::Delete($dir, $true)
    }
}
