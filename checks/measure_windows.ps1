#requires -Version 7.4
# Run in an interactive desktop with Word, against check_split.py's synthetic project.
param(
    [Parameter(Mandatory)][string]$Project,
    [Parameter(Mandatory)][string]$Destination,
    [Parameter(Mandatory)][string]$Exe,
    [Parameter(Mandatory)][string]$Pandoc,
    [int[]]$Sizes = @(6, 96, 500),
    [ValidateRange(1,5)][int]$Runs = 2
)
$ErrorActionPreference = 'Stop'
$program = (Resolve-Path -LiteralPath $Exe).Path
$env:PANDOC = (Resolve-Path -LiteralPath $Pandoc).Path
if ((& $env:PANDOC --version | Select-Object -First 1) -ne "pandoc 3.13") { throw "Expected Pandoc 3.13" }
$base = (Resolve-Path -LiteralPath $Project).Path
$target = (New-Item -ItemType Directory -Path $Destination).FullName
$build = (Get-FileHash -LiteralPath $program).Hash
function Measure-Conversion([string[]]$Arguments) {
    $start = [Diagnostics.ProcessStartInfo]::new($program)
    $start.UseShellExecute = $false
    foreach ($item in $Arguments) { $start.ArgumentList.Add($item) }
    $timer = [Diagnostics.Stopwatch]::StartNew()
    $process = [Diagnostics.Process]::Start($start)
    $peak = 0L
    try {
        while (!$process.WaitForExit(20)) {
            $process.Refresh()
            if (!$process.HasExited) { $peak = [Math]::Max($peak,$process.PeakWorkingSet64) }
        }
        if ($process.ExitCode) { throw "Conversion failed: $Arguments" }
        return @{ms=$timer.ElapsedMilliseconds; peak=$peak}
    } finally { $process.Dispose() }
}
foreach ($size in $Sizes) {
    $sample = Join-Path $target "input-$size"
    Copy-Item -LiteralPath $base -Destination $sample -Recurse
    $outline = Join-Path $sample 'document.md'
    (Get-Content -LiteralPath $outline -Raw).Replace('mode: normalize','mode: restructure') |
        Set-Content -LiteralPath $outline -NoNewline
    $body = Join-Path $sample 'chapters/introduction.md'
    $paragraph = 'Record the equipment identifier and compare the settings with the installation checklist. '
    1..$size | ForEach-Object { "`nInspection $_. " + ($paragraph * 37).TrimEnd() } |
        Add-Content -LiteralPath $body
    for ($run=1; $run -le $Runs; $run++) {
        $prefix = Join-Path $target "case-$size-$run"
        $import = Measure-Conversion @('import',$sample,"$prefix.docx",'-Final')
        $export = Measure-Conversion @('export',"$prefix.docx","$prefix-project",'--split','chapter')
        if (!(Select-String -LiteralPath "$prefix-project/chapters/introduction.md" -SimpleMatch "Inspection $size.")) {
            throw 'Missing last paragraph'
        }
        $timer = [Diagnostics.Stopwatch]::StartNew()
        & "$PSScriptRoot/Invoke-WordFieldReview.ps1" -Source "$prefix.docx" -Output "$prefix-review.docx" -Passes 2
        $elapsed = $timer.ElapsedMilliseconds
        $info = Get-Content -LiteralPath "$prefix-review.docx.json" -Raw | ConvertFrom-Json
        if ($info.status -ne 'Updated') { throw 'Word failed' }
        [ordered]@{build=$build; size=$size; run=$run; pages=$info.passes[-1].pages; images=1
            import=$import; export=$export; wordMs=$elapsed; bytes=(Get-Item "$prefix.docx").Length} |
            ConvertTo-Json -Compress | Add-Content -LiteralPath "$target/results.jsonl"
    }
}
