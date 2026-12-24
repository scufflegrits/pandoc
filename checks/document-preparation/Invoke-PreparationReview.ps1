#requires -Version 7.4
param(
    [Parameter(Mandatory)][string]$Original,
    [Parameter(Mandatory)][string]$Prepared,
    [switch]$Quiet
)
$ErrorActionPreference = 'Stop'
$PSNativeCommandUseErrorActionPreference = $false
. "$PSScriptRoot/PreparationReport.ps1"
. "$PSScriptRoot/Preservation.ps1"
$tools = (Resolve-Path "$PSScriptRoot/../../tools/windows").Path
$exe = "$tools/RoundTrip.exe"
$hash = (Get-FileHash -LiteralPath $exe).Hash
if ((Get-Content -LiteralPath "$tools/SHA256SUMS") -notcontains "$hash  RoundTrip.exe") {
    throw 'RoundTrip.exe checksum mismatch.'
}
$inputs = [ordered]@{
    Original = Get-Item -LiteralPath $Original
    Prepared = Get-Item -LiteralPath $Prepared
}
foreach ($file in $inputs.Values) {
    if ($file.PSIsContainer -or $file.Extension -ne '.docx') { throw 'Select two DOCX files.' }
}
if ($inputs.Original.FullName -eq $inputs.Prepared.FullName) { throw 'Choose two distinct input files.' }
$parent = $inputs.Original.Directory
for ($dir = $parent; $dir; $dir = $dir.Parent) {
    if (Test-Path -LiteralPath (Join-Path $dir.FullName '.git')) {
        throw 'Keep the original and review outputs outside Git.'
    }
}
$name = 'review-' + (Get-Date -Format 'yyyyMMdd-HHmmss') + '-' + [guid]::NewGuid().ToString('N')
$run = (New-Item -ItemType Directory -Path (Join-Path $parent.FullName $name)).FullName
if (!$Quiet) { Write-Host "Private results: $run" }
$timer = [Diagnostics.Stopwatch]::StartNew()
$record = [ordered]@{complete=$false; startedUtc=[datetime]::UtcNow; executableSHA256=$hash
    options='lint --report issues.json --report issues.html --annotate annotated.docx'
    inputs=[ordered]@{}}
$metrics = @{}
$evidence = @{}
$profilePath = $env:ROUNDTRIP_STYLES
$marks = $env:ROUNDTRIP_MARKS
$encoding = [Console]::OutputEncoding
try {
    # Preserve Word punctuation in native output on older Windows code pages.
    [Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
    $env:ROUNDTRIP_STYLES = $null
    $env:ROUNDTRIP_MARKS = $null
    foreach ($role in $inputs.Keys) {
        $path = $inputs[$role].FullName
        $record.inputs[$role] = [ordered]@{path=$path; before=(Get-FileHash -LiteralPath $path).Hash}
    }
    foreach ($role in $inputs.Keys) {
        $entry = $record.inputs[$role]
        $folder = (New-Item -ItemType Directory -Path "$run/$role").FullName
        $clock = [Diagnostics.Stopwatch]::StartNew()
        try {
            & $exe lint $entry.path --report "$folder/issues.json" --report "$folder/issues.html" --annotate "$folder/annotated.docx" *> "$folder/console.log"
            $entry.exitCode = $LASTEXITCODE
            $metrics[$role] = Read-PreparationMetrics $folder $entry.exitCode
            $evidence[$role] = Get-ReviewEvidence $entry.path $folder
        } catch {
            $entry.failure = $_.Exception.Message
        } finally {
            $entry.elapsedMilliseconds = $clock.ElapsedMilliseconds
        }
    }
    foreach ($role in $inputs.Keys) {
        $entry = $record.inputs[$role]
        $entry.after = (Get-FileHash -LiteralPath $entry.path).Hash
        if ($entry.before -ne $entry.after) {
            $entry.failure = 'Input changed during review.'
            $metrics.Remove($role)
        }
    }
    if ($metrics.Count -ne 2 -or $evidence.Count -ne 2) { throw 'One or both comparisons failed validation.' }
    Format-PreservationDelta $evidence.Original $evidence.Prepared $inputs.Original.FullName $inputs.Prepared.FullName |
        Set-Content -LiteralPath "$run/delta.txt"
    Format-PreparationComparison $metrics.Original $metrics.Prepared | Set-Content -LiteralPath "$run/summary.txt"
    $record.complete = $true
} catch {
    $record.failure = $_.Exception.Message
} finally {
    [Console]::OutputEncoding = $encoding
    $env:ROUNDTRIP_STYLES = $profilePath
    $env:ROUNDTRIP_MARKS = $marks
    $record.elapsedMilliseconds = $timer.ElapsedMilliseconds
    $record | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath "$run/run.json"
}
if (!$record.complete) { throw "Review incomplete. Inspect $run/run.json locally." }
if (!$Quiet) { & "$PSScriptRoot/Show-PreparationSummary.ps1" -Run $run | Out-Host }
$run
