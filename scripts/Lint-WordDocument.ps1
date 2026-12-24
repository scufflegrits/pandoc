<#
.SYNOPSIS
    Lints a Word document and opens a uniquely named HTML report.

.DESCRIPTION
    Prompts for a DOCX file unless -InputFile is supplied. The report is
    created in a new temporary folder, then opened with the default browser.
    The source document is not modified.

.EXAMPLE
    .\Lint-WordDocument.ps1

.EXAMPLE
    .\Lint-WordDocument.ps1 -InputFile C:\tmp\sip.docx
#>
[CmdletBinding()]
param(
    [string]$InputFile
)

$ErrorActionPreference = 'Stop'

function Resolve-InputDocx([string]$Value) {
    $path = $Value.Trim().Trim('"', "'")
    if (-not $path -or -not (Test-Path -LiteralPath $path -PathType Leaf)) {
        return $null
    }
    $resolved = (Resolve-Path -LiteralPath $path).ProviderPath
    if ([IO.Path]::GetExtension($resolved) -ine '.docx') {
        throw 'The input file must have a .docx extension.'
    }
    return $resolved
}

if ($InputFile) {
    $source = Resolve-InputDocx $InputFile
    if (-not $source) { throw "Input file not found: $InputFile" }
} else {
    do {
        $answer = Read-Host 'Word document path (blank to cancel)'
        if ([string]::IsNullOrWhiteSpace($answer)) { Write-Host 'Cancelled.'; return }
        $source = Resolve-InputDocx $answer
        if (-not $source) { Write-Warning "File not found: $answer" }
    } until ($source)
}

$repository = Split-Path -Parent $PSScriptRoot
$roundTrip = Join-Path $repository 'tools\windows\RoundTrip.exe'
if (-not (Test-Path -LiteralPath $roundTrip -PathType Leaf)) {
    throw "RoundTrip.exe was not found at $roundTrip"
}

$reportDirectory = Join-Path ([IO.Path]::GetTempPath()) ('RoundTrip-Lint-' + [guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($reportDirectory)
$report = Join-Path $reportDirectory 'issues.html'

& $roundTrip lint $source --report $report
$exitCode = $LASTEXITCODE
if (-not (Test-Path -LiteralPath $report -PathType Leaf)) {
    throw "Lint did not create a report. Exit code: $exitCode"
}

Write-Host "Lint report: $report"
Invoke-Item -LiteralPath $report
exit $exitCode
