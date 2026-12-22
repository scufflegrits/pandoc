#requires -Version 7.4
<#
.SYNOPSIS
    Compare two trusted local DOCX or PDF files in an offline browser report.
.DESCRIPTION
    Word renders disposable DOCX copies in a signed-in Windows session.
    PDF inputs skip Word. The report contains full document images.
    A successful run returns the path to index.html even when pages differ.
.EXAMPLE
    ./Compare-WordDocuments.ps1 ./original.docx ./rebuilt.docx -NoOpen
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory, Position=0)][string]$Original,
    [Parameter(Mandatory, Position=1)][string]$Rebuilt,
    [string]$Output,
    [string]$Python,
    [switch]$NoOpen
)
$ErrorActionPreference = 'Stop'
$PSNativeCommandUseErrorActionPreference = $false

function Get-ComparisonInput([string]$Path) {
    $file = Get-Item -LiteralPath $Path
    if ($file -isnot [IO.FileInfo] -or $file.Extension -notin '.docx','.pdf') {
        throw 'Choose a DOCX or PDF file.'
    }
    return $file
}

function Export-ComparisonPdf($Word, [IO.FileInfo]$File, [string]$Folder, [string]$Name) {
    if ($File.Extension -eq '.pdf') { return $File.FullName }
    $copy = Join-Path $Folder "$Name.docx"
    $pdf = Join-Path $Folder "$Name.pdf"
    [IO.File]::Copy($File.FullName, $copy)
    $doc = $null
    try {
        # ReadOnly, no recent-files entry. Never save over either input.
        $doc = $Word.Documents.Open($copy, $false, $true, $false)
        if (!$doc -or $doc.FullName -ne $copy) { throw "Word could not open the $Name copy." }
        $doc.Repaginate()
        $doc.ExportAsFixedFormat($pdf, 17)
        return $pdf
    } finally {
        if ($doc) { $doc.Close([ref]0) }
    }
}

$left = Get-ComparisonInput $Original
$right = Get-ComparisonInput $Rebuilt
if (!$Output) {
    $Output = Join-Path $right.DirectoryName ("split-comparison-" + [guid]::NewGuid().ToString('N'))
}
$Output = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Output)
if (Test-Path -LiteralPath $Output) { throw 'Choose a new output folder.' }
if (![IO.Directory]::Exists([IO.Path]::GetDirectoryName($Output))) { throw 'Create the output parent folder first.' }
$needsWord = '.docx' -in @($left.Extension, $right.Extension)
if ($needsWord -and !$IsWindows) { throw 'DOCX requires Windows with desktop Word. Use PDF exports on other systems.' }
if (!$Python) {
    $venv = Join-Path $PSScriptRoot '../../private/visual-env/Scripts/python.exe'
    $Python = if (Test-Path -LiteralPath $venv) { $venv } else { 'python' }
}
& $Python -c 'import PIL, pypdfium2'
if ($LASTEXITCODE) { throw 'Install the comparison dependencies using checks/visual/requirements.txt.' }

$temp = [IO.Directory]::CreateTempSubdirectory('RoundTrip-')
try {
    $word = $null
    $links = $null
    try {
        if ($needsWord) {
            $word = New-Object -ComObject Word.Application
            $word.Visible = $false
            $word.DisplayAlerts = 0
            $word.AutomationSecurity = 3
            $links = $word.Options.UpdateLinksAtOpen
            $word.Options.UpdateLinksAtOpen = $false
        }
        $a = Export-ComparisonPdf $word $left $temp.FullName 'Original'
        $b = Export-ComparisonPdf $word $right $temp.FullName 'Rebuilt'
    } finally {
        if ($word) {
            try {
                if ($null -ne $links) { $word.Options.UpdateLinksAtOpen = $links }
            } finally { $word.Quit([ref]0) }
        }
    }
    $index = Join-Path $Output 'index.html'
    & $Python "$PSScriptRoot/compare.py" $a $b $Output | Out-Host
    if ($LASTEXITCODE -notin 0,1 -or ![IO.File]::Exists($index)) { throw 'Comparison failed. Check the diagnostic above.' }
} finally {
    $temp.Delete($true)
}
Write-Output $index
if (!$NoOpen) { Start-Process -FilePath $index }
