<#
.SYNOPSIS
    Extracts word/styles.xml and word/numbering.xml from a Word template.
.DESCRIPTION
    Prompts for the template when -Path is not given. Enter a full path, a
    relative path, or just the filename if the file is in the current directory.
    The extension may be omitted. The template is opened read-only.

    Output goes to private/template-parts/<template name>/ under the current
    directory unless -OutputDirectory is given.

    Works in Windows PowerShell 5.1 and PowerShell 7+.
.EXAMPLE
    ./Export-TemplateParts.ps1
.EXAMPLE
    ./Export-TemplateParts.ps1 -Path Template.docx -Force
#>
[CmdletBinding()]
param(
    [string]$Path,
    [string]$OutputDirectory,
    [switch]$Force
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

function Resolve-TemplatePath([string]$Value) {
    # Remove the quotes added by Explorer's "Copy as path".
    $clean = $Value.Trim().Trim('"', "'")
    if (-not $clean) { return $null }
    foreach ($candidate in $clean, "$clean.docx", "$clean.dotx") {
        if (Test-Path -LiteralPath $candidate -PathType Leaf) {
            return (Resolve-Path -LiteralPath $candidate).ProviderPath
        }
    }
    return $null
}

if ($Path) {
    $source = Resolve-TemplatePath $Path
    if (-not $source) { throw "File not found: $Path" }
} else {
    Write-Host "Current directory: $($PWD.ProviderPath)"
    do {
        $answer = Read-Host 'Template path or filename (blank to cancel)'
        if ([string]::IsNullOrWhiteSpace($answer)) { Write-Host 'Cancelled.'; return }
        $source = Resolve-TemplatePath $answer
        if (-not $source) { Write-Warning "File not found: $answer" }
    } until ($source)
}

if (-not $OutputDirectory) {
    $name = [IO.Path]::GetFileNameWithoutExtension($source)
    $OutputDirectory = Join-Path (Join-Path (Join-Path $PWD.ProviderPath 'private') 'template-parts') $name
}
$OutputDirectory = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputDirectory)

try {
    $zip = [IO.Compression.ZipFile]::OpenRead($source)
} catch {
    throw "Cannot read '$source' as a DOCX package. It may be open in Word, encrypted, rights-protected, or not a .docx file. $($_.Exception.Message)"
}

try {
    $found = 0
    foreach ($part in 'word/styles.xml', 'word/numbering.xml') {
        $entry = $zip.GetEntry($part)
        if (-not $entry) { Write-Warning "$part is not in this template."; continue }
        $found++
        $target = Join-Path $OutputDirectory ([IO.Path]::GetFileName($part))
        if ((Test-Path -LiteralPath $target) -and -not $Force) {
            Write-Warning "Already exists, skipped (use -Force to replace): $target"
            continue
        }
        [IO.Directory]::CreateDirectory($OutputDirectory) | Out-Null
        [IO.Compression.ZipFileExtensions]::ExtractToFile($entry, $target, $true)
        Write-Host "Extracted: $target"
    }
    if ($found -eq 0) { throw "Neither part was found in '$source'." }
} finally {
    $zip.Dispose()
}
