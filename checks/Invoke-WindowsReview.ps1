# Run from an extracted Windows kit. Keep reports and intermediate files local.
[CmdletBinding()]
param(
    [string]$First,
    [string]$Second,
    [string]$Output = (Join-Path $PWD ("Review-" + (Get-Date -Format yyyyMMdd-HHmmss)))
)
$ErrorActionPreference = 'Stop'
if (-not $IsWindows) { throw 'Run in PowerShell 7 on Windows.' }
if ([bool]$First -ne [bool]$Second) { throw 'Supply both template paths or neither.' }
if (Test-Path -LiteralPath $Output) { throw 'Choose a new output directory.' }
$root = (New-Item -ItemType Directory -Path $Output).FullName
$log = Join-Path $root 'results.txt'
function Write-ReviewLine([string]$Message) {
    $Message | Tee-Object -FilePath $log -Append | Out-Host
}
function Invoke-ReviewTool([string]$Name, [string[]]$Arguments) {
    $global:LASTEXITCODE = -1
    & (Join-Path $PSScriptRoot $Name) @Arguments 2>&1 |
        ForEach-Object { Write-ReviewLine "$_" }
    if ($LASTEXITCODE -ne 0) { throw "$Name exited with $LASTEXITCODE" }
}
function Get-ReviewDigest([string]$Folder) {
    $body = Get-Content -LiteralPath (Join-Path $Folder 'body.md') -Raw
    # Snapshot-specific hashes change on save. Keep type and ordinal.
    $body = $body -creplace '(<!-- locked:[a-z]+-)[A-F0-9]{16}-', '$1'
    [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData([Text.Encoding]::UTF8.GetBytes($body)))
}
$oldPandoc = $env:PANDOC
$oldStyles = $env:ROUNDTRIP_STYLES
$failed = 0
try {
    foreach ($line in Get-Content -LiteralPath (Join-Path $PSScriptRoot 'SHA256SUMS')) {
        $digest,$name = $line -split '  ',2
        if ((Get-FileHash -LiteralPath (Join-Path $PSScriptRoot $name)).Hash -ne $digest) {
            throw "Checksum mismatch for $name"
        }
    }
    Invoke-ReviewTool 'WindowsCheck.exe' @()
    $env:PANDOC = Join-Path $PSScriptRoot 'pandoc.exe'
    $env:ROUNDTRIP_STYLES = Join-Path $PSScriptRoot 'styles.json'
    Invoke-ReviewTool 'pandoc.exe' @('--version')
    if (!$First) { Write-ReviewLine 'Launch check only. Template cycles pending.'; return }
    $paths = @((Resolve-Path -LiteralPath $First).Path,(Resolve-Path -LiteralPath $Second).Path)
    if ($paths[0] -eq $paths[1]) { throw 'Choose two different DOCX files.' }
    foreach ($index in 1,2) {
        try {
            Write-ReviewLine "Template $index"
            $source = $paths[$index-1]
            if ([IO.Path]::GetExtension($source) -ne '.docx') { throw 'Expected a DOCX file.' }
            $original = (Get-FileHash -LiteralPath $source).Hash
            $folder = Join-Path $root "template-$index-export-0"
            Invoke-ReviewTool 'RoundTrip.exe' @('export',$source,$folder)
            foreach ($cycle in 1,2) {
                Write-ReviewLine "Cycle $cycle"
                $doc = Join-Path $root "template-$index-cycle-$cycle.docx"
                Invoke-ReviewTool 'RoundTrip.exe' @('check',$folder,(Join-Path $folder 'body.md'))
                Invoke-ReviewTool 'RoundTrip.exe' @('import',$folder,$doc)
                $before = (Get-FileHash -LiteralPath $doc).Hash
                Write-Host "Open $doc in desktop Word. Select all, press F9, update entire tables, repeat as needed. Save and close."
                $notes = Read-Host 'Record F9 count, prompts and any errors'
                Write-ReviewLine "Word observations $notes"
                if ((Get-FileHash -LiteralPath $doc).Hash -eq $before) { throw 'No Word save detected.' }
                $answer = Read-Host 'Front matter, styles, headings, captions, lists, links and appendix pages correct, with no repair prompt? Type yes to confirm'
                Write-ReviewLine "Visual review $answer"
                if ($answer -ne 'yes') { throw 'Manual review incomplete or failed.' }
                $folder = Join-Path $root "template-$index-export-$cycle"
                Invoke-ReviewTool 'RoundTrip.exe' @('export',$doc,$folder)
                $hash = Get-ReviewDigest $folder
                Write-ReviewLine "Normalized Markdown SHA256 $hash"
                if ($cycle -eq 1) { $previous = $hash }
                elseif ($hash -ne $previous) { throw 'Markdown changed between Word cycles. Compare exports 1 and 2.' }
            }
            if ((Get-FileHash -LiteralPath $source).Hash -ne $original) { throw 'Source changed.' }
            Write-ReviewLine "Template $index completed both cycles. Review all warnings."
        } catch {
            $failed++
            Write-ReviewLine "Template $index FAILED $_"
        }
    }
    if ($failed) { throw "$failed template runs failed." }
} catch {
    Write-ReviewLine "Stopped. $_"
    throw
} finally {
    $env:PANDOC = $oldPandoc
    $env:ROUNDTRIP_STYLES = $oldStyles
}
