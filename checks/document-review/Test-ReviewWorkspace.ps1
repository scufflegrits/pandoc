# Run from a checkout with PowerShell 7.4+. Only the bundled sample is used.
#Requires -Version 7.4
$ErrorActionPreference = 'Stop'
$root = [IO.Directory]::CreateTempSubdirectory('roundtrip-review-').FullName
try {
    $src = Join-Path $root 'Test SIP.docx'
    Copy-Item "$PSScriptRoot/../../tools/windows/pump.docx" $src
    $hash = (Get-FileHash $src).Hash
    $setup = Join-Path $PSScriptRoot 'New-ReviewWorkspace.ps1'
    $a = & $setup -Source $src
    Set-Content "$($a.Work)/notes.txt" 'Keep this result'
    $stamp = (Get-Item $a.Pandoc).LastWriteTimeUtc
    $b = & $setup -Source $src
    if ($a.Work -eq $b.Work -or (Get-Content "$($a.Work)/notes.txt") -ne 'Keep this result') {
        throw 'An earlier run was overwritten'
    }
    foreach ($run in $a,$b) {
        $record = Get-Content "$($run.Work)/run.json" -Raw | ConvertFrom-Json
        if ((Split-Path $run.Work -Leaf) -notmatch '^\d{8}-\d{6}-[a-f0-9]{8}$' -or
            $record.sourceHash -ne $hash -or (Get-FileHash "$($run.Work)/source.docx").Hash -ne $hash) {
            throw 'Invalid run or copy'
        }
    }
    if ($a.Pandoc -ne $b.Pandoc -or (Get-Item $b.Pandoc).LastWriteTimeUtc -ne $stamp) {
        throw 'Pandoc was extracted again'
    }
    Set-Content -LiteralPath $a.Pandoc -Value 'damaged test cache'
    try {
        & $setup -Source $src
        throw 'Damaged Pandoc accepted'
    } catch {
        if ($_.Exception.Message -notlike 'Cached Pandoc checksum mismatch*') { throw }
    }
    if ((Get-FileHash $src).Hash -ne $hash) { throw 'Original changed' }
    'PASS independent runs, shared Pandoc, damaged cache refusal and unchanged source'
} finally {
    [IO.Directory]::Delete($root,$true)
}
