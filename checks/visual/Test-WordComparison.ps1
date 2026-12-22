#requires -Version 7.4
# Use only with two distinct synthetic documents in a signed-in Windows desktop.
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$Original,
    [Parameter(Mandatory)][string]$Rebuilt,
    [Parameter(Mandatory)][string]$Output,
    [string]$Python
)
$ErrorActionPreference = 'Stop'
$files = @($Original,$Rebuilt)
$before = (Get-FileHash -LiteralPath $files).Hash
$index = & "$PSScriptRoot/Compare-WordDocuments.ps1" -Original $Original -Rebuilt $Rebuilt -Output $Output -Python $Python -NoOpen
if (!(Test-Path -LiteralPath $index -PathType Leaf)) { throw 'Review page missing' }
$summary = Get-Content -LiteralPath (Join-Path $Output 'summary.json') -Raw | ConvertFrom-Json
if ($summary.status -ne 'review' -or !$summary.pairs.Count) { throw 'Expected visual differences' }
foreach ($pair in $summary.pairs) {
    $i = $pair.original
    $j = $pair.rebuilt
    foreach ($name in "Original$i.png","Reconstructed$j.png","Diff$i-$j.png") {
        if (!(Test-Path -LiteralPath (Join-Path $Output $name) -PathType Leaf)) { throw "Missing $name" }
    }
}
if (Compare-Object $before (Get-FileHash -LiteralPath $files).Hash -SyncWindow 0) { throw 'Source changed' }
Write-Output "PASS $($summary.pairs.Count) page pairs, overlays and unchanged inputs at $index"
