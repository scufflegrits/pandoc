#requires -Version 7.4
param([Parameter(Mandatory)][string]$Run)
$ErrorActionPreference = 'Stop'
$record = Get-Content -LiteralPath "$Run/run.json" -Raw | ConvertFrom-Json
if ($record.complete -ne $true) { throw 'Review incomplete. Inspect run.json locally.' }
Get-Content -LiteralPath "$Run/summary.txt"
