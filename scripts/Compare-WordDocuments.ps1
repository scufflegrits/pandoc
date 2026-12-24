#requires -Version 7.4
<#
.SYNOPSIS
    Compare two existing DOCX files and display preservation counts and structural evidence.
.DESCRIPTION
    Run with no arguments for the SIP pair, or supply -Original and -Prepared.
    Use -IsolateRevisions on Windows to accept revisions in a temporary Word copy.
    Use -Run to reuse a trusted, completed preparation review of unchanged files.
#>
[CmdletBinding(DefaultParameterSetName='Fresh')]
param(
    [Parameter(ParameterSetName='Fresh')][string]$Original = 'C:\tmp\test01\sip.docx',
    [Parameter(ParameterSetName='Fresh')][string]$Prepared = 'C:\tmp\test01\sip-normalize01.docx',
    [Parameter(ParameterSetName='Fresh')][switch]$IsolateRevisions,
    [Parameter(Mandatory,ParameterSetName='Saved')][string]$Run
)
$ErrorActionPreference = 'Stop'
$kit = (Resolve-Path "$PSScriptRoot/../checks/document-preparation").Path
if ($IsolateRevisions) {
    . "$kit/Preservation.ps1"
    . "$kit/RevisionIsolation.ps1"
    Invoke-RevisionIsolation $Original $Prepared
    return
}
if ($PSCmdlet.ParameterSetName -eq 'Fresh') {
    $Run = & "$kit/Invoke-PreparationReview.ps1" -Original $Original -Prepared $Prepared -Quiet
} else {
    . "$kit/PreparationReport.ps1"
    . "$kit/Preservation.ps1"
    $record = Get-Content -LiteralPath "$Run/run.json" -Raw | ConvertFrom-Json
    if ($record.complete -ne $true) {throw 'Use a completed review or run without -Run.'}
    $evidence = @{}
    foreach ($role in 'Original','Prepared') {
        $entry = $record.inputs.$role
        if ($entry.before -ne $entry.after -or (Get-FileHash -LiteralPath $entry.path).Hash -ne $entry.after) {
            throw 'A source changed. Run a fresh comparison.'
        }
        $evidence[$role] = Get-ReviewEvidence $entry.path "$Run/$role"
    }
    Format-PreservationDelta $evidence.Original $evidence.Prepared $record.inputs.Original.path $record.inputs.Prepared.path
    return
}
Get-Content -LiteralPath "$Run/delta.txt"
