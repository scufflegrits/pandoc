#requires -Version 7.4
<#
.SYNOPSIS
    Compare two existing DOCX files and display preservation counts and structural evidence.
.DESCRIPTION
    Run with no arguments for the SIP pair, or supply -Original and -Prepared.
    Use -IsolateRevisions on Windows to accept revisions in a temporary Word copy.
    Use -NormalizeFresh to prepare a new private copy with all eight operations and compare it.
    Use -Run to reuse a trusted, completed preparation review of unchanged files.
#>
[CmdletBinding(DefaultParameterSetName='Fresh')]
param(
    [Parameter(ParameterSetName='Fresh')][string]$Original = 'C:\tmp\test01\sip.docx',
    [Parameter(ParameterSetName='Fresh')][string]$Prepared = 'C:\tmp\test01\sip-normalize01.docx',
    [Parameter(ParameterSetName='Fresh')][switch]$IsolateRevisions,
    [Parameter(ParameterSetName='Fresh')][switch]$NormalizeFresh,
    [Parameter(Mandatory,ParameterSetName='Saved')][string]$Run
)
$ErrorActionPreference = 'Stop'
$kit = (Resolve-Path "$PSScriptRoot/../checks/document-preparation").Path
if ($NormalizeFresh) {
    if (!$IsWindows -or $PSBoundParameters.ContainsKey('Prepared')) { throw 'Use -NormalizeFresh on Windows with only the original DOCX.' }
    $inputDoc=Get-Item -LiteralPath $Original
    for ($parent=$inputDoc.Directory; $parent; $parent=$parent.Parent) {
        if (Test-Path -LiteralPath (Join-Path $parent.FullName '.git')) {throw 'Use a private document outside Git.'}
    }
    $before=(Get-FileHash -LiteralPath $inputDoc.FullName).Hash
    $folder=New-Item -ItemType Directory -Path (Join-Path $inputDoc.DirectoryName ("review-"+[guid]::NewGuid().ToString('N')))
    $Prepared=Join-Path $folder.FullName 'prepared.docx'
    "Private run $($folder.Name)"
    & "$PSScriptRoot/Normalize-WordDocument.ps1" -InputFile $inputDoc.FullName -OutputFile $Prepared -Operations (1..8) *> (Join-Path $folder.FullName 'normalization.log')
    if ((Get-FileHash -LiteralPath $inputDoc.FullName).Hash -ne $before) { throw 'Original changed during normalization.' }
    $report=Get-Content -LiteralPath "$Prepared.normalization.json" -Raw | ConvertFrom-Json
    $cleanup=$report.revisionCleanup
    $revisionSummary="Fresh revisions verified=$($cleanup.verified), Word=$($cleanup.afterReopen), markers=$($cleanup.savedMarkers)"
    $actionSummary="Verified joins=$($report.continuationTablesMerged), figures added=$($report.figureCaptionsAdded), repaired=$(@($report.actions | Where-Object Action -eq 'Repaired').Count)"
    $IsolateRevisions=$true
}
if ($IsolateRevisions) {
    . "$kit/Preservation.ps1"
    . "$kit/RevisionIsolation.ps1"
    if ($NormalizeFresh) {
        $log=Join-Path $folder.FullName 'comparison.txt'
        & { Invoke-RevisionIsolation $Original $Prepared; $revisionSummary; $actionSummary } | Tee-Object -FilePath $log
        $second=Join-Path $folder.FullName 'second.docx'
        $firstHash=(Get-FileHash -LiteralPath $Prepared).Hash
        Write-Host 'Repeating normalization and linting both copies...'
        & "$PSScriptRoot/Normalize-WordDocument.ps1" -InputFile $Prepared -OutputFile $second -Operations (1..8) *> (Join-Path $folder.FullName 'second.log')
        $again=Get-Content -LiteralPath "$second.normalization.json" -Raw | ConvertFrom-Json
        $review=& "$kit/Invoke-PreparationReview.ps1" -Original $Prepared -Prepared $second -Quiet
        if ($firstHash -ne (Get-FileHash -LiteralPath $Prepared).Hash -or $before -ne (Get-FileHash -LiteralPath $Original).Hash) {throw 'Input changed during repeat review.'}
        $passOne=Get-TableSnapshot $Prepared
        $passTwo=Get-TableSnapshot $second
        $status=Compare-RepeatStructure $passOne $passTwo
        $counts=@{}
        $references=@{}
        $lines=@(
            "Repeat structural check: $status"
            Compare-FieldEvidence $passOne $passTwo
            "Repeat joins=$($again.continuationTablesMerged), table additions=$($again.tableCaptionsAdded), figure additions=$($again.figureCaptionsAdded), revisions verified=$($again.revisionCleanup.verified)"
            'Historical SIP baseline: 22 errors, 77 warnings, 5 informational'
            $pass=0
            foreach ($role in 'Original','Prepared') {
                $pass++
                $lint=Get-Content -LiteralPath "$review/$role/issues.json" -Raw | ConvertFrom-Json
                $path=if ($role -eq 'Original') {$Prepared} else {$second}
                $references[$role]=Get-ReferenceReview $path $lint.findings
                $counts[$role]=@{}
                foreach ($row in $lint.countsByCode) {
                    $counts[$role]["$($row.severity) $($row.code)"]=[int]$row.count
                }
                "Lint pass ${pass}: errors=$($lint.errors), warnings=$($lint.warnings), informational=$($lint.info)"
            }
            Format-LintCodes $counts.Original $counts.Prepared
            Format-ReferenceReview $references.Original $references.Prepared
        )
        $lines | Add-Content -LiteralPath $log
        $lines
        "Review file: $log"
    } else { Invoke-RevisionIsolation $Original $Prepared }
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
