#requires -Version 7.4
# Display saved results only. Never read local logs or refresh the summary.
[CmdletBinding(DefaultParameterSetName='Latest')]
param(
    [Parameter(ParameterSetName='Latest')][string]$Base = 'C:\PrivateReview',
    [Parameter(Mandatory,ParameterSetName='Specific')][string]$Run
)
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/WorkPCRecords.ps1"
if ($PSCmdlet.ParameterSetName -eq 'Latest') {
    $latest = Get-ChildItem -LiteralPath $Base -Directory -Filter 'run-*' |
        Where-Object Name -CMatch '\Arun-[a-f0-9]{32}\z' |
        Sort-Object CreationTimeUtc -Descending | Select-Object -First 1
    if (!$latest) { throw 'No work PC run folders found. Check -Base or use -Run with the original run folder.' }
    $Run = $latest.FullName
}
$dir = (Resolve-Path -LiteralPath $Run).Path
$path = Join-Path $dir 'review-summary.json'
if (!(Test-Path -LiteralPath $path -PathType Leaf)) {
    throw "No review-summary.json in $dir. If the run has stopped, use Invoke-WorkPCTests.ps1 -Collect with that folder to rebuild the summary."
}
try {
    $summary = Get-Content -LiteralPath $path -Raw | ConvertFrom-Json -AsHashtable -NoEnumerate
} catch { throw 'Cannot read the saved summary. Check access or use -Collect after the run stops.' }

# Accept only known labels, statuses and codes for display, even in an edited file.
$ids = @(Get-ReviewIds)
$rows = @{}
$states = 'pass','fail','blocked','running','invalid','missing'
if ($summary -isnot [Collections.IDictionary] -or $summary.tests -isnot [array] -or
    $summary.complete -isnot [bool] -or $summary.run -isnot [string] -or
    $summary.run -cnotmatch '\A[a-f0-9]{32}\z' -or (Split-Path $dir -Leaf) -cne "run-$($summary.run)") {
    throw 'Invalid or mismatched summary. Use the original run folder.'
}
foreach ($row in $summary.tests) {
    if ($row -isnot [Collections.IDictionary] -or $row.template -isnot [string] -or
        $row.test -isnot [string] -or $row.status -isnot [string] -or $row.status -cnotin $states) {
        throw 'Invalid test record in summary.'
    }
    $id = "$($row.template)-$($row.test)"
    if ($id -cnotin $ids -or $rows.ContainsKey($id) -or $row.run -cne $summary.run) {
        throw 'Unknown, duplicate or mismatched test in summary.'
    }
    $rows[$id] = $row
}
$passed = @($rows.Values | Where-Object status -eq 'pass').Count
$complete = $summary.complete -and $passed -eq $ids.Count -and !$summary.unexpectedFiles
$state = if ($complete) { 'Complete' } else { 'Incomplete' }
"Work PC review - $state ($passed/$($ids.Count) passed)"
"Run folder: $dir"
'{0,-10} {1,5} {2,5} {3,8} {4,8} {5,8} {6,8}' -f 'Group', 'pass','fail','blocked','running','invalid','missing'
$details = foreach ($group in 'control','A','B') {
    $counts = @{}
    foreach ($key in $states) { $counts[$key] = 0 }
    $issues = @()
    foreach ($id in $ids) {
        if (!$id.StartsWith("$group-")) { continue }
        $row = $rows[$id]
        $status = if ($row) { $row.status } else { 'missing' }
        $counts[$status]++
        if ($status -in 'pass','missing') { continue }
        $exitText = if ($row['exitCode'] -is [long] -or $row['exitCode'] -is [int]) { " exit $($row.exitCode)" } else { '' }
        $codes = @($row['codes'] | Where-Object {
            $_ -is [string] -and $_ -cmatch '\A(?:DOCX|IMG|IMP|MARK|META|MODE|OUT|REF|SRC)[0-9]{3}\z'
        })
        $issues += "$id  $status$exitText  $($codes -join ', ')".TrimEnd()
        if ($issues.Count -eq 1) {
            $issues += "  First issue - inspect local/$id.log if present."
            $issues += if ($status -eq 'invalid') { '  Check the saved record and runner version before collecting again.' }
                elseif ($status -eq 'running') { '  Check whether the run is still active before collecting again.' }
                elseif ('META001' -in $codes) { '  Check required cover settings and mappings in the private check report.' }
                elseif ($id -like '*-02-lint') { "  Review local/$group/lint.json and correct the source copy." }
                elseif ($status -eq 'blocked') { '  Resolve the outstanding manual review before retrying.' }
                else { '  Resolve the first issue before starting a fresh run.' }
        }
    }
    [pscustomobject]@{Group=$group; Counts=$counts; Issues=$issues}
}
foreach ($item in $details) {
    $c = $item.Counts
    '{0,-10} {1,5} {2,5} {3,8} {4,8} {5,8} {6,8}' -f $item.Group,$c.pass,$c.fail,$c.blocked,$c.running,$c.invalid,$c.missing
}
foreach ($item in $details) {
    $item.Issues
    if ($item.Counts.missing) { "$($item.Group) - missing records may be skipped steps. Check the preceding results." }
}
if ($summary.unexpectedFiles) { 'Unexpected files were excluded. Inspect the review folder locally.' }
if (!$complete -and $passed -eq $ids.Count -and !$summary.unexpectedFiles) { 'Check collection warnings. The saved summary is incomplete.' }
