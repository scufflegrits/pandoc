# Aggregate only fixed metric names, validated diagnostic codes and integer counts.
function Read-PreparationMetrics([string]$Folder, [int]$ExitCode) {
    Set-StrictMode -Version Latest
    if ($ExitCode -notin 0,1) { throw "Lint failed (exit $ExitCode)." }
    foreach ($file in 'issues.html','issues.json','annotated.docx','console.log') {
        if (!(Get-Item -LiteralPath "$Folder/$file").Length) { throw "Empty $file" }
    }
    $report = Get-Content -LiteralPath "$Folder/issues.json" -Raw | ConvertFrom-Json -Depth 100
    if ($report.findings -isnot [array] -or $report.tableInventory -isnot [array] -or
        $report.countsByCode -isnot [array]) { throw 'Missing report arrays.' }
    # Check the report headers without loading a second full SIP report.
    $header = Get-Content -LiteralPath "$Folder/console.log" -TotalCount 1
    $reader = [IO.File]::OpenText("$Folder/issues.html")
    try {
        $buffer = [char[]]::new(32768)
        $html = [string]::new($buffer, 0, $reader.ReadBlock($buffer, 0, $buffer.Length))
    } finally { $reader.Dispose() }
    if (!$header.EndsWith($report.summary.Replace(' • ',' | ')) -or
        !$html.Contains([Net.WebUtility]::HtmlEncode($report.summary))) {
        throw 'HTML or console summary disagrees with JSON.'
    }
    $zip = [IO.Compression.ZipFile]::OpenRead("$Folder/annotated.docx")
    try {
        if (!$zip.GetEntry('word/document.xml') -or
            (($report.errors + $report.warnings) -gt 0 -and !$zip.GetEntry('word/comments.xml'))) {
            throw 'Incomplete annotated document.'
        }
    } finally { $zip.Dispose() }
    $metrics = [ordered]@{
        Errors = $report.errors
        Warnings = $report.warnings
        Informational = $report.info
        Total = $report.findings.Count
        LandscapeSections = $report.landscapeSections
    }
    foreach ($key in 'tables','nestedTables','images','imagesInTables','tablesWithImages',
        'mergedRegions','tablesWithMerges','affectedBlocks','tablesWithFindings') {
        $metrics[$key] = $report.statistics.$key
    }
    foreach ($value in $metrics.Values) {
        if (($value -isnot [long] -and $value -isnot [int]) -or $value -lt 0) { throw 'Invalid count.' }
    }
    if ($metrics.tables -ne $report.tableInventory.Count -or $ExitCode -ne [int]($metrics.Errors -gt 0)) {
        throw 'Inventory or exit status mismatch.'
    }
    $severity = @{Error=0; Warning=0; Info=0}
    $counts = @{}
    foreach ($finding in $report.findings) {
        if ($finding.severity -cnotmatch '\A(Error|Warning|Info)\z' -or $finding.code -cnotmatch '\ADOCX[0-9]{3}\z') {
            throw 'Invalid severity or code.'
        }
        $severity[$finding.severity]++
        $counts["$($finding.severity) $($finding.code)"]++
    }
    if ($severity.Error -ne $metrics.Errors -or $severity.Warning -ne $metrics.Warnings -or
        $severity.Info -ne $metrics.Informational) { throw 'Severity counts disagree.' }
    foreach ($row in $report.countsByCode) {
        $key = "$($row.severity) $($row.code)"
        if (!$counts.ContainsKey($key) -or $counts[$key] -ne $row.count) { throw 'Code counts disagree.' }
        $metrics[$key] = $counts[$key]
        $counts.Remove($key)
    }
    if ($counts.Count) { throw 'Missing code counts.' }
    return $metrics
}

function Format-PreparationComparison($Original, $Prepared) {
    'Metric                    Original    Prepared      Change'
    foreach ($key in (@($Original.Keys) + @($Prepared.Keys) | Select-Object -Unique)) {
        $left = [long]$Original[$key]
        $right = [long]$Prepared[$key]
        '{0,-23} {1,10} {2,11} {3,11:+0;-0;0}' -f $key,$left,$right,($right-$left)
    }
    'Change = prepared minus original. DOCX007 and DOCX201 count findings.'
    'Total section breaks and individual Word revision counts are unavailable.'
}
