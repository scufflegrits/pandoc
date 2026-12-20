# Records contain only bounded, structured values. Never bundle the raw CLI reports.
$script:ReviewRunnerVersion = '1.1.1'

function Get-ReviewIds {
    foreach ($name in '01-package','02-help','03-export','04-check','05-import','06-refusal') {
        "control-$name"
    }
    foreach ($label in 'A','B') {
        foreach ($name in '01-input','02-lint','03-findings','04-single') { "$label-$name" }
        foreach ($n in 1,2) {
            foreach ($step in 'check','import','visual','save','export') { "$label-05-cycle$n-$step" }
        }
        foreach ($name in '06-first-diff','06-first-review','06-stability','07-normalize','07-restructure',
                           '08-repeatability','09-edits') { "$label-$name" }
        foreach ($mode in 'normalize','restructure') {
            foreach ($name in "10-$mode-check","11-$mode-settings","12-$mode-import","13-$mode-visual",
                              "13-$mode-save","14-$mode-fresh","15-$mode-diff","16-$mode-review") {
                "$label-$name"
            }
        }
        "$label-17-source-integrity"
    }
}

function Write-AtomicJson($Path,$Value) {
    $tmp = "$Path.$([guid]::NewGuid().ToString('N')).tmp"
    $json = ConvertTo-Json -InputObject $Value -Depth 6
    [IO.File]::WriteAllText($tmp,$json)
    [IO.File]::Move($tmp,$Path,$true)
}

function New-ReviewRecord($Test) {
    [ordered]@{
        schema = 3; runnerVersion = $script:ReviewRunnerVersion; run = $run; template = $case; test = $Test
        utc = [datetime]::UtcNow.ToString('o'); status = 'running'
        cliSha256 = $build; powershell = $PSVersionTable.PSVersion.ToString()
        windows = [Environment]::OSVersion.Version.ToString()
        word = $wordVersion; expectedPandoc = '3.13'
        exitCode = $null; elapsedMs = $null; codes = @(); warnings = 0; errors = 0
    }
}

function Read-ReviewRecord($Path,$Id,$RunId) {
    if (!(Test-Path -LiteralPath $Path -PathType Leaf)) { throw 'Missing record' }
    $file = Get-Item -Force -LiteralPath $Path
    if ($file.Length -gt 16384 -or $file.Attributes.HasFlag([IO.FileAttributes]::ReparsePoint)) { throw 'Invalid file' }
    $raw = [IO.File]::ReadAllText($Path)
    $doc = [Text.Json.JsonDocument]::Parse([string]$raw)
    try {
        $stamp = $doc.RootElement.GetProperty("utc").GetString()
        $keys = @($doc.RootElement.EnumerateObject() | ForEach-Object { $_.Name })
    } finally { $doc.Dispose() }
    $fields = 'schema','run','template','test','utc','status','cliSha256','powershell','windows','word',
              'expectedPandoc','exitCode','elapsedMs','codes','warnings','errors'
    # Collect pre-versioning records only as a homogeneous schema 2 run.
    $legacy = 'runnerVersion' -cnotin $keys
    if (!$legacy) { $fields += 'runnerVersion' }
    if ($keys.Count -ne $fields.Count -or (Compare-Object $fields $keys -CaseSensitive)) { throw 'Unexpected fields' }
    $r = $raw | ConvertFrom-Json -AsHashtable -NoEnumerate
    $label,$name = $Id.Split('-',2)
    foreach ($key in 'run','template','test','status','cliSha256','powershell','windows','word','expectedPandoc') {
        if ($r[$key] -isnot [string]) { throw 'Invalid string' }
    }
    if ($r.run -cne $RunId -or $r.template -cne $label -or $r.test -cne $name -or
        $r.status -cnotin 'pass','fail','blocked','running' -or $r.cliSha256 -cnotmatch '\A[A-F0-9]{64}\z' -or
        $r.expectedPandoc -cne '3.13') { throw 'Invalid identity' }
    foreach ($key in 'powershell','windows','word') {
        if ($r[$key] -cnotmatch '\A[0-9]{1,6}(\.[0-9]{1,6}){1,4}\z') { throw 'Invalid version' }
    }
    foreach ($key in 'schema','exitCode','elapsedMs','warnings','errors') {
        if ($key -in 'exitCode','elapsedMs' -and $null -eq $r[$key]) { continue }
        if ($r[$key] -isnot [long] -and $r[$key] -isnot [int]) { throw 'Invalid number' }
        if ($key -ne 'exitCode' -and $r[$key] -lt 0) { throw 'Negative count' }
    }
    if ($legacy) {
        if ($r.schema -ne 2) { throw 'Missing runner version' }
    } elseif ($r.schema -ne 3 -or $r.runnerVersion -isnot [string] -or
              $r.runnerVersion -cnotmatch '\A[0-9]{1,5}(\.[0-9]{1,5}){2}\z') {
        throw 'Invalid runner version'
    }
    if ($r.codes -isnot [array] -or
        ($r.status -eq 'pass' -and $null -eq $r.elapsedMs)) { throw 'Invalid record' }
    foreach ($code in $r.codes) {
        if ($code -isnot [string] -or $code -cnotmatch '\A(?:DOCX|IMG|IMP|MARK|META|MODE|OUT|REF|SRC)[0-9]{3}\z') {
            throw 'Invalid code'
        }
    }
    if ($stamp -cnotmatch '\A[0-9]{4}-[0-9]{2}-[0-9]{2}T[0-9]{2}:[0-9]{2}:[0-9]{2}\.[0-9]{7}Z\z') { throw 'Invalid date' }
    if ($r.status -eq 'pass') {
        if ($Id -eq 'control-06-refusal') {
            if ($r.exitCode -ne 1 -or 'MODE001' -notin $r.codes) { throw 'Missing negative control' }
        } elseif ($null -ne $r.exitCode -and $r.exitCode -ne 0) { throw 'Unexpected exit code' }
    }
    $safe = [ordered]@{}
    foreach ($key in $fields) { $safe[$key] = $r[$key] }
    if ($legacy) { $safe.runnerVersion = 'unversioned' }
    $safe.utc = $stamp
    $safe
}

function Export-ReviewSummary([string]$Directory) {
    $dir = (Resolve-Path -LiteralPath $Directory).Path
    if ((Split-Path $dir -Leaf) -cnotmatch '\Arun-([a-f0-9]{32})\z') { throw 'Choose the original run folder.' }
    $runId = $Matches[1]
    $folder = Join-Path $dir review
    $ids = @(Get-ReviewIds)
    $names = @($ids | ForEach-Object { "$_.json" })
    $unexpected = @(Get-ChildItem -Force -LiteralPath $folder | Where-Object { $_.Name -cnotin $names })
    $ok = $unexpected.Count -eq 0
    if (!$ok) { Write-Warning 'Unexpected files excluded. Inspect review locally.' }
    $hash = $null
    $version = $null
    $results = foreach ($id in $ids) {
        $path = Join-Path $folder "$id.json"
        try {
            $safe = Read-ReviewRecord $path $id $runId
            if (!$hash) { $hash = $safe.cliSha256; $version = $safe.runnerVersion }
            if ($safe.runnerVersion -cne $version) { throw 'Mixed runner versions' }
            if ($safe.cliSha256 -cne $hash) { throw 'Mixed builds' }
            if ($safe.status -ne 'pass') { $ok = $false }
            $safe
        } catch {
            $ok = $false
            $label,$name = $id.Split('-',2)
            $state = if ([IO.File]::Exists($path)) { 'invalid' } else { 'missing' }
            [ordered]@{schema=3;runnerVersion=$null;run=$runId;template=$label;test=$name;status=$state}
        }
    }
    # The first valid record may come after missing or damaged records.
    foreach ($row in $results) {
        if ($row.status -in 'missing','invalid') {
            if ($version -eq 'unversioned') { $row.schema = 2 }
            $row.runnerVersion = $version
        }
    }
    $bundle = Join-Path $dir 'review-summary.json'
    Write-AtomicJson $bundle ([ordered]@{schema=3;runnerVersion=$version;run=$runId;complete=$ok;unexpectedFiles=$unexpected.Count;tests=$results})
    Write-Host "Review locally before sharing $bundle"
    $ok
}

function Complete-ReviewRun($Directory,$PrimaryFailure) {
    try { Export-ReviewSummary $Directory }
    catch {
        if (!$PrimaryFailure) { throw }
        # Keep the original exception in flight. Summary diagnostics stay local.
        Write-Warning "Summary collection also failed. $($_.Exception.Message)" -WarningAction Continue
    }
}
