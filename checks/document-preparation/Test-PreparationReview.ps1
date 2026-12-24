#requires -Version 7.4
param([switch]$KeepFiles)
$testRoot=if ($KeepFiles) {Join-Path $HOME "RoundTrip-TestFiles/PreparationReview"} else {[IO.Path]::GetTempPath()}
# Use synthetic files only. On Windows run against the distributed package.
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path "$PSScriptRoot/../..").Path
$temp = Join-Path $testRoot ("preparation test " + [guid]::NewGuid())
$null = New-Item -ItemType Directory $temp
try {
    $kit = $PSScriptRoot
    if (!$IsWindows) {
        # Stage a temporary launcher around the local Debug build.
        $kit = "$temp/stage/checks/document-preparation"
        $tools = "$temp/stage/tools/windows"
        $null = New-Item -ItemType Directory $kit,$tools -Force
        Copy-Item "$PSScriptRoot/*.ps1" $kit
        $null = New-Item -ItemType Directory "$temp/stage/scripts"
        Copy-Item "$root/scripts/Compare-WordDocuments.ps1" "$temp/stage/scripts"
        $exe = "$tools/RoundTrip.exe"
        $dll = (Resolve-Path "$root/src/RoundTrip/bin/Debug/net10.0/RoundTrip.dll").Path
        Set-Content $exe "#!/bin/sh`nexec dotnet `"`$PREPARATION_TEST_DLL`" `"`$@`""
        $env:PREPARATION_TEST_DLL = $dll
        chmod +x $exe
        Set-Content "$tools/SHA256SUMS" "$((Get-FileHash $exe).Hash)  RoundTrip.exe"
    }
    $invoke = "$kit/Invoke-PreparationReview.ps1"
    $show = "$kit/Show-PreparationSummary.ps1"
    $a = "$temp/private original.docx"
    $b = "$temp/private prepared.docx"
    Copy-Item "$root/tools/windows/pump.docx" $a
    Copy-Item $a $b
    $hash = (Get-FileHash $a).Hash
    foreach ($i in 1,2) {
        $run = & $invoke -Original $a -Prepared $b
        if ($i -eq 1) { $first = $run }
        if ($i -eq 2 -and $first -eq $run) { throw 'Run reused' }
        $summary = Get-Content -LiteralPath "$run/summary.txt" -Raw
        if ($summary -notmatch 'Warning DOCX201\s+1\s+1\s+0' -or $summary -match 'pump|private|Procedure|\.docx|[a-f0-9]{64}') {throw 'Aggregate summary'}
        if ((& $show -Run $run | Out-String).Trim() -ne $summary.Trim()) {throw 'Replay'}
        if ((Get-FileHash $a).Hash -ne $hash -or (Get-FileHash $b).Hash -ne $hash) {throw 'Source changed'}
    }
    # Corrupt one caption sequence in the disposable synthetic original.
    $zip = [IO.Compression.ZipFile]::Open($a, 'Update')
    try {
        $part = $zip.GetEntry('word/document.xml')
        $reader = [IO.StreamReader]::new($part.Open())
        try { $xml = $reader.ReadToEnd() } finally { $reader.Dispose() }
        $part.Delete()
        $writer = [IO.StreamWriter]::new($zip.CreateEntry('word/document.xml').Open())
        try { $writer.Write($xml.Replace('SEQ Table','SEQ Unsupported')) } finally { $writer.Dispose() }
    } finally { $zip.Dispose() }
    $note = @{source=$a;output=$b;continuationTablesMerged=15;tableCaptionsAdded=56;figureCaptionsAdded=0}
    $note | ConvertTo-Json | Set-Content "$b.normalization.json"
    $blocked = & $invoke -Original $a -Prepared $b
    $comparison = Get-Content "$blocked/summary.txt" -Raw
    if ($comparison -notmatch 'Error DOCX021\s+1\s+0\s+-1') {throw 'Blocked original stopped comparison'}
    $deltaText = Get-Content "$blocked/delta.txt" -Raw
    if ($deltaText -notmatch 'LiveMatched\s+1' -or $deltaText -notmatch '021 Sequence\s+1\s+0\s+-1' -or
        $deltaText -notmatch 'Reported joins\s+15' -or $deltaText -match 'private|pump|Procedure|\.docx|[a-f0-9]{64}') {
        throw 'Wrong preservation counts or private text'
    }
    $compare = "$kit/../../scripts/Compare-WordDocuments.ps1"
    foreach ($argsMap in @(@{Run=$blocked}, @{Original=$a;Prepared=$b})) {
        $text = & $compare @argsMap | Out-String
        if ($text.Trim() -ne $deltaText.Trim()) { throw 'Counts-only command disagrees' }
    }
    $json = Get-Content "$blocked/Original/issues.json" -Raw | ConvertFrom-Json
    $page = Get-Content "$blocked/Original/issues.html" -Raw
    $log = Get-Content "$blocked/Original/console.log" -Raw
    $caption = ($json.tableInventory | Where-Object caption)[0].caption
    if (!$log.Contains($caption)) {throw 'Console lost caption characters'}
    $zip = [IO.Compression.ZipFile]::OpenRead("$blocked/Original/annotated.docx")
    try {
        $reader = [IO.StreamReader]::new($zip.GetEntry('word/comments.xml').Open())
        try { $comments = $reader.ReadToEnd() } finally { $reader.Dispose() }
    } finally { $zip.Dispose() }
    foreach ($code in $json.findings.code) {
        if (!$page.Contains($code) -or !$log.Contains($code) -or !$comments.Contains($code)) {
            throw 'Cross-report mismatch'
        }
    }
    Set-Content $b 'invalid package'
    try { $null = & $compare -Run $blocked; throw 'Reused changed source' }
    catch { if ($_.Exception.Message -notmatch 'source changed') {throw} }
    try { $null = & $invoke -Original $a -Prepared $b; throw 'Accepted invalid input' }
    catch { if ($_.Exception.Message -notmatch 'incomplete') { throw } }
    . "$kit/PreparationReport.ps1"
    $before = @{Errors=1733;Warnings=10312;Info=1;Total=12046}
    $after = @{Errors=22;Warnings=77;Info=5;Total=104}
    $delta = Format-PreparationComparison $before $after | Out-String
    foreach ($n in '-1711','-10235','+4','-11942') {
        if (!$delta.Contains($n)) {throw "Missing difference $n"}
    }
    foreach ($file in 'issues.html','annotated.docx','console.log') {
        $path = "$first/Original/$file"
        $bytes = [IO.File]::ReadAllBytes($path)
        Set-Content -LiteralPath $path 'damaged report'
        $rejected = $false
        try { $null = Read-PreparationMetrics "$first/Original" 0 } catch { $rejected = $true }
        if (!$rejected) {throw "Accepted damaged $file"}
        [IO.File]::WriteAllBytes($path, $bytes)
    }
    $report = "$first/Original/issues.json"
    Set-Content -LiteralPath $report -Value '{}'
    try { $null = Read-PreparationMetrics "$first/Original" 0; throw 'Accepted invalid report' }
    catch { if ($_.Exception.Message -eq 'Accepted invalid report') {throw} }
    Remove-Item -LiteralPath $report
    try { $null = Read-PreparationMetrics "$first/Original" 0; throw 'Accepted missing report' }
    catch { if ($_.Exception.Message -eq 'Accepted missing report') {throw} }
    'PASS repeat runs, source integrity, replay, incomplete runs, summary and deltas'
} finally {
    if ($KeepFiles) { Write-Host "Saved synthetic test files in $temp" } else { Remove-Item -LiteralPath $temp -Recurse -Force }
}
