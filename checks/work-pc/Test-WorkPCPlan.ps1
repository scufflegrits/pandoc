#requires -Version 7.4
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/WorkPCReview.ps1"
function Assert-Result($Condition, $Label) {
    if (!$Condition) { throw "Failed $Label" }
    Write-Host "PASS $Label"
}
function Reject([scriptblock]$Action, $Label) {
    try { & $Action } catch { Write-Host "PASS $Label"; return }
    throw "Accepted $Label"
}
$base = [IO.Directory]::CreateTempSubdirectory().FullName
try {
    $run = [guid]::NewGuid().ToString('N')
    $root = Join-Path $base "run-$run"
    [void][IO.Directory]::CreateDirectory("$root/review")
    $private = [IO.Directory]::CreateDirectory("$root/local").FullName
    $wordVersion = '16.0'
    # A zero-exit stand-in and a valid parent-scope report must never authorize a check.
    $rt = (Get-Process -Id $PID).Path
    $build = (Get-FileHash -LiteralPath $rt).Hash
    $logs = [IO.Directory]::CreateDirectory("$base/probe-records").FullName
    $case = 'probe'
    $data = @{operation='check';outcome='ok';final=$true;settings=@{mode=@{value='normalize'}};changes=@()}
    $failure = $null
    try { Invoke-TemplateCli '10-normalize-check' @('-NoProfile','-Command','exit 0') }
    catch { $failure = $_.Exception.Message }
    Assert-Result ($failure -like '*--report*') 'missing flag cannot use inherited report'

    $stub = "$base/stub.ps1"
    Set-Content $stub 'if ($args[0] -ne "missing") { Set-Content -LiteralPath $args[-1] -Value $args[0] }'
    foreach ($fault in 'missing','empty','invalid','reused') {
        $case = $fault
        $path = "$private/$fault.json"
        if ($fault -eq 'reused') { Write-AtomicJson $path $data }
        $value = @{missing='missing';empty=' ';invalid='{';reused='missing'}[$fault]
        $failure = $null
        try { Invoke-TemplateCli '10-normalize-check' @('-NoProfile','-File',$stub,$value,'--report',$path) }
        catch { $failure = $_.Exception.Message }
        Assert-Result ($failure -like '*report*') "reject $fault workflow report"
    }
    # Simulate a lost review directory during cleanup, with and without a primary error.
    $lost = $base + '/run-' + [guid]::NewGuid().ToString('N')
    [void][IO.Directory]::CreateDirectory($lost)
    $failure = $null
    try {
        $primary = $null
        try { throw 'Original failure' }
        catch { $primary = $_; throw }
        finally { $null = Complete-ReviewRun $lost $primary 3>$null }
    } catch { $failure = $_.Exception.Message }
    Assert-Result ($failure -eq 'Original failure') 'primary failure preserved'
    Reject { Complete-ReviewRun $lost $null } 'standalone summary failure'
    $failure = $null
    try { Get-TemplateInventory $lost -Single } catch { $failure = $_.Exception.Message }
    Assert-Result ($failure -like '*single-file*body.md*') 'missing body diagnostic'

    [void][IO.Directory]::CreateDirectory("$private/sample/chapters")
    $chapter = "$private/sample/chapters/introduction.md"
    Set-Content $chapter 'Original'
    $original = (Get-FileHash $chapter).Hash
    New-RefusalProject $private
    Assert-Result ((Get-FileHash $chapter).Hash -eq $original -and
        (Get-FileHash "$private/refusal-project/chapters/introduction.md").Hash -ne $original) 'isolated refusal edit'
    Reject { New-RefusalProject $private } 'reused refusal folder'

    $logs = "$root/review"
    $ids = @(Get-ReviewIds)
    Assert-Result ($ids.Count -eq 82) 'manifest size'
    foreach ($id in $ids) {
        $case,$test = $id.Split('-',2)
        $row = New-ReviewRecord $test
        if ($id -eq 'control-06-refusal') { $row.exitCode = 1; $row.codes = @('MODE001') }
        $row.status = 'pass'
        $row.elapsedMs = 1
        Write-AtomicJson "$logs/$id.json" $row
    }
    Assert-Result (Export-ReviewSummary $root) 'exact set'
    $viewer = "$PSScriptRoot/Show-WorkPCResults.ps1"
    $display = (& $viewer -Run $root) -join "`n"
    Assert-Result ($display.Contains('82/82') -and !$display.Contains('MODE001')) 'passing control is not a failure'
    $example = "$base/run-$('a'*32)"
    [void][IO.Directory]::CreateDirectory($example)
    $bundle = "$example/review-summary.json"
    $sample = Get-Content "$root/review-summary.json" -Raw | ConvertFrom-Json -AsHashtable
    $sample.complete = $false
    $sample.run = 'a'*32
    $sample.runnerVersion = '1.1.1'
    foreach ($entry in $sample.tests) {
        $entry.run = $sample.run
        $entry.runnerVersion = $sample.runnerVersion
        $entry.excerpt = 'SECRET'
        switch ("$($entry.template)-$($entry.test)") {
            'A-02-lint' { $entry.status='fail'; $entry.exitCode=1; $entry.codes=@('DOCX014') }
            'A-03-findings' { $entry.status='missing' }
            'B-10-normalize-check' { $entry.status='blocked'; $entry.codes=@('META001') }
            'B-12-normalize-import' { $entry.status='running' }
            'B-17-source-integrity' { $entry.status='invalid' }
        }
    }
    Write-AtomicJson $bundle $sample
    (Get-Item $root).CreationTimeUtc = [datetime]::UtcNow.AddDays(-1)
    $before = (Get-FileHash $bundle).Hash
    $display = (& $viewer -Base $base) -join "`n"
    Assert-Result ($display.Contains('A-02-lint.log') -and $display.Contains('DOCX014') -and
        $display.Contains('B-10-normalize-check.log') -and $display.Contains('META001')) 'latest run and first issues'
    Assert-Result ($display.Contains('77/82') -and $display.Contains('running') -and
        $display.Contains('invalid') -and $display.Contains('missing') -and !$display.Contains('SECRET')) 'safe status counts'
    Assert-Result ((Get-FileHash $bundle).Hash -eq $before -and @(Get-ChildItem $example -Force).Count -eq 1) 'read-only viewer'
    [IO.File]::Delete($bundle)
    Reject { & $viewer -Base $base } 'no silent fallback to older summary'
    Set-Content $bundle '{"private":"SECRET"'
    Reject { & $viewer -Run $example } 'malformed summary'
    $summary = Get-Content "$root/review-summary.json" -Raw | ConvertFrom-Json
    Assert-Result ($summary.runnerVersion -eq '1.2.0' -and
        @($summary.tests | Where-Object runnerVersion -ne $summary.runnerVersion).Count -eq 0) 'runner version recorded'
    $file = "$logs/A-01-input.json"
    $clean = Get-Content $file -Raw
    foreach ($fault in 'run','build','version','duplicate','extra','empty','broken','type','unexpected','running') {
        $item = $clean | ConvertFrom-Json -AsHashtable
        # Preserve all seven fractional digits when round-tripping the fixture.
        $item.utc = [datetime]::UtcNow.ToString('o')
        switch ($fault) {
            run { $item.run = 'f'*32 }
            build { $item.cliSha256 = 'D'*64 }
            version { $item.runnerVersion = '9.9.9' }
            duplicate { $item.test = '02-lint' }
            extra { $item.excerpt = 'SECRET' }
            type { $item.codes = @(@{value='SECRET'}) }
            unexpected { Set-Content "$logs/private.json" '{"excerpt":"SECRET"}' }
            running { $item.status = 'running' }
        }
        Write-AtomicJson $file $item
        if ($fault -eq 'empty') { Clear-Content $file }
        if ($fault -eq 'broken') { Set-Content $file '{"bad":' }
        Assert-Result (!(Export-ReviewSummary $root)) $fault
        $text = Get-Content "$root/review-summary.json" -Raw
        Assert-Result (!$text.Contains('SECRET') -and ($text | ConvertFrom-Json).tests.Count -eq $ids.Count) 'safe collection'
        Set-Content $file $clean
        if ($fault -eq 'unexpected') { [IO.File]::Delete("$logs/private.json") }
    }
    foreach ($id in $ids) {
        $path = "$logs/$id.json"
        $legacy = Get-Content $path -Raw | ConvertFrom-Json -AsHashtable
        $legacy.Remove('runnerVersion')
        $legacy.schema = 2
        $legacy.utc = [datetime]::UtcNow.ToString('o')
        Write-AtomicJson $path $legacy
        if ($id -eq $ids[0]) { Assert-Result (!(Export-ReviewSummary $root)) 'mixed legacy records rejected' }
    }
    Assert-Result (Export-ReviewSummary $root) 'collect previous schema'
    $oldSummary = Get-Content "$root/review-summary.json" -Raw | ConvertFrom-Json
    Assert-Result ($oldSummary.runnerVersion -eq 'unversioned') 'legacy version identified'
    [IO.File]::Delete("$logs/$($ids[0]).json")
    Set-Content "$logs/$($ids[1]).json" '{'
    Assert-Result (!(Export-ReviewSummary $root)) 'partial legacy run stays incomplete'
    $partial = Get-Content "$root/review-summary.json" -Raw | ConvertFrom-Json
    Assert-Result ($partial.schema -eq 3 -and $partial.tests[0].status -eq 'missing' -and
        $partial.tests[1].status -eq 'invalid' -and
        @($partial.tests | Where-Object schema -ne 2).Count -eq 0 -and
        @($partial.tests | Where-Object runnerVersion -ne 'unversioned').Count -eq 0) 'legacy placeholders match run'
    $refusal = @{exitCode=1;codes=@('MODE001')}
    $outputPath = "$base/unexpected result.docx"
    Assert-Refusal -Record $refusal -OutputPath $outputPath
    Set-Content -LiteralPath $outputPath 'unexpected publication'
    Reject { Assert-Refusal -Record $refusal -OutputPath $outputPath } 'published refusal output'
    $data = @{operation='check';final=$true;outcome='ok';settings=@{mode=@{value='normalize'}};changes=@()}
    Reject { Assert-Workflow $data restructure check } 'second normalize'
    $data.settings.mode.value='restructure'
    $data.changes=@(@{kind='edited';target='revision';before='01';after='02'})
    Reject { Assert-Workflow $data restructure check } 'missing promotion'
    $data.changes+=@{kind='relocated';from='Chapters/start #3 (x.md)';to='Chapters/root #3 (x.md)'}
    Assert-Workflow $data restructure check
    foreach($target in 'header_marking','footer_marking','cover_header_marking','cover_footer_marking') {
        $data.changes[0].target=$target
        Assert-Workflow $data restructure check
    }
    $data.changes[0].target='unmapped'
    Reject { Assert-Workflow $data restructure check } 'unmapped setting'
    $data.changes[0].target='revision'
    $data.operation='import'
    $data.metadata=@{Mode='restructure';Validation='draft'}
    Reject { Assert-Workflow $data restructure import } 'draft import'
    foreach ($n in 1,2) {
        [void][IO.Directory]::CreateDirectory("$base/$n/media")
        Set-Content "$base/$n/media/$n.png" 'same'
        Set-Content "$base/$n/body.md" "![](./media/$n.png)"
    }
    Assert-Result (!(Compare-ReviewFiles "$base/1" "$base/2" -Single)) 'image rename'
    Set-Content "$base/2/media/2.png" 'changed'
    Assert-Result (@(Compare-ReviewFiles "$base/1" "$base/2" -Single).Count -gt 0) 'image replacement'
} finally { [IO.Directory]::Delete($base,$true) }
