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
    $logs = [IO.Directory]::CreateDirectory("$root/review").FullName
    $private = [IO.Directory]::CreateDirectory("$root/local").FullName
    $wordVersion = '16.0'
    $build = 'A'*64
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
    $file = "$logs/A-01-input.json"
    $clean = Get-Content $file -Raw
    foreach ($fault in 'run','build','duplicate','extra','empty','broken','type','unexpected','running') {
        $item = $clean | ConvertFrom-Json -AsHashtable
        switch ($fault) {
            run { $item.run = 'f'*32 }
            build { $item.cliSha256 = 'D'*64 }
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
    $data = @{operation='check';final=$true;outcome='ok';settings=@{mode=@{value='normalize'}};changes=@()}
    Reject { Assert-Workflow $data restructure check } 'second normalize'
    $data.settings.mode.value='restructure'
    $data.changes=@(@{kind='edited';target='revision';before='01';after='02'})
    Reject { Assert-Workflow $data restructure check } 'missing promotion'
    $data.changes+=@{kind='relocated';from='Chapters/start #3 (x.md)';to='Chapters/root #3 (x.md)'}
    Assert-Workflow $data restructure check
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
