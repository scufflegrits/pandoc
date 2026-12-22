. "$PSScriptRoot/WorkPCRecords.ps1"
function Invoke-TemplateTest([string]$Test, [scriptblock]$Action) {
    $id = "$case-$Test"
    $file = "$logs/$id.json"
    if (Test-Path -LiteralPath $file) { throw 'Start a new run before retrying' }
    $record = New-ReviewRecord $Test
    Write-AtomicJson $file $record
    $timer = [Diagnostics.Stopwatch]::StartNew()
    try {
        Write-Host "Starting $id"
        & $Action *> "$private/$id.log"
        $record.status = 'pass'
    } catch {
        $_ | Out-String | Add-Content -LiteralPath "$private/$id.log"
        if ($record.status -ne 'blocked') { $record.status = 'fail' }
        Write-Warning "Stopped at $id. See $private/$id.log"
        throw
    } finally {
        $record.elapsedMs = $timer.ElapsedMilliseconds
        Write-AtomicJson $file $record
        Write-Host "$id $($record.status)"
    }
}

function New-RefusalProject([string]$Directory) {
    $copy = Join-Path $Directory 'refusal-project'
    if (Test-Path -LiteralPath $copy) { throw 'Choose a fresh refusal project' }
    Copy-Item -LiteralPath "$Directory/sample" -Destination $copy -Recurse -Force
    $chapter = "$copy/chapters/introduction.md"
    if (!(Test-Path -LiteralPath $chapter -PathType Leaf)) { throw 'Missing synthetic introduction' }
    Add-Content -LiteralPath $chapter -Value 'Intentional normalize violation.'
}

function Assert-Refusal($Record, [string]$OutputPath) {
    if ($Record.exitCode -ne 1 -or 'MODE001' -notin $Record.codes -or
        (Test-Path -LiteralPath $OutputPath)) { throw 'Unsafe edit not refused as expected' }
}

function Invoke-TemplateCli([string]$Test, [string[]]$Arguments, [string]$RefusalOutput) {
    Invoke-TemplateTest $Test {
        if ($Test -eq '06-refusal') {
            if ([string]::IsNullOrWhiteSpace($RefusalOutput)) { throw 'Missing refusal output path' }
            $Arguments = @('import',"$private/refusal-project",$RefusalOutput,'--report',"$private/refusal.json",'-Final')
        }
        $data = $null
        $index = [array]::IndexOf($Arguments, '--report')
        if ($index -lt 0 -and $Test -match '^(10-|12-|06-refusal$)') {
            throw "Test $Test requires --report and a fresh JSON path"
        }
        if ($index -ge 0) {
            if ($index+1 -ge $Arguments.Count -or [string]::IsNullOrWhiteSpace($Arguments[$index+1])) {
                throw 'Missing --report path'
            }
            $report = $Arguments[$index+1]
            if (Test-Path -LiteralPath $report) { throw 'Choose a fresh report path' }
        }
        if ($Test -eq '06-refusal') { New-RefusalProject $private }
        if ((Get-FileHash -LiteralPath $rt).Hash -cne $build) { throw 'CLI changed during review' }
        & $rt @Arguments
        $record.exitCode = $LASTEXITCODE
        if ($index -ge 0) {
            if (Test-Path -LiteralPath $report -PathType Leaf) {
                $raw = Get-Content -LiteralPath $report -Raw
                if ([string]::IsNullOrWhiteSpace($raw)) { throw 'Empty CLI report' }
                try { $data = ConvertFrom-Json -InputObject $raw -NoEnumerate -ErrorAction Stop }
                catch { throw "Malformed JSON report. $($_.Exception.Message)" }
                if ($data -isnot [pscustomobject] -or !$data.PSObject.Properties['findings'] -or
                    $data.findings -isnot [array]) { throw 'Invalid CLI report structure' }
                $record.codes = @($data.findings | ForEach-Object { $_.code } |
                    Where-Object { $_ -cmatch '^[A-Z]{2,8}[0-9]{3}$' } | Sort-Object -Unique)
                $record.warnings = @($data.findings | Where-Object severity -eq 'warning').Count
                $record.errors = @($data.findings | Where-Object severity -eq 'error').Count
            } else { throw "Missing report after CLI exit $($record.exitCode)" }
        }
        if ($Test -eq '06-refusal') {
            Assert-Refusal -Record $record -OutputPath $RefusalOutput
            return
        }
        if ($record.exitCode -ne 0) { throw "CLI exit $($record.exitCode)" }
        if ($Test -match '^(10|12)-(normalize|restructure)-(check|import)$') {
            Assert-Workflow $data $Matches[2] $Matches[3]
        }
    }
}

function Confirm-TemplateReview([string]$Test, [string]$Question) {
    Invoke-TemplateTest $Test {
        $answer = Read-Host "$Question [pass/fail/blocked]"
        if ($answer -eq 'fail') { throw 'Manual review failed' }
        if ($answer -ne 'pass') { $record.status = 'blocked'; throw 'Review incomplete' }
    }
}

function Assert-Workflow($Data,$Mode,$Operation) {
    if ($Data.operation -ne $Operation -or $Data.outcome -ne 'ok') { throw 'Wrong operation or outcome' }
    if ($Operation -eq 'check') {
        if ($Data.final -ne $true -or $Data.settings.mode.value -ne $Mode) { throw 'Wrong mode or draft check' }
    } elseif ($Data.metadata.Mode -ne $Mode -or $Data.metadata.Validation -ne 'final') {
        throw 'Wrong mode or draft import'
    }
    if ($Mode -eq 'restructure') {
        $moves = @($Data.changes | Where-Object {
            $_.kind -eq 'relocated' -and $_.from -match '^Chapters/(?!root )' -and $_.to -match '^Chapters/root '
        })
        $edits = @($Data.changes | Where-Object {
            $_.kind -eq 'edited' -and $_.target -in 'revision','title','document_number','marking','cage_code',
                'header_marking','footer_marking','cover_header_marking','cover_footer_marking' -and
                $_.before -cne $_.after -and $_.after
        })
        if (!$moves.Count -or !$edits.Count) { throw 'Expected chapter promotion and a mapped cover edit' }
    }
}

function Get-TemplateInventory([string]$Folder, [switch]$Single) {
    $dir = (Resolve-Path -LiteralPath $Folder).Path
    $media = @{}
    foreach ($file in Get-ChildItem -LiteralPath $dir -File -Recurse -Force) {
        $path = [IO.Path]::GetRelativePath($dir,$file.FullName).Replace('\','/')
        if ($path -notmatch '^(document\.md$|chapters/|appendices/|media/)') { continue }
        $hash = (Get-FileHash -LiteralPath $file.FullName).Hash
        if ($Single -and $path.StartsWith('media/')) {
            $media[$path] = $hash
            "media $hash"
        } else { "$path $hash" }
    }
    if ($Single) {
        if (!(Test-Path -LiteralPath "$dir/body.md" -PathType Leaf)) {
            throw "Incomplete single-file export. Missing $dir/body.md"
        }
        $body = Get-Content -LiteralPath "$dir/body.md" -Raw
        $body = $body -creplace '(<!-- locked:[a-z]+-)[A-F0-9]{16}-', '$1'
        $body = [regex]::Replace($body,'(!\[[^\]]*\]\()(?:\./)?(media/[^)]+)\)',{
            param($match)
            $name = [uri]::UnescapeDataString($match.Groups[2].Value)
            if (!$media.ContainsKey($name)) { throw "Missing $name" }
            $match.Groups[1].Value + $media[$name] + ')'
        })
        $bytes = [Text.Encoding]::UTF8.GetBytes($body)
        "body.md $([Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($bytes)))"
    }
}

function Compare-ReviewFiles($Left,$Right,[switch]$Single) {
    $a = @(Get-TemplateInventory $Left -Single:$Single)
    $b = @(Get-TemplateInventory $Right -Single:$Single)
    if (!$a.Count -or !$b.Count) { throw 'Empty inventory' }
    Compare-Object $a $b -CaseSensitive | ForEach-Object { "$($_.SideIndicator) $($_.InputObject)" }
}

function Confirm-WordCopy([string]$Test, [string]$Doc) {
    $state = @{}
    Invoke-TemplateTest "$Test-visual" {
        $state.before = (Get-FileHash -LiteralPath $Doc).Hash
        $answer = Read-Host "Open $Doc in Word. Complete the Word checklist, save and close. All correct? [pass/fail/blocked]"
        if ($answer -eq 'fail') { throw 'Visual review failed' }
        if ($answer -ne 'pass') { $record.status = 'blocked'; throw 'Review incomplete' }
    }
    Invoke-TemplateTest "$Test-save" {
        if ((Get-FileHash -LiteralPath $Doc).Hash -eq $state.before) { throw 'No Word save detected' }
    }
}
