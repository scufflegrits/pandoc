#requires -Version 7.4
[CmdletBinding(DefaultParameterSetName='Run')]
param(
    [Parameter(Mandatory,ParameterSetName='Run')][string]$Base,
    [Parameter(Mandatory,ParameterSetName='Run')][ValidatePattern('\A[0-9]{1,6}(\.[0-9]{1,6}){1,4}\z')][string]$WordVersion,
    [Parameter(Mandatory,ParameterSetName='Collect')][string]$Collect
)
$ErrorActionPreference = 'Stop'
$PSNativeCommandUseErrorActionPreference = $false
. "$PSScriptRoot/WorkPCReview.ps1"
if ($Collect) {
    $complete = Export-ReviewSummary $Collect
    & "$PSScriptRoot/Show-WorkPCResults.ps1" -Run $Collect | Out-Host
    if (!$complete) { throw 'Incomplete review. See the results above.' }
    return
}
if (!$IsWindows) { throw 'Run on Windows with desktop Word.' }
$base = (Resolve-Path -LiteralPath $Base).Path
$repo = (Resolve-Path -LiteralPath "$PSScriptRoot/../..").Path
if ($base.StartsWith('\\') -or $base -eq $repo -or $base.StartsWith("$repo\",[StringComparison]::OrdinalIgnoreCase)) {
    throw 'Choose approved local storage outside Git.'
}
$kit = Join-Path $repo tools/windows
$rt = Join-Path $kit RoundTrip.exe
$run = [guid]::NewGuid().ToString('N')
$root = (New-Item -ItemType Directory -Path "$base/run-$run").FullName
$logs = [IO.Directory]::CreateDirectory("$root/review").FullName
$private = [IO.Directory]::CreateDirectory("$root/local").FullName
Write-Host "Results in $root"
$priorEnv = @{}
foreach ($key in 'TEMP','TMP','PANDOC','ROUNDTRIP_STYLES','ROUNDTRIP_BRANDING') {
    $priorEnv[$key] = [Environment]::GetEnvironmentVariable($key)
}
$case = 'control'
$primaryFailure = $null
$build = '0'*64  # unavailable until the package check reads the executable
try {
    Invoke-TemplateTest '01-package' {
        $script:build = (Get-FileHash -LiteralPath $rt).Hash
        $record.cliSha256 = $script:build
        $env:TEMP = $env:TMP = [IO.Directory]::CreateDirectory("$private/temp").FullName
        $env:PANDOC = "$private/pandoc-3.13/pandoc.exe"
        $env:ROUNDTRIP_STYLES = $env:ROUNDTRIP_BRANDING = $null
        foreach ($line in Get-Content -LiteralPath "$kit/SHA256SUMS") {
            $expected,$name = $line -split '  ',2
            if ((Get-FileHash -LiteralPath "$kit/$name").Hash -ne $expected) { throw "Mismatch $name" }
        }
        Expand-Archive -LiteralPath "$kit/pandoc-3.13-windows-x86_64.zip" -DestinationPath $private
        $version = & $env:PANDOC --version
        if ($LASTEXITCODE -ne 0 -or $version[0] -ne 'pandoc 3.13') { throw 'Pandoc version check failed' }
        $version
    }
    Invoke-TemplateCli '02-help' @('--help')
    Invoke-TemplateCli '03-export' @('export',"$repo/fixtures/modular/Handbook.docx","$private/sample",'--split','2')
    Invoke-TemplateCli '04-check' @('check',"$private/sample",'-Final')
    Invoke-TemplateCli '05-import' @('import',"$private/sample","$private/sample.docx",'-Final')
    Invoke-TemplateCli '06-refusal' -RefusalOutput "$private/rejected.docx"

    foreach ($case in 'A','B') {
        $src = "$base/$case/source.docx"
        $map = "$base/$case/styles.json"
        $d = "$private/$case"
        $inputState = @{}
        try {
            Invoke-TemplateTest '01-input' {
                $env:ROUNDTRIP_STYLES = $null
                [void][IO.Directory]::CreateDirectory($d)
                if (Test-Path -LiteralPath $map) { $env:ROUNDTRIP_STYLES = $map }
                $inputState.hash = (Get-FileHash -LiteralPath $src).Hash
                if ($case -eq 'B' -and (Test-Path -LiteralPath "$base/A/source.docx") -and
                    $inputState.hash -eq (Get-FileHash -LiteralPath "$base/A/source.docx").Hash) {
                    throw 'A and B are identical'
                }
            }
            Invoke-TemplateCli '02-lint' @('lint',$src,'--report',"$d/lint.json")
            Confirm-TemplateReview '03-findings' "Reviewed $d/lint.json and resolved all concerns?"
            try {
                Invoke-TemplateCli '04-single' @('export',$src,"$d/single0")
                foreach ($n in 1,2) {
                    $prior = "$d/single$($n-1)"
                    $doc = "$d/cycle$n.docx"
                    Invoke-TemplateCli "05-cycle$n-check" @('check',$prior,"$prior/body.md")
                    Invoke-TemplateCli "05-cycle$n-import" @('import',$prior,$doc)
                    Confirm-WordCopy "05-cycle$n" $doc
                    Invoke-TemplateCli "05-cycle$n-export" @('export',$doc,"$d/single$n")
                    if ($n -eq 1) {
                        Invoke-TemplateTest '06-first-diff' { Compare-ReviewFiles "$d/single0" "$d/single1" -Single }
                        Confirm-TemplateReview '06-first-review' "Compare source, single0 and single1. Reviewed $private/$case-06-first-diff.log and explained all changes?"
                    }
                }
                Invoke-TemplateTest '06-stability' {
                    $delta = Compare-ReviewFiles "$d/single1" "$d/single2" -Single
                    if ($delta) { $delta; throw 'Single-file cycles differ' }
                }
            } catch {
                Write-Warning 'Single-file acceptance incomplete. Continuing independent split tests.'
            }
            foreach ($mode in 'normalize','restructure') {
                Invoke-TemplateCli "07-$mode" @('export',$src,"$d/$mode",'--split','2')
            }
            Invoke-TemplateTest '08-repeatability' {
                $delta = Compare-ReviewFiles "$d/normalize" "$d/restructure"
                if ($delta) { $delta; throw 'Repeated exports differ' }
            }
            foreach ($mode in 'normalize','restructure') {
                $project = "$d/$mode"
                if ($mode -eq 'restructure') {
                    Confirm-TemplateReview '09-edits' "Set restructure, promote a chapter child to root and change a mapped value in $project/document.md. Saved and recorded edits?"
                }
                Invoke-TemplateCli "10-$mode-check" @('check',$project,'--report',"$d/$mode-check.json",'-Final')
                Confirm-TemplateReview "11-$mode-settings" "Verified $project settings, report, outline, links and media?"
                $doc = "$d/$mode.docx"
                Invoke-TemplateCli "12-$mode-import" @('import',$project,$doc,'--report',"$d/$mode-import.json",'-Final')
                Confirm-WordCopy "13-$mode" $doc
                Invoke-TemplateCli "14-$mode-fresh" @('export',$doc,"$d/$mode-fresh",'--split','2')
                Invoke-TemplateTest "15-$mode-diff" { Compare-ReviewFiles $project "$d/$mode-fresh" }
                Confirm-TemplateReview "16-$mode-review" "Reviewed $private/$case-15-$mode-diff.log and compared fresh content. Every difference explained?"
            }
        } catch {
            Write-Warning "Remaining dependent tests for $case skipped."
        } finally {
            if ($inputState.hash) {
                Invoke-TemplateTest '17-source-integrity' {
                    if ((Get-FileHash -LiteralPath $src).Hash -ne $inputState.hash) { throw 'Input changed. Stop and investigate.' }
                }
            }
        }
    }
} catch {
    $primaryFailure = $_
    throw
} finally {
    foreach ($key in $priorEnv.Keys) { [Environment]::SetEnvironmentVariable($key,$priorEnv[$key]) }
    $complete = Complete-ReviewRun $root $primaryFailure
    if ($null -ne $complete) {
        try { & "$PSScriptRoot/Show-WorkPCResults.ps1" -Run $root | Out-Host }
        catch { Write-Warning 'Could not display results. Inspect review-summary.json locally.' -WarningAction Continue }
    }
}
if (!$complete) { throw 'Review incomplete. See the results above and review-summary.json.' }
Write-Host 'All required checks passed.'
