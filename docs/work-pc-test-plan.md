# Phase 5B — Work PC template test plan

Use this plan for two representative filled-in DOCX files, one from each
real template. Run the same tests on A and B. Allow time for four manual
Word reviews per template. Word automation is optional and is not invoked
here. The [older kit runner](windows-review.md#review-both-documents)
covers the single-file cycles only. This plan includes those cycles.

**Release gate.** Both templates must pass the single-file cycles, two
identical split exports, an unchanged rebuild and an intentional restructure.
Any unexplained loss, repair prompt, failed test or incomplete review keeps
acceptance open. A successful command alone cannot establish visual quality.

## 1. Prepare a private workspace

Use PowerShell 7.4 or later on the authorized Windows PC. Start a fresh
session in the repository root. Use trusted disposable copies and local
storage approved for the documents, outside Git. Close the copies in Word.
Do not use the originals as test inputs. Keep the originals for comparison.

Create a folder such as `C:\PrivateReview` with two subfolders named
`A` and `B`. Put a different copy named `source.docx` inside each.
If a template requires a local style alias map, put its approved
`styles.json` beside that copy. A style map cannot define a cover profile.
Do not copy lab mappings onto real templates. Check the Word version under
**File → Account → About Word**.

Run the following blocks in order in the same window. Change the base
folder and Word version first. Use a new run for every retry. Leave
execution and security policies unchanged if the PC blocks a tool.

~~~powershell
$ErrorActionPreference = 'Stop'
$PSNativeCommandUseErrorActionPreference = $false
$base = 'C:\PrivateReview'
$wordVersion = 'REPLACE_WITH_NUMERIC_WORD_VERSION'
if (!$IsWindows -or $PSVersionTable.PSVersion -lt [version]'7.4') { throw 'Use PowerShell 7.4+ on Windows' }
if ($wordVersion -notmatch '^[0-9]+(\.[0-9]+){1,4}$') { throw 'Enter the numeric Word version' }
$kit = (Resolve-Path .\tools\windows).Path
$rt = Join-Path $kit 'RoundTrip.exe'
$run = [guid]::NewGuid().ToString('N')
$root = (New-Item -ItemType Directory -Path (Join-Path $base "run-$run")).FullName
$logs = (New-Item -ItemType Directory -Path "$root\review").FullName
$private = (New-Item -ItemType Directory -Path "$root\local").FullName
$build = (Get-FileHash -LiteralPath $rt).Hash
$env:PANDOC = "$private\pandoc-3.13\pandoc.exe"
Remove-Item Env:ROUNDTRIP_STYLES,Env:ROUNDTRIP_BRANDING -ErrorAction SilentlyContinue
Write-Host "Results in $root"
~~~

## 2. Load the test logger

Paste this block once. Each step writes a small JSON record before starting
and updates it on completion. A remaining **running** record means the
session was interrupted. Each command also writes a private console log.
Only the fixed test labels, tool versions, executable hash, random run ID,
timings, status, exit code and diagnostic counts/codes enter the review
records. Do not put names or descriptions into labels.

~~~powershell
function Invoke-TemplateTest([string]$Test, [scriptblock]$Action) {
    $id = "$case-$Test"
    $file = "$logs\$id.json"
    if (Test-Path -LiteralPath $file) { throw 'Start a new run before retrying' }
    $record = [ordered]@{
        schema = 1; run = $run; template = $case; test = $Test
        utc = [datetime]::UtcNow.ToString('o'); status = 'running'
        cliSha256 = $build; powershell = $PSVersionTable.PSVersion.ToString()
        windows = [Environment]::OSVersion.Version.ToString()
        word = $wordVersion; expectedPandoc = '3.13'
        exitCode = $null; elapsedMs = $null; codes = @(); warnings = 0; errors = 0
    }
    $record | ConvertTo-Json | Set-Content -LiteralPath $file -Encoding utf8
    $timer = [Diagnostics.Stopwatch]::StartNew()
    try {
        Write-Host "Starting $id"
        & $Action *> "$private\$id.log"
        $record.status = 'pass'
    } catch {
        $_ | Out-String | Add-Content -LiteralPath "$private\$id.log"
        if ($record.status -ne 'blocked') { $record.status = 'fail' }
        throw
    } finally {
        $record.elapsedMs = $timer.ElapsedMilliseconds
        $record | ConvertTo-Json | Set-Content -LiteralPath $file -Encoding utf8
        Write-Host "$id $($record.status)"
    }
}

function Invoke-TemplateCli([string]$Test, [string[]]$Arguments) {
    Invoke-TemplateTest $Test {
        & $rt @Arguments
        $record.exitCode = $LASTEXITCODE
        $index = [array]::IndexOf($Arguments, '--report')
        if ($index -ge 0) {
            $report = $Arguments[$index+1]
            if (Test-Path -LiteralPath $report) {
                $data = Get-Content -LiteralPath $report -Raw | ConvertFrom-Json
                $record.codes = @($data.findings | ForEach-Object { $_.code } |
                    Where-Object { $_ -cmatch '^[A-Z]{2,8}[0-9]{3}$' } | Sort-Object -Unique)
                $record.warnings = @($data.findings | Where-Object severity -eq 'warning').Count
                $record.errors = @($data.findings | Where-Object severity -eq 'error').Count
            } elseif ($record.exitCode -eq 0) { throw 'Missing report' }
        }
        if ($record.exitCode -ne 0) { throw "CLI exit $($record.exitCode)" }
    }
}

function Confirm-TemplateReview([string]$Test, [string]$Question) {
    Invoke-TemplateTest $Test {
        $answer = Read-Host "$Question [pass/fail/blocked]"
        if ($answer -eq 'fail') { throw 'Manual review failed' }
        if ($answer -ne 'pass') { $record.status = 'blocked'; throw 'Review incomplete' }
    }
}

function Get-TemplateInventory([string]$Folder, [switch]$Single) {
    $dir = (Resolve-Path -LiteralPath $Folder).Path
    Get-ChildItem -LiteralPath $dir -File -Recurse -Force | ForEach-Object {
        $path = [IO.Path]::GetRelativePath($dir, $_.FullName).Replace('\','/')
        if ($Single -and $path -eq 'body.md') {
            $body = Get-Content -LiteralPath $_.FullName -Raw
            $body = $body -creplace '(<!-- locked:[a-z]+-)[A-F0-9]{16}-', '$1'
            $bytes = [Text.Encoding]::UTF8.GetBytes($body)
            "$path $([Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($bytes)))"
        } elseif ($path -match '^(document\.md$|chapters/|appendices/|media/)') {
            "$path $((Get-FileHash -LiteralPath $_.FullName).Hash)"
        }
    }
}

function Confirm-WordCopy([string]$Test, [string]$Doc) {
    $before = (Get-FileHash -LiteralPath $Doc).Hash
    Confirm-TemplateReview "$Test-visual" "Open $Doc in Word. Complete the Word checklist, save and close. All correct?"
    Invoke-TemplateTest "$Test-save" {
        if ((Get-FileHash -LiteralPath $Doc).Hash -eq $before) { throw 'No Word save detected' }
    }
}
~~~

## 3. Verify the package before using real files

This checks the published distribution, the exact Pandoc version and a
known-good [synthetic Handbook](../fixtures/modular/Handbook.docx).
If this block fails, stop and resolve the environment first. Skip to
section 6 for the records. The control tests modular conversion. Running
the separate source linter on this fixture also produces DOCX014 because
two headings share the title “Safety checks”. The modular project gives
them distinct IDs. Keep any such findings on real inputs for review.
Failures before the logger loads are setup
issues. Record the failing setup step locally.

~~~powershell
$case = 'control'
Invoke-TemplateTest '01-package' {
    foreach ($line in Get-Content -LiteralPath "$kit\SHA256SUMS") {
        $expected,$name = $line -split '  ',2
        if ((Get-FileHash -LiteralPath "$kit\$name").Hash -ne $expected) { throw "Mismatch $name" }
    }
    Expand-Archive -LiteralPath "$kit\pandoc-3.13-windows-x86_64.zip" -DestinationPath $private
    $version = & $env:PANDOC --version
    if ($LASTEXITCODE -ne 0 -or $version[0] -ne 'pandoc 3.13') { throw 'Pandoc version check failed' }
    $version
}
Invoke-TemplateCli '02-help' @('--help')
$sample = (Resolve-Path .\fixtures\modular\Handbook.docx).Path
Invoke-TemplateCli '03-export' @('export',$sample,"$private\sample",'--split','2')
Invoke-TemplateCli '04-check' @('check',"$private\sample",'-Final')
Invoke-TemplateCli '05-import' @('import',"$private\sample","$private\sample.docx",'-Final')
~~~

## 4. Read the review criteria before starting

At each prompt enter **pass**, **fail** or **blocked**. Choose blocked if
a check cannot be completed. Keep detailed notes and F9 counts in
`local` only. The script stops dependent tests for that template and
continues with the other. Missing tests are unrun, never passes.

- **Lint** — Open the local JSON and console log. Review each warning in
  Word, including tracked changes. Correct errors in a new copy and restart.
- **Word checklist** — Open the indicated output in desktop Word. Stop on
  repair, external-content or unexpected permission prompts. Press Ctrl+A,
  F9 and update entire tables. Repeat after repagination. Check the TOC,
  figure and table lists, captions, cross-reference destinations, headers
  and footer fields separately. Inspect cover values, logo, CAGE code if
  present, page breaks, landscape sections, styles, tables, graphics and
  appendices against the intended version. Save and close the copy.
- **Split export** — Review the export report, settings, module links and
  images. Only the tagged [Handbook cover](../src/RoundTrip/README.md#mapped-cover-values)
  is recognized automatically. Missing required mappings block final output.
  Keep the failure and diagnostic codes. Never edit the map to force a pass.
- **Restructure** — In the separate edit project, change `mode: normalize`
  to `mode: restructure`, outdent one suitable subsection by two spaces
  and edit a mapped value such as revision. Save the outline. Record the
  intended number, reference and cover changes locally. Leave IDs intact.
- **Fresh exports** — Read the local differences log and compare actual
  text and media against the intended project. Inspect both import reports.
  A fresh export resets the mode. Promotion may create new child files.
  Snapshot-specific marker hashes can change. Explain every difference.
  Block acceptance for unexplained losses even if the CLI succeeded.

## 5. Run both templates

Paste this whole block. The loop uses absolute paths, including for names
with spaces. For each template it runs two single-file Word cycles, then
independent normalize and restructure projects. It always checks the
input hash after a completed or failed sequence. Do not close the shell
before collecting logs.

~~~powershell
foreach ($case in 'A','B') {
    $src = "$base\$case\source.docx"
    $map = "$base\$case\styles.json"
    $d = (New-Item -ItemType Directory -Path "$private\$case").FullName
    $original = $null
    try {
        Remove-Item Env:ROUNDTRIP_STYLES -ErrorAction SilentlyContinue
        if (Test-Path -LiteralPath $map) { $env:ROUNDTRIP_STYLES = $map }
        Invoke-TemplateTest '01-input' {
            if (!(Test-Path -LiteralPath $src -PathType Leaf)) { throw 'Missing input' }
            if ($case -eq 'B' -and (Test-Path -LiteralPath "$base\A\source.docx") -and
                (Get-FileHash -LiteralPath $src).Hash -eq (Get-FileHash -LiteralPath "$base\A\source.docx").Hash) {
                throw 'A and B are identical'
            }
        }
        $original = (Get-FileHash -LiteralPath $src).Hash
        Invoke-TemplateCli '02-lint' @('lint',$src,'--report',"$d\lint.json")
        Confirm-TemplateReview '03-findings' "Reviewed $d\lint.json and resolved all concerns?"
        Invoke-TemplateCli '04-single' @('export',$src,"$d\single0")
        foreach ($n in 1,2) {
            $prior = "$d\single$($n-1)"
            $doc = "$d\cycle$n.docx"
            Invoke-TemplateCli "05-cycle$n-check" @('check',$prior,"$prior\body.md")
            Invoke-TemplateCli "05-cycle$n-import" @('import',$prior,$doc)
            Confirm-WordCopy "05-cycle$n" $doc
            Invoke-TemplateCli "05-cycle$n-export" @('export',$doc,"$d\single$n")
        }
        Invoke-TemplateTest '06-stability' {
            $delta = Compare-Object (Get-TemplateInventory "$d\single1" -Single) (Get-TemplateInventory "$d\single2" -Single) -CaseSensitive
            if ($delta) { $delta; throw 'Single-file cycles differ. Inspect locally.' }
        }
        foreach ($mode in 'normalize','restructure') {
            Invoke-TemplateCli "07-$mode" @('export',$src,"$d\$mode",'--split','2')
        }
        Invoke-TemplateTest '08-repeatability' {
            $delta = Compare-Object (Get-TemplateInventory "$d\normalize") (Get-TemplateInventory "$d\restructure") -CaseSensitive
            if ($delta) { $delta; throw 'Repeated exports differ' }
        }
        foreach ($mode in 'normalize','restructure') {
            $project = "$d\$mode"
            if ($mode -eq 'restructure') {
                Confirm-TemplateReview '09-edits' "Made and recorded the planned edits to $project\document.md?"
            }
            Invoke-TemplateCli "10-$mode-check" @('check',$project,'--report',"$d\$mode-check.json",'-Final')
            Confirm-TemplateReview "11-$mode-settings" "Verified $project settings, report, outline, links and media?"
            $doc = "$d\$mode.docx"
            Invoke-TemplateCli "12-$mode-import" @('import',$project,$doc,'--report',"$d\$mode-import.json",'-Final')
            Confirm-WordCopy "13-$mode" $doc
            Invoke-TemplateCli "14-$mode-fresh" @('export',$doc,"$d\$mode-fresh",'--split','2')
            Invoke-TemplateTest "15-$mode-diff" {
                Compare-Object (Get-TemplateInventory $project) (Get-TemplateInventory "$d\$mode-fresh") -CaseSensitive
            }
            Confirm-TemplateReview "16-$mode-review" "Reviewed $private\$case-15-$mode-diff.log and compared fresh content. Every difference explained?"
        }
    } catch {
        Write-Warning "Stopped $case. Read the last local log in $private."
    } finally {
        if ($original) {
            Invoke-TemplateTest '17-source-integrity' {
                if ((Get-FileHash -LiteralPath $src).Hash -ne $original) { throw 'Input changed. Stop and investigate.' }
            }
        }
        Remove-Item Env:ROUNDTRIP_STYLES -ErrorAction SilentlyContinue
    }
}
~~~

## 6. Collect the records even after a failure

Run this block in the same window. If the session closed, set `$root` to
the existing run folder and `$logs = Join-Path $root 'review'` first.
The combined JSON is an array with one object per attempted test.
A complete run contains **77 passing records** — five controls and
36 for each template. An integrity pass alone cannot clear a prior failure.
The numbers on the tests indicate sequence. The JSON timestamp records
actual order. Elapsed time includes your responses at manual prompts.
A zero diagnostic count only covers findings read from a JSON report.
Console-only steps require local review.
The comparison steps log that a comparison ran. The following manual
reviews decide whether differences are acceptable.

~~~powershell
$results = @(Get-ChildItem -LiteralPath $logs -Filter '*.json' -File |
    Sort-Object Name | ForEach-Object { Get-Content -LiteralPath $_.FullName -Raw | ConvertFrom-Json })
if (!$results.Count) { throw 'No test records found' }
$bundle = Join-Path $root 'review-summary.json'
ConvertTo-Json -InputObject $results -Depth 5 | Set-Content -LiteralPath $bundle -Encoding utf8
$results | Group-Object template,status | Select-Object Name,Count
foreach ($label in 'control','A','B') {
    $expected = if ($label -eq 'control') { 5 } else { 36 }
    $passed = @($results | Where-Object { $_.template -eq $label -and $_.status -eq 'pass' }).Count
    if ($passed -ne $expected) { Write-Warning "$label has $passed of $expected required passes" }
}
$results | Where-Object status -ne 'pass' | Format-Table template,test,status,exitCode,codes
Write-Host "Review locally before sharing: $bundle"
~~~

For example, `B / 10-normalize-check / fail / META001` means the second
template failed final validation because required settings were missing.
Inspect `local\B\normalize-check.json` on the work PC to identify which
ones. A matching test ID across both templates helps distinguish a shared
problem from a template-specific one.

**Share only `review-summary.json` if workplace policy permits**, after
opening it locally and checking every field. Keep the entire `local`
folder, raw CLI JSON, Word copies, style maps, paths, notes and screenshots
on the work PC. If sharing files is prohibited, provide only permitted
test IDs, statuses and rule codes. Never upload the run folder.

Ask for a review of missing tests, the first failure for each template,
differences between A and B, and the shortest targeted retest. Retain prior
runs locally. After correcting a blocker, repeat the complete plan with
fresh copies for final acceptance.
