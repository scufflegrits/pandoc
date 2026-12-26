# Windows review

See the [testing strategy](testing-strategy.md) for when to run these checks
and which results to record.

The Windows x64 pilot checks unsigned execution and two Word round trips for each of two originals. The private kit includes self-contained .NET executables, Pandoc 3.13, Lua, a local style map, the review script and checksums. The repository contains the [runner source](../checks/Invoke-WindowsReview.ps1). The runner expects the other kit files beside it.

## Before starting

On the Mac and lab VM, use only synthetic files. The refreshed lab kit
includes two synthetic probes. Its style map matches those probes only.
For a real template review, prepare a separate kit on the work PC with
the matching local style map and updated checksums. Keep real files,
extracted parts, reports and that kit on the work PC.

Use PowerShell 7.4 or later and desktop Word. Extract the whole kit into a private local folder. Use trusted disposable DOCX copies. The runner writes snapshots, media, document text and logs to disk. Keep the entire review folder private. The converter lacks a complete preflight for untrusted files.

Open PowerShell in the extracted folder and run the launch check.

```powershell
.\Invoke-WindowsReview.ps1
```

This checks the listed file hashes, runs WindowsCheck and prints the bundled Pandoc version. If execution is blocked, record the exact message and stop. A successful launch still leaves Word conversion to check.

## Inspect the source documents

After the launch check, use the [source linter](../src/RoundTrip/Lint/README.md) on each trusted copy. Review errors and warnings before running the conversion cycles. The runner does not invoke lint automatically.

## Review both documents

Use two distinct input paths. The optional output directory must be new. Without `-Output`, the runner creates a timestamped folder in the current directory.

```powershell
.\Invoke-WindowsReview.ps1 -First .\probe1.docx -Second .\probe2.docx -Output .\Review01
```

The script exports each source, checks and imports the Markdown, then pauses. Repeat the following steps for both cycles of each document.

1. Open the generated DOCX named by the runner. Record any repair or external-content prompt and stop that document's review if one appears.
2. Press Ctrl+A, then F9. Choose **Update entire table** when prompted. Check page numbers after Word repaginates. Repeat if references or lists remain stale. Record the actual count and prompts.
3. Compare cover, approvals, contents, headers, footers, caption lists and body styles with the original. Check table and figure sequences independently, links to moved items, each landscape boundary and the first page of each appendix. Inspect footer fields separately.
4. Save and close the generated copy. Enter observations at the prompt. Type `yes` only after the visual checks pass. An unchanged file hash stops that review.

## Interpret the results

Read `results.txt`, then each export's `export-report.md` and any `warnings.txt`. The runner uses draft mode. Investigate warnings even when both cycles finish. A failed review is recorded separately for each template. Use a fresh output folder on retry.

The runner compares exports 1 and 2 after masking the snapshot hash in locked markers. Marker type and ordinal still count. It also checks the original file hash after successful cycles. Matching Markdown cannot prove that formatting, media bytes, fields or package parts survived. Record any visible discrepancy and the affected cycle. Share only a sanitized summary outside the private workspace.

Synthetic documents passed two Word cycles per style profile on the Windows lab VM. Original-template and work-PC acceptance remain pending. On Mac, Word fields were updated individually in reverse order. Those passes do not establish a Windows F9 count.

## Modular release checklist

### Cover and appendix decisions

Use disposable copies. Record each result separately, including unsupported
cases. A shared marking in a test file cannot establish support for
independent values.

1. Use different body header, body footer, cover header and cover footer
   values. Check each after a second Word save and export. Preserve the
   separate designation block.
2. Introduce a mismatched header identifier and revision. Check that lint
   reports the discrepancy and that every rebuilt header matches the cover.
3. Reproduce Sample B’s mismatch with a synthetic heading under Appendix A.
   Correct only its style to `Heading 1 Appendix A`. Verify both exports,
   both dependent captions under A2 and the refreshed lists.

Use the [logged Phase 5B test plan](../checks/work-pc/work-pc-test-plan.md) for a complete run with one JSON record per test. The steps below are a manual reference.

Run on the authorized Windows work PC only. Keep originals, copies, template
settings, checksums, reports and generated files in approved private storage.
Use the [Windows setup](../tools/windows/README.md#run-from-a-checkout) to
verify checksums and set `PANDOC`. Complete the two single-file cycles above.
Then repeat the following for each template using a fresh local directory
outside Git. Start in `tools\windows` and adjust the example path. Run one
command at a time and stop on a nonzero exit code.

~~~powershell
$rt = (Resolve-Path .\RoundTrip.exe).Path
Set-Location C:\PrivateReview\TemplateA
& $rt lint .\source.docx --report .\issues.html
& $rt export .\source.docx .\first --split 2
& $rt export .\source.docx .\repeat --split 2
~~~

Resolve lint errors before exporting. Read both export reports and inspect
the settings in `first\document.md`. If the cover lacks the
[Handbook mappings](../src/RoundTrip/README.md#mapped-cover-values),
record the incompatibility and stop that case. A style map alone does
not configure the cover. Never invent metadata or edit the source map to
get a passing result.

Compare the two exports. Expect no output from `Compare-Object`.

~~~powershell
function Get-AuthoredFiles([string]$Folder) {
    $root = (Resolve-Path -LiteralPath $Folder).Path
    Get-ChildItem -LiteralPath $root -File -Recurse -Force | ForEach-Object {
        $path = [IO.Path]::GetRelativePath($root, $_.FullName).Replace('\','/')
        if ($path -eq 'document.md' -or $path -match '^(chapters|appendices|media)/') {
            "$path $((Get-FileHash -LiteralPath $_.FullName).Hash)"
        }
    }
}
Compare-Object (Get-AuthoredFiles .\first) (Get-AuthoredFiles .\repeat) -CaseSensitive
~~~

1. **Normalize** — Leave `first` unchanged. Run the following commands.

~~~powershell
& $rt check .\first -Final
& $rt import .\first .\normalized.docx --report .\normalized.json -Final
~~~

2. **Restructure** — In `repeat\document.md`, change the mode to
   `restructure`, promote a subsection and change a mapped value. Record
   expected changes locally. Check affected links and any required
   [logo](../src/RoundTrip/README.md#replace-the-corporate-logo).

~~~powershell
& $rt check .\repeat -Final
& $rt import .\repeat .\edited.docx --report .\edited.json -Final
~~~

3. Review both reports. Open each output in Word and follow the field and
   visual checks above. Save and close the reviewed copies. Export each
   again to a fresh directory.

~~~powershell
& $rt export .\normalized.docx .\normalized-again --split 2
& $rt export .\edited.docx .\edited-again --split 2
Compare-Object (Get-AuthoredFiles .\first) (Get-AuthoredFiles .\normalized-again) -CaseSensitive
Compare-Object (Get-AuthoredFiles .\repeat) (Get-AuthoredFiles .\edited-again) -CaseSensitive
~~~

4. Explain every difference. New exports start in normalize mode. A promoted
   child may now have its own file. Check text, image bytes, links, IDs,
   ordering, captions and metadata against the intended layout. Check the
   original remains unchanged. Any unexplained loss, incorrect field,
   repair prompt or missing acceptance check keeps release open.

Share only a sanitized result for each template. Include the two-cycle
result, repeatability, normalize, restructure, Word review and re-export
as pass, fail or blocked, plus tool versions and relevant rule codes.
Exclude paths, excerpts, screenshots, real identifiers and documents.

## Multipage instruction table regression

Use a development checkout with Python, lxml and Pandoc 3.13 on PATH.
From the repository root in PowerShell 7, use a fresh review directory.

```powershell
$work = Join-Path $env:TEMP ([guid]::NewGuid().ToString())
foreach ($test in 'uncaptioned_layout','caption_identity','instruction_guidance','appendix_captions','lint_captions','visual_styles') {
    python ".\checks\check_$test.py" --exe .\tools\windows\RoundTrip.exe
    if ($LASTEXITCODE) { throw "Failed $test" }
}
python checks/check_split_tables.py --exe .\tools\windows\RoundTrip.exe --review-dir $work
if ($LASTEXITCODE) { throw 'Instruction table tests failed' }
foreach ($mode in 'single','split') {
    .\checks\Invoke-WordFieldReview.ps1 -Source "$work\long-$mode.docx" -Output "$work\$mode-word.docx" -Passes 2 -ReviewHandbook
}
```

1. Compare each `*-word.docx.pdf` with `long.docx`. Expect steps 1 through
   80 once each. Step 41 must follow 40 without a forced page break.
2. Check that Step and Instruction repeat on each table page, the List of
   Tables contains one entry and its link goes to the procedure.
3. Export the Word-saved files into fresh folders in their respective
   modes. Rebuild with `-Final`. Expect one table and no second join.
   The [test](../checks/check_split_tables.py) also runs two rebuilds
   without desktop Word on shorter cases.

## Review history regression

Use a fresh directory in a development checkout with lxml, Pandoc and
desktop Word. The test creates synthetic comments, a resolved thread, a
reply, tracked edits and an unchanged snapshot. It deliberately tries
unsupported structure and retained review markup in both workflows.

~~~powershell
$work = Join-Path $env:TEMP ([guid]::NewGuid().ToString())
python checks/check_review_cleanup.py --exe .\tools\windows\RoundTrip.exe --review-dir $work
if ($LASTEXITCODE) { throw 'Review history test failed' }
foreach ($mode in 'single','split') {
    .\checks\Invoke-WordFieldReview.ps1 -Source "$work\$mode.docx" -Output "$work\$mode-word.docx" -Passes 2
}
~~~

Reopen the two Word saves. Expect no comments or revisions and Track
Changes off. Check Accepted10 in body text, Accepted20 in the table,
Accepted30 before the body, Accepted40 in the header, Accepted50 in the
footer and Accepted60 in a footnote. Export again in the same mode and
verify the accepted text survives. Keep Word reports private.

## Repeatable Word COM field check

Run [Invoke-WordFieldReview.ps1](../checks/Invoke-WordFieldReview.ps1) in PowerShell 7.4 or later from a signed-in Windows desktop with Word installed. For the offline kit, use the script beside RoundTrip.exe. The script is a separate check. The two-template runner still uses manual F9 for its visual review.

Use a trusted local test copy. Work from a folder containing the script and the input document, with a new output name for each run.

```powershell
.\Invoke-WordFieldReview.ps1 -Source .\review.docx -Output .\updated.docx -Passes 2
$run = Get-Content .\updated.docx.json -Raw | ConvertFrom-Json
$run.status
$run.passes | Select-Object number,pages,contents,lists
$run.passes[-1].fields | Where-Object code -Match '^REF '
$run.comments | Select-Object text,anchor
```

The script launches Word, disables macros and automatic link updates for the open operation, and opens a temporary copy. It updates unlocked main-document fields in reverse order and repaginates after each pass. The default is two passes. It saves the updated copy, checks the input hash and records the Word version, per-pass results, comments and anchors in JSON. The JSON includes document content. Treat it as private.

A status of **Updated** confirms that automation finished. Compare values with the answer key and inspect the saved file. The script does not validate every result, update all header or footer stories, or measure manual prompts. On a VM, SSH can launch a noninteractive session (session 0) where Word refuses COM access or returns no document. Run in the signed-in desktop session. No stored password or change to COM security settings is needed.

For the full pump sample, compare saved reports from both cycles against the
fixture answer key on a machine with Python 3. From the repository root, run

```sh
python3 checks/check_word_review.py first.docx.json second.docx.json
```

This compares the final pass's caption number set including duplicates and
the ordered reference values. It cannot check which title belongs to each
number, visual layout or the completeness of the contents field. Keep the
JSON private. If Word reports a COM server startup failure (`0x80080005`),
check desktop Word for a pending dialog and retry the same input with a new
output name.
Keep the failed JSON for diagnosis.

## Synthetic Handbook review

On the edited complex cover and promoted Startup outputs, run
`checks/Invoke-WordFieldReview.ps1` with separate fresh `-Output` DOCX
paths, `-Source`, `-Passes 2 -ReviewHandbook`. This optional switch
updates footer fields, selects the Maintenance and parts table bookmarks
and exports a PDF alongside each copy. Run
`python checks/check_handbook_review.py complex.docx.json promoted.docx.json`
with the actual output report paths in that order. Inspect both PDFs for
clipping, chapter numbers, cover and appendix placement and captions.
Keep copies, PDFs and JSON private.

## Optional visual comparison

Run the [side-by-side comparison](../checks/visual/README.md)
on the two DOCX files or their PDF exports to locate changes in page layout,
list entries and indentation. Check the numbered page pairs and record
any unexplained differences before accepting the rebuild. Keep all output
local. The runner does not launch this check automatically.
