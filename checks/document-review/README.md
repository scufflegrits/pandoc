# Test one Word document on your work PC

Use this guide for a first look at `C:\tmp\pandoc\sip.docx`. You need only
one document. **Run sections 1 and 2 without a style map, then stop.**
This first run shows what RoundTrip detects with its default settings.
Review the findings before editing the source, adding mappings or converting.
The [two-template acceptance run](../work-pc/work-pc-test-plan.md) is separate.

## How to reply

Use the IDs below. Answer questions with **yes/no** and checks with **pass/fail**.
Use **N/A** for an absent feature and **blocked** when you cannot run a check.
Omit anything you haven't attempted. For example:

~~~text
1a. yes
1b. pass
1c. no
2a. pass
2b. yes
2c. no — DOCX118
2d. yes
2e. yes
~~~

Keep the document, reports, logs, maps and completed notes on the authorized
work PC outside Git. Share only permitted results such as IDs, counts and
diagnostic codes. Keep this checkout copy blank.

## 1. Prepare a private working copy

Use an approved folder outside the checkout. Close the document in Word.
Open a fresh PowerShell 7.4+ window at the repository root. Run the blocks
in order in that same window. Stop on errors or unexpected security prompts.
For another document, change only `$src`. Each attempt gets its own folder.

### What happens when you run this block

This step prepares the tools and a working copy. It leaves your original
Word document unchanged. Linting starts in section 2.

1. Git updates the current checkout if it can do so without a merge.
2. PowerShell records a fingerprint of the original file for comparison
   in section 6. It also checks the packaged tools against `SHA256SUMS`
   and stops if a file is missing or its fingerprint differs.
3. The [setup script](New-ReviewWorkspace.ps1) extracts Pandoc once under
   `review\tools` beside the source. On every run it verifies the executable
   against the packaged ZIP before use. Stop on a mismatch and investigate
   the cache. No system-wide installation is required.
4. Each attempt gets a new folder under `review\sip`. Its name uses local
   date and time plus a short random suffix so two runs in the same second
   stay separate. It contains a verified copy named `source.docx` and a
   private `run.json` with the start time, Git commit and SHA-256 fingerprints
   of the source, RoundTrip and Pandoc.
5. This window and programs started from it use the run folder for temporary
   files. Setup clears previous RoundTrip style and branding settings.

**What you should see** is Pandoc version 3.13 followed by the new folder
path. Keep this window open. If setup already succeeded without a style map
and the window is still open, go directly to section 2. If you closed the
window, repeat section 1. Previous results remain on disk.

~~~powershell
$ErrorActionPreference = 'Stop'
git pull --ff-only
if ($LASTEXITCODE -ne 0) { throw 'Git pull failed' }
$src = 'C:\tmp\pandoc\sip.docx'
$run = .\checks\document-review\New-ReviewWorkspace.ps1 -Source $src
$work = $run.Work
$copy = $run.Copy
$originalHash = $run.OriginalHash
$rt = $run.RoundTrip
$env:TEMP = $env:TMP = $work
Remove-Item Env:ROUNDTRIP_STYLES,Env:ROUNDTRIP_BRANDING -ErrorAction SilentlyContinue
$env:PANDOC = $run.Pandoc
& $env:PANDOC --version
if ($LASTEXITCODE -ne 0) { throw 'Pandoc failed' }
$work
~~~

For the first run, the setup block above clears any previous style map.
Leave it unset. You can go straight to section 2 after these checks.

- **1a.** Is the working copy outside Git with the original saved separately?
- **1b.** Package checksums passed and Pandoc reported 3.13.
- **1c.** Did you load a style map? Answer **no** on the first run.

## 2. Run the linter and pause

~~~powershell
& $rt lint $copy --report "$work\issues.html" --report "$work\issues.json" --annotate "$work\annotated.docx"
$lintCode = $LASTEXITCODE
"Lint exit code = $lintCode"
if (Test-Path "$work\issues.html") { Invoke-Item "$work\issues.html" }
if (Test-Path "$work\annotated.docx") { Invoke-Item "$work\annotated.docx" }
~~~

Start with **Findings by code** at the top of the HTML report. Errors come
first, followed by warnings and informational findings. Within each group,
the most frequent codes appear first. Select a code to show only that code
and severity. **All** clears the filters. Table counts always cover the
entire document. You can also search by heading or code. Use **Review → Next Comment**
in the annotated Word copy. Informational findings appear only in reports.
The JSON file is for local diagnosis. Use [the code reference](../../docs/linter-reference.md)
to distinguish authoring issues, mapping issues and converter limitations.

- **2a.** The scan completed and produced HTML and JSON reports.
- **2b.** Did the annotated copy open with comments at the expected locations? Use N/A if no comments were expected.
- **2c.** Did lint return 0? If no, include the exit code and permitted finding codes.
- **2d.** Were there warnings? If yes, list permitted codes or counts.
- **2e.** Could you locate the reported issues in the source? Use N/A for a clean scan.

**Stop here on the first run, even if lint returns 0.** Reply with 1a–2e
and any permitted codes or counts. Keep the original and first reports
unchanged so we can tell which findings need an author correction, a style
map or further investigation.

- **Exit 0** — Review any warnings. After reviewing the results, continue
  to section 3 if no changes are needed.
- **Exit 1** — Investigate likely blockers before conversion.
- **Exit 2** — Investigate the command failure before retrying.

If the review identifies missing mappings, follow the
[optional retry with a style map](#optional-retry-with-a-style-map).
Otherwise, you can continue without a map once the checks pass.

Close the annotated file. Always export from `$copy`, never the annotated file.

### Get counts from an existing report

You can review an older run without repeating lint. Set `$lintPath` to
the saved lint JSON for the document you want to investigate. In the
current session use the first line below. For an earlier run replace that
line with the full path to its `issues.json`. Use the prepared copy's lint
report when investigating what remains after preparation.

~~~powershell
$lintPath = Join-Path $work 'issues.json'
$report = Get-Content -LiteralPath $lintPath -Raw -ErrorAction Stop | ConvertFrom-Json -Depth 100
if ($null -eq $report.findings) { throw 'Choose a lint JSON report.' }
if ($null -ne $report.countsByCode) {
    $report.countsByCode | Format-Table severity, code, count -AutoSize
} else {
    $report.findings | Group-Object severity, code |
        Sort-Object Count -Descending | Format-Table Count, Name -AutoSize
}
~~~

For **2c** and **2d**, share only permitted severity, code and count values.
Keep detailed reports private.

## 3. Convert Word to a single Markdown file

~~~powershell
if ($lintCode -ne 0) { throw 'Resolve the lint result first' }
& $rt export $copy "$work\single"
if ($LASTEXITCODE -ne 0) { throw 'Single export failed' }
notepad "$work\single\export-report.md"
notepad "$work\single\body.md"
~~~

- **3a.** Export completed and both files opened.
- **3b.** Headings, instructions, tables, captions and image references appear in the expected order.
- **3c.** The report accounts for conversions and limitations. No unexplained content loss.
- **3d.** Does the text reflect the intended accepted edits? Comments are omitted. The private snapshot retains the original review history.

## 4. Rebuild and inspect the Word document

Leave Markdown unchanged for this first comparison.

~~~powershell
& $rt check "$work\single" "$work\single\body.md"
if ($LASTEXITCODE -ne 0) { throw 'Single check failed' }
& $rt import "$work\single" "$work\rebuilt.docx"
if ($LASTEXITCODE -ne 0) { throw 'Single import failed' }
Invoke-Item "$work\rebuilt.docx"
~~~

Compare with `source.docx` side by side. In the **rebuilt copy only**, press
**Ctrl+A**, then **F9**. Choose **Update entire table** if prompted. Repeat
after repagination if needed. Save, close and reopen the rebuilt copy.

- **4a.** Check and import passed. Word opened without repair prompts.
- **4b.** Cover, identifiers, markings, headers, footers and page numbers are correct.
- **4c.** Contents, figure and table lists, cross-references and appendix entries refresh correctly.
- **4d.** Images, table borders, column widths, repeated headers and instruction order are correct.
- **4e.** Body and appendix captions use the intended paragraph styles. Check the Home tab even if the numbers look right.
- **4f.** Accepted text is intact, comments and revisions are gone and Track Changes is off.
- **4g.** Would you accept the reconstructed layout?

For more detail, use the [16-point visual checklist](../work-pc/work-pc-test-plan.md#phase-5b8-visual-checklist).
Prefix those answers with **V** to distinguish them, for example `V10. fail`.

## 5. Test modular Markdown in Normalize mode

Once the single-file review passes, split at heading depth two. Inspect
`document.md` and its linked files without editing them. Some documents
need additional template mappings or lack the supported modular structure.
Record a failed final check instead of changing the project to force a pass.

~~~powershell
& $rt export $copy "$work\modular" --split 2
if ($LASTEXITCODE -ne 0) { throw 'Split export failed' }
notepad "$work\modular\document.md"
& $rt check "$work\modular" --report "$work\check.json" -Final
if ($LASTEXITCODE -ne 0) { throw 'Modular check failed' }
& $rt import "$work\modular" "$work\normalized.docx" --report "$work\import.json" -Final
if ($LASTEXITCODE -ne 0) { throw 'Modular import failed' }
Invoke-Item "$work\normalized.docx"
~~~

- **5a.** Split export produced an outline with the intended sections and order.
- **5b.** Final check passed and wrote `check.json`.
- **5c.** Final import passed and wrote `import.json` and `normalized.docx`.
- **5d.** After repeating the Word review from section 4, does Normalize preserve the intended content and order? Reference any failures as `5d. no — 4e`.

## 6. Finish the review

Even if you stopped early, run this in the same window once setup succeeded.

~~~powershell
(Get-FileHash -LiteralPath $src).Hash -eq $originalHash
Invoke-Item $work
~~~

- **6a.** Did the hash comparison return True, confirming the original is unchanged?
- **6b.** Did you identify anything that needs a style map or a converter change?

Close the PowerShell window to discard the session settings. Keep results
private. A complete run includes these files, with additional snapshots,
reports and media as applicable.

~~~text
C:\tmp\pandoc\
├── sip.docx
└── review\
    ├── tools\pandoc-3.13\pandoc.exe
    └── sip\
        ├── 20261223-091500-19ad237b\
        └── 20261223-103000-c4d19a21\
            ├── run.json
            ├── source.docx
            ├── issues.html
            ├── issues.json
            ├── annotated.docx
            ├── single\
            │   ├── body.md
            │   └── export-report.md
            ├── rebuilt.docx
            ├── modular\
            │   ├── document.md
            │   └── chapters\
            ├── check.json
            ├── import.json
            └── normalized.docx
~~~

## Repeat after an update

1. Keep a known-good run. Save the checklist answers, Word version and
   any approved map privately with that run. Record whether the map was used.
2. Start at section 1 in a new window with the same original and settings.
   Compare the two `run.json` files. Confirm the source fingerprints match
   and note which tools changed. The commit identifies the checkout.
   The RoundTrip fingerprint tells you whether the executable changed.
3. Repeat the same checks and compare results by ID. Review new lint codes,
   Markdown differences and changed Word layout. Record unexpected changes
   even if both commands succeeded. For example, `4e. pass → fail`.
4. To test the setup itself with the bundled sample, run the following from
   the checkout. It creates two temporary runs, checks reuse and preservation,
   then verifies rejection of a damaged test cache. It removes only its own
   temporary test area.

~~~powershell
.\checks\document-review\Test-ReviewWorkspace.ps1
~~~

## Optional retry with a style map

Use this only after reviewing the first run and obtaining an approved
[style map](../../docs/architecture/template-profiles.md) for the document.

1. Repeat section 1 in a fresh PowerShell window using the same source.
   Keep the first run folder for comparison.
2. Copy the approved map into the new folder printed by section 1 as
   `styles.json`. Check both caption IDs against your template before using
   the [example](../work-pc/captions.example.json).
3. Run the following command in that window **before** repeating section 2.

~~~powershell
$env:ROUNDTRIP_STYLES = (Resolve-Path "$work\styles.json").Path
~~~

Record **1c. yes** for this retry. Compare the new lint findings with the
first run. Keep the map active in the same window for any conversion steps.

## Optional cleanup

Normal runs never delete previous results. Keep your baseline and anything
needed for investigation. Follow local retention rules. Earlier folders
named `sip-review-<run-id>` stay in their original locations.

After closing Word and the review window, use a fresh PowerShell window.
This example lists SIP runs and previews removal of **one** selected run.
Adjust the parent folder for another document. Enter only the exact folder
name from the list. The preview leaves everything intact.

~~~powershell
$ErrorActionPreference = 'Stop'
$parent = 'C:\tmp\pandoc\review\sip'
Get-ChildItem -LiteralPath $parent -Directory | Select-Object Name, LastWriteTime
$id = Read-Host 'Run folder name to preview'
if ($id -notmatch '^[0-9]{8}-[0-9]{6}-[a-f0-9]{8}$') { throw 'Invalid run name' }
$target = Join-Path $parent $id
if (!(Test-Path -LiteralPath "$target\run.json" -PathType Leaf)) { throw 'Missing run record' }
Remove-Item -LiteralPath $target -Recurse -WhatIf
~~~

Check the full path in the preview. If you decide to permanently remove
that run, repeat only the final line with `-Confirm` in place of `-WhatIf`.
Keep the shared tools folder and the original document.

## Future option

A proposed `Invoke-DocumentReview.ps1` could prepare this workspace, collect
logs, run lint and ask whether to continue. No such script ships today.
Use the PowerShell blocks above.
