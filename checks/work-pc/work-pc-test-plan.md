# Phase 5B — Work PC template acceptance

**Already ran the tests?** [Show the saved results](#show-the-saved-results)
without repeating any tests.

Run [Invoke-WorkPCTests.ps1](Invoke-WorkPCTests.ps1) once from a checkout.
It asks you to inspect four Word copies per template. The runner never starts
Word or automates approval. Use the [Phase 5B.8 visual checklist](#phase-5b8-visual-checklist)
at each Word prompt.

## Prepare the PC

1. Use an authorized Windows PC, PowerShell 7.4 or later and desktop Word.
   Complete the [PC check](../windows-check/pccheck.md) first. Stop if a tool
   or script is blocked. Leave security policies unchanged.
2. Create a fresh, approved local workspace outside Git, for example
   **C:\PrivateReview**. Use a local directory without links or junctions.
   Use filled-in Word documents from two different templates. Put a
   disposable copy of the longer document in A and the other in B.
   Name both copies `source.docx`. Close them in Word and keep the originals
   for comparison. The runner generates the Markdown files.
3. Add the matching local style map beside each copy only when required.
   A style map supplies aliases. It cannot define the cover profile.
   Never transfer real templates or maps to the development Mac or lab.
4. Under **Word → File → Account → About Word**, note the numeric version.
   Replace the example version and directory in the command below.

~~~text
C:\PrivateReview\
    A\source.docx
    A\styles.json       optional
    B\source.docx
    B\styles.json       optional
~~~

### Verify the optional style map

For example, if the appendix title uses Word style ID `ExampleAppendixTitle`
and its first numbered section uses `ExampleSectionA`, the matching
`styles.json` would contain the following.

```json
{
  "SupplementTitle": "ExampleAppendixTitle",
  "SupplementALevel1": "ExampleSectionA"
}
```

Use the IDs from each template. Merge entries into its existing map.
See [template profiles](../../docs/architecture/template-profiles.md)
for levels 2 through 6. After running, open `local/A/lint.json` and
`local/B/lint.json` under the run folder. Check `profileLoaded` and
`mappingCount` against the expected map size, even when lint fails.
These details stay in local output. DOCX002 means the map needs attention.

If your template has separate table and figure caption styles, merge both
entries from [captions.example.json](captions.example.json) into each
applicable `styles.json`. Keep the other entries. Check the
[style IDs](../../docs/architecture/template-profiles.md#figure-captions-and-first-paragraphs)
in each template and adjust the example values to match. A missing mapping
can leave a correctly numbered caption in the generic Caption style even
when its list entry looks right.

After Word refreshes the fields, click in a table caption and a figure
caption in the body and again in the appendix. Check the paragraph style
on the Home tab against the source. In the example these are
`Caption - Table` and `Caption - Figure`.
Compare table widths, header rules and column alignment in Word after
refresh. A zero error count alone cannot establish the correct layout.

For a styled title and a horizontal identifier table, check the
[cover mappings](../../docs/architecture/template-profiles.md#styled-covers)
before running. Compare the four exported values to Word. If marking
copies disagree, keep the original, record the difference and ask the
author to confirm the wording before retesting a corrected copy.

## Run the tests

Open PowerShell at the repository root. Keep the entire checkout together.
The runner locates the packaged CLI, Pandoc ZIP, helper scripts and sample
relative to its own location. No SDK or Python is needed.

~~~powershell
git pull --ff-only
.\checks\work-pc\Invoke-WorkPCTests.ps1 -Base 'C:\PrivateReview' -WordVersion '16.0.20625'
~~~

The console prints the private run directory. Every retry gets a new
**run-** directory with a random ID. The script verifies package checksums,
extracts Pandoc 3.13, points child processes at private TEMP and TMP folders
and restores session settings on exit. Word opened separately uses its own
temporary storage. Confirm that location is approved too.

Enter **pass**, **fail** or **blocked** at each prompt. Use blocked when a
check cannot be completed. Keep notes, F9 counts and observations inside
the run's **local** folder. Avoid free text at the prompts.

## What to check

### Approved cover and appendix decisions

1. Compare each body and cover header and footer marking with its intended
   value. Review [the four locations](../../docs/architecture/template-profiles.md#independent-page-markings).
   DOCX119 identifies conflicting copies in one group. Inspect each footer,
   including copyright text. Preserve intentional differences and record
   the source result before correcting a working copy.
2. Compare every header document number and revision with the authoritative
   cover values. Map HeaderIdentifier for the combined number and revision
   line. DOCX118 identifies stale copies. Verify every copy again after
   field refresh, including the last appendix. Keep dates separate.
3. Retain the original Sample B result. In a separate working copy, change
   the disputed last level-one example to `Heading 1 Appendix A`. Keep its
   text and title. Repeat both workflows in a fresh run and verify DOCX012
   clears, DOCX024 no longer blocks export and both A2 captions and lists
   refresh correctly.

### Review history

1. Inspect the original changes and comments. Reject unwanted edits and
   apply any suggestions you intend to keep on a working copy.
2. Compare `export-report.md` with the accepted text, including table cells,
   headers, footers and notes. Keep the snapshot private.
3. After saving each rebuilt copy, reopen it in Word. Choose **Review →
   All Markup** and show all reviewers. Check the Reviewing Pane for zero
   revisions, the Comments pane for no open or resolved threads, and
   Track Changes for Off. Check the accepted wording in every story.
   Record a failure if any review data remains.

### Multipage instructions

For DOCX112, check the table pair in `export-report.md`. Verify one
Markdown table, one heading row, all steps in order and one list entry
if captioned. In Word, select the rebuilt table to confirm it spans
the pages as one object. Verify the heading row repeats on later pages.
For DOCX113, review the separator and both tables on a working copy
before combining them. Record any changed section layout.

### Review the run

| Test | Expected result |
| --- | --- |
| Control 01–05 | Package, help, split export, final check and final import succeed on the [synthetic Handbook](../../fixtures/modular/Handbook.docx). |
| Control 06 | The runner edits a separate copy in local/refusal-project. Expect exit 1, MODE001 and no rejected.docx. The original sample project remains unchanged. |
| 01–03 | The two input files are distinct. Inspect local lint.json and the console log. Review tracked changes and every warning in Word. Use the [category and owner](../../src/RoundTrip/Lint/README.md#who-handles-a-finding) to route errors before retrying. Keep originals unchanged. |
| 04–06 | Run two single-file Word cycles. Compare the original with single0 and single1 after the first save. Explain every difference, including documented transformations. The next cycle must be stable. |
| 07–08 | Two depth-two exports of the same input have byte-identical authored Markdown and media. Both start in normalize mode. |
| 09 | Only at the edit prompt, edit the restructure project as described below. |
| 10–12 | Inspect the export report, outline, settings, references and media. Both final check and final import must confirm the intended mode. Inspect the private import report for unexpected changes. |
| 13–16 | Review, save and close each modular Word output, then compare its fresh export against the intended project. |
| 17 | Each input hash matches the starting value, including after a failed sequence when an initial hash was obtained. |

**Word checklist for every copy.** Open the indicated DOCX. Stop that
review on a repair, external-content or unexpected permission prompt.
Press Ctrl+A, then F9. Choose **Update entire table**. Repeat after
repagination if needed. Inspect the TOC, figure and table lists, captions,
cross-reference destinations, page numbering and footer fields separately.
Compare cover, logo, CAGE code when present, headers, styles, tables,
graphics, landscape sections and appendices. Save and close the output.
A changed file hash is required but cannot confirm visual quality.

**Normalize first.** Leave the normalize project untouched. Missing
[Handbook mappings](../../src/RoundTrip/README.md#mapped-cover-values)
can block final output. Record incompatibilities locally. Do not fabricate
settings or change the source inventory to pass.

**Restructure second.** At step 09 open the displayed document.md. Change
mode from normalize to restructure. Under Chapters, promote one second-level
section to a chapter by removing its two leading spaces. Keep IDs and links
intact. Change a mapped value such as revision or an independent marking and preserve quoting.
Record intended changes locally, save and close the editor. Both JSON
reports must show a move to chapter level and a changed mapped setting.
If there is no eligible subsection or mapped setting, enter blocked.

**Compare the content.** In local diff logs, the left arrow identifies
the earlier version and the right arrow the later one. Compare the actual
files behind the hashes. Single-file checks ignore snapshot-specific marker
hashes and compare linked image bytes in place, so renaming an image alone
is harmless. Split repeatability requires exact names and bytes. A fresh
Word export resets the mode and may split promoted children into new files.
Verify text, numbering, order, IDs, media and link targets against the
intended layout. A diff step records that the comparison ran. The following
manual review decides whether all differences are explained.

During manual review, apply the [accepted layout differences](../../docs/release-1.0-acceptance.md#acceptable-layout-differences).
For Figure 2-2 check both labels against the image. For Table 2-2 check
the meaning of the first and last rows even if the cells are unmerged.
Locate them by content if numbering changed. Record the difference and
decision privately. Keep failed or missing runner checks open.

## Phase 5B.8 visual checklist

Copy this section into the run’s private `local` folder before recording
results. Keep the repository copy blank. Compare each output side by side
with its source after updating fields. Use a fresh copy of the table for
each pair of outputs. The numbers below identify review items, separate
from the runner’s step numbers.

**Output** ☐ Single-file cycle 1 · ☐ Single-file cycle 2 · ☐ Normalize · ☐ Restructure

Mark one box per sample and item. In Notes, record the page or heading,
what changed and why. Use **N/A** only when a feature is absent or the
item does not apply to this output. Give the reason. If you cannot inspect
a required item, leave its boxes blank, write **Blocked** and the reason,
and enter `blocked` at the runner prompt. An unchecked item remains open.

| # | What to check in Word | A Pass | A Fail | A N/A | A Notes | B Pass | B Fail | B N/A | B Notes |
| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |
| 1 | **Cover** — Compare title, date, logo, CAGE code when present, spacing and cover tables against the intended version. | ☐ | ☐ | ☐ | | ☐ | ☐ | ☐ | |
| 2 | **Identifiers** — Match every header document number and revision to the rebuilt cover, including the last appendix. | ☐ | ☐ | ☐ | | ☐ | ☐ | ☐ | |
| 3 | **Markings** — Check cover header, cover footer, body header and body footer against their intended values. Preserve intentional differences. | ☐ | ☐ | ☐ | | ☐ | ☐ | ☐ | |
| 4 | **Headers and footers** — Check alignment, copyright, page number format and sequence across section and orientation changes. | ☐ | ☐ | ☐ | | ☐ | ☐ | ☐ | |
| 5 | **Table of Contents** — Verify heading order, levels, indentation, page numbers and link destinations after refresh. | ☐ | ☐ | ☐ | | ☐ | ☐ | ☐ | |
| 6 | **List of Figures** — Match every expected figure to one entry. Verify numbers, titles, pages and links, including appendices. | ☐ | ☐ | ☐ | | ☐ | ☐ | ☐ | |
| 7 | **List of Tables** — Match each captioned table to one entry. Check titles, numbers, pages and links, including appendices. | ☐ | ☐ | ☐ | | ☐ | ☐ | ☐ | |
| 8 | **Headings and body** — Compare heading levels, fonts, first-line indents, spacing, bullets and numbered steps. | ☐ | ☐ | ☐ | | ☐ | ☐ | ☐ | |
| 9 | **Figures** — Compare image size, position, labels and caption numbering. Click a caption and check its mapped style on Home, for example Caption - Figure. | ☐ | ☐ | ☐ | | ☐ | ☐ | ☐ | |
| 10 | **Tables** — Check cell text, widths, borders, heavy header rule, alignment and marking rows. Verify the mapped caption style, for example Caption - Table, even if numbering looks correct. | ☐ | ☐ | ☐ | | ☐ | ☐ | ☐ | |
| 11 | **Multipage instructions** — Select the table. Confirm one continuous table, repeating headings and all steps in order with no duplicates. | ☐ | ☐ | ☐ | | ☐ | ☐ | ☐ | |
| 12 | **Cross-references** — Follow section, table and figure references to their intended targets. Check displayed numbers and look for field errors. | ☐ | ☐ | ☐ | | ☐ | ☐ | ☐ | |
| 13 | **Appendices** — Verify letters, heading styles, TOC placement and both caption styles. For corrected B, confirm Heading 1 Appendix A and the refreshed A2 entries. | ☐ | ☐ | ☐ | | ☐ | ☐ | ☐ | |
| 14 | **Review history** — Save, close and reopen. Confirm accepted wording, zero revisions, no open or resolved comments and Track Changes off. | ☐ | ☐ | ☐ | | ☐ | ☐ | ☐ | |
| 15 | **Layout differences** — Explain changed page breaks or removed whitespace. Check that no text, labels or row meaning was lost. Record why each difference is acceptable or fails. | ☐ | ☐ | ☐ | | ☐ | ☐ | ☐ | |
| 16 | **Workflow** — For Normalize, confirm original content and order after agreed corrections. For Restructure, verify the promoted section, edited setting and updated references against your intended edits. | ☐ | ☐ | ☐ | | ☐ | ☐ | ☐ | |

At each prompt, report the result for the current sample and output.
Enter `fail` for a confirmed defect. Enter `pass` only after all applicable
checks pass. The runner accepts no N/A response. Keep the original results
when retesting a correction and record the new results in the new run.

## Show the saved results

The runner displays results at the end of a run. To see them again,
open PowerShell 7.4 or later in the repository root and run

~~~powershell
.\checks\work-pc\Show-WorkPCResults.ps1
~~~

This reads the saved summary in the newest run folder under
`C:\PrivateReview`, including summaries from runner 1.1.1. It does not
start Word, run conversions, open private logs or write files. Check the
printed folder to confirm you are looking at the intended run. If the latest
folder has no summary, the viewer reports that instead of showing an older run.

For a different base directory or a particular run, use one of these commands.

~~~powershell
.\checks\work-pc\Show-WorkPCResults.ps1 -Base 'D:\PrivateReview'
$run = Read-Host 'Full path to the run folder'
.\checks\work-pc\Show-WorkPCResults.ps1 -Run $run
~~~

Read the counts for the control, A and B. The viewer lists failures,
blocked reviews, interrupted or active steps and invalid records. Start
with the first issue for each group in test-plan order. Follow the local
log location and suggested next step. Missing records are counted separately
because one failed check can prevent many later checks from running.
The screen includes a local path. Keep it private.

## Results and recovery

A complete run requires **82 distinct passes** across six controls and
38 checks per template. A failed single-file cycle leaves acceptance open
and independent split tests can still run. Other dependent tests stop on
failure. A failed source integrity check stops the run. The synthetic
control checks modular conversion. Its two Safety checks headings have
different targets. A repeated title alone no longer triggers DOCX014.
For repeated headings, follow each link and check the instructions under
the destination. Identical heading text cannot prove a link is correct.

- **local/** contains private per-test console logs, reports, source
  snapshots, media, Word copies, scratch files and exports. Use the
  failing test ID printed on screen to locate its log.
- **review/** holds one structured JSON file per attempted test. A running
  record indicates interruption. Missing steps remain missing. Invalid
  records, duplicate IDs, mixed runs or builds and unexpected files prevent
  completion. The collector excludes unexpected content.
- **review-summary.json** contains the runner version, schema version, run ID, completion
  flag, unexpected file count and a tests array. Records include test ID,
  status, tool versions, CLI hash, elapsed milliseconds, exit code and
  diagnostic counts and codes. Manual time includes your response. Zero
  counts on console-only steps do not establish that there were no warnings.

Runner 1.2.0 writes schema 3 records. Each attempted test records
`runnerVersion` alongside the CLI hash. Collection also accepts an entire
schema 2 run and labels its runner `unversioned`. Mixing runner versions
or record formats blocks completion. The summary itself always uses
schema 3. Missing and invalid entries use the schema and runner version
of the first valid record. If none survive, they use schema 3 with an
unknown runner version. Leave generated hashes and timestamps unchanged.

The runner attempts collection even after a test fails. If collection
also fails, the console warns about that failure and preserves the
original error. Read the first failing step's local log. Check access to
the run directory before retrying collection. If the shell was closed,
use the original run path printed at startup. Collection rewrites only the
summary and displays the results. An incomplete result raises an error
after writing it. Use this recovery command only when the summary needs
to be rebuilt. For read-only inspection, use the viewer above.

~~~powershell
$run = Read-Host 'Full path to the run folder'
.\checks\work-pc\Invoke-WorkPCTests.ps1 -Collect $run
~~~

Inspect the result locally, even if collection reported incomplete.

~~~powershell
$summary = Get-Content -LiteralPath "$run\review-summary.json" -Raw | ConvertFrom-Json
$summary.runnerVersion
$summary.complete
$summary.tests | Where-Object status -ne 'pass' | Format-Table template,test,status,exitCode,codes
~~~

For example, B / 10-normalize-check / META001 indicates a missing required
setting. Inspect **local\B\normalize-check.json** privately.
Steps 10 and 12 require a fresh JSON report for each invocation. Missing,
empty, malformed or pre-existing reports fail the step. A missing body.md
indicates an incomplete single-file export. Keep previous runs and start
a new one after corrections.

**Share only review-summary.json after checking it locally and only if
workplace policy permits.** Never upload a run directory, raw logs, paths,
notes, screenshots or source material. If file sharing is prohibited,
provide only permitted test IDs, statuses and rule codes. Request the
first blocker per template, missing tests and a targeted retest plan.

## Individual commands for local diagnosis

Use these separately after a failed run. They do not count as acceptance.
Run from the checkout root. Change A to B as needed. Use PowerShell in
a fresh window, run one command at a time and inspect the exit code after
each. Stop on unexpected errors. Close this window afterward.

~~~powershell
$base = 'C:\PrivateReview'
$case = 'A'
$src = "$base\$case\source.docx"
$rt = (Resolve-Path .\tools\windows\RoundTrip.exe).Path
$d = (New-Item -ItemType Directory -Path "$base\diagnosis-$([guid]::NewGuid())").FullName
$env:TEMP = $env:TMP = $d
Expand-Archive -LiteralPath .\tools\windows\pandoc-3.13-windows-x86_64.zip -DestinationPath $d
$env:PANDOC = "$d\pandoc-3.13\pandoc.exe"
Remove-Item Env:ROUNDTRIP_STYLES,Env:ROUNDTRIP_BRANDING -ErrorAction SilentlyContinue
if (Test-Path "$base\$case\styles.json") { $env:ROUNDTRIP_STYLES = "$base\$case\styles.json" }
& $env:PANDOC --version
& $rt --help
& $rt lint $src --report "$d\lint.json"
& $rt export $src "$d\single0"
& $rt check "$d\single0" "$d\single0\body.md"
& $rt import "$d\single0" "$d\cycle1.docx"
# Review cycle1.docx in Word, update fields, save and close.
& $rt export "$d\cycle1.docx" "$d\single1"
& $rt check "$d\single1" "$d\single1\body.md"
& $rt import "$d\single1" "$d\cycle2.docx"
# Review cycle2.docx in Word, update fields, save and close.
& $rt export "$d\cycle2.docx" "$d\single2"
& $rt export $src "$d\normalize" --split 2
& $rt export $src "$d\restructure" --split 2
& $rt check "$d\normalize" --report "$d\normalize-check.json" -Final
& $rt import "$d\normalize" "$d\normalize.docx" --report "$d\normalize-import.json" -Final
# Review normalize.docx in Word, update fields, save and close.
& $rt export "$d\normalize.docx" "$d\normalize-fresh" --split 2
# Apply the step 09 edits to restructure\document.md now.
& $rt check "$d\restructure" --report "$d\restructure-check.json" -Final
& $rt import "$d\restructure" "$d\restructure.docx" --report "$d\restructure-import.json" -Final
# Review restructure.docx in Word, update fields, save and close.
& $rt export "$d\restructure.docx" "$d\restructure-fresh" --split 2
~~~

For maintainer checks run **pwsh -NoProfile -File checks/work-pc/Test-WorkPCPlan.ps1**
from the repository root. These use disposable test records and media.
They cannot establish real template acceptance.

## Optional visual comparison

Run the [side-by-side comparison](../visual/README.md)
on the two DOCX files or their PDF exports to locate changes in page layout,
list entries and indentation. Check the numbered page pairs and record
any unexplained differences before accepting the rebuild. Keep all output
local. The runner does not launch this check automatically.
