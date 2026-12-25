# Preparing a Word document before Markdown conversion

**Standalone investigation · 24 December 2026 · Outside the release roadmap**

Can we make a large, heavily edited Word document easier to convert without
asking the author to correct thousands of individual findings? Start by
identifying repeated causes. A better report, a style map or a correction
to a lint rule may be enough. Decide whether to build a preparation step
only after testing those possibilities.

## Resume here

**P0.7A–C passed in the Windows lab.** See the [acceptance report](milestones/preparation-p0-7.md).
The author ran the [comparison](../checks/document-preparation/README.md)
at work. [P0.8B.1–4](milestones/preparation-p0-8b.md) passed in the lab.
The work PC rerun paired 222 tables and identified two joined sources.
One source remained unmatched. Individual revision acceptance survived
reopening. [P0.8B.8–11](milestones/preparation-p0-8b11.md) adds the
[fresh run](../checks/document-preparation/README.md#prepare-and-compare-a-fresh-copy).
The first fresh SIP run verified one join, zero saved revisions and all
2,770 post-acceptance rows. All 55 classified cell changes involved paragraph
counts. Two earlier captions were detected. One table per side remained
unmatched. [P0.8B.12–15](milestones/preparation-p0-8b15.md) adds a second
pass and lint comparison. The two-pass work PC run returned 20 errors,
74 warnings and 5 informational findings on both passes. [P0.8B.16–20](milestones/preparation-p0-8b20.md) investigates
caption insertion, unmatched wording, fields and remaining paragraph changes.
The work PC run accounted for all 225 source tables after revision
acceptance. It found no paired cell differences, added blank paragraphs
or unmatched tables. Both passes still had 20 errors, including 14 DOCX006
findings. All 531 PAGEREF arguments changed. The subsequent work PC check
matched all 531 measured destinations under new generated names. This
explains the field difference within the scope of the XML comparison.

**Next is source correction guidance.** Follow the [authoring standard](document-authoring-standard.md)
and [preparation workflow](document-preparation.md). Complex sample content
does not justify a new preservation subsystem. Keep existing safety checks.
[Verified section and page locations](#p1-word-locations)
remain the first priority for Word-assisted linting.

The two lint summaries are reconciled. The author explicitly selected **all eight**
preparation operations on a large software installation procedure (SIP).
Markdown export of the prepared copy has not been attempted. The two passes reproduced
the lint counts and the second pass added no joins or captions. Full content
preservation and visual fidelity remain unverified.

## Results reported by the author

**Historical baseline.** The first prepared copy had 22 errors, 77 warnings
and 5 informational findings. See [Resume here](#resume-here) for the later
two-pass results.

The original scan ran without a style map. The reports were generated and
the annotated copy opened. Preparation took about three minutes on the
work PC. These are observations from one document, not a speed target.

| Finding | Original | Prepared |
| --- | ---: | ---: |
| Errors | 1,733 | 22 |
| Warnings | 10,312 | 77 |
| Informational | 1 | 5 |
| **Total** | **12,046** | **104** |

The scan reported 99.1% fewer findings. A lower count alone cannot establish
which changes fixed a problem, which content survived or whether the file
will convert. The author reported good results adding missing table captions,
joining tables manually split for readability and updating page numbers in
the contents, List of Figures and List of Tables. No Word automation
limitation was reported. RoundTrip detected issues the author wanted to
repair without editing the converter on the work PC.

### Findings by code

These are occurrence counts. Multiple comments in one table do not identify
how many distinct tables or underlying causes are involved.

| Severity | Code | Finding | Original | Prepared |
| --- | --- | --- | ---: | ---: |
| Error | DOCX006 | Protected object or revision conflict | 1,221 | 14 |
| Error | DOCX034 | Incomplete field | 336 | 0 |
| Error | DOCX021 | Caption number fields | 157 | 2 |
| Error | DOCX013 | Empty heading | 15 | 0 |
| Error | DOCX025 | Table missing below caption | 2 | 4 |
| Error | DOCX007 | Unsupported section layout | 1 | 1 |
| Error | DOCX035 | Missing cross-reference target | 1 | 1 |
| Warning | DOCX201 | Tracked edits | 10,187 | 1 |
| Warning | DOCX107 | Possible missing table caption | 70 | 1 |
| Warning | DOCX202 | Comments | 35 | 0 |
| Warning | DOCX115 | Possible typed substep | 12 | 12 |
| Warning | DOCX203 | Highlighted text | 6 | 5 |
| Warning | DOCX102 | Possible typed heading number | 1 | 1 |
| Warning | DOCX108 | Merged cells | 1 | 1 |
| Warning | DOCX106 | Unfinished caption | 0 | 56 |
| Info | DOCX301 | Preserved object placeholder | 1 | 5 |

### What the annotated copy revealed

- A multipage table with an embedded image had several comments. Plain
  commands, paths and URLs appeared in affected areas. One checked URL
  had no active hyperlink. Test the object and each conflict separately.
  Neither slashes nor direct font formatting establish a cause.
- **Authoring recommendation for CM/DM:** When practical, put an
  instructional screenshot below the table as a numbered figure and use
  a live Word cross-reference from the applicable instruction. Let the
  author choose the step and placement. An image alone is informational.
- One flagged caption was Table 4-1 in 4.1.1 after Table 3-17 in 3.3.
  The reported field example showed the Table label, STYLEREF, SEQ Table
  and a title. Test a valid restart and lookalike failures separately.
  Existing code does not compare the preceding caption number.
- The preparation prototype inserted a second caption when an empty Body
  Text paragraph intervened. This could explain some of the increase in
  DOCX025. The linter already skips certain empty paragraphs. Test both
  the original spacing and the resulting duplicate.
- No landscape pages were observed. Block 1782 is an internal body index.
  A portrait section break alone can trigger DOCX007. Inspect the break
  before recommending a change.
- Inferred 5.7.6 and 5.18.1.3 corresponded to 4.7.6 and 4.18.1.3 in
  Word. Do not apply a blanket offset. Tracking was off and no revision
  was visible at the suspected paragraph. Verify the exact revision marker
  and location before attributing the warning to a Word defect.
- Investigate the missing REF target independently. Preserve the original
  bookmark and cross-reference evidence until reviewed.

## Repeat the comparison

The current linter includes a clickable breakdown in HTML and a
`countsByCode` array in JSON. The commands below also support older reports.

Keep documents, reports, excerpts, maps and paths on the authorized work PC.
The prototype lint wrapper produces HTML only. If a RoundTrip lint JSON file
already exists for the **prepared** copy, use it directly. The normalization
action report and the original 12,046-finding report answer different questions.

If only HTML exists, use the same executable and profile settings as the
prepared scan. In the [single-document review](../checks/document-review/README.md)
PowerShell session, with `$rt` and `$work` set, run this optional block.
Choose the prepared DOCX, never the annotated review copy. This runs lint
only and writes a fresh report.

~~~powershell
$prepared = (Read-Host 'Full path to prepared DOCX').Trim('"')
$lintPath = Join-Path $work "prepared-lint-$([guid]::NewGuid()).json"
& $rt lint $prepared --report $lintPath
if ($LASTEXITCODE -notin 0,1 -or !(Test-Path -LiteralPath $lintPath)) {
    throw 'No usable lint report. Check the console output.'
}
$lintPath
~~~

For an existing report, set `$lintPath` to its full path. This block only
reads the report. It displays counts and codes without document excerpts.

~~~powershell
$report = Get-Content -LiteralPath $lintPath -Raw -ErrorAction Stop |
    ConvertFrom-Json -Depth 100
if ($null -eq $report.findings) { throw 'Choose a RoundTrip lint JSON report.' }
$errors = @($report.findings | Where-Object severity -eq 'Error')
"Errors = $($errors.Count), total findings = $($report.findings.Count)"
$errors | Group-Object code | Sort-Object Count -Descending |
    Select-Object Count, Name | Format-Table -AutoSize
~~~

Share only permitted codes and counts. If the totals differ from 22 and
104, preserve both results and check the input, tool version and active
profile. Compare errors by code and review warnings separately.

## Prototype inventory

The three scripts are in `private/temp/` on the development machine.
They were reviewed as source code here. The work PC results came from the
author. Keep the scripts private and preserve them as independent references.

| Prototype | What to carry forward |
| --- | --- |
| `Lint-WordDocument.ps1` | Prompt for a DOCX, run the linter, open a uniquely named HTML report and preserve the exit code. Check the executable path before reuse because it depends on the script location. |
| `Normalize-WordDocument.ps1` | Work on a disposable copy, protect front matter, run selected operations, record changes and skips with reasons, page locations and timings. |
| `Find-MergedWordTables.ps1` | Use Word for pagination and XML for merge geometry. Keep detection separately testable. The script offers a limited optional split for vertical merges. Horizontal spans prevent that automatic path. |

The normalization menu offers eight operations. The current blank selection
runs 1–6 despite the prompt saying “all.” Record actual selections rather
than inferring which operations ran from the menu.

1. Accept revisions.
2. Disable tracking.
3. Remove comments and associated package data.
4. Restyle or add table captions.
5. Restyle or add figure captions.
6. Join continuation tables. This requires 1 and 2 and runs before caption insertion.
7. Continue body page numbering while retaining the initial restart. This requires 2.
8. Refresh the contents and generated lists.

Two prototype details need tests. The body boundary depends on named Word
styles. Also, PowerShell treats brackets in a wildcard pattern as a set of
characters. Font cleanup must match the literal placeholder before removing
formatting from a caption.

## Remaining findings and regression cases

| Code | What to investigate | Expected behavior |
| --- | --- | --- |
| DOCX006 · Error | The reported table identifier does not tell the author where to look. A protected table may contain a field, hyperlink, bookmark, review marker or other structure that prevents safe isolation. The actual trigger is unknown. | Identify the conflicting element and its location. Reproduce it before deciding whether the document or converter needs a change. Preserve the safety check. |
| DOCX021 · Error | A caption looked correct in Word. The [field reader](../src/RoundTrip/CaptionEvidence.cs) expects two instructions, STYLEREF followed by SEQ Table or Figure. | Compare field codes and visible text with a working example. Test legitimate alternatives separately from typed numbers and wrong sequences. |
| DOCX025 · Error | An empty Body Text paragraph separated an existing caption from its table. The prototype inserted another caption with a placeholder. | Recognize the existing caption, preserve its title and fields, and avoid inserting a duplicate. Verify the original pairs with its table after preparation and re-linting. |
| DOCX106 · Warning | A generated title still contains `[caption needed]`. | Proposed policy allows preparation, Markdown editing and draft reconstruction. Flag every unfinished title before final publication. This final gate is proposed. |
| DOCX108 · Warning | Export may split merged cells and repeat values. | Review labels, quantities, step order and marking rows. This warning alone does not establish that a table must be split before export. |

### Caption rules to test

Use one association rule in preparation, lint and conversion. Check above a
table and below a figure. Test direct adjacency, one empty Body Text paragraph,
several empty paragraphs, a competing caption, meaningful text, a section
break and a nested cell boundary. Ignore a blank only when the association
is unique and the paragraph carries no protected content or layout intent.
If the downstream reader requires adjacency, remove only a proven safe
spacer on the copy. Flag ambiguous cases for review.

Operation 5 now generates chapter-numbered figures and can repair simple
typed figure numbers in caption styles. Keep appendix numbering, complex
captions and images inside tables under separate review.
After a second preparation pass, verify no duplicate captions. Save and
reopen in Word, then check both generated lists and cross-references.

### Two different table problems

**Joining separate tables** restores one instruction table across pages.
Word pagination helps identify candidates. Consecutive pages and equal
column counts alone cannot prove continuity. Compare column roles, headers,
steps and separators. Test unrelated adjacent tables, intentional section
breaks and repeated headings. The prototype retains the second header.
Verify that any change preserves the instructions and printed header behavior.

**Splitting merged cells** changes the meaning of individual rows and columns.
Keep this separate from joining tables. The current merged-region count was
reported correct. The desired report should show the caption identifier
used in the List of Tables (for example, Table 3-17), heading hierarchy
(for example, 3.3), displayed page, merged-region count and actual columns
spanned. Use the section title and table location when no caption exists.

The prototype counts tables in enumeration order and reads Word's layout
section number. Neither identifies the intended caption or subsection.
Its Columns field is the total table width in columns. Use each region's
computed span instead. Keep row coordinates, vertical extent, merge type
and grid details in expanded diagnostics. Omit total rows and GridSpans
from the default view. Include a test where a two-column span occurs
inside a wider table.

## Diagnostic plan

Keep inspection read-only. A diagnostic must distinguish observations from
proposed changes. Retain current diagnostic codes and safety checks.
The standard linter should run without desktop Word.

| Stage | Work and evidence needed |
| --- | --- |
| [P0.1](milestones/preparation-p0-1.md) | Baseline complete. Passing controls and failing diagnostic expectations are recorded separately. |
| [P0.2](milestones/preparation-p0-2.md) | Complete. DOCX006 explains protected table conflicts and DOCX301 identifies protected contents. |
| [P0.3](milestones/preparation-p0-3.md) | Complete. DOCX021 explains label and field problems, DOCX022 distinguishes title and spacing issues, and DOCX025 identifies possible duplicates or intervening content. |
| [P0.4](milestones/preparation-p0-4.md) | Complete. DOCX007 explains break type, geometry and heading context. Reports count explicit landscape sections separately from rendered pages. |
| [P0.5](milestones/preparation-p0-5.md) | Complete. DOCX201 identifies insertions, deletions, both ends of moves and paragraph or character formatting revisions at the affected location. |
| [P0.6](milestones/preparation-p0-6.md) | Complete. Document statistics and searchable table inventory include stored captions, inferred heading paths, merge geometry, nested tables and image counts. |
| [P0.7A](#p07a-windows-vm-acceptance) | Passed. Verified the packaged CLI and desktop Word annotations. |
| [P0.7B](#p07b-work-pc-test-kit) | Passed. Built and tested a repeatable comparison of two existing DOCX files. |
| [P0.7C](#p07c-work-pc-review-checklist) | Passed. Published the checklist and rehearsed the handoff with synthetic files. |
| [P0.8](#p08-preservation-and-diagnostics) | In progress. Reference review received. Author correction guidance is next. |
| [P1](#p1-word-locations) | Optional Word-assisted inspection on a disposable copy. Match actual heading and caption numbers, page ranges, landscape pages and visible revisions to structural findings. Handle timeout, unavailable Word and ambiguous matches explicitly. Never accept changes or save field updates during inspection. |
| P2 | Reinspect both SIP versions on the work PC. Separate author corrections, profile gaps, false positives and converter limitations. Attempt export once blockers are resolved, then verify Markdown content and Word reconstruction. |
| P3 | Integrate proven preparation operations only. Prioritize live figure and table captions, duplicate avoidance and safe continuation joins. Defer automatic cell splitting until loss is demonstrated. |

If attribution remains unclear, compare fresh copies with no operations,
then 1–2, 1–3, 1–3 plus 6, 1–6 and finally 1–8. Defer automating this
matrix until the diagnostics can explain the changes. Record operations,
tool versions, counts, skips, elapsed time per operation and total time.

## P0.7 acceptance and work PC handoff

The developer verifies the package and builds the kit on synthetic data.
The author runs it later on the work PC. Keep both SIP documents, all
derived files and raw logs on that PC. The kit compares existing files.
It must never run normalization, accept revisions or save changes to either input.

### P0.7A Windows VM acceptance

1. Verify the repository package checksums and run `tools\windows\RoundTrip.exe`
   independently of the development environment. Record the commit, package
   hash and Windows and Word versions.
2. Run the strict preparation controls and table inventory checks against
   the executable. Start from the P0.6 baseline of 32 controls and five
   inventory cases. Include clean, warning-only and blocked documents.
3. Compare console, HTML and JSON totals by severity and code, statistics
   and inventory entries. Exercise both HTML searches and severity filters.
   Open annotated copies read-only in desktop Word. Check that error and
   warning comments identify the intended paragraphs and cells. Allow
   grouped comments and informational findings without annotations.
4. Verify unchanged source hashes, exit codes and supported single-file
   and split conversion regressions. Record failures and skipped checks.
   Keep required failures open until a repeat run passes.

### P0.7B Work PC test kit

The [work PC kit](../checks/document-preparation/README.md) contains the
runner, summary viewer, shared report checks and synthetic regression
test. It uses the same executable as the [single-document review](../checks/document-review/README.md).
The [template acceptance runner](../checks/work-pc/work-pc-test-plan.md)
remains separate.

Run this from PowerShell 7.4 or later at the repository root.
The first path is the untouched original. The second is the copy already
prepared using operations 1–8. No style map is required for the baseline.

```powershell
.\checks\document-preparation\Invoke-PreparationReview.ps1 `
    -Original C:\tmp\test01\sip.docx `
    -Prepared C:\tmp\test01\sip-normalize01.docx
```

- Create a fresh timestamped run folder outside Git with separate original
  and prepared outputs. Preserve prior runs and print the new folder path.
- For each input save HTML, JSON, an annotated Word copy, console output,
  SHA-256 before and after, document statistics and table inventory.
  Log the tool version or hash, options, elapsed time and exit status.
- Continue after lint exit 1 so both documents receive reports even when
  conversion is blocked. Treat exit 2, missing or invalid reports and
  changed input hashes as incomplete runs. Never substitute zero for
  unavailable counts.
- Compare totals by severity and code, tables, nested tables, images,
  merged regions, section breaks, landscape sections and tracked edits.
  Distinguish findings from affected objects. Mark unavailable metrics
  explicitly. DOCX007 counts only flagged breaks and DOCX201 counts
  affected locations. Neither gives a complete Word object count.
- Generate a concise aggregate summary for manual review before sharing.
  Exclude paths, filenames, hashes, headings, captions, excerpts, reviewer
  details and raw logs. Never upload results automatically.

Use the earlier author-reported totals to test subtraction. Fresh runs
may differ. A lower finding count alone cannot prove content preservation.

| Severity | Original | Prepared | Prepared minus original |
| --- | ---: | ---: | ---: |
| Errors | 1,733 | 22 | −1,711 |
| Warnings | 10,312 | 77 | −10,235 |
| Informational | 1 | 5 | +4 |
| Total | 12,046 | 104 | −11,942 |

On the VM, run the same pair twice, verify independent outputs and unchanged
inputs, then exercise incomplete runs and redisplay a saved summary.

### P0.7C Work PC review checklist

See the [kit checklist](../checks/document-preparation/README.md#4-reply-using-the-checklist). Answer by ID, for example
`1a yes, 1b pass, 2a no`. Use N/A when the relevant finding is absent.
For a failure, identify the input and code without sharing document text.

| ID | Question |
| --- | --- |
| 1a | Did the script finish and produce both sets of reports and the comparison? |
| 1b | Did both input hashes remain unchanged? |
| 2a | Do sampled captions match the List of Tables in Word? |
| 2b | Do the reported subsections match the actual heading locations? |
| 3a | Are merged-region counts correct in the sampled tables? |
| 3b | Do the reported spans match the columns each merge covers? |
| 4a | Does DOCX021 explain the caption problem when compared with Alt+F9? |
| 4b | Does DOCX006 identify the embedded image or conflicting content and its location? |
| 4c | Does DOCX201 identify the remaining tracked change? |
| 4d | Can you locate the DOCX007 break and verify its type and orientation? |

## P0.8 Preservation and diagnostics

The work PC comparison found 16 exact live image placement matches,
six unmatched placements marked for deletion and no unmatched live images.
This accounts for the image counts. It does not verify placement or visual
layout. The author reports a long history of unresolved edits. The later isolation run accounted for the table reduction through revision
acceptance and one verified join.

Use synthetic failing tests first. Extend the existing comparison command
so the author can return aggregate counts without reading individual
findings. Keep text, revision authors, hashes and locations local.

| Step | Question and acceptance evidence |
| --- | --- |
| [P0.8A](milestones/preparation-p0-8a.md) | Work PC results received. Acceptance removed 14 top-level tables, two nested tables and 172 rows, matching the deletion counts. Preparation reduced the remaining top-level count by one with no net change in rows. |
| [P0.8B.1](milestones/preparation-p0-8b.md) | Lab passed. Compare paired table captions separately from numbering, markings, labels, whitespace, punctuation and placeholders. |
| [P0.8B.2](milestones/preparation-p0-8b.md) | Lab passed. Compare cell positions and distinguish cached field results from changes to targets and wording. Nine field-result matches were observed in step 2. |
| [P0.8B.3](milestones/preparation-p0-8b.md) | Lab passed. Compare two reported joins with one observed boundary and one net table reduction. Shared action locations cannot prove duplicate joins. |
| [P0.8B.4](milestones/preparation-p0-8b.md) | Lab passed. Locate the residual formatting marker, compare its signature and try individual acceptance on a second temporary copy. The work PC trial reached zero in memory. |
| [P0.8B.5](milestones/preparation-p0-8b7.md) | Lab passed. Preserve unique visible row matches and classify unpaired tables. |
| [P0.8B.6](milestones/preparation-p0-8b7.md) | Lab passed. Verify individual acceptance after saving and reopening a separate copy. |
| [P0.8B.7](milestones/preparation-p0-8b7.md) | Lab passed. Verify joins before counting them and check saved revisions during normalization. |
| [P0.8B.8](milestones/preparation-p0-8b11.md) | Classify the 55 cell changes by primary difference. |
| [P0.8B.9](milestones/preparation-p0-8b11.md) | Locate single unmatched tables on both sides. |
| [P0.8B.10](milestones/preparation-p0-8b11.md) | Reconcile placeholders and flag earlier captions. |
| [P0.8B.11](milestones/preparation-p0-8b11.md) | Work PC run received. One verified join and zero saved revisions. |
| [P0.8B.12](milestones/preparation-p0-8b15.md) | Classify inserted and removed blank paragraphs and formatting. |
| [P0.8B.13](milestones/preparation-p0-8b15.md) | Compare the two unmatched candidates directly without assuming identity. |
| [P0.8B.14](milestones/preparation-p0-8b15.md) | Preserve existing captions across a safe blank paragraph. |
| [P0.8B.15](milestones/preparation-p0-8b15.md) | Normalize twice and lint both copies. SIP totals matched. [P0.8B.21](milestones/preparation-p0-8c.md) explains the field differences. |
| [P0.8B.16](milestones/preparation-p0-8b20.md) | Create captions outside the first cell and preserve its paragraphs. |
| [P0.8B.17](milestones/preparation-p0-8b20.md) | Compare unmatched wording by cell independently of blank paragraphs. |
| [P0.8B.18](milestones/preparation-p0-8b20.md) | Classify repeat field differences without exposing targets or instructions. |
| [P0.8B.19](milestones/preparation-p0-8b20.md) | Break down ambiguous and multiple paragraph edits. |
| [P0.8B.20](milestones/preparation-p0-8b20.md) | Work PC passed table matching and lint counts. PAGEREF arguments changed. |
| [P0.8B.21](milestones/preparation-p0-8c.md) | Work PC matched 531 renamed destinations. Keep raw counts and report equivalent ranges separately. |
| [P0.8C](milestones/preparation-p0-8c.md) | Work PC identified 14 protected tables. Keep safeguards and prioritize correction guidance. |
| P0.8C.1 | Planned. Summarize generated name changes as equivalent only when every destination matches and no other field difference remains. |
| P0.8C.2 | Next authoring task. Identify nested tables, merged cells, cell images and text boxes individually, including those without DOCX006. |
| P0.8C.3 | Give the author an actionable correction at the section, table, row and cell. |
| P0.8C.4 | Add optional verified Word page and heading locations using P1. |
| P0.8C.5 | Extend existing annotated copies to include each structural correction. |
| P0.8C.6 | Recheck corrected files before conversion. Keep highlighted text, non-black author text and manual breaks visible as possible corrections. |
| P0.8D | Explain both DOCX021 label findings using the actual leading characters, whitespace and field boundaries. Check for hidden runs and nonbreaking spaces before recommending a repair. |
| P0.8E | Reproduce the Next Page break with unspecified orientation. Verify header, footer, numbering and layout preservation before changing DOCX007 behavior. |
| P0.8F | Keep regression coverage for blank spacers and competing captions. DOCX025 fell from four findings to two on both fresh passes. Verify the two remaining cases and prevent new duplicates on repeat. |

The 14 DOCX006 findings mapped to 14 distinct tables. Ten contained
nested tables and seven contained images. These sets overlap. Three had
contained bookmark ranges only and eleven had enclosing ranges. All 14 had
reference relationships outside the table. Do not infer that a measured
range match makes an object safe to flatten. Authors must retain the
meaning and update references when moving figures or restructuring tables.
The absence of an unresolved link in that subset does not clear DOCX035.

Keep the missing REF target open. Bulk acceptance leaves one paragraph formatting revision that fresh normalization cleared.
All 19 merged regions still span two columns. Defer cell splitting until
a conversion test demonstrates a need. Compare findings by cause and
distinguish document defects, preparation defects, converter limitations
and false positives.

## P1 Word locations

**First priority — tell the author exactly where to look.** For example,
a verified finding could read “Section 4.7.6 · Installation · page 83 ·
Table 4-12 · row 8, cell 2 · DOCX006”. This is illustrative.

1. Use optional Windows desktop Word on a disposable, unannotated copy.
   Repaginate without refreshing fields, accepting revisions or saving.
   Record Word version and markup display settings. Keep the ordinary
   linter independent of Word.
2. Match the affected range using bookmarks, heading path, nearby text
   and table coordinates. Read the displayed heading label and title
   separately from Word's layout section index. Never apply a global
   numbering offset.
3. Report the page containing the actual issue, including a later row
   in a multipage table. Give a range for spanning findings. Distinguish
   displayed page labels from physical page positions when numbering
   restarts. Keep inferred values separate from Word-verified values.
4. Carry locations into HTML, JSON, console and annotated comments. If
   Word is unavailable or a match is ambiguous, retain the heading,
   excerpt and coordinates and explicitly mark the page unverified.
5. Test repeated headings, an unnumbered preface, appendix labels, Roman
   front matter, restarted page numbering, multipage tables and a
   formatting-only revision against desktop Word. Verify the original
   hash and keep location details out of shareable counts.

## Compare three approaches

| Approach | What to try | Decision |
| --- | --- | --- |
| Existing RoundTrip with a profile | Map a verified template style to a supported role, then lint the unchanged document again. | First choice when the difference is a style name. If this resolves the issue, stop here. |
| Targeted Word preparation | Change one well-understood structure in a disposable DOCX copy, then compare it with the original. | Consider when a map cannot express the correction and the intended result is unambiguous. |
| Pandoc DOCX-to-DOCX experiment | Rebuild a disposable copy with a reference document, then inspect what survives. | Use as a comparison. A falling lint count can also mean that evidence or content disappeared. |

### What a Pandoc experiment would tell us

Pandoc reads a document into its internal representation and writes a new
DOCX. A reference DOCX supplies styles and document properties. It cannot
guarantee that all original Word structures survive. See the
[Pandoc guide](https://pandoc.org/MANUAL.html#option--reference-doc).

Illustrative experiment only. Use a fresh, private test folder with a
disposable input, an approved reference DOCX and a new output name.

~~~powershell
& $env:PANDOC .\source.docx --reference-doc=.\template.docx -o .\pandoc-trial.docx
~~~

Check the cover, header and footer stories, independent markings, section
breaks, landscape pages, numbering, bookmarks, cross-references, fields,
images and complex tables **before** considering the result as input to
RoundTrip. The original remains the comparison baseline throughout.

## Proposed preparation workflow

Preparation would be optional and could precede either existing workflow.
Normalize keeps the intended content and order. Restructure allows
deliberate changes. Both still need an accurate source.

1. **Inspect** the original without editing it. Inventory styles and
   structures and summarize lint findings by likely cause.
2. **Preview** proposed mappings and corrections. Show affected locations,
   evidence, expected effects and unresolved decisions. Let the author
   approve the mapping or decline the change.
3. **Prepare** a new copy using only approved, tested rules. Preserve the
   original and its review history. Record each change and any skipped item.
4. **Verify** the saved copy against the original, then lint again. Stop on
   unexplained loss or unresolved blockers. Preserve both reports.
5. **Convert** using the existing exporter. Rebuild from Markdown and
   inspect the result in desktop Word after field refresh, save and reopen.

### Where each rule belongs

| Responsibility | Mechanism |
| --- | --- |
| Identify a template's names for supported roles | Local JSON [style map](architecture/template-profiles.md). Suggest candidates for review and flag ambiguous matches. |
| Repair Word structures and verify preservation | C# and Open XML. Reuse existing logic for fields, bookmarks, tables and review history where applicable. |
| Interpret semantic formatting that Pandoc can see | A [proposed Lua export filter](architecture/lua-export-filters.md) could turn custom warning and note styles into ⚠️ and 📝 callouts if examples justify it. |
| Read and write Markdown | Pandoc through the existing RoundTrip workflow. |
| Refresh fields and inspect rendered pages | Desktop Word, with optional automation for repeatable checks. |

### Candidate rules and limits

These are investigation candidates. A rule already applied during conversion
should move earlier only if doing so solves a verified problem.

| Pattern | Candidate action | When to stop |
| --- | --- | --- |
| Generic caption style | Apply the mapped table or figure style when the object and caption match uniquely. | Missing caption, conflicting evidence or uncertain association. |
| Heading or list conventions | Map a known role and preserve hierarchy, list nesting and order. | Meaning depends on visual appearance alone. |
| Stale caption numbers or header identifiers | Reuse supported field rules or synchronize mapped identifiers from the authoritative cover. | Ambiguous reference target or conflicting source values. |
| Split instruction table | Reuse the existing safe join criteria. Verify every row and step. | Separate tables are plausible or a section boundary would change. |
| Spaces, blank paragraphs and table formatting | Compare layout and meaning before proposing cleanup. | Changes could affect commands, indentation, page layout or cell meaning. |
| Comments and tracked edits | Follow the [review policy](../src/RoundTrip/README.md#comments-and-track-changes) on a copy and verify accepted wording. | Unsupported revisions or unresolved author intent. |
| Missing headings, captions or reference targets | Identify the location and ask the author. | Never invent missing content or silently discard an object. |

## Make a large lint report actionable

Build on the existing [category and owner guidance](../src/RoundTrip/Lint/README.md#who-handles-a-finding).
Show totals by severity and code, the likely cause, affected sections and
one or two representative examples. Retain access to every finding.
Distinguish automatic correction candidates, configuration changes and
author decisions. Show whether conversion is blocked separately, since a
configuration issue can also be a blocker.

A correction report should record the rule, location, reason, before and
after values, verification result and remaining concerns. Keep detailed
reports private. Compare findings that disappeared, persisted or appeared
for the first time. Explain why each group changed.

## How to test a first rule

1. Reproduce one confirmed pattern with synthetic data. Write a failing
   test and define the expected result independently of the converter.
2. Include a valid control, a renamed style, an ambiguous case and a case
   where a lower lint count hides lost content. Reject the loss case.
3. Compare the original, profile-only run and prepared copy. Verify the
   original hash, text, ordered steps, table cells, media and reference
   targets. Run preparation twice and require no additional changes.
4. Run fast checks on macOS, then verify the packaged executable and
   desktop Word on Windows. Use the [visual checklist](../checks/work-pc/work-pc-test-plan.md#phase-5b8-visual-checklist).
   Repeat on the authorized work PC with the real source.
5. Accept a rule only when the expected findings are resolved, all changes
   are accounted for and ambiguous cases remain available for review.

## Possible command interface

**Proposal only.** `inspect` and `prepare` do not exist today. The intended
sequence would be `inspect source.docx`, review the proposed changes, then
`prepare source.docx prepared.docx`. Existing `lint` and `export` commands
would operate on the verified copy. Existing direct export would remain
available.

The preparation interface remains a proposal. No release commitment
is implied.
