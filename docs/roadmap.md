# RoundTrip release roadmap

## Current status

**Release 1.0 · Milestone 5 is in progress.**

[Phase 5A passed](milestones/1.0-m5a.md). The Windows package, synthetic
Word layouts, local logo replacement and performance checks passed in the lab.

**5B.8 is open.** The [5B.7 lab review](milestones/1.0-m5b7.md),
[layout corrections](milestones/1.0-m5b7-layout.md),
[cover and appendix trials](milestones/1.0-m5b7-cover.md),
[instruction table repair](milestones/1.0-instruction-tables.md) and
[Section 4 follow-up](milestones/1.0-section4.md) are documented.
[Independent markings and header identifiers](milestones/1.0-page-settings.md)
and [review cleanup](milestones/1.0-review-cleanup.md) passed lab checks.

The [VM review and caption correction](milestones/1.0-m5b8-lab.md#side-by-side-word-review-on-the-vm)
confirmed both caption styles in all six rebuilt files.

**Next up** — Complete the [work PC acceptance run](../checks/work-pc/work-pc-test-plan.md)
on authorized copies of both real documents. Compare with the
[lab rehearsal](milestones/1.0-m5b8-lab.md), record the manual checks
and update the [CM/DM draft](cm-dm/template-and-sample-findings.md)
before release.

## Release 1.0 progress

| Milestone | Objective | Status |
| --- | --- | --- |
| [0](#milestone-0-breakdown) | Establish test documents and acceptance criteria | ✅ Complete |
| [1](#milestone-1-breakdown) | Read a modular outline and preview the document structure | ✅ Complete |
| [2](#milestone-2-breakdown) | Assemble Markdown and validate content, links and images | ✅ Complete |
| [3](#milestone-3-breakdown) | Rebuild and verify a Word document | ✅ Complete |
| [4](#milestone-4-breakdown) | Export Word into separate Markdown files | ✅ Complete |
| [5](#milestone-5-breakdown) | Verify release readiness and finish user guides | 🟡 In progress |

## Milestone 5 breakdown

| Phase | Objective | Status |
| --- | --- | --- |
| [5A](milestones/1.0-m5a.md) | Finish CLI guidance, verify the package and measure Windows performance | ✅ Complete |
| [5B.1](milestones/1.0-m5b1.md) | Reproduce the template failures with synthetic cases | ✅ Complete |
| [5B.2](milestones/1.0-m5b2.md) | Preserve overlapping bookmarks | ✅ Complete |
| [5B.3](milestones/1.0-m5b3.md) | Verify style maps and six appendix heading levels | ✅ Complete |
| [5B.4](milestones/1.0-m5b4.md) | Preserve separate targets for repeated headings | ✅ Complete |
| [5B.5](milestones/1.0-m5b5.md) | Correct unambiguous appendix caption fields | ✅ Complete |
| [5B.6](milestones/1.0-m5b6.md) | Explain who can resolve each finding | ✅ Complete |
| [5B.7](milestones/1.0-m5b7.md) | Verify both workflows on the Windows VM | Review complete with open findings |
| [Section 4](milestones/1.0-section4.md) | Correct caption advice and preserve instruction rows and bullets | ✅ Synthetic review passed |
| [Markings and identifiers](milestones/1.0-page-settings.md) | Keep independent markings and synchronize header identifiers | ✅ Lab checks passed |
| [Review cleanup](milestones/1.0-review-cleanup.md) | Accept supported edits and verify the saved package | ✅ Lab checks passed |
| [5B.8](phase-5b.md) | Repeat both workflows on the work PC | ⏭️ [Lab rehearsal](milestones/1.0-m5b8-lab.md) · Work PC pending |
| [5B.8 deliverable](#cmdm-reference-document) | Prepare a prioritized outline of template and sample issues for CM/DM | Draft ready |

## What remains

- **Markings and identifiers.** Confirm the [mapped locations](architecture/template-profiles.md#styled-covers)
  on the work PC. Resolve disagreements within each location. Verify that
  header copies match the cover after both workflows and that copyright and
  designation text remain separate.
- **Sample B correction approved.** Apply `Heading 1 Appendix A` to the
  disputed paragraph in a working copy. Check DOCX012, DOCX024 and both
  captions after field refresh.
- **5B.8** — Complete the [work PC checks](../checks/work-pc/work-pc-test-plan.md).
  Apply the [style mappings](architecture/template-profiles.md#figure-captions-and-first-paragraphs).
  Verify both workflows, refresh fields, inspect layout and compare fresh
  exports. Keep original documents and results on the work PC.

See the [implementation plan](modular-markdown.md#milestones-15) for the
detailed sequence and the [testing strategy](testing-strategy.md) for
the Mac and Windows checks.

### Linter reports for authors

Release 1.0 reports help authors find and correct an issue without
memorizing rule codes.

1. ✅ [Individual code reference](linter-reference.md) generated from the
   shared catalog, including severity-specific outcomes.
2. ✅ Plain-language titles appear alongside codes in all four outputs.
3. ✅ Expandable offline HTML help uses the same catalog as the guide.
4. ✅ [Location checks](../checks/check_lint_locations.py) cover repeated
   headings, appendix titles and table captions, cell paragraphs and Word
   comment anchors. Section numbers remain inferred.

See the [Windows results](milestones/1.0-linter-reports.md) and
[report design and checks](../src/RoundTrip/Lint/README.md#offline-report-help).
Word-assisted page numbers and layout checks follow Release 1.0.

### Review history cleanup

Both workflows apply the [review policy](../src/RoundTrip/README.md#comments-and-track-changes).
The [cleanup report](milestones/1.0-review-cleanup.md) records the test
results and refusal cases. On the work PC, confirm accepted wording and
check the Reviewing Pane, comments and tracking after reopening in Word.
The source snapshot still contains the original review history.

### Table and figure checks and split table repair

See the [author checklist](cm-dm/template-and-sample-findings.md#author-guidance-for-tables-and-figures)
and [caption checks](../checks/check_lint_captions.py).

1. ✅ Missing table and figure caption warnings (DOCX107 and DOCX105)
   tested with a standard section and a decorative cover image as controls.
2. ✅ [Mapped caption checks](../src/RoundTrip/Lint/README.md#captions-and-lists)
   report the current and expected styles (DOCX110 and DOCX111). Renamed
   and intentionally generic styles are covered. Verify both refreshed
   lists on the work PC.
3. ✅ [Instruction table tests](../checks/check_split_tables.py) cover
   normal tables, continuation headers, empty paragraphs, line and page
   breaks, three-part procedures and ambiguous boundaries.
4. ✅ [Both export workflows](../src/RoundTrip/README.md#split-instruction-tables)
   join clear continuations on a copy (DOCX112). DOCX113 asks the author
   to review ambiguous cases. Section breaks and protected content prevent
   automatic repair.
5. [Windows verification](milestones/1.0-instruction-tables.md) covers
   one rebuilt table, repeated headers, one list entry and a second export.
   Confirm the behavior with a representative work PC procedure.
6. ✅ [Section 4 regressions](milestones/1.0-section4.md) cover one-space
   captions, mismatched labels and sequences, headerless continuations,
   line breaks within bullets, typed substeps and mapped table styles.
   On the work PC, check the list entries, page breaks and exceptions.

### CM/DM reference document

Check the [findings and proposed fixes](cm-dm/template-and-sample-findings.md)
against the current template and both original samples on the work PC.
Keep identifying details and evidence locally, outside Git.

Open with a short, prioritized list of changes and decisions requested
from CM/DM. Follow it with a complete issue list covering the template,
Sample A and Sample B. Each entry should cover the following points.

1. Where it occurs, down to the section, style, field or table. Record
   which template version or date was tested and which samples are affected.
2. What should happen, what Word actually does, how to reproduce it and
   why it matters to authors or readers.
3. Who can fix it, the recommended change, alternatives where useful and
   how to verify the fix in Word. Address documents already in progress.
4. Status and supporting evidence. Flag uncertain causes for confirmation.

Check appendix heading levels, contents entries and caption numbering
after field refresh. Record the approved Sample B correction and its
verification results. Record RoundTrip defects and accepted visual
differences separately so CM/DM can see which changes belong in the template.

## Completed milestones

The phase labels for Milestones 0 and 1 group the work retrospectively.
Each had one completion report. Milestone 2 follows the original phase plan.

### Milestone 0 breakdown

| Phase | Objective | Status |
| --- | --- | --- |
| [0A](../fixtures/modular/README.md) | Create the synthetic Handbook and hand-write the expected outline and combined Markdown | ✅ Complete |
| [0B](milestones/1.0-m0.md#results) | Establish the single-file baseline for numbering, references, diagnostics and protected objects | ✅ Complete |
| [0C](milestones/1.0-m0.md#results) | Prove the comparison catches missing text, redirected references, changed images and deleted charts | ✅ Complete |
| [0D](milestones/1.0-m0.md#handoff) | Confirm the first preview test fails because the CLI lacks the outline command | ✅ Complete |

[Milestone 0 report](milestones/1.0-m0.md) · All 47 baseline checks passed on both platforms.

### Milestone 1 breakdown

| Phase | Objective | Status |
| --- | --- | --- |
| [1A](milestones/1.0-m1.md) | Read document settings, chapter links, appendices and exclusions from `document.md` | ✅ Complete |
| [1B](milestones/1.0-m1.md) | Preview heading order, nesting and numbering without Word or a source snapshot | ✅ Complete |
| [1C](milestones/1.0-m1.md) | Report invalid paths, heading errors and warnings in the console and JSON | ✅ Complete |
| [1D](milestones/1.0-m1.md) | Verify the preview, file safety and existing conversion workflow on Mac and packaged Windows builds | ✅ Complete |

[Milestone 1 report](milestones/1.0-m1.md) · The preview placed Startup at 2.1 under Operation, passing the test introduced in Milestone 0.

### Milestone 2 breakdown

| Phase | Objective | Status |
| --- | --- | --- |
| [2A](milestones/1.0-m2a.md) | Prepare 48 acceptance cases and confirm which commands were missing | ✅ Complete |
| [2B](milestones/1.0-m2b.md) | Combine active sections into one Markdown file without overwriting existing work | ✅ Complete |
| [2C](milestones/1.0-m2c.md) | Check cross-file references and images and identify the source section, file and line | ✅ Complete |
| [2D](milestones/1.0-m2d.md) | Compare edits with the source and enforce normalization, restructuring and final checks | ✅ Complete |
| [2E](milestones/1.0-m2.md) | Repeat the full regression suite on macOS and the packaged Windows build | ✅ Complete |

[Milestone 2 report](milestones/1.0-m2.md) · All 48 acceptance cases and 21 additional checks passed on both platforms.

### Milestone 3 breakdown

| Phase | Objective | Status |
| --- | --- | --- |
| [3A](milestones/1.0-m3a.md) | Build reconstruction tests and confirm the original import failures | ✅ Complete |
| [3B](milestones/1.0-m3b.md) | Rebuild the modular Handbook and verify the staged Word file | ✅ Complete |
| [3C](milestones/1.0-m3c.md) | Preserve protected objects, CAGE codes and basic formatting | ✅ Complete |
| [3D](milestones/1.0-m3d.md) | Synchronize mapped cover values, headers, footers and properties | ✅ Complete |
| [3E](milestones/1.0-m3e.md) | Verify conversion reports and handle publication failures | ✅ Complete |
| [3F](milestones/1.0-m3.md) | Complete the Windows Word review and close Milestone 3 | ✅ Complete |

### Milestone 4 breakdown

| Phase | Objective | Status |
| --- | --- | --- |
| [4A](milestones/1.0-m4.md#phase-4a) | Export a validated project and compare repeated exports | ✅ Complete |
| [4B](milestones/1.0-m4.md#phase-4b) | Rebuild both layouts and check fresh exports and Word results | ✅ Complete |

## Future releases

The [side-by-side viewer](../checks/visual/README.md) is available now.
[Batch comparisons in the work PC runner](backlog.md) are low priority
and do not block Release 1.0.

The order below is proposed. No delivery dates have been set.

| Release | User outcome | Stopping point |
| --- | --- | --- |
| [1.1 · Site installation guides](site-guides.md) | Select procedures from several documents and build one guide per site. | Three guides share one procedure and retain distinct hardware instructions. |
| [1.2 · Document quality](document-quality.md) | Check an existing document against team standards and review proposed changes. | A reviewer can locate each issue and compare the proposed result before publishing. |
| [1.3 · Team distribution](team-distribution.md) | Hand a reproducible project to a teammate. | A second machine can verify and rebuild it offline. |
| [2.0 · Local web application](web-workspace.md) | Launch a Python application on a Windows workstation and assemble a guide in the browser, offline. | Browser and command line produce equivalent documents and diagnostics. |

After 1.0, add [optional desktop Word verification](../src/RoundTrip/Lint/README.md#future-word-assisted-verification)
in two steps. First locate findings by actual page and displayed heading
number. Then verify caption numbering, list entries and pagination,
including tables spanning pages. Keep standard lint available without Word.

### Markdown authoring and presentation

The [authoring standard](document-authoring-standard.md) and
[corporate requirements](corporate-template-requirements.md) separate
author decisions from presentation rules. Judge source readiness, intended
content and generated presentation independently. Keep the current release
boundary and the [preparation investigation](word-document-preparation.md)
separate.

1. **Reference inputs available.** Use the [installation procedure and checks](../fixtures/markdown-authoring/README.md)
   and [formatting standard](markdown-formatting-standard.md) before coding.
   The r1.0.3 sample is in author review. Once approved, it defines the target
   and RoundTrip will be updated to accept it.
2. **Source guidance planned.** Identify unsupported table structures,
   explain author corrections and provide Word-assisted locations. Flag
   unexpected color, highlighting and manual breaks for optional review.
3. **Conversion checklist planned.** Give teammates who are new to Markdown
   a short guide to adjusting an exported document to match the approved sample.
   Show what the export produces, what to change and what to leave alone.
   Mark sample syntax that RoundTrip does not accept yet. Base it on real
   exports of synthetic documents and test each example.
   Explain that a Draft status does not add a watermark yet. Until it does,
   add one in Word with **Design > Watermark** before printing a review copy.
4. **Generation planned.** Test simplified landscape directives, page
   breaks, inline formatting and omission of author comments against the answer key. Verify the corporate
   layout and content after re-export. Keep old exported markers readable.
   Turn [substeps](markdown-formatting-standard.md#step-tables) into real Word
   bullets when a table cell opens with a sentence. Distinguish them from
   literal hyphens and verify repeat export.

After 1.0, evaluate [creation from Markdown](create-mode.md) alongside
the site guide pilot. Prioritize independent templates, generated lists,
revision history, image sizing and [emoji-labeled instructions](markdown-specification.md#semantic-formatting).
Include the [draft watermark](create-mode.md#draft-watermark) and its command
option for printed review copies. Its checkbox belongs to 2.0.
Keep the 1.1 pilot independent of the create-mode delivery date.

Keep the existing style map for 1.0. Revisit [template profiles](architecture/template-profiles.md)
when routine template changes need more than style mappings.

After Release 1.0 acceptance, use the work PC results to
[choose between style mapping, Lua and C#](architecture/lua-export-filters.md#when-to-use-style-mapping-lua-or-c).
Consider a Lua export filter only for recurring Markdown cleanup that
style mapping cannot address. Verify with synthetic examples that
Pandoc exposes the required content first.

The first graphical interface will run on one person's computer. During
1.x, keep the [command line usable from other programs](modular-markdown.md#calling-roundtrip-from-another-program).
Python packaging and browser work belong to 2.0. Consider shared hosting
in 2.x only if the team needs it.

## Release 1.0 boundary

Start with one source DOCX and a supported template profile. Keep the existing
single-file workflow. Add modular export, a clickable outline, document settings,
source linting, assembly checks and a report of actual changes.
For supported templates, [extract cover values into Markdown](modular-markdown.md#word-cover-and-markdown-front-matter)
and reuse the original Word cover layout when rebuilding. Use dummy cover
images for development and the actual local template on the work PC.
Allow an optional [local corporate logo](modular-markdown.md#optional-corporate-logo)
when restructuring. Keep URL downloads in the backlog.

- **Normalize** preserves authored content, order and identity while correcting
  supported styles, numbering and references with known targets.
- **Restructure** accepts intentional edits, new sections, exclusions and
  reordering. Verify the rebuilt document against the edited project.

### Release acceptance criteria

Use the [Release 1.0 definition of done](release-1.0-acceptance.md) for the
full checklist and [acceptable layout differences](release-1.0-acceptance.md#acceptable-layout-differences).
The release stays open until the evidence covers every item.

- Both workflows complete for both templates on the authorized Windows work PC.
- Desktop Word opens the results without repair. Refreshed fields and references are correct.
- Independent re-export shows no unexplained loss. Two unchanged exports produce byte-identical authored Markdown.
- Unsafe final builds are blocked and known limitations are documented.

## Keeping the work bounded

- During 1.0, add work only to fix defects, prevent loss or meet the stated
  release checks. Keep new ideas in the relevant brief or the
  [unscheduled backlog](backlog.md).
- Keep Word automation optional and validation callable independently of
  the CLI. Version the project format, keep authored files separate from
  outputs and use portable relative paths. Give referenced items stable IDs.
- Expand the next brief into tests and milestones only after the current
  release passes. A real installation guide should drive the 1.1 design.
  Defer general frameworks, inline conditional logic and service integrations
  until a concrete use case requires them.

## Reference documents

- [README](../README.md) and [Markdown authoring reference](markdown-specification.md)
- [Test fixtures and baseline](../fixtures/modular/README.md) and [milestone report template](milestone-report.md)
- [Engineering plan and earlier Word review evidence](../pandoc-plan.md)
