# Compare an original and a prepared Word document

Use this check to see what changed after document preparation. It runs
the packaged RoundTrip linter twice by default. Revision isolation and fresh normalization
start desktop Word. The checks leave the inputs intact and keep results local.

Use **PowerShell 7.4 or later** on Windows. Start `pwsh` in the repository
root after pulling the current version. The package includes the executable.
You do not need a style map, Python, Pandoc or the .NET SDK for this check.
The script uses the default style and marking settings for both documents.
It restores any existing RoundTrip environment settings afterward.

## Prepare and compare a fresh copy

From the repository root in PowerShell 7.4 or later on Windows with desktop
Word, run this on a trusted document. It defaults to `C:\tmp\test01\sip.docx`.

```powershell
.\scripts\Compare-WordDocuments.ps1 -NormalizeFresh
```

This runs all eight operations on a copy, including accepting tracked changes
and removing comments. It compares that first pass with an accepted copy,
runs all eight operations again on the prepared document, then lints both
passes with the packaged Windows executable. Allow time for two Word runs.
Supply `-Original` for a different source outside Git. Omit `-Prepared`.

Every run keeps a new private `review-<id>` directory beside the source.
Leave earlier runs in place for comparison. The directory contains

- `prepared.docx` and `second.docx`, each with a `.normalization.json` report
- `normalization.log`, `second.log` and the combined `comparison.txt`
- A nested `review-<timestamp>-<id>` with lint reports, annotated documents,
  a run record, `summary.txt` and `delta.txt`. In this nested report
  **Original** means pass 1 and **Prepared** means pass 2.

Keep all files on the authorized PC. A failed run may contain partial results.
After the reference checks, the console prints **Review file** and the full
path to the completed `comparison.txt`. This path stays out of the report. The historical
SIP totals provide context only. Other documents have their own baselines.

Operation 5 requires **Caption - Figure**. New eligible body captions use
STYLEREF and SEQ Figure fields with a placeholder. Simple typed numbers in
Caption or Caption - Figure paragraphs can become live numbers without
replacing the title. Existing fields, ambiguous numbering, cover images
and images in cells require separate review. No images are moved. A valid
chapter number still requires correctly numbered headings.

Read **Step 2** in the semantic comparison. The fresh revision line
applies to pass 1. The repeat line covers pass 2. A bulk acceptance warning refers to the
separate baseline copy.

- Each changed cell gets one primary difference in priority order.
  **CellLayout** means a missing counterpart, **OpaqueXml** an unsupported
  field structure, **FieldCode** different instructions, **VisibleText**
  different normalized text, **Paragraphs** different paragraph counts,
  **SpecialChars** different counts of breaks, tabs or nonbreaking hyphens,
  and **OtherCell** the remainder. Multiple differences can coexist.
- For a single unmatched table per side, **SourceOrdinal** and **TargetOrdinal**
  count top-level tables from one. Zero means no unique location. Word reports
  the start page and layout section when table counts agree. These are local
  hints, independent of heading numbers and caption numbers.
- **PlaceholderNew**, **PlaceholderKept**, **PlaceholderReplaced** and
  **PlaceholderOther** divide destination placeholders by whether the
  paired source had no recognized caption, a placeholder, another caption
  or no individual pair. **EarlierCaption** flags a preceding numbered
  caption behind a placeholder. Check for a duplicate before assuming a
  title was lost. **OtherWording** excludes destination placeholders.

### Reading the repeat check

1. **EmptyAdded** and **EmptyRemoved** require one identifiable blank
   paragraph in a changed cell. First, middle and last indicate its position.
   **EmptyFormatted** counts those with explicit paragraph or run properties.
   **ParagraphUnknown** is broken down into **RepeatedBlank** for
   indistinguishable adjacent blanks, **MultipleParagraphs** for count
   differences larger than one, and **ContentBoundary** when a single
   empty insertion or removal fails to explain the paragraph sequence.
2. **Candidates only** compares a single unmatched table on each side.
   Counts show direct rows and cells, descendant tables and image placements.
   The other checks cover ordered embedded image bytes, field instructions,
   visible paragraph text and selected layout elements. **wording** compares
   direct paragraph text per cell, including nested cells in document order.
   It ignores empty paragraphs and joins paragraphs with a space. Text
   inside wrapped content can require separate inspection. Unknown media and
   differences require review. Matching candidates do not prove identity.
3. Operation 4 preserves an earlier caption across one blank Normal or
   Body Text paragraph above a top-level table. It leaves the spacer in
   place. For missing captions it splits the preceding body paragraph at
   its end mark outside the table. Unsupported boundaries and ambiguous
   nearby captions are logged for review. A change to the table range text
   during insertion stops the run and discards the temporary copy.
4. **Repeat structural check** compares body text by paragraph, table and
   paragraph structure, selected styles, fields, media and revision counts.
   Equivalent Word field encodings can match. Stable does not guarantee
   identical pagination, formatting, headers or footers. Check for zero
   additional joins and captions, verified revisions and matching lint totals.
5. **Field stream** compares body instructions in order. The report groups
   differences by known Word field type. It keeps raw instructions private.
   **instruction** counts unmatched pairs after normalizing spacing outside
   quotes. **spacing** counts additional differences in the raw codes.
   **added** and **removed** count the remaining surplus on either side.
   **argument** and **switches** compare first arguments and trailing tokens
   for REF, PAGEREF, NOTEREF, SEQ, STYLEREF and DOCPROPERTY. These counts can
   overlap. **reordered** indicates a different sequence within a type with
   the same set of instructions and occurrence counts. A changed stream with
   no type differences can reflect ordering across types or field boundaries.
   Counts identify differences across a group and cannot prove which specific
   reference was edited or why.
6. The **Diagnostic** table lists every lint code seen on either pass.
   Change is pass 2 minus pass 1. A zero total difference can hide a change
   from one code to another. Equal code counts can still refer to different
   locations. Use the private annotated copies for that level of detail.

### Reading the reference checks

The last two sections of `comparison.txt` compare the first prepared file
with the second. They use the saved main document XML. They do not update
links or remove any conversion blockers.

**PAGEREF destinations** checks the bookmark behind each page reference.
Pass1 and Pass2 count recognized page references. The script pairs them by
body block and order within the block and checks the source offset and
block content. It compares destination block number, text and structural
markers, and both bookmark offsets. A match is structural evidence only.
It cannot verify printed page numbers or whether the author intended that
destination.

| Result | Meaning |
| --- | --- |
| RenamedSame | The name changed and the measured destination stayed the same. |
| Generated | Subset of RenamedSame where both names start with `_Toc`. This convention suggests a generated link. |
| Unchanged | Same target name and measured destination. |
| Different | Destination position or block content changed. Review before assuming a broken reference. |
| Missing | A recognized target could not be found in the main document. |
| Unresolved | A malformed, duplicate, column or multi-block range, or an unsupported field prevents comparison. |
| Unpaired | The source slot is absent on one side or its context changed. |

**DOCX006 evidence** counts findings separately from distinct body blocks.
Unmapped findings have no usable block number. Tables, Nested, Images and
Hyperlinks count affected blocks with those features and can overlap.
Every mapped block falls into one bookmark group, in priority order.

1. **InvalidBlocks** contains an endpoint with an ambiguous or incomplete range.
2. **BoundaryBlocks** has a range crossing or enclosing the block.
3. **ContainedBlocks** has only complete bookmarks within the block.
4. **NoBookmarkBlocks** has no detected bookmark involvement.

Internal, Crossing and Enclosing count range encounters, so one bookmark
can contribute to multiple blocks. Field rows count instructions starting
inside affected blocks. FieldCrossing counts multi-block fields touching
them. Local, Inbound and Outbound count REF, PAGEREF, NOTEREF and internal
hyperlink anchors relative to those blocks. LinkedBlocks counts distinct
blocks involved in detected inbound or outbound references. UnresolvedLinks
counts unknown or invalid targets referenced from those blocks. Headers,
footers, external links and other stories require separate review. A
contained bookmark can still have readers elsewhere in the document.

Keep the input files and reports private. The two sections print counts
and fixed labels without bookmark names, field arguments or document text.

## Isolate tracked table changes

For the two SIP paths below, use this command in PowerShell 7.4 or later
on Windows with desktop Word installed. Use trusted files.

```powershell
.\scripts\Compare-WordDocuments.ps1 -IsolateRevisions
```

This mode prints counts and structural revision evidence without document
text. It does not run lint or the normalizer.
It opens a temporary copy of the original in a separate Word session,
disables macros and link updates on open, accepts revisions, saves the
copy and checks both input hashes. The temporary folder is removed on
exit. Use `-Original` and `-Prepared` to supply other paths.

- **Step 1** is Accepted minus Original. This includes Word's open and
  save behavior. **Step 2** is Prepared minus Accepted. It compares
  existing files and cannot prove which operation caused a change.
- **WholeMarked** counts top-level tables marked for removal, including
  tables with every direct row deleted. **NestedMarked** includes tables
  inside a deleted parent row. **PartialTables** counts surviving tables
  with deleted direct rows. **RevisionMarkers** counts common body XML
  revision elements. A residual warning means acceptance was incomplete.
- **Exact** and **NestedExact** count unique matches of ordered row and
  cell text after excluding deleted rows and deleted or moved-from text.
  Nested tables are compared separately. **JoinBoundaries** counts seams
  where adjacent source tables match one destination table in row order.
  A repeated header removed during preparation can prevent a match.
- **Ambiguous** includes repeated, textless and competing matches.
  **Unresolved** and **NestedUnresolved** are unmatched source tables.
  **TargetUnmatched** counts destination tables without a confident
  match. These counts alone cannot establish data loss, visual fidelity,
  field preservation or image placement.

### Semantic comparison

The same command prints a second comparison. **Step 1** compares the
original with Word's accepted copy. **Step 2** compares the accepted
copy with the prepared file. Send the output from **Semantic comparison**
through the end for the follow-up review.

- **PairedTables** counts top-level pairs. The script reserves unique matches by
  visible row text, compares remaining cell content, then uses the nearest recognized heading to disambiguate
  repeated content or pair a unique title in that heading. **JoinedSources**
  counts tables in recognized joins. **Unpaired** includes unresolved
  matches, including the **Ambiguous** subset. Caption and cell changes
  are measured on pairs. **Placeholders** counts destination table
  captions containing the placeholder, even on unpaired tables.
- **ExactRecovered** counts pairs with unique matching visible rows and
  different cell signatures. Field targets still get checked. **Unpaired**
  is split into **NoText** (no usable row text), **Ambiguous** (competing
  or repeated matches), **Conflicting** (matching content already claimed)
  and **NoMatch** (no remaining match).
- **FieldResults** counts paired tables with different visible row text
  but matching normalized cells. **RefreshedCells** counts those cell
  positions. Recognized REF, PAGEREF, STYLEREF, SEQ, PAGE and NUMPAGES
  fields retain instructions and targets while cached results are ignored.
  Whitespace normalization can also account for a match. **CellChanges**
  and **ChangedCells** count tables and positions with differences that
  remain. A shifted row can affect many positions.
- **SameTitles** and **WordingChanges** compare title text after removing
  recognized labels, numbers, leading parenthesized marks, extra spaces
  and terminal punctuation. Renumbering, label differences, marking
  changes, spacing and punctuation are separate signals and can overlap.
  Parenthesized text may be part of a title. Missing or unrecognized
  numbered captions can appear as additions or removals.
- **Beyond row matches** subtracts semantic join boundaries from reported
  joins. **Beyond net drop** subtracts the net top-level table decrease.
  Repeated locations count extra actions on the same reported page and
  layout section. The historical report cannot identify a specific failed
  join from those counts alone.
- For one residual body marker, the script reports its XML location in
  the accepted copy. It compares the marker XML and paragraph text with
  both inputs, allowing a separate match when only the revision ID differs.
  An absent signature can reflect changed XML or text. It cannot establish
  that Word created a new revision. If Word sees one revision on reopening
  a second disposable copy, the script tries accepting it individually,
  saves that copy and reports Word counts before saving and after reopening,
  plus tracked markers in the saved body XML. The accepted baseline stays
  intact. Its residual warning can coexist with a successful trial.

For future runs of `Normalize-WordDocument.ps1`, operation 1 checks the
temporary output after all edits. It tries remaining revisions individually
once and verifies the saved file. Check `revisionCleanup.verified` in the
private JSON report. False means review is still needed. The cleanup record
is null when operation 1 was omitted. Operation 6 counts a join only after
Word shows one fewer table at the expected boundary with the combined row
count and identical ordered text. If verification fails, the script stops
and discards the temporary output. Existing prepared files stay unchanged.

## Get just the delta counts

For the two SIP paths below, run this from the repository root in PowerShell 7.4 or later.

```powershell
.\scripts\Compare-WordDocuments.ps1
```

It runs the comparison, saves `delta.txt` beside `summary.txt` in a fresh
review folder and prints just the counts. If you already have a completed
review open in the same PowerShell session, reuse it instead.

```powershell
.\scripts\Compare-WordDocuments.ps1 -Run $run
```

Use only your own trusted run folder. Replay checks both input hashes and
prints the counts without changing that folder. For a different pair use
`-Original` and `-Prepared` on the comparison command.

### Reading the delta

- **LiveUnmatched** counts original embedded image placements without an
  exact byte match in the prepared copy after excluding tracked deletions
  and move sources. A recompressed or replaced image can be unmatched.
- **DeletedUnmatched** and **MoveSourceUnmatched** count unmatched original
  placements marked for deletion or as move sources. The script matches
  live copies first. Repeated uses count separately. The counts are
  consistent with possible causes and cannot prove editing intent.
- **UniquePositionChanges** compares table order, physical row and cell
  for images used once on both sides. Joining tables or shifting rows
  can change these coordinates. Positions outside tables are grouped.
  **UnresolvedImages** includes linked or unavailable images excluded
  from byte matching. No external links are opened.
- **Nested text** compares normalized nested cell text. **Table titles**
  compares stored titles ignoring common numbering prefixes. Edited
  wording can appear on both sides as unmatched and new.
- **Reported joins** and added captions come only from a matching
  `<prepared>.docx.normalization.json` beside the prepared file.
  The report records paths, so these values are historical evidence.
  Missing reports are shown as unavailable.
- Counts use the main document body. Revision values count XML markers.
  Diagnostic rows such as `006 Image` count findings mentioning a cause.
  One finding may have several causes. Merge widths count regions spanning
  that number of grid columns. No filenames, hashes or document text
  appear in the delta. Review counts before sharing.

## 1. Put both documents on the work PC

Save and close both files in Word. Keep both outside Git in a private,
writable folder with enough room for reports and two annotated copies.

| File | Contents |
| --- | --- |
| `C:\tmp\test01\sip.docx` | Original Word document before preparation |
| `C:\tmp\test01\sip-normalize01.docx` | Existing prepared copy created with operations 1–8 |

Use your actual paths if the names differ. Both inputs must already exist.

## 2. Run one comparison

The script verifies the executable, records both input checksums, then
creates a new timestamped review folder beside the original. You can run
this repeatedly in the same window. Each run preserves all earlier results.

```powershell
$run = .\checks\document-preparation\Invoke-PreparationReview.ps1 `
    -Original C:\tmp\test01\sip.docx `
    -Prepared C:\tmp\test01\sip-normalize01.docx
```

The console displays the private folder path and the comparison. A completed
comparison can include conversion blockers. Lint exit 1 means blockers
were found. Exit 2, missing or inconsistent results, or a changed input
make the run incomplete. Check the printed folder's `run.json` and the
affected input's `console.log` locally. A failed run has no valid summary.

## 3. Inspect the results

| Output inside the run folder | Purpose |
| --- | --- |
| `delta.txt` | Image matching, structure changes and diagnostic causes |
| `summary.txt` | Aggregate comparison by severity, code and document statistic |
| `run.json` | Completion status, private paths, executable hash, options, input hashes, exit codes, timings and any failure |
| `Original\` and `Prepared\` | Separate reports for each input |
| `issues.html` in each folder | Search findings and expand **Table inventory** |
| `issues.json` in each folder | Full findings, statistics and table inventory |
| `annotated.docx` in each folder | Disposable copy with comments on errors and warnings |
| `console.log` in each folder | Full linter output |

Open the prepared report and annotated copy first. Compare them with the
original when a finding needs more context.

```powershell
Invoke-Item -LiteralPath "$run\Prepared\issues.html"
Invoke-Item -LiteralPath "$run\Prepared\annotated.docx"
```

To redisplay a successful comparison without linting again, use the same
window or set `$run` to the saved review folder path in a new window.

```powershell
.\checks\document-preparation\Show-PreparationSummary.ps1 -Run $run
```

**Change** is prepared minus original. A negative count means fewer
findings or objects. Check unexpected losses of images or tables even if
errors decline. Fewer findings alone cannot prove preservation. Counts
for DOCX007 and DOCX201 represent flagged locations. Total section breaks
and individual Word revisions are unavailable in this comparison.

## 4. Reply using the checklist

Use short answers such as `1a yes, 1b pass, 2a no, 4c N/A`. Use N/A if
a finding is absent. For failures, name the input and diagnostic code.
Review `summary.txt` before sharing any counts and follow workplace rules.
Keep raw logs, paths, screenshots, reports and Word documents on the work PC.

| ID | Check |
| --- | --- |
| 1a | Did both sets of reports and the comparison appear? |
| 1b | In run.json, does each input's before hash match its own after hash? |
| 2a | Do sampled stored table captions match Word's List of Tables? |
| 2b | Do inferred subsection numbers and titles match Word? |
| 3a | Do sampled tables show the right number of merged regions? |
| 3b | When you expand a merge count, do the spans match the actual columns covered? |
| 4a | Does DOCX021 explain the problem when you press Alt+F9 to inspect caption fields? |
| 4b | Does DOCX006 identify the embedded image or conflict at the right location? |
| 4c | Does DOCX201 identify the tracked change, including formatting if present? |
| 4d | Can you locate DOCX007 with Show/Hide ¶ and verify its break type and orientation? |

See the [linter guide](../../docs/linter-quick-start.md) and the
[standalone investigation](../../docs/word-document-preparation.md#diagnostic-plan).

## Developer regression check

Run `pwsh -NoProfile -File checks/document-preparation/Test-RevisionIsolation.ps1`
for synthetic table matching and, on Windows, desktop Word acceptance.
Run `pwsh -NoProfile -File checks/document-preparation/Test-PreparationReview.ps1`
from the repository root. It uses disposable copies of the synthetic pump
sample. Windows uses the packaged executable. macOS requires a local Debug
build and uses a temporary launcher. Work PC runs are retained automatically.

### Retain synthetic fixtures

The four standalone tests normally clean up their temporary folders. To
keep generated documents and reports for later investigation, run these
commands from the repository root in PowerShell 7 on Windows with Word.

```powershell
.\checks\document-preparation\Test-Preservation.ps1 -KeepFiles
.\checks\document-preparation\Test-PreparationReview.ps1 -KeepFiles
.\checks\document-preparation\Test-RevisionIsolation.ps1 -KeepFiles
.\checks\document-preparation\Test-FreshNormalization.ps1 -KeepFiles
```

Each test prints its new directory under `$HOME\RoundTrip-TestFiles`.
Revision isolation includes the semantic comparison cases. Keep the run
folder and Git commit together when reproducing a failure. The option
retains the test workspace, including failed runs. Internal temporary Word
copies and files deliberately deleted in failure tests are still disposable.
Remove old run folders when no longer needed. Keep generated artifacts out
of Git. The test code and assertions recreate the synthetic examples.
