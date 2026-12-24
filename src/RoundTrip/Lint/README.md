# Lint a Word document before conversion

[Windows quick start and all lint options](../../../docs/linter-quick-start.md)
includes a sample Word copy with comments and a command for all three outputs.

Run `lint` on the source DOCX to find likely conversion problems while you can still correct them in Word. Each finding includes a rule ID, severity, heading path, location, excerpt, issue and suggested correction. The scanner reads the file with the Open XML SDK. It does not run Word or Pandoc, update fields, follow external links or edit the source.

Use trusted local documents. This is a conversion review tool, not a security scanner. The reports contain document text. Store them and any annotated copies with the same care as the original.

## Table inventory

Every lint run includes document statistics and a table inventory. No
extra switch or Word session is required. Expand **Table inventory** in
the HTML report and search for a caption, heading title or location.
Typing a normal hyphen matches a Word nonbreaking hyphen. The console
prints compact rows. JSON includes `statistics` and `tableInventory` with
a `mergedRegions` array for each table.

- **Stored caption** uses the saved caption text above the table, including
  cached field results. Search by title when numbers are stale. Duplicate
  captions stay separate. Check Word for current numbering, List of Tables
  membership and displayed page numbers.
- **Location** includes the inferred heading path and a position such as
  Table 2 in section. This means the second table under that heading.
  Nested tables also show the containing row and cell. Block numbers
  identify positions in the document body. Front matter is labeled separately.
- **Merged regions** counts each rectangle once. Expand a count for the
  starting row and grid column, height in rows and width in columns.
  Coordinates start at 1. A two-column merge in a four-column table shows
  two columns. A combined merge spanning two rows and two columns is one
  region. The inventory describes stored geometry and makes no repairs.
- **Images** counts stored picture placements in the main document,
  including front matter. Reusing a picture counts each placement. An
  image in a nested table counts only under that table. Headers, footers,
  separate notes and alternate fallback copies are excluded.
- **Findings** count individual issues. **Affected blocks** counts distinct
  body locations with findings, excluding document-wide issues. Several
  cell warnings can belong to one top-level table. Nested tables appear
  separately in the inventory but share their containing block for findings.
  Inventory totals include tables with no findings, including cover tables.

A merge or an image alone does not establish an error. Use the finding
and its location to decide whether to edit a working copy.

## Review history warnings

| Code | What to review before export |
| --- | --- |
| DOCX201 | Supported tracked edits become accepted text. Reject unwanted edits in a Word working copy first. |
| DOCX202 | Comment threads are omitted from Markdown. Apply suggestions you want to keep before exporting. |

DOCX201 lists each kind of tracked edit found at the reported location.
Repeated insertions in one paragraph produce one warning. A move can
appear twice, once at the original location and once at the destination.
The warning count therefore measures affected locations, not Word’s
revision count. The comment covers the paragraph, including when only a
few characters changed. Nested tables may have a table-level warning.

1. Locate the heading and excerpt in the working copy. For a table,
   use the row, cell and paragraph when available.
2. In Windows Word, choose **Review → All Markup**. Under **Show Markup**,
   include all reviewers, insertions and deletions, and formatting.
3. For **paragraph formatting**, inspect settings such as alignment or
   spacing. For **character formatting**, inspect the text formatting.
   The wording may look unchanged. Open the Reviewing Pane if needed.
4. Turning off Track Changes leaves earlier edits in place. Reject any
   unwanted changes in a working copy before exporting. Supported edits
   are accepted on export. A separate conversion error still needs review.

Lint leaves the source unchanged. Export the working document, since an
annotated lint copy also contains diagnostic comments. See
[Comments and Track Changes](../README.md#comments-and-track-changes)
for snapshot locations and current cleanup limits.

## Before splitting into chapters

From `tools\windows`, run
`.\RoundTrip.exe lint .\pump.docx --report .\issues.html` with a fresh path.
Expect one DOCX201 warning under Procedure, paragraph 1. It lists an
insertion and a deletion together. In Word, review each tracked
edit before accepting the exported text. Use the heading title and excerpt
when inferred numbering differs from Word. Resolve errors and rerun lint
on a saved copy. Then [export the project](../README.md#export-a-modular-handbook)
and run `check` with `-Final`. A clean source lint cannot confirm a supported
cover profile, an edited outline or the final layout.

## Windows pilot

Extract the lab kit, open PowerShell in the extracted folder and use a fresh directory for each review. Use its style map only with the two bundled synthetic probes. Omit the environment variable for the public pump sample. Real templates require a separate map on the authorized work PC.

```powershell
$env:ROUNDTRIP_STYLES = (Resolve-Path .\styles.json).Path
New-Item -ItemType Directory -Path .\review01
.\RoundTrip.exe lint .\probe1.docx --report .\review01\issues.html --report .\review01\issues.json --annotate .\review01\comments.docx
$LASTEXITCODE
```

To stop using the map in this PowerShell session, run
`Remove-Item Env:ROUNDTRIP_STYLES -ErrorAction SilentlyContinue`.
The pilot runner uses its own settings. Lint is a separate step before the two Word cycles.

## Run from source

From the repository root with the .NET 10 SDK, run any of these commands. Replace the sample filename with your DOCX path.

```sh
dotnet run --project src/RoundTrip -- lint source.docx
dotnet run --project src/RoundTrip -- lint source.docx --report issues.html
dotnet run --project src/RoundTrip -- lint source.docx --report issues.json --annotate review.docx
```

The console summary is always printed after a completed scan. All file outputs are optional. The parent folders must exist. The command refuses to overwrite existing outputs. The same run can create both report formats and a review copy.

| Exit code | Meaning | What to do |
| --- | --- | --- |
| 0 | No error-level findings | Review warnings and informational items before exporting. |
| 1 | At least one likely blocker | Follow the owner's next step and run lint again. Reports are still written. |
| 2 | The command could not complete | Check the arguments, file access, style profile and diagnostic. A partial output set is possible. |

## Who handles a finding

Severity tells you whether conversion is blocked. The category and owner
tell you who should act first. Search the HTML report by owner to group work.

| Category | Owner | Next step |
| --- | --- | --- |
| Converter limitation | Developer | Keep the original intact. Report the code and structure using a safe example. |
| Template configuration | Template maintainer | Check the template layout and local style mapping before editing the document. |
| Safe automatic correction | RoundTrip | Check the proposed change at export and verify the result in Word after import. |
| Author decision | Author | Review the indicated passage and decide what the document should say or contain. |

Lint only reports findings. For example, DOCX024 can be a warning that
RoundTrip can handle on import, or an error requiring an author to resolve
a conflicting heading. Check the severity and next step together.

## Find and correct an issue

For example, the synthetic pump document produced this finding.

```text
[Warning DOCX106] Caption title is unfinished — 2 Equipment › 2.2 Layout / Paragraph 4
  Author decision | Author
  “Table 2‑3  [caption needed]”
  Caption title is unfinished.
  Replace the placeholder with a descriptive title.
```

1. Open the HTML report locally. Filter by severity or search for a heading, rule ID or excerpt. Expand a section to see its findings.
2. In Word, use the Navigation pane to find the heading title, then search for the quoted text. In the annotated copy, use **Review → Next Comment**. Comments group findings at the same location. Protection conflicts attach to the first identifiable conflicting paragraph. Whole-table findings without a specific anchor use the first paragraph in the table. Document-level findings use the first available paragraph.
3. If the author needs to edit the document, use a working copy. For a caption, keep the live number fields and edit the title. Save, close and lint again using fresh output names. Keep the annotated copy for review only.
4. Run `export` on the corrected DOCX. Use `check` on the exported Markdown before import. Neither command runs lint implicitly. A clear lint report does not guarantee export, import or visual fidelity.

For a tracked edit in a table, the report can show a location like
`Appendix B – Parts › B1 Inventory / Table 1, row 2, cell 2, paragraph 2`.
The table caption follows the coordinates when recognized. Look for the
quoted text in that cell. If several sections have the same title, use
the parent heading in the path to distinguish them. Document-wide findings
have no single affected paragraph. Nested tables can have a whole-table
location instead of a cell address.

**Location conventions.** Heading numbers are inferred by counting recognized headings in document order. Actual Word numbering can differ after overrides or restarts. Heading titles and excerpts are the best search keys. Paragraph and table counts restart at each recognized heading. Paragraphs include blank and drawing paragraphs. Row, cell and cell-paragraph positions are one-based XML positions. Merged cells can make these differ from visual columns.

### Protected tables

DOCX301 identifies protected contents such as an embedded image or nested
table. The original object stays in the source snapshot. Keep its marker in
Markdown. An image alone does not require correction.

DOCX006 can identify both the protected content and the conflicting elements
elsewhere in that table. For example, an image in paragraph 2 may be followed
by STYLEREF and SEQ Figure fields in paragraph 3. The report gives each
location. A single finding can describe more than one field. Follow the
comment to the first conflict and check the remaining locations in the report.
A stored caption can contain a stale number. Confirm it against the heading
and cell positions before editing.

If appropriate, move an instructional screenshot and its caption below the
table on a working copy and insert a live cross-reference in the relevant
instruction. Check the result in Word and lint again. The linter never
moves images, removes fields or changes the source.

## Rules and limits

Use the [individual rule reference](../../../docs/linter-reference.md)
for the meaning, owner, remedy and conversion impact of each finding.

Maintainers edit [rules.tsv](rules.tsv), one row per code and severity.
The tab-separated columns are code, severity, title, category, owner,
explanation, action and conversion impact. From the repository root run
`python checks/check_lint_catalog.py --write` to regenerate the guide.
Run it without `--write` to check coverage and detect stale documentation.

| Codes | Coverage |
| --- | --- |
| DOCX001–008 | Style definitions and configured mappings, explicit Roman front-matter boundary, empty body, unsupported blocks, locked-object conflicts, review markup, section topology and missing main chapters |
| DOCX011–016 | Appendix title and style mismatches, empty or duplicate heading targets, undefined paragraph styles and appendix levels beyond six |
| DOCX021–026 | Likely typed or incomplete caption fields, separator, placement, chapter context and incorrect main-chapter lookup inside appendices |
| DOCX031–037 | Broken hyperlink relationships, unsupported link schemes, missing bookmarks, unclosed or unsupported fields |
| DOCX041–042 | Linked or missing image relationships |
| DOCX101–109 | Heading gaps, possible typed numbers and references, empty standard sections, missing or unfinished captions, merged cells and boundary review |
| DOCX110–111 | Recognized table or figure caption uses a different paragraph style from the local map |
| DOCX112–113 | Automatic instruction table repair or possible continuation requiring review |
| DOCX114 | Caption label, sequence or placement needs review |
| DOCX115–117 | Typed substeps, mapped cell styles and repeating headers |
| DOCX118–119 | [Header identifiers and conflicting page markings](../../../docs/architecture/template-profiles.md#styled-covers) |
| DOCX201–204 | Tracked edits, body comments, highlighting and possible missing portion marks |
| DOCX301 | Objects expected to become locked placeholders |

**DOCX024** means an appendix caption still looks up the main chapter.
A warning names the numbered section RoundTrip can use. Check the proposed
correction in `export-report.md` and the completed correction in the import
console or split report. Refresh the fields in Word and check the number.
An error blocks conversion. Check the appendix letter, numbered heading,
style mapping and matching Table or Figure sequence before retrying.
Changing the displayed number alone leaves the field pointing at the chapter.

The portion check activates when configured marks appear in the body. Set `ROUNDTRIP_MARKS` to comma-separated names without parentheses. Defaults are `PUBLIC,SAMPLE`. A human must decide which mark applies. Missing table captions in standard reference sections are intentionally suppressed.

The scanner targets the converter's main-body conventions and optional style aliases. It cannot infer every custom heading style or inspect every story in a DOCX. It does not evaluate live fields, calculate page numbers, compare all style definitions, validate every package relationship or resolve visually overlapping shapes. Stored results may be stale. A heuristic warning can be intentional. No automatic fixes are applied.

HTML and console reports include a document-wide count for each severity
and code that occurs. The console prints the breakdown after the details.
In HTML, select a code to filter by both severity and code. All clears the
filters. The summary stays fixed while the number of findings shown changes.
Counts represent occurrences, including multiple findings at one location.

JSON includes a `countsByCode` array with `severity`, `code`, `count` and
`title` for each group. Errors, warnings and informational groups appear in
that order, then by descending count and ascending code for ties. A clean
scan has an empty array. [Read saved counts](../../../checks/document-review/README.md#get-counts-from-an-existing-report)
from either report version.

JSON uses camelCase with `document`, `status`, `summary`, `errors`, `warnings`, `info` and `findings`. Each finding has `severity`, `code`, `category`, `owner`, `section`, `block`, `location`, `excerpt`, `issue` and `fix`. Block is the one-based direct child index in the main Word body, including front matter. Zero denotes a document-wide issue. Re-scan after editing because positions can change.

## Captions and lists

Check DOCX107 for a table missing its caption above and DOCX105 for a
picture missing its caption below. Check whether a table continues a prior
procedure or a picture is decorative before adding a caption.

For an existing caption, set the [caption style IDs](../../../docs/architecture/template-profiles.md#figure-captions-and-first-paragraphs)
in the local map. DOCX110 checks `TableCaption` and DOCX111 checks
`FigureCaption`. A missing role disables the corresponding style check.
For example, if the finding names Caption and recommends Caption - Figure,
apply the recommended paragraph style to the existing caption. Keep its
number fields. Refresh the entire list in Word and verify the entry.
Lint cannot confirm rendered list membership.

### Caption numbers and placement

1. **DOCX021** — Press Alt+F9 in Windows Word to see field codes. Check
   for a visible Table or Figure label, then a STYLEREF chapter field
   followed by the matching SEQ Table or SEQ Figure field. Check the
   field named in the finding before replacing anything. An extra REF
   might be a cross-reference the author wants to keep. Move that
   reference into the surrounding text if appropriate. Press Alt+F9 again
   to see the numbers. A restart from Table 3-17 to Table 4-1 is valid.
2. **DOCX022** — Add a missing title or correct the separator. Use one
   or two ordinary spaces after the live number. Typing the title later
   is fine if the fields remain intact.
3. **DOCX025** — Check what follows the caption. Blank Body Text and
   Caption paragraphs alone do not break the pairing. If another caption
   follows, compare both titles and numbers with the table. A generated
   placeholder may also have DOCX106. Keep the intended caption and
   remove only a confirmed duplicate. Check layout before moving text
   or changing a section break.

Work on a copy. Refresh fields and lists in Word, then lint again.

### Possible table continuations

DOCX112 reports a [safe automatic join](../README.md#split-instruction-tables).
DOCX113 asks the author to review the boundary. Both identify the original
pair of body tables and the intervening break or paragraph. The finding
points to the second table. Check the continuation before adding a second
caption. Lint itself leaves the tables unchanged.

See [caption repair](../README.md#caption-repair) for DOCX114.
DOCX115 identifies likely typed substeps such as `1. Inspect the panel`.
A version such as `1.2.3` alone does not trigger it. The optional
[table paragraph mappings](../../../docs/architecture/template-profiles.md#table-paragraph-checks)
enable DOCX116 and DOCX117. Confirm exceptions in Word.

## Bookmark and section errors

**DOCX014** means two heading targets would use the same Word bookmark.
Check the bookmarks and their references. Identical heading titles alone
are permitted. RoundTrip retains supported IDs and assigns distinct IDs
to repeated titles without bookmarks. Keep those IDs when moving sections.
See [repeated section titles](../../../docs/markdown-specification.md#repeated-section-titles).

Word can place the end of a bookmark between paragraphs. Several bookmarks
can finish at the same place. RoundTrip preserves these ranges when each has
one matching start at the beginning of an editable paragraph, a unique name,
and a closing marker immediately after a paragraph. Normally, each endpoint
paragraph must have unique, nonempty text in the editable body.

One supported exception is a blank paragraph after a table and before a
separate section break and appendix title. Other bookmarks must start on
that blank and end at identifiable positions in the appendix. RoundTrip
checks the table cells, title and endpoint text before restoring the ranges.
Repeated endpoint text also needs a distinct following paragraph. Word may
save an endpoint at the start of a paragraph between the two paragraphs.
RoundTrip recognizes that position on the next export.

If you edit the anchoring text, table or surrounding structure, import may
stop rather than attach a bookmark to the wrong content. Review the range
in Word and make a fresh export if the source needs to change.

**DOCX005** identifies a body block the converter cannot handle. For a
bookmark error, inspect the range in Word and check any links or fields
that use it. Avoid deleting bookmarks just to clear the report.

**DOCX007** flags an unsupported pattern of interior breaks. Even one
portrait break can trigger it. Export supports no interior breaks or two
bounding one landscape section. Recognized appendix boundaries are separate.

1. Find the heading and excerpt in Word or open the annotated copy. A
   block number is an internal position in the file. Use the heading
   title when Word's numbering differs from the report.
2. Turn on **Home → Show/Hide ¶**. Look for the indicated break, such as
   Next Page or Continuous. The report gives the break's position among
   interior breaks, the following style and the next heading when adjacent.
3. Compare the orientation and paper dimensions in inches with the
   section ending at the break. Word stores its settings at the end of
   that section. The following section determines how it starts. An omitted
   start type defaults to Next Page. Missing orientation is shown as
   unspecified and dimensions appear only when both are stored.
4. Check the appendix title mapping before moving or deleting a break.
   Changing breaks can alter headers, footers and page numbering.

**Landscape sections** counts explicit landscape settings in the main
document, including front matter, appendices and the final section.
The console and HTML show the count even on a clean report. JSON uses
`landscapeSections`. One section can span many pages. Use Word to check
the actual pages.

## Offline report help

Select a finding title such as **Word comments detected (DOCX202)**
or use Tab and Enter to expand the explanation. The location, issue,
owner and immediate next step stay visible when help is collapsed.
Use the search box to find a title, code, excerpt or help text.

The [individual reference](../../../docs/linter-reference.md) and HTML
help use the same embedded rule catalog. No external files or network
connection are needed to read a saved report. Each JSON finding includes
a `title`. Keep using `code` and `severity` to identify an outcome in scripts.

### Acceptance checks

1. Test for missing catalog entries and stale generated documentation.
   Exercise both outcomes of DOCX024 and the DOCX202 warning.
2. Open the HTML file offline. Expand a code using the keyboard, find the
   corrective steps and verify that search and severity filters still work.
3. Use repeated headings and a table with multiple cells to confirm an
   author can find the passage using the heading path, local position and
   excerpt. Compare the report with the annotated Word copy. Label
   document-wide issues explicitly when no single paragraph is responsible.

## Future Word-assisted verification

The [standalone investigation](../../../docs/word-document-preparation.md#p1-word-locations)
prioritizes displayed heading numbers and pages in Windows Word. This
feature is planned outside the 1.0 release. Record locations after repagination on an unannotated
copy before refreshing fields, since comments and updates can move text.
If a passage cannot be matched reliably, keep its static location and
explain the uncertainty. Never guess a page number.

Next compare refreshed captions, contents and figure/table lists, and
inspect pagination. Distinguish one table flowing across pages from two
separate tables. Keep the original location separate from any page number
that changes during refresh.

The current lint command has no Word automation flag. A separate Windows
[COM review script](../../../checks/Invoke-WordFieldReview.ps1) now records
field values and comment anchors. Run it on an annotated copy and read
the [review instructions](../../../docs/windows-review.md#repeatable-word-com-field-check).
The following steps describe future integration with the linter.

1. Keep the static scan as the baseline. Give an optional Word adapter a disposable copy, a source hash and the JSON findings. Never open the original for automated editing. Keep the pre-update copy for comparison.
2. On Mac, invoke Word through AppleScript. Open the exact copy, verify its full path, then update individual document fields from the last index to the first. Earlier experiments found that updating the collection alone left some results stale. Direct Word commands avoid simulated F9 keystrokes. If Apple events are denied, ask the user to check **System Settings → Privacy & Security → Automation** for the requesting app's Microsoft Word permission.
3. On Windows, use a dedicated desktop Word COM session from PowerShell. Disable macro execution and automatic external-link updates before opening the copy. Update individual main-story fields in reverse order. Refresh the contents and figure/table lists, repaginate, and repeat once if page numbers change. Traverse relevant header and footer stories separately. Close the copy and release only the Word session the adapter created, including on failure.
4. Reconcile findings using heading paths, bookmarks and surrounding text. Word paragraph indices differ from DOCX block indices. If several passages match, report the ambiguity. Add actual list labels, page numbers and field results only when a match is reliable.
5. Compare before and after results for broken REF targets, caption prefixes, sequence restarts, list entries and stale pagination. Save the observed Word version, update passes, prompts and unresolved differences in a separate report. If Word is unavailable, access is denied or a prompt blocks automation, retain the static report and mark Word verification incomplete.

The [Windows review guide](../../../docs/windows-review.md) describes the current manual procedure. The [converter guide](../README.md) covers export, check and import.
