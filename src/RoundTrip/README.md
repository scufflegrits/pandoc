# Round-trip prototype

Start with the synthetic pump fixture. See the [Windows pilot](../../docs/windows-review.md) for controlled template review. The project requires .NET 10 and
Pandoc 3.13 on PATH or its absolute path in PANDOC. The fixture generator
uses Python with lxml. From the repository root, choose fresh output paths.

```sh
python3 checks/make_thin.py pump.docx
dotnet run --project src/RoundTrip -- export pump.docx draft
# Edit draft/body.md
dotnet run --project src/RoundTrip -- check draft draft/body.md
dotnet run --project src/RoundTrip -- import draft revised.docx
```

Export keeps a snapshot and its SHA-256. The last paragraph with explicit
lower Roman numbering ends front matter. The importer rebuilds the body in
Markdown order inside a copy. Front matter comes from the snapshot.
Use one pair of landscape markers only when the source has an interior
landscape section. Put each marker on its own line with blank lines around it.

Move, add or delete chapters, paragraphs and simple pipe tables. Keep a
`Table:` paragraph above each table and a `Figure:` paragraph below each
image. Move or remove existing images. To add a new one, put a PNG in
the export's media directory and use a new simple filename such as
`![](media/flow.png)`. Existing paths reuse the original embedded bytes.
When multiple drawings share one image, the builder assigns their original
sizes in source order. This includes reused EMF drawings. Reordering identical
image links does not tell the builder which size belongs to which caption.
Check those sizes after edits. Use PNG for new images.
Word may rename media on save. Start the next edit from the latest export.

## Table layout

Keep the caption identifier when editing an existing table. If the identifier
uniquely matches a source table and the row count, grid and cell spans match,
RoundTrip reuses its table and column widths, borders, cell margins, header
flags and cell paragraph styles. Cell text still comes from Markdown.
Formatting follows row and column positions. Check the result after
reordering rows. For multi-paragraph cells, keep the exported
`<br>` separators. Where the original paragraph count and stand-alone breaks
match, import restores each paragraph and its own style. Ambiguous cells
keep the generated formatting.

New, uncaptioned, reshaped and vertically merged tables use the existing
conversion rules. Locked tables stay protected. Inspect changed layouts
before publishing. The [style map](../../docs/architecture/template-profiles.md#figure-captions-and-first-paragraphs)
also controls the paragraph styles used for figure captions and body text.

### Caption repair

A live Table or Figure caption can have one or two spaces after its number.
RoundTrip checks the text immediately after the sequence field. A pair of
spaces later in the title cannot substitute for the separator. As elsewhere
in Markdown, repeated spaces in ordinary prose can collapse to one.

When a caption has a table below it or a picture above it, export uses
that object to resolve a conflicting Table or Figure label and sequence.
Check DOCX114 in the lint and export reports. Rebuild uses the mapped
caption style. Refresh both lists and check references in Word.
Between a picture and a table, review placement yourself. A conflicting
label and sequence there needs correction in Word. Missing fields and
uncertain appendix numbering can still block conversion.

### Split instruction tables

A single table can span several pages in Word. If an author has split
one procedure into two or more tables for pagination, run `lint` first.
The same checks run during single-file and split export.

- **DOCX112** identifies a continuation that export joins automatically.
  Check `export-report.md` for both original body table positions and the
  separator. These positions count from the start of the editable body.
  They are independent of Word caption numbers and local section counts.
- **DOCX113** means review the boundary in Word. Check repeated headings,
  step numbers and whether the tables describe the same procedure.
  Resolve an ambiguous continuation on a working copy and export again.
  A separate table may need its own caption. Existing checks can block
  unsupported section layouts or protected content.

Automatic repair requires matching column widths, one recognizable Step
column (Step, Step No. or Step #) and consecutive positive integers.
A period or closing parenthesis after the number is allowed. The next
table may repeat the same headings or begin with the next step. Export
keeps that first data row. It removes only a matching header.

Tables can be adjacent or separated by simple empty paragraphs, line
breaks or page breaks. A second caption or intervening prose stops the
match. Section changes, merged cells, automatic step numbers, drawings,
links and bookmarks prevent automatic joining.

Keep the exported bullet markers in instruction cells. For example,
`- Open panel<br>Check seal<br>- Close panel` gives two bullets.
Check seal starts on a new line inside the first bullet. Typed numbers
remain text. Review manual numbers after moving instructions.

For example, two tables containing steps 1–10 and 11–20 become one
Markdown table with one header and steps 1–20. The original caption stays
with the first table. Export does not invent a missing caption. The source
DOCX and snapshot stay unchanged. After rebuilding, check **Table Layout →
Repeat Header Rows**, verify the step order across pages and update the
List of Tables. A captioned procedure should appear once.

## How RoundTrip builds a Word document

When you import Markdown, Pandoc reads the text and formatting. A Lua
filter runs inside Pandoc to preserve instructions that RoundTrip needs
when it rebuilds the Word document. For example, the filter turns
`<!-- page-break -->` into a temporary marker. The C# builder replaces
that marker with a Word page break.

```text
Markdown (one file or assembled chapters)
    ↓
Pandoc reads the Markdown
    ↓
Lua filter (image.lua) processes the document inside Pandoc
    ↓
Pandoc writes a temporary DOCX
    ↓
C# and the Open XML SDK rebuild the body in a copy of the source
    ↓
Final Word document (.docx)
```

### What the Lua filter handles

| Feature | What the filter does |
| --- | --- |
| Images | Passes the image path to the builder so it can reuse an embedded picture or insert a new PNG. |
| Landscape sections and page breaks | Marks where a landscape section starts and ends or a new page begins. |
| Appendices | Checks the heading level and appendix letter and passes them to the builder. |
| Cross-references | Keeps internal link targets available so the builder can reconnect references in Word. |
| Table markings and captions | Passes marking-row instructions and the explicit `<!-- no caption -->` marker to the builder. |
| Review notes | Removes Markdown comments beginning with `<!-- review:` from the Word output. |
| Line breaks | Turns `<br>` into a line break. |
| Unsupported markup | Stops conversion when it encounters an unrecognized raw block or inline markup. |

**You do not need to install Lua separately.** Pandoc includes a Lua
interpreter. On Windows, keep [image.lua](../../tools/windows/image.lua)
beside `RoundTrip.exe`. Word-to-Markdown export uses Pandoc without this filter.

For developers, [Program.cs](Program.cs) passes the [source filter](image.lua)
to Pandoc with `--lua-filter`. [Assembly.cs](Assembly.cs) reads the temporary
document and turns the markers into Word content.

The [Lua export proposal](../../docs/architecture/lua-export-filters.md)
explores the reverse direction, starting with Word styles for warnings,
cautions, notes and tips.

## Source review

Use `lint source.docx` before export to find issues in the Word document. Use `check` after export to review Markdown. See the [linter README](Lint/README.md) for HTML, JSON and an optional annotated copy.

## Comments and Track Changes

The default policy for both single-file and split projects is to start
Markdown from the accepted text. Keep the original Word file for review
history. Use Git commits, diffs and pull request discussions for later
reviews if your team uses version control. No extra switch or frontmatter
setting is needed.

### What happens today

1. **Before export**, run the [source linter](Lint/README.md). Review
   DOCX201 for tracked edits and DOCX202 for comments. Reject unwanted
   changes and apply any useful suggestions on a working copy in Word.
   Deleting a comment does not carry out the suggestion it contains.
2. **During export**, RoundTrip works on a copy. It keeps inserted text
   and move destinations, removes deleted text and move origins, and keeps
   the current formatting for supported run and paragraph changes. It
   removes body comment markers. Unsupported structural revisions can
   stop export. Resolve those in Word and export to a fresh folder.
3. **After export**, check `export-report.md` for body comment and revision
   element counts. One redline can involve multiple elements. The counts
   do not include a transcript of the review.
4. **Before sharing a rebuilt DOCX**, inspect it in Word. Check comments,
   revisions and the Track Changes setting, including front matter,
   headers and footers. A successful `-Final` check does not yet certify
   that all review data has been removed.

The snapshot is an unchanged copy of the export input. Single-file projects
store it at `source.docx`. Split projects store it at `.roundtrip/source.docx`.
Keep the snapshot and checksum intact for reconstruction. Anyone who can
read the snapshot can also read the original comments and deleted text.
Review what you stage in Git or share with others, including hidden folders,
lint reports and annotated copies.

### Agreed final output policy

The target is to accept all tracked changes, delete all comments and
replies, and turn off Track Changes in the rebuilt document. Final
verification must reopen the DOCX and check for remaining revisions,
comments, associated reviewer metadata and enabled tracking across the
document. Report any unresolved item and block final publication until
it is resolved. [Whole-document cleanup and verification](../../docs/roadmap.md#review-history-cleanup)
are still planned.

## Outline preview

Run from the repository root. No snapshot, Word installation or Pandoc
is required. The optional JSON report needs a fresh filename.

```powershell
.\tools\windows\RoundTrip.exe outline .\fixtures\modular\valid\Handbook
.\tools\windows\RoundTrip.exe outline .\fixtures\modular\valid\Handbook --report "$env:TEMP\handbook-outline.json"
```

The [sample outline](../../fixtures/modular/valid/Handbook/document.md)
produces six files and ten headings. Startup appears at 2.1. Outdent its
link by two spaces in a disposable copy to make it chapter 3. Local
subheadings appear before nested files. Excluded entries are listed separately.

Use UTF-8, one link per line, forward slashes and exact filename case.
Use the form `- [Label](chapters/example.md)` and two spaces per level.
Put comments on their own lines. The file's first heading supplies the
title. Use ATX headings (`#` through `######`) and a single H1 per file.
The preview ignores headings in fenced code blocks. Keep headings simple.
It does not render inline formatting or interpret arbitrary Markdown.
Links, junctions, parent paths and nested document.md files cannot be included.

The optional [header](../../docs/modular-markdown.md#document-settings)
supports flat, one-line settings. Use plain strings, single quotes for literal
values or JSON-style double quotes. The format version is the integer 1.
Preview shows the declared values or defaults. It does not read a Word
profile, enforce mode-specific edits or validate references or images. Use the modular check below for links and images.

Exit 0 includes warnings about stale labels and unlisted Markdown files in
content folders. Exit 1 means the outline or an input file needs correction.
Exit 2 means invalid command arguments or an unwritable report. A requested
JSON report includes settings, source locations, headings, excluded files,
counts and findings. Keep it private if the project contains sensitive data.

## Assemble a Markdown body

From the repository root, choose a new file in an existing folder.

~~~powershell
.\tools\windows\RoundTrip.exe flatten .\fixtures\modular\valid\Handbook .\handbook.md
~~~

The output follows the active outline, adjusts heading depth and assigns
appendix letters. It omits the project settings. Simple inline image links
point back to local files relative to the output folder. Keep the images
in place and choose the same drive. No files are copied or overwritten.
The project root's `body.md` is reserved for single-file conversion.

Exit 2 indicates invalid arguments or destination. Exit 1 indicates a
project or file operation failure. Exit 0 means assembly succeeded.
Flatten checks links and images before writing. Use check for a JSON report.

## Check a modular project

~~~powershell
.\tools\windows\RoundTrip.exe check .\fixtures\modular\valid\Handbook --report .\review.json
~~~

Omit `--report .\review.json` for console output only. Choose a new report
filename. Exit 0 means no blocking findings, 1 means validation failed and
2 means invalid usage or a report write failure.

For example, if Startup links to `[Section](#maintenance)` and you move
Maintenance to Excluded, the report points to the link in Startup and the
exclusion in `document.md`. Each reference or image finding includes the
section, project file, line and a suggested fix. Related locations identify
conflicting IDs or target definitions.

[Repeated heading titles](../../docs/markdown-specification.md#repeated-section-titles)
are supported. Move the ID with the instructions it identifies. Check
the text beneath each reference target after reordering.

Use unique `{#id}` values on headings and Figure or Table captions. Use
`[Section](#id)`, `[Table](#id)` or `[Figure](#id)` to check target types.
A title-based link works only when unambiguous. Word bookmark comparisons
ignore case, treat hyphens like underscores and compare the first 37 ID
characters after reserving space for `Rt_`.

Use simple inline images such as `![Layout](../media/layout.png)`. Encode
spaces as `%20`. The check verifies local file paths, spelling and case.
It does not inspect image contents or cover all Markdown syntax, such as
reference-style images or image titles.

### Compare a project with its source

The sample Handbook has no source snapshot. Its draft check warns that no
source comparison ran. For a project with a source inventory, use

~~~powershell
.\tools\windows\RoundTrip.exe check .\Handbook --report .\comparison.json -Final
~~~

Keep `source.docx`, `source.sha256` and `document.map.json` together in
`Handbook/.roundtrip/`. Check compares the DOCX SHA-256 with both saved
values. A partial or mismatched snapshot blocks even a draft. Keep the
original files safe. This consistency check assumes a trusted inventory.
The [synthetic tests](../../fixtures/modular/README.md#phase-2-assembly-tests)
create temporary inventories. Split export creates the inventory automatically.

Choose a mode in the YAML header of `document.md`.

- `normalize` is the default. It blocks changes to source settings, module
  text, order, hierarchy, paths and media. Text comparison normalizes line
  endings. Even a Markdown formatting edit can change the module digest.
- `restructure` allows intentional changes. Keep explicit heading IDs stable
  when moving files. Put omitted modules under `# Excluded` and keep them
  on disk so the report distinguishes omissions from missing files.

Omitted settings inherit source values. Final checks require a snapshot,
title, document number, revision and marking. Unlisted files and missing
locked markers trigger draft warnings and block final validation.
Unknown or duplicate locked markers and unmatched landscape section
boundaries block both. Close each landscape section in the file that opens it.

Review `settings`, `changes` and `findings` in the JSON report even when a
workflow blocks the edit. The comparison identifies changed modules by
digest. It cannot verify rendered Word content. Keep reports private.
`flatten` remains a body preview and does not enforce the source comparison.

## Export a modular Handbook

From the repository root, use a fresh destination for every export.

~~~powershell
.\tools\windows\RoundTrip.exe export .\Handbook.docx .\Working --split 2
.\tools\windows\RoundTrip.exe outline .\Working
.\tools\windows\RoundTrip.exe check .\Working -Final
.\tools\windows\RoundTrip.exe import .\Working .\Rebuilt.docx -Final
~~~

Use `--split chapter` or `--split 1` for chapters and appendix titles.
Depths 2 through 6 also separate headings through that level. Deeper
headings stay in their parent's file. An appendix can contain six numbered
levels below its title. At depth 1, an appendix that uses all six levels
gets separate files for its first numbered sections so each Markdown file
uses at most six heading levels. The depth option does not add Word
styles to the source template. Preserve the generated heading IDs.
Images have content-based names so Word can rename its internal parts.
Keep the hidden `.roundtrip` directory with the project.

Read `export-report.md`. The supported Handbook has a Title tag with
matching header and property, a labeled document number, revision and
marking destinations and optional CompanyCode. Conflicting copies stop
export for this tagged layout. Untagged documents can use
[styled cover mappings](../../docs/architecture/template-profiles.md#styled-covers)
for the title, identifier table and running markings. Without either
mapping, expect a draft with missing settings.
The supplied pump sample demonstrates this limit. A draft check does
not certify that the source can be rebuilt.

Keep `mode: normalize` for an unchanged rebuild. To change the outline
or mapped settings, set `mode: restructure` in `document.md`. For example,
remove the two spaces before Startup to promote it to a chapter. A fresh
depth-two export will also separate its newly promoted children. After
editing in Word, export to a new folder. There is no automatic merge.

### Replace the corporate logo

Leave `corporate_logo` out to keep the original picture. To replace it,
use a trusted Word source with a single uncropped inline cover picture
named `CorporateLogo` in Word's Selection Pane. Put the new file in the
project and add these settings to the existing front matter.

~~~yaml
mode: restructure
corporate_logo: 'media/company-logo.png'
~~~

To use an absolute path, choose a dedicated local branding folder for
this PowerShell session with `$env:ROUNDTRIP_BRANDING = 'C:\Branding'`.
Set `corporate_logo: 'C:\Branding\company-logo.jpg'`. Keep paths single
quoted. Use a fixed local drive on Windows. Network paths, URLs, links,
junctions and paths outside the selected root are refused. Keep reports
private because they can contain the path.

Run `check` before import. Use a PNG or JPEG up to 16 MiB and 40 megapixels.
Checks examine dimensions, file structure and PNG chunk checksums. They
do not decode every pixel. Import embeds a new image part, fits the image
inside the old box and verifies the bytes after saving. Inspect the result
in Word. A fresh export retains the embedded picture without recording a
local path. Replacing a picture does not remove old image data from the
package.

## Import a modular Handbook

The pilot requires Pandoc 3.13, the Lua filter, `document.md` and a
[verified source inventory](#compare-a-project-with-its-source). The
checked-in Handbook only contains Markdown and media. Use the
[reconstruction tests](../../fixtures/modular/README.md#milestone-3-reconstruction-tests)
to generate complete disposable examples. For a prepared project, run

~~~powershell
.\tools\windows\RoundTrip.exe import .\Handbook ".\Rebuilt Handbook.docx" -Final
~~~

Choose an existing destination folder with both the DOCX and
`Rebuilt Handbook.report.md` names free. Import refuses a project containing
both `body.md` and `document.md`. It checks the project, rebuilds a temporary
copy, verifies the staged Word package and publishes a new file. Review
the Markdown report on success or refusal. If the report path is unavailable,
read the console error. Add `--report result.json` before `-Final` for an additional machine-readable report at a fresh path. Each file is published separately. After an interruption, check for a verified DOCX without reports and use fresh names to retry. Keep reports with the same care as source documents.

Use explicit unique heading and caption IDs, plain one-line paragraphs,
simple pipe tables, captioned PNGs in `media/`, and the pilot appendix
styles. For a project with [cover mappings](#mapped-cover-values), review
the proposed values in `check` before import. Without a mapping profile,
cover edits require a unique standalone plain text value for
each changed title, document number, revision or marking.

Use optional `cage_code: "00123"` in frontmatter for a synthetic example.
Omitting the key inherits the source setting. Normalization blocks edits.
Restructuring can replace an existing standalone code or a single plain
text value such as `CAGE Code: 00001` on the cover, preserving its label.
Import requires a matching saved value and does not insert a new cover
field or perform a registry lookup. Only explicitly mapped destinations
are updated in headers, footers and document properties.

Use `**bold**`, `*italic*`, simple bullets and decimal steps. Keep each
paragraph or list item on one line. Nested emphasis, multiline items and
arbitrary Word formatting remain outside the pilot.

Keep each protected marker on a line by itself. The importer compares the
saved block and linked package parts with the verified source. Tests cover
a nested table, a marked figure, a chart and an embedded Word document.
A missing marker blocks final output. Duplicate or unknown markers block
draft and final imports. A changed protected object blocks publication.
Open a copy in Word to update fields and review pagination.

### Mapped cover values

Edit the values in the YAML header of `document.md`. Keep the source
inventory unchanged. The optional `coverMappings` object in the trusted
`.roundtrip/document.map.json` records which Word locations belong to
each setting. It is separate from the paragraph style map. This fragment
shows the synthetic profile used in [the cover tests](../../checks/check_cover.py).

~~~json
{
  "coverMappings": {
    "title": ["coverTag:Title", "headerTag:Title", "coreTitle"],
    "document_number": ["coverCell:Document number", "headerTag:Number"],
    "revision": ["coverTag:Revision", "headerTag:Revision", "property:PilotRevision", "footerField:PilotRevision"],
    "marking": ["coverTag:Marking", "footerTag:Marking"],
    "cage_code": ["coverTag:CompanyCode", "headerTag:CompanyCode"]
  }
}
~~~

| Selector | Word destination |
| --- | --- |
| `coverTag`, `headerTag`, `footerTag` | A content control with the exact tag in the cover, a referenced header or a referenced footer |
| `coverCell` | The second cell of a two-cell cover row whose first cell exactly matches the label |
| `coreTitle` | The built-in Title property |
| `property` | A named custom text property |
| `footerField` | A simple or run-based DOCPROPERTY field in a referenced footer, paired with the same custom property on that setting |

Each selector must resolve once. Use a single text node for a control,
cell or field result. Data-bound controls, nested fields and split result
text are outside this pilot. The importer preserves field instructions.
A missing location, conflicting source values or edits to an unmapped
setting block the operation. Resolve conflicts in the source before
creating a new inventory. The importer checks all mapped destinations
again after saving and before publishing. Reports can include original
and proposed values, so treat them like the source.

## Command reference

| Command arguments | Effect |
| --- | --- |
| `check folder [--report result.json] [-Final]` | Check a modular draft or validate against its source inventory |
| `flatten folder new-output.md` | Write the active Markdown body for review |
| `outline folder [--report result.json]` | Preview a modular project without changing its Markdown |
| `export source.docx folder --split chapter` | Create a modular project. A number from 1 to 6 also works. |
| `export source.docx folder` | Creates a fresh directory with `body.md`, `source.docx`, `source.sha256`, `export-report.md` and extracted media when present |
| `check folder candidate.md [-Final]` | Validates the candidate against the snapshot and attempts a temporary assembly |
| `import modular-folder output.docx [--report result.json] [-Final]` | Rebuild the supported modular pilot and write a Markdown report |
| `import folder output.docx [-Final]` | Reads `folder/body.md`, verifies the snapshot and writes a new DOCX |

Place `-Final` last. A failure exits nonzero. Single-file check and import write
`warnings.txt` after initial validation. If validation stops early, the report
may still belong to a previous run. Read the console diagnostic first.
Keep `image.lua` beside the built program. Set `PANDOC` to an absolute path
if the executable is outside PATH. Pandoc runs in the export directory.

See the [fixture guide](../../fixtures/README.md) for the sample workflow
and the [tradeoffs](../../docs/tradeoffs.md) before interpreting results.

## Appendix experiment

Regenerate the synthetic fixture to get the A and B styles. Each appendix
requires a title followed by one or more marked sections. Level two inherits
the letter. Use a separate title for B.

```markdown
# Test Data {appendix-title=A}

# Results {appendix=A}

## Readings

# Calibration {appendix=A}
```

The synthetic heading styles provide numbering. Hidden sequence resets on
each appendix section heading restart table and figure counts independently.
The title is a styled paragraph. Each appendix starts a new section with a lettered footer and a PAGE field starting at 1.

## Validation

With dotnet on PATH, run `python3 checks/check_errors.py draft` after the
Debug build and export. This checks exit status and line numbers against
the error fixture index. It does not compare message wording.

## Everyday sample

Use a fresh export from the current synthetic generator. Copy fixtures/sample.md
over draft/body.md and copy both fixtures/media PNGs into draft/media.
Run check and import as above. The draft reports two missing captions and
one merge review. Append -Final to reject output while warnings remain.
Each check or import replaces warnings.txt in the export folder. Set
ROUNDTRIP_MARKS to a comma-separated list of mark names without parentheses.

The sample exercises nested bullets, independent ordered lists, table cell
breaks and bullets, live caption and section references, marking rows,
uncaptioned tables and page breaks. Merged data cells export as repeated
values with a review comment. Import consumes review comments. Keep the
original Markdown and report for review. Matching full-width first and last
rows are interpreted as markings.

## Contents, footnotes and review

The generator creates a live Word contents field in front matter. Update it
in Word after editing. Export builds a linked Markdown contents list from
headings. Import skips the marked list. The first main section starts on page
1 and the landscape section continues page numbering.

Use standard Markdown footnotes such as `[^pump]` with a separate definition
`[^pump]: Inspection note.`. Text formatting survives. Images and lists in
notes are unsupported. The synthetic template defines its own data, reference,
bullet, numbered and table bullet paragraph styles. Regenerate older fixtures
to exercise them.

The generator includes one tracked deletion and insertion. Export accepts
body run edits on the working copy, removes body comment markers and writes
counts to export-report.md. Front matter comes from the snapshot. Structural
revisions and full comment metadata cleanup remain outside the tested cases.

## Locked objects

Generate a second synthetic document from the pump fixture and run the
locked-object checks with the Debug build.

```sh
python3 checks/make_locked.py pump.docx objects.docx
dotnet run --project src/RoundTrip -- export objects.docx objects
python3 checks/check_locked.py objects
```

A marker such as `<!-- locked:chart-0123456789ABCDEF-3 -->` represents one
whole source block. Leave it on a separate line between blank lines. Move it
with its caption. Keep table captions above and figure captions below.
Deleting an item produces a warning and blocks -Final. Duplicating or
editing a marker stops import. Use the markers from the latest export.
Their IDs include part of the snapshot hash, so saving in Word changes them.

The checks cover a nested table, a picture and marking shape in one paragraph,
a pie chart and an embedded DOCX. The converter restores the original XML
from the snapshot and retains referenced parts. It rejects locked blocks with
section boundaries, fields, review markup or bookmarks. Separate anchored
paragraphs cannot be grouped by visual overlap. This syntax is experimental.

## Limits

Use synthetic documents for development and trusted copies for the Windows pilot. There is no hostile package preflight.
The scanner can mistake literal code for markup. Bookmark names and heading
slugs support a limited character set. References from unrelated Word files
are unsupported. The fallback for older fixtures copies Pandoc list definitions.
Endnotes, general template mapping, full accessibility metadata, complex drawing groups
and Windows verification remain pending. Draft warnings are heuristic.

## Windows pilot

Use PowerShell 7.4 or later on Windows x64 with the extracted private kit.
Run `.\Invoke-WindowsReview.ps1` for the launch check. The kit README
explains the two-template review and Word steps. Each run writes a new
local results folder. The script requires manual confirmation of appearance
and compares Markdown across two Word saves. It does not establish package
fidelity by itself.

The optional ROUNDTRIP_STYLES environment variable points to a local JSON
dictionary from supported roles to Word style IDs. See the
[style map example](../../docs/architecture/template-profiles.md#today--one-local-style-map).
Use the same map during lint, export, import and fresh export. Keep maps
private. Missing mapped styles stop conversion.
