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
Word may rename media on save. Start the next edit from the latest export.

## Source review

Use `lint source.docx` before export to find issues in the Word document. Use `check` after export to review Markdown. See the [linter README](Lint/README.md) for HTML, JSON and an optional annotated copy.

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
profile, enforce mode-specific edits or validate references or images yet.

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
Check links and images separately until cross-file validation is available.

## Command reference

| Command arguments | Effect |
| --- | --- |
| `flatten folder new-output.md` | Write the active Markdown body for review |
| `outline folder [--report result.json]` | Preview a modular project without changing its Markdown |
| `export source.docx folder` | Creates a fresh directory with `body.md`, `source.docx`, `source.sha256`, `export-report.md` and extracted media when present |
| `check folder candidate.md [-Final]` | Validates the candidate against the snapshot and attempts a temporary assembly |
| `import folder output.docx [-Final]` | Reads `folder/body.md`, verifies the snapshot and writes a new DOCX |

Place `-Final` last. A failure exits nonzero. Check and import write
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
dictionary from prototype style roles to source style IDs. Style maps and
the packaged kit stay private. Missing mapped styles stop conversion.
