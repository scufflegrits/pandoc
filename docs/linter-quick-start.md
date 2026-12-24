# Word linter quick start for Windows

Look up a code and its severity in the [Word linter reference](linter-reference.md).

Run these PowerShell commands from the repository root. The included
`tools\windows\RoundTrip.exe` reads a local DOCX without starting Word.
You can run lint without installing Pandoc, Python or the .NET SDK.

To compare an original document with a separately prepared copy, use the
[one-command preparation review](../checks/document-preparation/README.md).

## Create a Word copy with comments

Try the included sample first. This creates a fresh folder under your
Windows temporary directory, so you can repeat the example.

```powershell
$lint = '.\tools\windows\RoundTrip.exe'
$source = '.\tools\windows\pump.docx'
$review = New-Item -ItemType Directory -Path (Join-Path $env:TEMP ([guid]::NewGuid().ToString()))
& $lint lint $source --annotate "$review\review.docx"
$LASTEXITCODE
$review.FullName
```

Expect exit code **0** and one warning, **DOCX201**, about tracked edits.
Open `review.docx` in the printed folder. In Word, use **Review → Next
Comment** to move between findings. The original stays unchanged.

Errors and warnings at the same location share a comment. Informational
findings appear in the reports only. A DOCX006 table comment points to the first identifiable conflict.
Read the comment for the protected content and any other affected cells.
If no specific paragraph is available, check the first paragraph of the table. A document-wide
finding may point to the first available paragraph.

## Check your own document and save all three outputs

From the repository root, replace the example path with your own trusted
DOCX. Save your edits in Word first. The command creates a fresh review
folder beside the source. Keep the reports as private as the document.

```powershell
$lint = '.\tools\windows\RoundTrip.exe'
$source = 'C:\PrivateReview\A\source.docx'
$folder = Split-Path -Parent $source
$review = New-Item -ItemType Directory -Path (Join-Path $folder ("review-" + [guid]::NewGuid()))
& $lint lint $source --annotate "$review\review.docx" --report "$review\issues.html" --report "$review\issues.json"
$LASTEXITCODE
$review.FullName
```

1. Open `issues.html` in a browser. Select a finding title for help.
   Search by heading, code or excerpt.
   Section numbers are inferred. Use the heading text and quoted passage
   to locate the issue. Standard lint does not calculate page numbers.
2. Use `review.docx` to see the comments in context. Make corrections in
   a separate working copy without diagnostic comments. Save it, point
   `$source` to that copy and rerun the block.
3. Keep `issues.json` for automated checks or troubleshooting. It includes
   document excerpts. Share it only with authorized reviewers.

## All lint options

```text
RoundTrip.exe lint source.docx [--report issues.html] [--report issues.json] [--annotate review.docx]
RoundTrip.exe lint --help
RoundTrip.exe lint -h
```

| Argument | Purpose |
| --- | --- |
| `source.docx` | Required first argument for a scan. Omit the output options for console results only. |
| `--annotate review.docx` | Save a Word copy containing diagnostic comments. |
| `--report issues.html` | Save a searchable, offline HTML report. |
| `--report issues.json` | Save structured results. Repeat `--report` to request both formats. |
| `--help` or `-h` | Print lint usage instead of scanning a document. |

Use a different, unused filename for each output. The destination folder
must already exist. A bare filename writes to the current directory.

**Optional style map.** For a template with custom styles, set
`$env:ROUNDTRIP_STYLES` to the full path of its `styles.json` before running
lint. This setting applies to subsequent commands in the same PowerShell
session. Use a fresh session for the sample or another template.
See [template profiles](architecture/template-profiles.md).

## Find the most frequent issues

Open **Findings by code** at the top of the HTML report. Select a code
to see matching locations and **All** to reset. The same code may appear
at different severities. The table counts the entire document, even when
searching. The console prints this breakdown last. For JSON, see
[Get counts from an existing report](../checks/document-review/README.md#get-counts-from-an-existing-report).

## Find a table or merged cell

1. Open the HTML report and expand **Table inventory** above the findings.
2. Search for a caption such as `Table 3-17`, a title or a subsection.
   Use the inventory search box to leave the findings filter unchanged.
3. Check **Images** and **Merged regions**. Expand a merge count to see
   where each region begins and how many rows and columns it spans.
4. If the caption is missing or repeated, use the heading title and
   the table's position within that section. Stored numbers can be stale.
   Check the List of Tables and page number in Word.

See [how to read the inventory](../src/RoundTrip/Lint/README.md#table-inventory)
for counting rules and limitations.

## Find a tracked edit

For DOCX201, use the heading and excerpt or the comment in the annotated
copy. In Word, select **Review → All Markup**. Under **Show Markup**, include
**Formatting** and all reviewers. Turning off tracking leaves earlier
changes in the file. See [review history warnings](../src/RoundTrip/Lint/README.md#review-history-warnings).

## Find a section break

For DOCX007, open the annotated copy and turn on **Home → Show/Hide ¶**.
Use the heading and excerpt to find the break. The size and orientation
describe the section ending there. The landscape count is for sections
across the document. Check page counts in Word. See the
[section guide](../src/RoundTrip/Lint/README.md#bookmark-and-section-errors).

## Check a flagged caption

For DOCX021, press Alt+F9 in Windows Word to compare the fields with the
finding. For DOCX022, check the title and spaces after the number. For
DOCX025, look for another caption or intervening content before adding
a new caption. See [caption numbers and placement](../src/RoundTrip/Lint/README.md#caption-numbers-and-placement).

## Read the exit code

| `$LASTEXITCODE` | What to do |
| --- | --- |
| 0 | No known blockers. Read warnings before converting. |
| 1 | The scan found likely blockers. Open the requested reports, correct the issues and rerun lint. |
| 2 | The command failed. Check the console message, input path, permissions and output names. |

See the [linter guide](../src/RoundTrip/Lint/README.md) for rule groups,
limitations and examples, or the [Windows guide](../tools/windows/README.md)
for conversion commands.
