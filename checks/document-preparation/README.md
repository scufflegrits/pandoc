# Compare an original and a prepared Word document

Use this check to see what changed after document preparation. It runs
the packaged RoundTrip linter twice and compares the results. It never
normalizes either document, starts Word, exports Markdown or uploads files.

Use **PowerShell 7.4 or later** on Windows. Start `pwsh` in the repository
root after pulling the current version. The package includes the executable.
You do not need a style map, Python, Pandoc or the .NET SDK for this check.
The script uses the default style and marking settings for both documents.
It restores any existing RoundTrip environment settings afterward.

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

Run `pwsh -NoProfile -File checks/document-preparation/Test-PreparationReview.ps1`
from the repository root. It uses disposable copies of the synthetic pump
sample. Windows uses the packaged executable. macOS requires a local Debug
build and uses a temporary launcher. This developer check removes its own
temporary test folder. Work PC runs are retained.
