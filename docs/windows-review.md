# Windows review

See the [testing strategy](testing-strategy.md) for when to run these checks
and which results to record.

The Windows x64 pilot checks unsigned execution and two Word round trips for each of two originals. The private kit includes self-contained .NET executables, Pandoc 3.13, Lua, a local style map, the review script and checksums. The repository contains the [runner source](../checks/Invoke-WindowsReview.ps1). The runner expects the other kit files beside it.

## Before starting

On the Mac and lab VM, use only synthetic files. The refreshed lab kit
includes two synthetic probes. Its style map matches those probes only.
For a real template review, prepare a separate kit on the work PC with
the matching local style map and updated checksums. Keep real files,
extracted parts, reports and that kit on the work PC.

Use PowerShell 7.4 or later and desktop Word. Extract the whole kit into a private local folder. Use trusted disposable DOCX copies. The runner writes snapshots, media, document text and logs to disk. Keep the entire review folder private. The converter lacks a complete preflight for untrusted files.

Open PowerShell in the extracted folder and run the launch check.

```powershell
.\Invoke-WindowsReview.ps1
```

This checks the listed file hashes, runs WindowsCheck and prints the bundled Pandoc version. If execution is blocked, record the exact message and stop. A successful launch still leaves Word conversion to check.

## Inspect the source documents

After the launch check, use the [source linter](../src/RoundTrip/Lint/README.md) on each trusted copy. Review errors and warnings before running the conversion cycles. The runner does not invoke lint automatically.

## Review both documents

Use two distinct input paths. The optional output directory must be new. Without `-Output`, the runner creates a timestamped folder in the current directory.

```powershell
.\Invoke-WindowsReview.ps1 -First .\probe1.docx -Second .\probe2.docx -Output .\Review01
```

The script exports each source, checks and imports the Markdown, then pauses. Repeat the following steps for both cycles of each document.

1. Open the generated DOCX named by the runner. Record any repair or external-content prompt and stop that document's review if one appears.
2. Press Ctrl+A, then F9. Choose **Update entire table** when prompted. Check page numbers after Word repaginates. Repeat if references or lists remain stale. Record the actual count and prompts.
3. Compare cover, approvals, contents, headers, footers, caption lists and body styles with the original. Check table and figure sequences independently, links to moved items, each landscape boundary and the first page of each appendix. Inspect footer fields separately.
4. Save and close the generated copy. Enter observations at the prompt. Type `yes` only after the visual checks pass. An unchanged file hash stops that review.

## Interpret the results

Read `results.txt`, then each export's `export-report.md` and any `warnings.txt`. The runner uses draft mode. Investigate warnings even when both cycles finish. A failed review is recorded separately for each template. Use a fresh output folder on retry.

The runner compares exports 1 and 2 after masking the snapshot hash in locked markers. Marker type and ordinal still count. It also checks the original file hash after successful cycles. Matching Markdown cannot prove that formatting, media bytes, fields or package parts survived. Record any visible discrepancy and the affected cycle. Share only a sanitized summary outside the private workspace.

Synthetic documents passed two Word cycles per style profile on the Windows lab VM. Original-template and work-PC acceptance remain pending. On Mac, Word fields were updated individually in reverse order. Those passes do not establish a Windows F9 count.

## Repeatable Word COM field check

Run [Invoke-WordFieldReview.ps1](../checks/Invoke-WordFieldReview.ps1) in PowerShell 7.4 or later from a signed-in Windows desktop with Word installed. For the offline kit, use the script beside RoundTrip.exe. The script is a separate check. The two-template runner still uses manual F9 for its visual review.

Use a trusted local test copy. Work from a folder containing the script and the input document, with a new output name for each run.

```powershell
.\Invoke-WordFieldReview.ps1 -Source .\review.docx -Output .\updated.docx -Passes 2
$run = Get-Content .\updated.docx.json -Raw | ConvertFrom-Json
$run.status
$run.passes | Select-Object number,pages,contents,lists
$run.passes[-1].fields | Where-Object code -Match '^REF '
$run.comments | Select-Object text,anchor
```

The script launches Word, disables macros and automatic link updates for the open operation, and opens a temporary copy. It updates unlocked main-document fields in reverse order and repaginates after each pass. The default is two passes. It saves the updated copy, checks the input hash and records the Word version, per-pass results, comments and anchors in JSON. The JSON includes document content. Treat it as private.

A status of **Updated** confirms that automation finished. Compare values with the answer key and inspect the saved file. The script does not validate every result, update all header or footer stories, or measure manual prompts. On a VM, SSH can launch a noninteractive session where Word refuses COM access or returns no document. Run in the signed-in desktop session. No stored password or change to COM security settings is needed.

For the full pump sample, compare saved reports from both cycles against the
fixture answer key on a machine with Python 3. From the repository root, run

```sh
python3 checks/check_word_review.py first.docx.json second.docx.json
```

This compares the final pass's caption number set including duplicates and
the ordered reference values. It cannot check which title belongs to each
number, visual layout or the completeness of the contents field. Keep the
JSON private. If Word reports a COM server startup failure, check desktop
Word for a pending dialog and retry the same input with a new output name.
Keep the failed JSON for diagnosis.

## Synthetic Handbook review

On the edited complex cover and promoted Startup outputs, run
`checks/Invoke-WordFieldReview.ps1` with separate fresh `-Output` DOCX
paths, `-Source`, `-Passes 2 -ReviewHandbook`. This optional switch
updates footer fields, selects the Maintenance and parts table bookmarks
and exports a PDF alongside each copy. Run
`python checks/check_handbook_review.py complex.docx.json promoted.docx.json`
with the actual output report paths in that order. Inspect both PDFs for
clipping, chapter numbers, cover and appendix placement and captions.
Keep copies, PDFs and JSON private.
