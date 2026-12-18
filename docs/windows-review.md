# Windows review

The Windows x64 pilot checks unsigned execution and two Word round trips for each of two originals. The private kit includes self-contained .NET executables, Pandoc 3.13, Lua, a local style map, the review script and checksums. The repository contains the [runner source](../checks/Invoke-WindowsReview.ps1). The runner expects the other kit files beside it.

## Before starting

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
.\Invoke-WindowsReview.ps1 -First 'C:\Work\Copy1.docx' -Second 'C:\Work\Copy2.docx' -Output 'C:\Work\Review01'
```

The script exports each source, checks and imports the Markdown, then pauses. Repeat the following steps for both cycles of each document.

1. Open the generated DOCX named by the runner. Record any repair or external-content prompt and stop that document's review if one appears.
2. Press Ctrl+A, then F9. Choose **Update entire table** when prompted. Check page numbers after Word repaginates. Repeat if references or lists remain stale. Record the actual count and prompts.
3. Compare cover, approvals, contents, headers, footers, caption lists and body styles with the original. Check table and figure sequences independently, links to moved items, each landscape boundary and the first page of each appendix. Inspect footer fields separately.
4. Save and close the generated copy. Enter observations at the prompt. Type `yes` only after the visual checks pass. An unchanged file hash stops that review.

## Interpret the results

Read `results.txt`, then each export's `export-report.md` and any `warnings.txt`. The runner uses draft mode. Investigate warnings even when both cycles finish. A failed review is recorded separately for each template. Use a fresh output folder on retry.

The runner compares exports 1 and 2 after masking the snapshot hash in locked markers. Marker type and ordinal still count. It also checks the original file hash after successful cycles. Matching Markdown cannot prove that formatting, media bytes, fields or package parts survived. Record any visible discrepancy and the affected cycle. Share only a sanitized summary outside the private workspace.

The Windows pilot remains unverified. On Mac, Word fields were updated individually in reverse order. Those passes do not establish a Windows F9 count.
