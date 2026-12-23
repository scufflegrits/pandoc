# Test one Word document on your work PC

Use this guide for a first look at `C:\tmp\pandoc\sip.docx`. You need only
one document. **Start with sections 1 and 2, then pause to review the findings.**
The [two-template acceptance run](../work-pc/work-pc-test-plan.md) is separate.

## How to reply

Use the IDs below. Answer questions with **yes/no** and checks with **pass/fail**.
Use **N/A** for an absent feature and **blocked** when you cannot run a check.
Omit anything you haven't attempted. For example:

~~~text
1a. yes
1b. pass
2a. pass
2b. yes
2c. no — DOCX118
2d. yes
3a. blocked
~~~

Keep the document, reports, logs, maps and completed notes on the authorized
work PC outside Git. Share only permitted results such as IDs, counts and
diagnostic codes. Keep this checkout copy blank.

## 1. Prepare a private working copy

Use an approved folder outside the checkout. Close the document in Word.
Open a fresh PowerShell 7.4+ window at the repository root. Run the blocks
in order in that same window. Stop on errors or unexpected security prompts.
For another document, change only `$src`. Each attempt gets its own folder.

### What happens when you run this block

This step prepares the tools and a working copy. It leaves your original
Word document unchanged. Linting starts in section 2.

1. Git updates the current checkout if it can do so without a merge.
2. PowerShell records a fingerprint of the original file for comparison
   in section 6. It also checks the packaged tools against `SHA256SUMS`
   and stops if a file is missing or its fingerprint differs.
3. PowerShell creates a folder such as `C:\tmp\pandoc\sip-review-<run-id>`
   beside the original and copies `sip.docx` into it as `source.docx`.
4. For this PowerShell session and programs started from it, the block
   directs temporary files to that folder and clears any previous RoundTrip
   style and branding settings.
5. It extracts the bundled Pandoc ZIP into the review folder and tells
   RoundTrip to use that copy. No system-wide installation is required.

**What you should see:** Pandoc version 3.13 followed by the full review
folder path. Keep this window open so the next commands can use that path
and the other settings. The folder stays on disk after you close the window.

~~~powershell
$ErrorActionPreference = 'Stop'
git pull --ff-only
if ($LASTEXITCODE -ne 0) { throw 'Git pull failed' }
$src = 'C:\tmp\pandoc\sip.docx'
$originalHash = (Get-FileHash -LiteralPath $src).Hash
$tools = (Resolve-Path .\tools\windows).Path
$rt = Join-Path $tools 'RoundTrip.exe'
Get-Content "$tools\SHA256SUMS" | ForEach-Object {
    $expected, $name = $_ -split '  ', 2
    if ((Get-FileHash -LiteralPath (Join-Path $tools $name)).Hash -ne $expected) {
        throw "Checksum mismatch for $name"
    }
}
$stem = [IO.Path]::GetFileNameWithoutExtension($src)
$work = Join-Path (Split-Path $src) "$stem-review-$([guid]::NewGuid())"
New-Item -ItemType Directory -Path $work | Out-Null
$copy = Join-Path $work 'source.docx'
Copy-Item -LiteralPath $src -Destination $copy
$env:TEMP = $env:TMP = $work
Remove-Item Env:ROUNDTRIP_STYLES,Env:ROUNDTRIP_BRANDING -ErrorAction SilentlyContinue
Expand-Archive -LiteralPath "$tools\pandoc-3.13-windows-x86_64.zip" -DestinationPath $work
$env:PANDOC = "$work\pandoc-3.13\pandoc.exe"
& $env:PANDOC --version
if ($LASTEXITCODE -ne 0) { throw 'Pandoc failed' }
$work
~~~

For a baseline, leave the profile unset. If you already have an approved
[style map](../../docs/architecture/template-profiles.md) for this document,
copy it to `styles.json` in the printed folder and run the optional line below
before linting. Keep that map active throughout the run. Check both caption
IDs against your template before using the [example](../work-pc/captions.example.json).

~~~powershell
$env:ROUNDTRIP_STYLES = (Resolve-Path "$work\styles.json").Path
~~~

- **1a.** Is the working copy outside Git with the original saved separately?
- **1b.** Package checksums passed and Pandoc reported 3.13.
- **1c.** Did you load a style map? Either answer is valid.

## 2. Run the linter and pause

~~~powershell
& $rt lint $copy --report "$work\issues.html" --report "$work\issues.json" --annotate "$work\annotated.docx"
$lintCode = $LASTEXITCODE
"Lint exit code = $lintCode"
if (Test-Path "$work\issues.html") { Invoke-Item "$work\issues.html" }
if (Test-Path "$work\annotated.docx") { Invoke-Item "$work\annotated.docx" }
~~~

Search the HTML report by heading or code. Use **Review → Next Comment**
in the annotated Word copy. Informational findings appear only in reports.
The JSON file is for local diagnosis. Use [the code reference](../../docs/linter-reference.md)
to distinguish authoring issues, mapping issues and converter limitations.

- **2a.** The scan completed and produced HTML and JSON reports.
- **2b.** Did the annotated copy open with comments at the expected locations? Use N/A if no comments were expected.
- **2c.** Did lint return 0? If no, include the exit code and permitted finding codes.
- **2d.** Were there warnings? If yes, list permitted codes or counts.
- **2e.** Could you locate the reported issues in the source? Use N/A for a clean scan.

**Pause here.** Exit 0 means review warnings before proceeding. Exit 1
means likely blockers. Exit 2 means the command failed. For either failure,
keep the evidence and investigate before retrying in a fresh folder.
Preserve the initial findings before correcting a disposable copy.
Close the annotated file. Always export from `$copy`, never the annotated file.

## 3. Convert Word to a single Markdown file

~~~powershell
if ($lintCode -ne 0) { throw 'Resolve the lint result first' }
& $rt export $copy "$work\single"
if ($LASTEXITCODE -ne 0) { throw 'Single export failed' }
notepad "$work\single\export-report.md"
notepad "$work\single\body.md"
~~~

- **3a.** Export completed and both files opened.
- **3b.** Headings, instructions, tables, captions and image references appear in the expected order.
- **3c.** The report accounts for conversions and limitations. No unexplained content loss.
- **3d.** Does the text reflect the intended accepted edits? Comments are omitted. The private snapshot retains the original review history.

## 4. Rebuild and inspect the Word document

Leave Markdown unchanged for this first comparison.

~~~powershell
& $rt check "$work\single" "$work\single\body.md"
if ($LASTEXITCODE -ne 0) { throw 'Single check failed' }
& $rt import "$work\single" "$work\rebuilt.docx"
if ($LASTEXITCODE -ne 0) { throw 'Single import failed' }
Invoke-Item "$work\rebuilt.docx"
~~~

Compare with `source.docx` side by side. In the **rebuilt copy only**, press
**Ctrl+A**, then **F9**. Choose **Update entire table** if prompted. Repeat
after repagination if needed. Save, close and reopen the rebuilt copy.

- **4a.** Check and import passed. Word opened without repair prompts.
- **4b.** Cover, identifiers, markings, headers, footers and page numbers are correct.
- **4c.** Contents, figure and table lists, cross-references and appendix entries refresh correctly.
- **4d.** Images, table borders, column widths, repeated headers and instruction order are correct.
- **4e.** Body and appendix captions use the intended paragraph styles. Check the Home tab even if the numbers look right.
- **4f.** Accepted text is intact, comments and revisions are gone and Track Changes is off.
- **4g.** Would you accept the reconstructed layout?

For more detail, use the [16-point visual checklist](../work-pc/work-pc-test-plan.md#phase-5b8-visual-checklist).
Prefix those answers with **V** to distinguish them, for example `V10. fail`.

## 5. Test modular Markdown in Normalize mode

Once the single-file review passes, split at heading depth two. Inspect
`document.md` and its linked files without editing them. Some documents
need additional template mappings or lack the supported modular structure.
Record a failed final check instead of changing the project to force a pass.

~~~powershell
& $rt export $copy "$work\modular" --split 2
if ($LASTEXITCODE -ne 0) { throw 'Split export failed' }
notepad "$work\modular\document.md"
& $rt check "$work\modular" --report "$work\check.json" -Final
if ($LASTEXITCODE -ne 0) { throw 'Modular check failed' }
& $rt import "$work\modular" "$work\normalized.docx" --report "$work\import.json" -Final
if ($LASTEXITCODE -ne 0) { throw 'Modular import failed' }
Invoke-Item "$work\normalized.docx"
~~~

- **5a.** Split export produced an outline with the intended sections and order.
- **5b.** Final check passed and wrote `check.json`.
- **5c.** Final import passed and wrote `import.json` and `normalized.docx`.
- **5d.** After repeating the Word review from section 4, does Normalize preserve the intended content and order? Reference any failures as `5d. no — 4e`.

## 6. Finish the review

Even if you stopped early, run this in the same window once setup succeeded.

~~~powershell
(Get-FileHash -LiteralPath $src).Hash -eq $originalHash
Invoke-Item $work
~~~

- **6a.** Did the hash comparison return True, confirming the original is unchanged?
- **6b.** Did you identify anything that needs a style map or a converter change?

Close the PowerShell window to discard the session settings. Keep results
private. A complete run includes these files, with additional snapshots,
reports and media as applicable.

~~~text
C:\tmp\pandoc\
├── sip.docx
└── sip-review-<run-id>\
    ├── source.docx
    ├── issues.html
    ├── issues.json
    ├── annotated.docx
    ├── pandoc-3.13\
    ├── single\
    │   ├── body.md
    │   └── export-report.md
    ├── rebuilt.docx
    ├── modular\
    │   ├── document.md
    │   └── chapters\
    ├── check.json
    ├── import.json
    └── normalized.docx
~~~

## Future option

A proposed `Invoke-DocumentReview.ps1` could prepare this workspace, collect
logs, run lint and ask whether to continue. No such script ships today.
Use the PowerShell blocks above.
