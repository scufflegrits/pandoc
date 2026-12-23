# P0.1 — Synthetic diagnostic baseline

**23 December 2026 · Test design complete. Diagnostic improvements open.**
This [standalone investigation](../word-document-preparation.md#diagnostic-plan)
uses the linter at `c2e3db7` with the plan at `20e5fb9`. Only tests and
documentation changed. Run ID `p0-1-baseline` used the macOS .NET 10 Debug
build and the packaged Windows x64 executable with SHA-256
`df64e1db87ff730be8be7853b73d3e29e4e3cf51e2f1989295b1d5969aecad92`.

## Reproduce

Use Python with lxml and the [synthetic Handbook](../../fixtures/modular/README.md).
The [test](../../checks/check_preparation_diagnostics.py) creates and removes a
temporary directory for each case. Run the following from the checkout root.

~~~sh
dotnet build src/RoundTrip
python3 checks/check_preparation_diagnostics.py
python3 checks/check_preparation_diagnostics.py --targets
~~~

On Windows, the second command below is the stricter test.

~~~powershell
python .\checks\check_preparation_diagnostics.py --exe .\tools\windows\RoundTrip.exe
python .\checks\check_preparation_diagnostics.py --exe .\tools\windows\RoundTrip.exe --targets
~~~

Both modes check the expected codes and exit status, input bytes and
report evidence. For non-informational primary findings, they verify that
the Word comment is anchored in the reported body block. The default run
reports missing details without treating planned changes as regressions.
`--targets` exits 1 until every required explanation appears in the JSON
issue or location. A fixture or control failure stops the run immediately.

## Checks

| Check | Result |
| --- | --- |
| macOS | 18 controls passed. The existing lint guidance and location checks passed. |
| Windows executable | The strict run passed all 18 controls and reproduced the same 11 missing explanations as macOS. |
| Word field updates and visual review | Skipped. These are structural tests of stored XML and annotations. No rendered page, displayed heading number or actual multipage layout has been verified. |
| Real SIP, automated repairs and full release suite | Outside P0.1. No work PC content was used. |

### What the controls establish

- Literal commands, network paths and URL text caused no protected-object
  error. A table with an image alone produced DOCX301. A field or bookmark
  elsewhere in that table triggered DOCX006. The real conflicts remain unknown.
- A valid chapter restart with Table 3-17 followed by Table 4-1 passed.
  One blank Body Text paragraph also passed. Adding a second placeholder
  caption reproduced both DOCX025 and DOCX106. A valid number with no
  title produced DOCX022. A missing REF target produced DOCX035.
- A portrait break before the appendix passed. A single interior portrait
  break triggered DOCX007, as did an isolated landscape break.
- An extra Heading 1 with numbering disabled changed the inferred chapter.
  The test checks heading titles and the correct paragraph independently
  of that number. Compare with Word in P1 before attributing the real offset.

### Expected failures under --targets

| Next work | Cases | Missing detail |
| --- | ---: | --- |
| P0.2 | 4 | Identify the embedded image and cell, and distinguish REF or bookmark conflicts from the image or nested table that caused protection. |
| P0.3 | 3 | Identify a second caption, missing STYLEREF or additional REF field. |
| P0.4 | 2 | Include the next-page break type alongside portrait or landscape orientation. |
| P0.5 | 2 | Distinguish paragraph and character formatting revisions. |

Start P0.2 with the image-only and image-plus-field pair. Keep the plain
command control clean. Confirm that the actual conflict and cell are
identifiable in all output formats before closing that work.
