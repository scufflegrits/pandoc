# P0.5 — Tracked edit diagnostics

**23 December 2026 · P0.5 passed.** Run `p05` used revision `6b804b9` plus
these changes, .NET SDK 10.0.405, Pandoc 3.13 and Windows Word 16.0.20625.
The Windows x64 executable matched SHA-256
`e59516cca94f97b362f9dc4173d460dcf8a51b03da451866fd14892e3bd9c8a3`.

## What changed

DOCX201 lists the types of tracked edits at each reported location. One
paragraph can contain several changes. The warning count still measures
locations. See [review history warnings](../../src/RoundTrip/Lint/README.md#review-history-warnings)
for Word settings and how to review the working copy. Export behavior is unchanged.

## Checks

| Check | Result |
| --- | --- |
| Before implementation | The prior warning lacked formatting and insertion details and gave no guidance on Show Markup. |
| macOS and packaged Windows CLI | All 32 preparation controls passed with zero remaining diagnostic gaps in this suite. The formatting cases and mixed insertion, deletion and move case verified JSON, HTML, console, annotated comments and unchanged source bytes. |
| Location | Verified the heading path, excerpt, paragraph and table cell annotations. The unnumbered preface control still locates the paragraph when inferred numbering differs. |
| Desktop Word | Opened the annotated character formatting case read-only. Word reported one revision and the DOCX201 comment covered the affected paragraph. |
| Other checks | Review cleanup, guidance and caption mapping tests passed on both systems. The local catalog, HTML counts and Windows package checksums passed. The pump sample produced one warning listing insertion and deletion. |
| Skipped | No work PC test, full release checkout or visual pagination review. Conversion and layout did not change. |

## Handoff

Run `python checks/check_preparation_diagnostics.py --targets` to repeat
the strict checks. The remaining work document warning still needs
inspection. Use the title and excerpt when Word's section number differs.
Comments identify paragraphs rather than individual changed characters.

Continue the [standalone preparation plan](../word-document-preparation.md#diagnostic-plan)
with P0.6 for document statistics and the table inventory.
