# P0.8B.12–15 — Paragraphs, captions and repeat preparation

**24 December 2026 · Lab passed. Work PC confirmation pending.** Standalone investigation
based on `c54c7b1` plus the PowerShell changes in this report. The converter
package was unchanged. Synthetic Windows runs used desktop Word and the
packaged RoundTrip executable. Lab run labels were `p08keep` and `p08keeprev`.

## First fresh work PC result

The [previous run](preparation-p0-8b11.md) verified one join with 2,770 rows
preserved after accepting edits. Both Word and the saved document reported
zero residual revisions. The remaining 55 changed cells were classified by
paragraph count. One unmatched table remained on each side. Of 56 destination
placeholders, 53 appeared new, two followed recognized source titles and one
had no individual pairing. Two earlier captions were detected. These totals
alone cannot identify duplicate captions.

## Checks

| Check | Outcome |
| --- | --- |
| macOS regression | Passed paragraph insertion, removal, position and explicit formatting cases. Changed field targets, equivalent field encodings, nested tables and replaced image bytes were distinguished. Preparation review and replay passed. |
| Windows repeat review | Tested a blank Body Text paragraph above a table. The earlier script generated a duplicate. The correction keeps the title and spacer. The second pass was structurally stable, with no additional captions or joins and verified revisions. Both passes reported two errors and one warning on this synthetic fixture. Conversion approval remains separate. |
| Saved artifacts | The [fixture instructions](../../checks/document-preparation/README.md#retain-synthetic-fixtures) describe retaining each test workspace. A saved pair showed Word switching from simple fields to equivalent complex fields. The comparison now handles both forms and split instruction runs. |
| Limits | No visual sign-off, real SIP access or release-wide checkout. The comparison covers selected main-body features. It cannot establish identical pagination or preservation of every Word object. |

## Handoff

Run the [two-pass check](../../checks/document-preparation/README.md#prepare-and-compare-a-fresh-copy)
on the authorized work PC. Compare empty-paragraph evidence, candidate
differences, earlier captions, additional actions and both lint totals.
Keep unresolved differences open for review. P0.8C remains separate.
