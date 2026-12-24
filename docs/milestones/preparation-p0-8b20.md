# P0.8B.16–20 — Caption insertion and repeat diagnostics

**24 December 2026 · Synthetic review. Work PC confirmation pending.**
Standalone preparation work based on `27bf961` plus these PowerShell changes.
Lab labels include `p08twenty`, `p08verify20` and `p08details20`. The
packaged converter was unchanged.

## Checks

| Check | Evidence |
| --- | --- |
| Table caption insertion | With the earlier script, a new paragraph appeared before the first header cell's text. The corrected operation splits the preceding body paragraph at its end mark and checks that the table text stays intact. Tested a blank preceding paragraph and an introduction. |
| Unmatched tables | Synthetic comparisons distinguish changed words from an extra blank or a split between words. Candidate matching remains separate from the paired totals. |
| Repeat fields | Tests cover whitespace, changed REF arguments and switches, added fields, split runs and equivalent simple and complex representations. Field targets stay private. |
| Paragraph evidence | Tested a formatted blank, repeated blanks with ambiguous positions and a multi-paragraph change. |
| Lint comparison | Tested added and removed codes. The Windows two-pass fixture returned DOCX003 once for missing front matter, DOCX021 once for the preserved typed title and DOCX106 twice for unfinished captions on each pass. No additional joins or captions appeared. |

The macOS comparison, preservation and review checks ran locally. Windows
used desktop Word and the packaged executable. The synthetic document has
no numbered chapter setup, so live fields can display chapter zero.
Visual sign-off and full release acceptance remain outside this check.

## Handoff

Run the [fresh comparison](../../checks/document-preparation/README.md#prepare-and-compare-a-fresh-copy)
once on the work PC. Check whether the 50 first-cell blanks and three other
paragraph differences persist, compare unmatched wording if present, and
review changed field types and lint code deltas. Keep any discrepancies open.
The last work run had 20 errors, 74 warnings and 5 informational findings.
