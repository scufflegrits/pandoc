# P0.8B.8–11 — Fresh normalization and comparison

**24 December 2026 · Lab passed. Work PC acceptance open.** Standalone
investigation on `0608b76` plus these PowerShell changes. Runs `p08fresh`
and `p08b8` used synthetic files. The Windows converter package was unchanged.

## Checks

| Scope | Result |
| --- | --- |
| macOS and Windows comparison | Classified 56 synthetic field target changes, an additional paragraph, new and replacement placeholders, an earlier caption behind a placeholder and unmatched ordinals. |
| Windows desktop Word | Verified the first table on physical page 1 in layout section 1. Rechecked split-table joins, saved revision acceptance and input hashes. |
| Fresh preparation | Ran all eight operations through the new command. Word added one figure caption and repaired one typed number. Checked saved STYLEREF and SEQ Figure fields, title retention, one placeholder, zero residual markers and the original hash. A second caption pass preserved those counts. |
| Regression | Preservation and preparation review passed locally and on Windows, including the packaged Windows review. |
| Open | No production SIP, visual comparison, appendix numbering or populated List of Figures review in the lab. Field presence alone cannot demonstrate correct displayed chapter numbers. |

## Handoff

The prior work run showed 55 cell differences and one unmatched source.
It found 56 placeholders, 53 added captions and two wording changes.
Those counts do not establish the cause. The saved individual revision
trial reached zero. Run the [fresh check](../../checks/document-preparation/README.md#prepare-and-compare-a-fresh-copy)
to verify the new output. Use the isolation command on the old files to
investigate historical differences if the fresh totals change.

Keep P0.8B.11 open until the work results establish what remains.
Images inside cells are still excluded from automatic caption insertion.
