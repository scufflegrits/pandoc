# P0.8B.5–7 — Table matching, saved revisions and verified joins

**24 December 2026 · Passed in the lab. Work PC confirmation pending.**
Standalone preparation investigation, run `p08b8`, revision `25fd593` plus
these PowerShell changes. The converter package was unchanged.

## Checks

| Check | Outcome |
| --- | --- |
| macOS and Windows comparison | All 56 synthetic tables with unique visible rows, new placeholders and changed field targets paired. All 56 caption additions and field target differences remained visible. |
| Windows desktop Word | Individual acceptance on a disposable copy reached zero revisions in memory and after reopening, with zero saved body markers. The source hash stayed unchanged. |
| Windows normalization | Word removed a page break but left two tables. Removing the remaining blank separator produced one verified join with both rows. A second pass recorded zero joins. Saved revision checks passed on both runs. |
| Regression | Preservation and preparation review passed locally and on Windows with the existing packaged executable on Windows. |
| Scope | No visual review or release-wide checkout. This test covers structural changes on synthetic documents. |

## Handoff

The earlier work PC comparison showed 56 unpaired sources and 56 destination
placeholders. Equal totals alone cannot identify the same tables. The two
reported joins and one observed boundary are consistent with the lab behavior.
The earlier report cannot establish which edits took place.

Repeat the [isolation command](../../checks/document-preparation/README.md#isolate-tracked-table-changes)
on the existing inputs. Check the pairing breakdown and saved trial counts.
Only a fresh normalization can verify the new join accounting and revision
cleanup on the work document. P0.8C covers protected objects separately.
