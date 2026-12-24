# P0.8B — Caption, table and revision comparison

**24 December 2026 · P0.8B.1–4 passed on synthetic documents.**
Run `p08b` used revision `dca5792` plus these PowerShell changes on
macOS and the Windows lab with desktop Word. No converter rebuild was needed.

## Checks

| Scope | Result |
| --- | --- |
| Captions | Tested renumbering, changed markings, punctuation, deleted and inserted text, placeholders, changed wording and repeated titles under reordered headings. |
| Cells | Equivalent simple and split complex REF fields with different results matched. Changing the target or instruction text remained visible. Tested changed cell counts. |
| Joins | Tested one observed boundary against two logged actions, two actions at one location, repeated rows, chained and competing joins and an intervening paragraph. Fixed inconsistent path separators during Windows testing. |
| Residual revision | Located a synthetic paragraph formatting change. Distinguished matching, changed-ID and absent signatures. Desktop Word accepted a single revision in memory and closed without saving. The trial input hash stayed unchanged. |
| Regressions | The isolation, preservation and comparison tests passed locally and on Windows. Desktop Word repeated the deletion and join scenario with both source hashes unchanged. |

Reproduce with `pwsh -NoProfile -File checks/document-preparation/Test-RevisionIsolation.ps1`.
This also runs the semantic cases. The individual revision and three-way
Word checks require desktop Word on Windows.

## Handoff

The [work PC command](../../checks/document-preparation/README.md#isolate-tracked-table-changes)
is unchanged. The original SIP comparison showed 225 top-level tables after
revision acceptance and 224 after preparation. Ten tables were unresolved
and one revision remained. The new comparison has not yet been run on
those documents. It cannot prove that a historical join succeeded or that
the residual marker is the same edit solely from document counts.

Next in the [standalone plan](../word-document-preparation.md#p08-preservation-and-diagnostics)
is P0.8C, classification of protected objects.
