# P0.8A — Isolating table changes during revision acceptance

**24 December 2026 · Synthetic lab checks passed.** Run `p08a` used
revision `e118951` plus the new comparison mode. The Windows lab used
PowerShell 7.7.1 and desktop Word 16.0.20625. The
[revision isolation command](../../checks/document-preparation/README.md#isolate-tracked-table-changes)
uses Word on a disposable copy. It does not require a new executable.

## Checks

| Check | Result |
| --- | --- |
| Regression controls | The missing isolation module and missing revision counts failed before implementation. The final tests passed on macOS and Windows. |
| Desktop Word | Top-level tables went from 4 to 3 after acceptance, then to 2 in the prepared sample. Nested tables went from 1 to 0 to 0. Rows went from 7 to 4 to 4. Both original input hashes stayed unchanged. |
| Attribution | Detected one wholly deleted table, one nested table in a deleted row and a separate partial row deletion. All three surviving tables matched. The second comparison identified one joined boundary. |
| Conservative matching | Tested repeated tables, overlapping candidates, a three-table chain, an intervening text paragraph and unmatched content. |
| Existing tools | Preparation review and image preservation regressions passed on both systems. The Windows review used the packaged CLI. |
| Skipped | No work PC documents, page rendering comparison or field refresh. The check compares table structure and text. |

## Handoff

Word may rewrite document structure while opening and saving. The two
deltas isolate stages and cannot prove a particular edit caused a loss.
The real difference of 15 top-level tables and two nested tables remains
open pending the work PC run. Continue with P0.8B in the
[standalone investigation](../word-document-preparation.md#p08-preservation-and-diagnostics).
