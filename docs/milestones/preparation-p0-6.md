# P0.6 — Document statistics and table inventory

**23 December 2026 · P0.6 passed.** Run `p06` used revision `75686bc` plus
these changes, .NET SDK 10.0.405 and Pandoc 3.13. The Windows x64 package
matched SHA-256
`b6365e7bece8045aad2215a6e406a77bce4952b3b2a68d9cb16d8b098c97666d`.

## What changed

The [inventory guide](../../src/RoundTrip/Lint/README.md#table-inventory)
explains the stored caption, inferred subsection, images, nested tables
and merged regions. Console and HTML reports distinguish findings from
affected blocks and tables. JSON exposes the counts and grid coordinates.
No Word content, conversion rules or severity thresholds changed.

## Checks

| Check | Result |
| --- | --- |
| Before implementation | The inventory was absent from JSON. The missing-caption test also reproduced the need for a table position within the section. |
| macOS and packaged Windows CLI | Five inventory cases passed with unchanged input bytes. Verified the 3-17 to 4-1 chapter transition, blank spacing, missing captions, nested and repeated images, and distinct affected locations. Four findings in the missing-caption case involved two blocks and one affected table. |
| Merge geometry | A four-column table contained a two-by-two rectangle, a vertical merge, a horizontal span after an omitted column and a legacy horizontal merge. Verified four regions and the start and size of each. |
| Other regressions | All 32 preparation controls, guidance, locations and caption checks passed on both systems. The local catalog, HTML encoding, independent inventory and finding filters, and package checksums passed. |
| Independent synthetic handbook | The local Section 2 inventory kept two identical stored numbers at distinct locations and counted one image in each table. Source checksum unchanged. |
| Skipped | No work PC test, desktop Word automation or pagination comparison. This change affects report output. Stored field values and inferred headings still need verification for displayed numbering. |

## Handoff

Run `python checks/check_table_inventory.py` after building Debug, or
pass `--exe` and the Windows executable path. Run
`node checks/check_lint_counts.mjs` to exercise the two offline filters.
Continue the [standalone preparation plan](../word-document-preparation.md#diagnostic-plan)
with P0.7 for combined Windows verification across all output formats.
