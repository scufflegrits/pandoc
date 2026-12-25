# P0.8B.21 and P0.8C — Page references and protected blocks

**24 December 2026 · Lab passed. Work PC comparison received.** Standalone preparation
investigation based on `33083cf` plus the comparison scripts in this change.
The converter, normalization rules and DOCX006 safeguards are unchanged.

## Work PC baseline

The [previous check](preparation-p0-8b20.md) paired 223 top-level tables
and accounted for two more through one verified join. No unpaired tables
or changed cells remained. Both passes preserved the 2,770 post-acceptance
rows, introduced no further joins on the repeat and verified zero revisions.
Both returned 20 errors, 74 warnings and 5 informational findings, including
14 DOCX006 errors. All 531 PAGEREF arguments differed. Generated bookmark
renaming remains a hypothesis until the destinations are compared.

## Checks

| Scope | Evidence |
| --- | --- |
| Synthetic reference tests | Compared 531 generated-name changes with unchanged destinations. Also exercised split instructions, quoted names, changed text, shifted blocks and offsets, duplicate names, missing endpoints and missing targets. |
| Protected blocks | Tested local, inbound and outbound references, contained, crossing and enclosing ranges, duplicate findings on one nested table and counts-only output. The Windows package supplied a real DOCX006 finding to check the body block lookup. |
| Repeat preparation | Both saved Word copies resolved one live PAGEREF to the same named destination. The title check reads each complete paragraph because Word split a retained title across runs in an earlier test. |
| Regression | macOS comparison, preservation and preparation review. Windows packaged lint, repeat normalization and revision isolation. Lab labels are `p08refs2` and `p08blocks2`. |
| Limits | No production SIP in the lab, visual pagination approval or full release checkout. Only the main document is examined. Comparing saved ranges cannot guarantee a working link after conversion. |

## Work PC comparison and handoff

The [reference checks](../../checks/document-preparation/README.md#reading-the-reference-checks)
matched all 531 PAGEREF destinations under regenerated names. No measured
destination differed or went missing. This is structural evidence. Actual
page numbers and link behavior still require desktop Word verification.

All 14 findings mapped to separate tables. Ten had nested tables and seven
had images. Eleven were enclosed by bookmark ranges and three had only
internal ranges. None had a range crossing only one boundary. All 14
had reference relationships outside their block. The affected blocks had
14 STYLEREF, 15 SEQ and 11 REF fields. There were 27 inbound and 11
outbound references. The groups can overlap.

Follow the [authoring standard](../document-authoring-standard.md).
Prioritize actionable source corrections and retesting. Keep the protection
rule. Future work should verify references after the author moves content
out of table cells.
