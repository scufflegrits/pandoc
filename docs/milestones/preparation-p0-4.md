# P0.4 — Section break diagnostics

**23 December 2026 · P0.4 passed.** Run `p04` used revision `ed46791` plus
these changes, .NET SDK 10.0.405, Pandoc 3.13 and Windows Word 16.0.20625.
The Windows x64 executable matched SHA-256
`a8bd1a4eaa39c8cccef95ff760f6c300b2cd687d633598b0932f6ed3f0d61bd8`.

## What changed

DOCX007 identifies the break among interior breaks and reports the start
type of the following section, the preceding section's stored orientation
and dimensions, the heading context and the following style. See the
[section guide](../../src/RoundTrip/Lint/README.md#bookmark-and-section-errors).
The console, HTML and JSON now count explicitly marked landscape sections
across the document. Conversion support is unchanged.

## Checks

| Check | Result |
| --- | --- |
| Before implementation | The new count assertion failed. Portrait and landscape controls already showed missing break type evidence. |
| macOS and packaged Windows CLI | All 31 preparation controls passed. Verified console, HTML, JSON and anchored DOCX007 comments for portrait, landscape and continuous breaks. Checked default Next Page against a preceding Odd Page start, appendix exclusion, paired boundaries and the final section count. |
| Desktop Word | Word opened the annotated sample read-only, confirmed one landscape section and found the comment on the break paragraph with the expected heading and dimensions. |
| Other checks | Boundary round trips, refusal cases, guidance, locations and caption mappings passed on both systems. The local catalog, HTML counts and package checksums passed. The independent synthetic handbook had zero explicit landscape sections and an unchanged checksum. |
| Skipped | No work PC acceptance, full release review or rendered page counting. This diagnostic change does not alter pagination. |

## Handoff

The work document's break still needs inspection. On the prepared copy,
locate DOCX007 by heading and excerpt and check formatting marks before
changing any layout. Page counts remain part of optional Word inspection.

Run `python checks/check_preparation_diagnostics.py --targets` to reproduce
the two remaining expected failures. Continue the
[standalone preparation plan](../word-document-preparation.md#diagnostic-plan)
with P0.5 for paragraph and character formatting revisions.
