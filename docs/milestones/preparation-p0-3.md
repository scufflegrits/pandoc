# P0.3 — Caption diagnostics

**23 December 2026 · P0.3 passed.** Run `p03` used revision `6db3cbe` plus
these changes, .NET SDK 10.0.405, Pandoc 3.13 and Windows Word 16.0.20625.
The packaged Windows x64 executable matched SHA-256
`9f30242bd0c9b02d60c9b9aa47783238bc9b7ae7175a99d43ea423e802062a57`.

## What changed

DOCX021 identifies problems with visible labels and live fields. DOCX022
distinguishes a missing title from invalid spacing. DOCX025 describes what
follows the caption and flags possible duplicates for review. See the
[caption guide](../../src/RoundTrip/Lint/README.md#caption-numbers-and-placement).
The linter leaves the source intact. Conversion rules remain unchanged.

## Checks

| Check | Result |
| --- | --- |
| Regression before implementation | The duplicate case failed because the original finding did not mention the second caption. Typed chapters and extra fields also lacked explanations. |
| macOS and packaged Windows CLI | All 29 preparation controls passed. Caption checks verified the issue in JSON, console, HTML and anchored Word comments. They covered missing and reversed fields, an extra REF, missing label, title and spacing problems, duplicate captions, intervening text and a heading. |
| Valid documents | The chapter restart from Table 3-17 to 4-1 and successive blank Body Text and Caption paragraphs stayed clean. Section 2 of the independent synthetic handbook retained only the expected DOCX301 and DOCX006. The handbook checksum was unchanged. |
| Desktop Word | Word opened an annotated copy read-only. The DOCX021 comment on the intended caption identified the extra REF field. |
| Other regressions | Guidance, locations, caption mappings, caption identity and appendix checks passed on both systems. The rule catalog, HTML counts and package checksums passed locally. |
| Skipped | No work PC test, full release checkout or visual pagination review. The change concerns diagnostics and leaves layout alone. |

## Handoff

The cause of the two DOCX021 findings in the work document remains open.
Rerun lint on the same prepared copy at work and compare the explanations
with the field codes in Word before changing either caption.

Run `python checks/check_preparation_diagnostics.py --targets` to reproduce
the four remaining expected failures. Continue the
[standalone preparation plan](../word-document-preparation.md#diagnostic-plan)
with P0.4 for portrait and landscape break details, followed by P0.5 for
paragraph and character formatting revisions.
