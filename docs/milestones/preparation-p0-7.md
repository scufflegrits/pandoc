# P0.7 — Windows acceptance and work PC handoff

**24 December 2026 · P0.7A–C passed on synthetic documents.**
Run `p07` used commit `5844783` plus the new PowerShell kit, Windows
build 26100, PowerShell 7.7.1, Word 16.0.20625 and Pandoc 3.13.
The unchanged Windows x64 executable matched the repository SHA-256
`b6365e7bece8045aad2215a6e406a77bce4952b3b2a68d9cb16d8b098c97666d`.

## P0.7A — Windows acceptance

| Check | Result |
| --- | --- |
| Package | All repository package checksums passed locally. The VM executable hash matched. The packaged CLI ran without a development build. |
| Windows controls | All 32 strict preparation controls and five inventory cases passed. Guidance, locations, caption mapping and both HTML filters passed. The filters used Node with simulated controls. |
| Report agreement | Five synthetic cases covered clean, informational, warning and blocking outcomes. Compared severity totals, codes, statistics, locations, stored captions and image counts across console, HTML and JSON. Verified unchanged inputs and expected exits. |
| Desktop Word | Opened five annotated copies read-only. Confirmed the tracked edit paragraph, caption with extra REF and table cell with two live fields. Clean and informational-only cases had no diagnostic comments. |
| Conversion regressions | Single-file and split review cleanup, source preservation and refusal cases passed after staging the companion image.lua omitted in the first lab setup. |

## P0.7B — Comparison kit

The [PowerShell kit](../../checks/document-preparation/README.md) passed on
macOS using the Debug launcher and on Windows using the packaged executable.
Tests covered source hashes, distinct run folders, summary replay, historical
count arithmetic, invalid input and missing or damaged reports. A blocked
original still produced a comparison with a clean prepared input.

The VM's default code page changed Word punctuation in console logs.
The wrapper now captures UTF-8 and restores the original setting. All five
cross-report checks passed on fresh runs. Direct CLI output on legacy
consoles can still substitute characters.

## P0.7C — Handoff

The [numbered checklist](../../checks/document-preparation/README.md#4-reply-using-the-checklist)
is ready. Repeating a synthetic pair on Windows produced identical aggregate
summaries in separate folders. The raw results and documents stayed private.

The actual SIP files, scale of the full work PC run, displayed page numbers
and content preservation remain unverified. No normalization or Word field
refresh ran. Those operations are outside this diagnostic check.

Pause before P1. Use the [standalone plan](../word-document-preparation.md#diagnostic-plan)
to decide whether the real comparison should precede Word-assisted inspection.
