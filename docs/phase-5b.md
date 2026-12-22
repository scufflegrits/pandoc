# Phase 5B — Template compatibility and Word acceptance

[Roadmap](roadmap.md#milestone-5-breakdown) · [Template profiles](architecture/template-profiles.md) · [Work PC commands](../checks/work-pc/work-pc-test-plan.md)

**5B.8 is open.** See the [Windows lab rehearsal](milestones/1.0-m5b8-lab.md). Keep the Windows executable the same
when a template changes only its style names. Use the existing local
`styles.json` for 1.0. New profile formats, export filters and a settings
screen remain future work.

## What the inspection established

Both samples reproduced the work PC lint failures. Word showed that a
hidden bookmark ends after a blank paragraph between a table and a section
break. Three TOC bookmarks and a cross-reference bookmark start there
and continue across the break. Removing the blank could change their targets.

Mapping the appendix title cleared DOCX007. Mapping the numbered headings
cleared DOCX023 and exposed other problems. Both samples use six appendix
levels, while the original exporter handled two. Both have two captions flagged
for main chapter numbering. One sample repeats a heading title. The other
uses a heading for a different appendix without a matching title.

These are inspection results. The inspection preceded the later lab corrections. Both original documents still need work PC acceptance.

## What success looks like

Use the [Release 1.0 checklist](release-1.0-acceptance.md) throughout 5B.
The 5B.1 cases check that overlaid figure labels and merged table rows
retain their information. Exact text box placement and
cell merging are optional. Apply the same criteria during 5B.7 and 5B.8.

## Implementation and acceptance

For each behavior change, reproduce the failure with synthetic data first.
Confirm the failure reason, implement the smallest fix and rerun the checks.
Follow the [testing strategy](testing-strategy.md) at each step.

| Step | Work | Evidence needed to close |
| --- | --- | --- |
| [5B.1 passed](milestones/1.0-m5b1.md) | Build synthetic cases for the observed structures and two equivalent templates with different style IDs. | Record independent expected ranges, heading levels, caption targets and failure codes. Confirm the current failures. |
| [5B.2 passed](milestones/1.0-m5b2.md) | Preserve overlapping bookmarks around the blank paragraph in C#. | Word retains the intended ranges and section boundaries after refresh. Ambiguous or changed boundaries still fail with an explanation identifying the endpoint. |
| [5B.3 passed](milestones/1.0-m5b3.md) | Validate local mappings and support appendix levels 1 through 6 across lint, export, rebuild and verification. | Pass the style rename test below. Report profile presence and mapping counts without revealing private names. |
| [5B.4 passed](milestones/1.0-m5b4.md) | Give repeated titles distinct, stable identities. | Both headings survive reordering and links keep their targets. Report ambiguous references instead of guessing. |
| [5B.5 passed](milestones/1.0-m5b5.md) | Correct appendix caption fields when the numbered section is unambiguous. | Report each correction and verify table and figure numbers and references after Word refresh. Block uncertain targets. |
| [5B.6 passed](milestones/1.0-m5b6.md) | Explain who can resolve each finding. | Identify the section, issue and next action. Test all four categories below. |
| [5B.7 reviewed](milestones/1.0-m5b7.md) | Run both workflows on the Windows VM with desktop Word. | Verify packaged builds, source integrity, field refresh and repeated exports. Record unresolved author decisions separately. |
| 5B.8 | Repeat both workflows on both real templates on the authorized work PC. | Meet the [release criteria](roadmap.md#release-acceptance-criteria) and publish a sanitized milestone report. |

During 5B.8, complete the [CM/DM reference document](roadmap.md#cmdm-reference-document).
Reconcile the earlier findings with both work PC reviews and keep the
detailed issue list separate from the public milestone report.

## Style rename test

1. Run an unchanged synthetic template with its local map. Keep a separate
   no-profile control using standard roles.
2. Rename a mapped appendix style in a copy, update its uses in Word and
   change only the corresponding map value. Confirm a stale map fails clearly.
3. Use the same executable for both copies. Compare authored Markdown,
   outline, bookmark targets and refreshed caption numbering. Verify each
   rebuilt DOCX uses its own style IDs. Repeat export to check stability.
4. Keep template-specific names out of the engine. If the rename requires
   a source change, the test has exposed a dependency to fix.

## How to handle findings

| Category | Example | Action |
| --- | --- | --- |
| Converter limitation | An unsupported bookmark endpoint | Preserve the source and report the limitation to a developer. |
| Template configuration | A renamed appendix style | Ask the template maintainer to update the local mapping. |
| Safe automatic correction | A caption with one proven appendix target | Rebuild the field and report the change. |
| Author decision | A heading points to a different appendix with no matching title | Ask whether to change the heading style or supply the missing title. |

Keep originals untouched. Use synthetic fixtures for automated tests.
Keep the user-provided VM samples on that VM and use disposable copies
for authorized reviews. Keep real work PC material on the work PC.
Never substitute a corrected copy for a failing original in the results.
VM results inform development. Work PC acceptance remains required.
