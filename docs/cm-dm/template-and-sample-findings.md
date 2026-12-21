# Word template and sample findings for CM/DM

Draft for review • 21 December 2026 • Work PC confirmation pending

## Decisions requested

1. **Fix appendix navigation and numbering first.** Readers need to find
   an appendix by title and trust the table and figure references after
   Word updates fields. Test the changes together before releasing a template.
2. **Ask the Sample B author to confirm the intended appendix.** Changing
   the wrong heading could renumber two captions incorrectly.
3. **Publish guidance for authors.** Specify the supported heading depth,
   preferred cover fields and styles for captions and body text. Include
   instructions for documents already in progress.

The earlier template review covered two template families. The December
VM checks covered two example documents. A sample can contain local edits.
Confirm each finding in a new document made from the current template
before assigning it to CM/DM. Record the template revision, sample dates,
Word build and before/after evidence in the local review log.

## T1 · Appendix titles and levels · Earlier review of both templates

In Word, open View → Navigation Pane and update the entire contents table.
Appendix titles were missing, some sections appeared beside their parent
and others disappeared. PDF bookmarks generated from headings may also
lose this hierarchy.

In a template copy, open Home → Styles → Modify → Format → Paragraph.
Change **Outline level** without changing the printed heading format.

| Style family | Earlier observation | Proposed outline level |
| --- | --- | --- |
| Appendix Title Center | Body text | 1 |
| Appendix A headings 1–6 | First two both at level 1 | 2–7 |
| Appendix B headings 1–6 | Body text | 2–7 |
| Appendices C–I | Inherit B | Verify inheritance after fixing B |
| Appendix J headings 1–5 | Body text | 2–6 |
| Appendices K–M headings 1–4 | Body text | 2–5 |

The earlier count was 30 direct style changes per template. Check inheritance
before applying that count to a new version. In the TOC field, remove only
the explicit B–I chapter mappings that force level 1. Preserve unrelated
entries. Keeping `\o "1-6"` shows five appendix levels below the title.
Using `\o "1-7"` includes the sixth and may also include body Heading 7.

**Verify** by adding nested headings in A, B, an inherited family and J.
Update the entire table. Collapse each title in Navigation Pane and check
that only its children disappear. Check PDF bookmarks and body entries too.

## T2 · Uneven heading depth · Earlier review of both templates

Check the Styles pane for the deepest available level. A–I have six levels,
J has five and K–M have four. Authors who need deeper levels may borrow a
different letter's style. CM/DM should either provide six throughout or
document the limit. Test a deepest-level heading for numbering and nesting.

## T3 · Appendix caption fields · Sample A confirmed, Sample B unresolved

In a working copy, use Alt+F9 to inspect a table and figure caption in the
second appendix chapter. A chapter lookup using `STYLEREF 1 \s` can follow
the last body chapter. A sequence using `\s 1` may continue across custom
appendix chapter boundaries. Cached results can hide both problems.

Have the template maintainer test a named appendix chapter reference such
as `STYLEREF "Heading 1 Appendix A" \n`. Check whether the returned number
already contains the letter. Restart each sequence at its first caption
per appendix chapter, for example with `SEQ Table \r 1`, then increment
normally. Provide reusable examples for both tables and figures.

**Verify** with different body and appendix chapter numbers, two captions
of each kind and a second appendix chapter. Refresh twice, save, reopen
and check numbering, cross-references and both lists. Sample A required
two corrections. Check the template itself before distributing a fix.

## B1 · Heading and appendix disagree · Author decision

Locate DOCX012 in Sample B's source review, then inspect the preceding
appendix title and the heading style. If the section belongs to A, apply
the corresponding A style at the same depth. If it starts B, insert the
missing B title with the approved title style. Confirm intent before editing.
Both exports stopped and DOCX024 deferred two caption fixes.

The last level-one example explicitly names Appendix A but uses the B
style. On a disposable copy, changing just that style to Appendix A let
both workflows rebuild and survive two Word refreshes. This is the
recommended correction pending author confirmation. Rerun review,
both exports and the T3 checks after the author approves the change.

## A1 · Cover and style conventions · Confirmation requested

Sample A uses a styled title, a table of identifiers and a marking block.
Confirm which title and marking are authoritative and where they must repeat.
Stable, named Word content controls would simplify future edits. Confirm
the figure caption style used by the List of Figures and the preferred
first paragraph, compact paragraph and table styles. Document these choices
for existing files. No template redesign is required to review them.

## A2 · Repeated identifiers and markings · Confirm on the work PC

In Sample A the running header uses a different identifier placeholder
from the cover table. The designation block heading and running markings
also use different wording. A block label and a page marking may serve
different purposes. Check the first page and each section's headers and
footers, including the appendix. Ask CM/DM which values must agree. Link
repeated values to a single approved source where appropriate. Change one
test value in a copy, update fields and verify every occurrence in print
preview. Do not infer an approved marking from a placeholder.

The VM review also found differences between the running headers and
footers themselves. Check the spelling of each occurrence, especially the
last footer. The [cover and appendix trials](../milestones/1.0-m5b7-cover.md)
used a synthetic value only to verify the conversion.

## Conversion findings for context

| Sample A observation | Disposition and verification |
| --- | --- |
| Split final import initially lacked four values | Three now map directly. A consistent test marking allowed final import. See A2. |
| Empty List of Figures and lost body indents | Corrected with local style mappings. Verify all three entries after refresh. |
| Tables 2-1 and 2-2 lost widths, borders, heading rule and cell alignment | Builder corrected. Compare the plain and marked layouts separately. Only the latter needs merged marking rows. |
| Figure 2-2 has overlaid text boxes and Table 2-2 has merged cells | Accepted examples outside ordinary Markdown editing. Check preservation in Word. |
| Image sizing and spacing differences | Visual review accepted. Recheck placement and captions on the work PC. |
| Repeated drawings, bookmark checks and Word opening failures | Converter fixes verified in the lab. Repeat export after Word saves both drafts. |

See the [VM results](../milestones/1.0-m5b7.md), [visual review](../milestones/1.0-m5b7-layout.md)
and [work PC procedure](../../checks/work-pc/work-pc-test-plan.md).

## Existing documents

Keep the original. Apply approved style and field changes to a copy.
Updating the template alone may leave existing documents unchanged.
Compare the heading tree, lists, page breaks and references before replacing
a working copy. Record each finding as confirmed, corrected, accepted or
unresolved, with an owner and the Word check that supports the decision.
Keep document text, screenshots and local logs outside the public repository.
