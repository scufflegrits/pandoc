# Word template and sample findings for CM/DM

Draft for review • 21 December 2026 • Work PC confirmation pending

## Decisions requested

1. **Fix appendix navigation and numbering first.** Readers need to find
   an appendix by title and trust the table and figure references after
   Word updates fields. Test the changes together before releasing a template.
2. **Correct the last level-one example in Sample B.** Use the approved
   Appendix A style and verify the two dependent captions.
3. **Publish guidance for authors.** Specify the supported heading depth,
   preferred cover fields and styles for captions and body text. Include
   instructions for documents already in progress.
4. **Add notice and command styles.** Give warnings, cautions, notes, tips
   and commands one approved look in every document. See [T4](#t4--notice-and-command-styles--reviewed-in-two-templates).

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

## T3 · Appendix caption fields · Sample A confirmed, Sample B correction approved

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

## T4 · Notice and command styles · Reviewed in two templates

A review of the style lists on 26 December 2026 found no body style named
for a warning, caution, note, tip, command or code block. The only warning
styles are small centered text for the cover. Notes in the body use the
ordinary body text style. Confirm this against the current template release.

Authors can format these paragraphs by hand, so the same warning can look
different from one document to the next. A reader may miss it. Commands
in a proportional font are hard to read and copy accurately.

Please consider adding these paragraph styles. The names are suggestions.

| Style | Purpose | Suggested appearance |
| --- | --- | --- |
| Notice - Warning | Risk of injury, data loss or serious damage | Colored left bar or light shading, readable in grayscale |
| Notice - Caution | Risk of a lesser problem or an unwanted change | Same layout, distinct from Warning |
| Notice - Note | Information the reader needs | Same layout, less prominent |
| Notice - Tip | Optional advice | Same layout, least prominent |
| Command | Commands, code and screen output | Fixed-width font, left aligned, spelling and grammar checks off |

**Decisions for CM/DM**

1. Are these five styles acceptable, and what should they be called?
2. What does each notice level mean? The purposes above are proposals.
3. May the notice text begin with a small icon and a bold label, such as
   **Warning:**? The label carries the meaning if the icon does not print.
4. Should commands inside a sentence also have a character style?

Until styles are approved, notices stay in body text with a bold label.
RoundTrip will not add its own shading or borders. Matching labels to
approved styles is planned after 1.0.

**Verify** each style in a new document made from the template. Check a
notice that wraps to a second line, one directly before a step table and one
that falls at a page break. Print in color and grayscale. Copy a command
from Word and check that quotation marks and hyphens are unchanged.

## B1 · Heading and appendix disagree · Correction approved

The author confirmed that the last level-one example under Appendix A
belongs to A. In a working copy, locate DOCX012 and change only that
paragraph from `Heading 1 Appendix B` to `Heading 1 Appendix A`. Keep
the text and existing Appendix A title. No Appendix B title is needed.

The original mismatch blocked both exports and deferred two caption
corrections (DOCX024). The approved style change passed both workflows
and two Word refreshes on a VM copy. Repeat the review on the work PC,
check both captions under A2 and verify the contents and lists. Keep the
original for regression testing. Other ambiguous headings still need
individual author review.

## A1 · Cover and style conventions · Confirmation requested

Sample A uses a styled title, a table of identifiers and a marking block.
Confirm the intended title style. Keep the designation block independent.
Stable, named Word content controls would simplify future edits. Confirm
the figure caption style used by the List of Figures and the preferred
first paragraph, compact paragraph and table styles. Document these choices
for existing files. No template redesign is required to review them.

## A2 · Repeated identifiers and markings · Confirm on the work PC

Sample A uses different identifier placeholders in the header and cover
table. The cover document number and revision are authoritative. Every
corresponding header must match them. Change both values on a copy,
refresh fields and check every header in print preview, including appendices.

A header and footer on the same page can legitimately differ. The cover
can also have separate markings. Compare each location with its own
approved wording. Check spelling across equivalent footers, especially
the last one. Do not infer an approved marking from a placeholder.

The [cover and appendix trials](../milestones/1.0-m5b7-cover.md)
used a synthetic value only to verify the conversion.

In the lab, some footer copyright paragraphs shared the marking style.
Give them distinct styles so automated checks can identify each purpose.
[LastFooterMarking](../architecture/template-profiles.md#styled-covers)
is a temporary option when the last matching paragraph always has the
marking. Check that assumption in each work PC template.

## Author guidance for tables and figures

These work PC observations need confirmation in the current template.
They have not been attributed to either sample.

### One instruction table across multiple pages

Keep a continuous procedure in one Word table. Let Word paginate it and
use **Table Layout → Repeat Header Rows** for the column headings.
To keep an individual step together when it fits on a page, select its
row and clear **Allow row to break across pages** in Table Properties →
Row. A step taller than a page needs room to flow.

If a continuation looks like a second table, turn on **Home → ¶** and
inspect the boundary. Use the table selection handle to see whether it
selects both parts. The original separator is unknown. Check for an empty
paragraph, manual page break or section break. Preserve section settings
such as orientation and headers. On a copy, move continuation rows into
the first table, remove any duplicate heading row and verify numbering,
cell alignment, page layout and the next section. Keep separate tables
when they represent different procedures.

**RoundTrip behavior.** Word-to-Markdown export joins matching plain
step tables (DOCX112) and records the repair in the export
report. The original Word file stays unchanged. If the relationship is
unclear or the break changes section settings, review the flagged boundary
before combining the tables (DOCX113). See the [repair criteria](../../src/RoundTrip/README.md#split-instruction-tables).

### Caption labels and instruction lists

On a working copy, check the object, visible label, numbering field and
paragraph style together. Use Alt+F9 in Word to inspect the fields. A table
needs a Table label and a `SEQ Table` field. A figure needs a Figure label
and a `SEQ Figure` field. Changing the style alone leaves a wrong sequence
in place. Check cross-references after correcting it.

Please provide examples of a manual line break within one bullet, a new
bullet and a numbered substep. Confirm the preferred styles for column
headings and body cells. Include a continuous table that spans pages.

The current converter can reject single-space caption separators and lose
breaks inside list items. Track these as [converter findings](../instruction-table-follow-up.md)
unless independently reproduced in the corporate template.

### Caption checklist

| Finding | Author action |
| --- | --- |
| Data or instruction table missing a caption | First check for a detached continuation. Otherwise use References → Insert Caption, label Table, above the table. |
| Table caption uses Caption | Apply **Caption - Table** to the existing paragraph. Preserve the number fields and bookmarks. |
| Figure missing a caption | For an illustration that belongs in the figure list, insert a Figure caption below it. Exclude decorative images. |
| Figure caption uses Caption | Apply **Caption - Figure** to the existing paragraph. Keep its fields and cross-references intact. |

Update the entire List of Tables and List of Figures. Check that each
intended item appears once with the correct title and page number.
A caption can look correct and still be absent from a style-based list.
Ask CM/DM to supply correctly styled examples and a multipage instruction
table in the author guidance.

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
