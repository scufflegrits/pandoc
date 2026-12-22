# Instruction tables and captions — Release 1.0 follow-up

**Synthetic review passed 22 December 2026.** See the [test results and remaining checks](milestones/1.0-section4.md). This work extends
[the first table repair](milestones/1.0-instruction-tables.md) before
starting independent page markings. Use synthetic cases in Git.

## What the Section 4 trial established

Before the fix, single-file and split exports gave the same results on isolated copies.

| Change to the test section | Current export result |
| --- | --- |
| None | Stopped with `Unsupported field paragraph` |
| Correct only the visible labels and numbering sequences | Same failure |
| Change only the one-space caption separators to two spaces | Export completed, but table captions still appeared as figure captions |
| Correct labels, sequences and spacing | Export completed |
| Correct the paragraph styles as well | Export completed |

Spacing was the only demonstrated export blocker **in this section**.
The full document stopped earlier on section layout and, with the appendix
map applied, DOCX024. Keep these failures separate in regression results.

Two successful exports can still contain the same defect. Inspect the
actual Markdown and rebuilt Word content against independent expectations.

- A manual line break inside a bulleted cell disappeared and adjacent
  instructions ran together.
- A blank paragraph separated two fragments with identical column widths.
  The continuation began with the next step and had no header. DOCX113
  correctly requested review, but Markdown treated that step as a heading.
- Typed substep numbers survived as text. The saved tables had two columns
  and no remaining merge definitions despite their construction history.

## Agreed handling

| Outcome | When to use it | What the author sees |
| --- | --- | --- |
| Conversion blocker | Content cannot be extracted or represented reliably | Exact location, cause and repair steps |
| Review recommended | Content can be retained but intent is uncertain | Preserve the content, explain the decision and identify the affected objects |
| Automatic correction | The object and intended transformation are unambiguous | Record the change and identify what to verify after rebuilding |

Apply these outcomes to individual findings. Keep lint read-only. A warning
about a future repair must say whether it occurs during export or rebuild.
Do not downgrade a blocker until the correction is implemented and tested.

## Implementation order and acceptance checks

Write a failing synthetic test before each change. Exercise both export
modes and keep the input and saved snapshot byte-identical.

1. **Identify the object first.** Compare caption position, neighboring
   object, visible label, paragraph style and live sequence independently.
   A Figure label above a table can misdirect the current style advice.
   Test a caption between an image and a table as an ambiguous case.
   Avoid contradictory missing-object and missing-caption suggestions.
2. **Normalize captions.** Accept one or two spaces between a valid number
   field and title. Preserve the title, reference targets and bookmarks.
   Correct the label and numbering sequence only for a clear match. Apply
   the mapped style on rebuild. Check both lists and cross-references.
3. **Handle continuations without a repeated header.** Test matching grids,
   an uninterrupted step sequence, a blank separator and no second caption.
   Retain the first continuation row as data. Include a bulleted cell in
   that row. Keep the review path for restarts, uncertain boundaries,
   section settings and protected content.
4. **Preserve instructions inside cells.** Distinguish a manual break
   within a bullet from a new bullet or paragraph. Verify that words never
   run together and that the rebuilt list retains its items and order.
   Retest the combined continuation case from step 3.
5. **Recognize typed substeps.** Preserve literal numbers, report likely
   manual numbering and avoid converting version numbers into list items.
6. **Check table styles.** Compare header and body paragraph styles with
   explicit template mappings. Report discrepancies. Preserve deliberate
   column widths and alignment differences. Review repeating header settings
   for multipage procedures.
7. **Verify in desktop Word.** Compare all three layouts with synthetic
   originals after two field refreshes. Check row counts, substeps, heading
   repetition, caption numbering, lists and reference destinations. Export
   again and confirm that no correction repeats or loses content.

Use the existing [rule catalog](../src/RoundTrip/Lint/rules.tsv) and
[reference checks](../checks/check_lint_catalog.py). Assign new codes only
where an existing finding cannot express the required action.
