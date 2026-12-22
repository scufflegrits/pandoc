# Conversion limits and evidence

Updated 2026-12-18. The [project plan](../pandoc-plan.md) describes release goals. This page describes the current prototype.

## What survives a cycle

The original file stays separate. Export saves a snapshot, then prepares a working copy for Pandoc. Import rebuilds the editable body in a copy of that snapshot. Word owns the document after review. Export again before editing more Markdown.

| Area | Current behavior | What to review |
| --- | --- | --- |
| Front matter | The last paragraph with explicit lower Roman numbering sets the boundary. Earlier content comes from the snapshot. | Check the boundary, especially for footer-only numbering. Later edits to a separate Word file are excluded. |
| Captions | Table and figure fields count separately. Hidden resets sit on appendix section headings. | Check the lists after updating all fields. Typing over a number destroys the field. |
| References | The sample uses bookmarks and live REF fields for caption and section links. Native caption bookmarks have limited support. | Renaming a heading can break its link. Typed references never update. Unrecognized fields can stop export. |
| Contents | Markdown navigation is regenerated. Import ignores the marked contents block. Word uses the existing front-matter field. | A source TOC can omit or misclassify appendix headings. Updating the body may leave headers and footers stale. |
| Tables | Merged data cells become repeated values. A review comment identifies the split. Matching full-width first and last rows are treated as markings. | Check totals and repeated labels. Import consumes the review comment. Widths, borders and shading may change. |
| Caption exceptions | Tables without a recognized caption may receive a no-caption marker. | Distinguish layout tables from missing captions manually. The checker cannot infer author intent. |
| Lists and cells | The prototype uses mapped numbering definitions where available, with a fallback for incompatible levels. Multiple paragraphs may flatten to line breaks. | Check nesting, restarts and numbered cells. Markdown spacing can change on the first pass. |
| Images | Existing references can reuse embedded image bytes. New local PNGs are supported. Word may rename media. | Use a new filename for a replacement. Verify cropping, wrapping, size and alt text. |
| Locked items | A marker restores a whole source block. A deletion warns and blocks final mode. Invalid or repeated markers stop import. | Move captions with their objects. Separate paragraphs that overlap visually may not move together. |
| Tracked edits and comments | Supported edits are accepted across document stories. Comment threads are removed and counted. Unsupported structural edits and residual review markup block publication. | Review changes before export. The snapshot retains source data. Unrelated metadata and embedded files can still identify people. |
| Footnotes | Formatted text survived the synthetic example. | Lists and images inside notes are unsupported. Endnotes and equations remain unverified. |
| Pagination | The prototype handles one existing interior landscape section and creates appendix page restarts with lettered footers. | Check original section settings, custom headers and footer design. Generated appendix footers can replace template formatting. |
| Styles | A local profile maps prototype roles to Word style IDs. | The profile does not preserve all manual formatting. Missing styles may stop conversion. |
| Warnings | Drafts permit warnings. Final mode refuses detected warnings. | Portion marks and highlighting use heuristics. Code examples can trigger false positives. A clean report cannot certify fidelity. |

## Evidence and outstanding work

On Mac, both private style sets were applied to synthetic content. Each produced stable Markdown over two Word cycles. All 15 captions and 10 references matched the answer key. The locked-object experiment retained the image and embedded document bytes. Word rewrote the chart XML while retaining its values.

An earlier design attached the restart to the first appendix caption. Moving that caption yielded A1‑7, copying it duplicated A1‑1, and deleting it yielded A1‑6. The heading reset corrected those cases. A second field pass corrected observed stale list pagination. Manual F9 counts still require observation.

The [Windows pilot](windows-review.md) is pending. Original template compatibility, full package preflight, complete loss reporting and visual fidelity remain release gates. Keep input files, snapshots, extracted XML, style maps and review results private.
