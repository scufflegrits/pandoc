# Design Direction and Tradeoffs

Status: draft, 2026-12-18. Nothing here has been built. The design itself is in
`pandoc-plan.md`.

## Goal

1. Convert a Word document to clean Markdown.
2. Edit it freely: add, delete, move, and reword content.
3. Convert it back to Word with the template's styles applied.
4. Press Ctrl+A, then F9 in Word to update caption numbers, the table of
   contents, the list of figures, and the list of tables.

## Agreed behavior

| Markdown | Word |
| --- | --- |
| `Table: My table description` | Template's table caption style, label, and number fields |
| `Figure: My figure description` | Template's figure caption style, label, and number fields |

- Captions are numbered by chapter, such as `Table 3-1`, and by appendix
  section, such as `Table A1-1`. Two spaces follow the number. Numbers never
  appear in Markdown.
- Every level-1 appendix section (`A1`, `A2`) is marked `{appendix=A}` in
  Markdown. Syntax for the appendix title itself is undecided.
- Word is the master after each Word review; export again before editing more
  Markdown.
- Missing captions become `Table: [caption needed]` or
  `Figure: [caption needed]`, except for layout-only tables.
- Tracked changes are discarded as if accepted. Comments are not carried over
  in version 1. Both are counted and reported.
- The caption style and number fields are both applied, so lists built from
  either one will find the caption.
- The cover page and roman-numeral pages are not converted. They are copied
  from the original document.

## Main tradeoff

The body is rebuilt, not patched. That allows free editing, but anything in the
body that Markdown cannot represent must be locked, reported, or lost.

## Tradeoffs

Handling not listed under Agreed behavior is proposed, not final.

| Area | Limitation | Proposed handling |
| --- | --- | --- |
| Typed references, such as "see Table 3-1" | Plain text does not renumber when tables move | List each one with its line number for manual checking |
| Existing cross-reference fields | Those to captioned tables and figures are kept; others become plain text | Report the others |
| Appendix captions | Appendix headings use different styles, so ordinary chapter numbering can show the last main chapter's number | Use appendix-specific fields; test in Word |
| Tables or figures before the first chapter heading | There is no chapter number to use | Report as an error |
| Front-matter detection | Relies on section breaks and page-number formats; an unusual layout could be misread | Show the detected boundary; stop if it is unclear |
| Front-matter text | Cannot be edited in Markdown | Edit it in Word; import can take it from the newer file |
| Editing Word and Markdown at the same time | Changes cannot be merged | Work in one at a time; warn where detectable |
| Several paragraphs or lists in a table cell | Become line breaks; list formatting is lost | Report lists |
| Missing captions | The source has no description to use | Placeholder; warn if any remain at import |
| Layout tables | Can look like data tables | Report them; let the user mark exceptions |
| Merged cells | Split permanently; content is repeated in each cell. Repeated numbers could be counted twice, and full-width title rows repeat across every column | Report each table and add a review comment above it |
| Multiple header rows | Ordinary Markdown tables have one header row | Keep the first as the header; later ones become ordinary rows |
| Nested tables | Ordinary Markdown tables cannot represent them | Locked placeholder that restores the original table |
| Table appearance | Column widths, shading, and borders may change | Apply a standard template table style |
| Body tracked changes | Change history is lost; unreviewed insertions become ordinary text | Review changes in Word before exporting |
| Body comments | Lost in version 1 | Report the count; comments in Markdown are on the roadmap |
| Text boxes, shapes, charts, SmartArt, embedded files | No Markdown equivalent | Locked placeholder, or stop if it cannot be restored |
| Image layout | Cropping, wrapping, and exact position may change | Place images inline and centered; keep size where possible |
| Manual formatting | Fonts, colors, and spacing not set by a named style are lost | Report it |
| Custom styles | Keeping every style name would clutter the Markdown | Map common styles automatically; mark only the exceptions |
| Page and section breaks in the body | Markdown has none; landscape pages are affected | Use explicit markers |
| Footnotes and equations | Supported by Pandoc, but not tested here | Test before promising |
| Bookmarks and internal links | May be renamed or lost | Rebuild only those that are needed |
| Field updates | Lists come before captions, so a second F9 may be needed after edits in Word; Word may ask what to update | Choose "Update entire table"; test in Milestone 1 |
| Appendix captions edited in Word | Moving or deleting the first caption can break the restart | Make these changes in Markdown |
| Headers and footers | F9 in the body does not update their fields | Keep the originals |
| Round trips | The result is equivalent, not byte-identical | Compare content and structure, not file hashes |

## Evidence so far

A small Pandoc 3.13 test produced the correct caption styles and number fields
in a DOCX. It used simple numbering. Chapter numbering, appendix numbering, a
full template, and F9 in Word are all untested.

## Open decisions

Tracked in the Status section of `pandoc-plan.md`.
