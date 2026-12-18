# Word and Markdown Round-Trip Plan

## Status

Updated 2026-12-18 after four independent design reviews. **Nothing has been
built.** Next step: answer the open questions, then start Milestone 0.

Open questions:

1. **Appendix titles.** Is there an "Appendix A" title above section `A1`, and
   which style does it use?
2. **List definitions.** What are the field codes of the table of contents,
   list of figures, and list of tables? (Alt+F9 in a real document.)
3. **Work PC.** Can it run PowerShell 7, Pandoc, and an unsigned in-house
   program?
4. **Layout-only tables.** How are they recognized? Can wait until Milestone 3.

Limitations are in `docs/tradeoffs.md`. `fixtures/SPEC.md` is outdated.

## 1. Goal

1. Convert a Word document to clean Markdown.
2. Edit it freely: add, delete, move, and reword content.
3. Convert it back to Word with the original template's styles.
4. Press Ctrl+A, then F9 in Word to update caption numbers, the table of
   contents, the list of figures, and the list of tables.

The source document is never modified. Output always goes to a new file.

## 2. Working Cycle

**Word is the master after each Word review.** Markdown is the master only
between an export and the next import.

1. Export Word to Markdown.
2. Edit the Markdown.
3. Import to a new Word file and press F9.
4. Review and edit in Word.
5. Export again from the reviewed Word file before any further Markdown edits.

Do not edit Word body text and Markdown at the same time; there is no merge.

- Each export is its own folder with the Markdown, media, map, report, and an
  unmodified snapshot of the source. Export never overwrites edited Markdown.
- An export ID links the Markdown, the map, and the output file.
- Front matter is edited in Word. Import can take it from a newer copy of the
  Word file, provided the body and everything else it depends on are unchanged.
- Import stops if that body changed, and says what differs.
- Import warns if its previous output was edited in Word since it was written.

## 3. Markdown Format

```markdown
# System Description

Body text.

Table: Parts list

| Part | Qty |
| ---- | --- |
| Bolt | 12  |

![](media/image1.png)

Figure: System overview
```

### Captions

- `Table:` goes directly above its table. `Figure:` goes directly below its
  image. Blank lines separate them.
- Users never type caption numbers. Export removes the existing label, number,
  and separator.
- Uncaptioned data tables and figures get `Table: [caption needed]` or
  `Figure: [caption needed]`. Layout-only tables do not.
- Pandoc's own caption handling is turned off (`markdown-table_captions` and
  `-implicit_figures`). Otherwise a caption can silently attach to the previous
  table, and image alt text can become a second caption.
- Our Lua filter pairs captions strictly by position.
- Body text that really starts with `Table:` or `Figure:` is escaped.

### Headings and appendices

- `#` to `######` map to the main heading styles. Numbers never appear.
- **Every** level-1 appendix section carries a marker. `# Setup {appendix=A}` is
  section `A1`; the next one is `A2`. Subheadings inherit it.
- An unmarked `#` after an appendix section is an error, so a forgotten marker
  cannot silently start a new chapter.
- The appendix title above `A1` needs its own syntax (open question 1).
- The letter and heading level must both exist in the template; some appendices
  support fewer levels.

### Tables

- Merged cells are split and their content repeated. A review comment goes
  above the caption: `<!-- review: 3 merged cells were split; check repeated
  values -->`. Merges are not restored.
- Tables always use pipe format. Line and paragraph breaks in a cell become
  `<br>`, which import turns back into line breaks.
- Lists in cells become separate lines and are reported.

## 4. Caption Numbering

| Location | Result |
| --- | --- |
| Main body, chapter 3 | `Table 3-1  Parts list` |
| Appendix A, section A1 | `Table A1-1  Parts list` |

- Exactly two spaces follow the number. Tables and figures count separately and
  restart at each chapter and appendix section.
- Candidate fields, to be proven in Milestone 1:

| Part | Main body | Appendix |
| --- | --- | --- |
| Chapter | `STYLEREF 1 \n` | `STYLEREF "<appendix level-1 style>" \n` |
| Counter | `SEQ Table \* ARABIC \s 1` | `SEQ Table \* ARABIC`, plus `\r 1` on the first in each section |

- Export reads the source's list definitions and chooses caption styles and
  counter names that those lists will find. It stops if it cannot.
- Import writes correct initial numbers and rebuilds or clears old list entries
  whose links would be broken.
- Expected: correct immediately after import; possibly F9 twice after moving
  captions in Word. Users choose "Update entire table" when asked.
- Adding, moving, or deleting appendix captions is safest in Markdown, because
  the restart is attached to the first caption in each section.
- A caption before the first numbered heading is an error.

### Cross-references

- Live references to captioned tables and figures keep working in version 1.
  Export gives the target a short ID and the reference a matching marker.
- Other live references become plain text and are reported.
- Typed references such as "see Table 3-1" are listed with line numbers for
  manual checking.

## 5. Front Matter

- The cover and roman-numeral pages are copied, not converted.
- Front matter ends at the last roman-numbered section before the first
  numbered chapter heading. Leading sections without roman numbering, such as
  a cover, are included.
- Page-number fields in footers are checked too, because roman numerals can be
  set there instead of in the section.
- Export shows the boundary and stops if it is unclear or if a comment,
  bookmark, field, or content control crosses it. The user can then name the
  first body heading.
- References from front matter into the body are recreated or reported.

## 6. Comments, Tracked Changes, and Locked Content

- Body tracked changes are accepted before conversion, matching Word's Accept
  All. Unknown change types stop the export.
- Body comments are not carried over in version 1; the count is reported.
- Front matter keeps its comments and tracked changes.
- Nested tables, shapes, charts, and embedded files become locked placeholders.
  Version 1 may move or delete them. Duplicated placeholders are an error.
- If an item cannot be restored safely, export stops and names it.
- Body sections, including landscape pages, use paired start and end markers.

## 7. Architecture

```text
Export
  source.docx
    --> safety check
    --> prepare temporary copy (.NET)
    --> Pandoc + Lua
    --> compare counts
    --> document.md, media/, document.map.json, export-report.md

Import
  document.md
    --> check
    --> Pandoc + Lua
    --> assemble into a copy of the source (.NET)
    --> clean up
    --> validate
    --> output.docx, import-report.md
```

### Prepare (before Pandoc)

Pandoc silently drops shapes and section breaks and misreads template headings
and lists, so the .NET tool works on a temporary copy first:

1. Remove the front matter.
2. Accept tracked changes.
3. Map appendix heading and list styles to forms Pandoc recognizes.
4. Keep captions as ordinary paragraphs.
5. Replace locked items and section breaks with unique tokens.
6. Repair table grids that would lose cells.

Afterward, every table, image, object, note, and section must be accounted for
as exported, locked, or reported. Otherwise export fails.

### Check

A separate command that writes no Word file and reports line numbers for:
unknown or misspelled markers, misplaced or missing captions, leftover review
comments, duplicate or missing placeholders, and invalid appendix levels.

### Assemble

1. Map every Pandoc style to a template style by context. An unmapped style is
   an error; Pandoc's defaults would otherwise fall back to `Normal`.
2. Rebuild lists with the template's own list styles and a new numbering
   instance for each separate list. Discard Pandoc's list definitions.
3. Discard Pandoc's section settings. Restore the originals, with headers and
   footers set explicitly. Only the first body section restarts page numbers.
4. Import images, links, and notes with new, non-conflicting IDs.

### Clean up

Remove old body comments, author entries, notes, images, charts, and embedded
files that nothing kept still uses. Tests search every part of the output for
text that should be gone. Custom XML is kept and reported.

### Reports

Reports are files, not only console messages. Draft mode warns; `-Final` refuses
to write output while placeholders or review comments remain.

## 8. Tools

- .NET 10 (LTS) and the Open XML SDK: one program with `export`, `check`, and
  `import` commands.
- Pandoc 3.13 with pinned checksums, plus Lua filters.
- PowerShell: a thin launcher only. Drop it if the program is enough.
- Python and lxml: building test documents only.
- Develop on macOS; release on Windows. Milestone 0 may change these choices.

## 9. Safety

- Reject damaged, encrypted, signed, or macro-enabled files, and those over
  size limits. Reject ActiveX and OLE links. Chart workbooks and embedded
  Office files are kept as data and never opened.
- Allow `http`, `https`, and `mailto` links. Turn file links into reported text.
  Remove external template links with a notice. Reject other external content.
  Never open a link.
- Exported Markdown, media, and maps leave behind the source's markings. Warn
  at export and add a configurable marking banner. Keep names and full paths
  out of the map.
- Stage beside the output, delete on failure, and replace existing output only
  with `-Force`.
- Real documents, templates, and anything derived from them stay out of the
  public repository.

## 10. Milestones

Each ends with a review before the next begins.

0. **Windows check.** On the work PC, run a small PowerShell script, Pandoc, and
   a trivial unsigned .NET program. Record what is allowed.
1. **Prove captions in Word.** Use the real style and numbering definitions,
   kept private:
   - main chapters, plus appendices A and B with titles, two sections each, and
     level-2 headings;
   - lists built from styles and from fields, matching the real definitions;
   - deliberately wrong starting numbers, so F9 must change them;
   - move, insert before the first, and delete captions, in body and appendix;
   - record the number of F9 presses, prompts, and every result, on Mac and
     Windows.
2. **Thin round trip.** Front matter, headings, paragraphs, one landscape
   section, simple tables, images, and captions.
3. **Everyday content.** Lists, merged cells, multi-paragraph cells, notes,
   live cross-references, tracked changes, cleanup, reports, and `-Final`.
4. **Locked content.** Nested tables, shapes, charts, and embedded files.
5. **Real templates on Windows**, then user documentation.

## 11. Tests

- Compare every caption and list entry against a table of expected values.
- Round trip twice without edits: the Markdown must stop changing.
- An uncaptioned table followed by a captioned one.
- Misspelled markers, forgotten appendix markers, and invalid levels.
- Front-matter text, section settings, headers, and footers are unchanged,
  excluding fields refreshed by F9.
- Every second-cycle case in section 2.
- Every source item is exported, locked, or reported.
- No removed comment, author, or image remains in the output.
- Word opens the output without a repair prompt.

## 12. Definition of Done

- Both templates complete two full cycles on Windows.
- Caption numbers, lists, and live references are correct after the documented
  F9 steps.
- Front matter is preserved, and body text uses template styles.
- Every loss appears in a saved report.

## 13. Roadmap

1. Comments in Markdown, between paired markers directly before the paragraph,
   table, or figure they belong to:

   ```markdown
   <!-- comments:start -->
   <!-- comment author="Reviewer 1" date="2026-12-18": Confirm this quantity. -->
   <!-- comments:end -->
   ```

2. Automatic updating of typed references.
3. Preserving tracked changes.

## Review Evidence

| Finding | Basis |
| --- | --- |
| Pandoc drops a shape without warning and shows no section boundary | Reproduced |
| Template appendix headings are read as list items | Reproduced |
| Captions attach to the wrong table by default; fixed by the setting above | Reproduced |
| Pandoc writes styles the templates lack (`FirstParagraph`, `Compact`) | Reproduced |
| Multi-paragraph cells, nested lists, and tracked row deletions need handling | One reviewer's test |
| F9 order, field switches, list prompts, and section restarts | Not tested in Word |
| Windows restrictions | Not tested |

Estimated confidence in the full round trip is about 70% until Milestone 1
passes in Word.
