# Error Files

Run `python3 checks/check_errors.py private/demo/full` with the Debug build
and a [fresh sample export](../README.md). The harness reads this table and
compares the first diagnostic line and exit status for every numbered file.
It does not verify the message text or call import.

Each file has one mistake. The `check` command must report it at the line shown,
and import must write no Word file. Wording may change; the line and meaning must
not.

| File | Line | Expected error |
| --- | --- | --- |
| `01-misspelled-caption.md` | 3 | Looks like a misspelled `Table:` caption |
| `02-caption-without-table.md` | 3 | Caption has no table directly below it |
| `03-table-without-caption.md` | 5 | Table has no caption, placeholder, or `no caption` marker |
| `04-two-captions.md` | 3 | Caption has no table directly below it |
| `05-figure-caption-above.md` | 3 | Figure caption must be directly below its image |
| `06-comment-after-caption.md` | 5 | Comment must be above the caption, not below it |
| `07-no-caption-conflict.md` | 3 | Table has both a caption and a `no caption` marker |
| `08-typed-number.md` | 3 | Caption must not include a typed number |
| `09-caption-before-chapter.md` | 1 | Caption appears before the first chapter heading |
| `10-forgotten-appendix-marker.md` | 11 | Level-1 heading after an appendix has no `appendix` marker |
| `11-misspelled-appendix-marker.md` | 7 | Unknown heading attribute `apendix` |
| `12-unclosed-appendix-marker.md` | 7 | Heading marker is missing its closing brace |
| `13-appendix-letter-mismatch.md` | 7 | Section is marked B but is under the Appendix A title |
| `14-appendix-without-title.md` | 5 | Appendix A section has no appendix title above it |
| `15-unknown-appendix-letter.md` | 5 | Template has no styles for Appendix Z |
| `16-duplicate-id.md` | 9 | ID `tbl-parts` is already used |
| `17-broken-reference.md` | 3 | Reference target `tbl-missing` does not exist |
| `18-reference-type-mismatch.md` | 3 | Reference says Figure but the target is a table |
| `19-unclosed-section.md` | 3 | Section marker has no matching `section:end` |
| `20-unclosed-toc.md` | 1 | Contents marker has no matching `toc:end` |
| `21-caption-punctuation.md` | 3 | Caption must not end with a period or comma |
| `22-broken-section-reference.md` | 3 | Reference target `layuot` does not exist |
