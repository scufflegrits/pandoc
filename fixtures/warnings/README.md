# Warning Files

The `check` command must report a warning at each line shown. Import still writes
the Word file in draft mode. `-Final` refuses.

The portion marks `(PUBLIC)` and `(SAMPLE)` are invented. The real list of marks is
configurable. The checker only finds text with no mark; a person decides what the
mark should be.

| File | Lines | Expected warning |
| --- | --- | --- |
| `01-incomplete-portion-marking.md` | 1, 5, 11 | Portion marks are used, but this text has none |
| `02-leftover-instruction.md` | 3 | Highlighted text may be a leftover instruction |
| `03-empty-standard-section.md` | 3 | Standard section is empty; complete it or enter `Not Applicable` |
