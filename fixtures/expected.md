# Expected Results for `sample.md`

This is the acceptance key for the [sample](sample.md). On Mac, both style
profiles reproduced the 15 captions and 10 reference results using synthetic
documents. The remaining layout details and five edits are review targets.
Check the numbers immediately after import and again after updating fields. Numbers use a non-breaking hyphen and are followed by
two spaces.

## Headings

| Heading | Number |
| --- | --- |
| System Overview | 1. |
| Purpose | 1.1 |
| Scope | 1.2 |
| Equipment | 2. |
| Parts and Tools | 2.1 |
| Layout | 2.2 |
| Procedures | 3. |
| Preparation | 3.1 |
| Operation | 3.2 |
| Schedule | 3.3 |
| Supplementary Information | 4. |
| Referenced Documents | 4.1 |
| Definitions | 4.2 |
| Abbreviations | 4.3 |
| Revision Record | 4.4 |
| Test Data | Appendix A title |
| Measured Results | A1. |
| Raw Readings | A1.1 |
| Calibration Records | A2. |
| Site Information | Appendix B title |
| Site Layout | B1. |
| Access Routes | B1.1 |
| Site Contacts | B2. |

Appendix titles appear as `Appendix A – Test Data`. Which headings reach Word's
table of contents depends on the template's contents field.

## List of Tables

| Number | Caption |
| --- | --- |
| Table 2-1 | Parts list |
| Table 2-2 | Tool list |
| Table 2-3 | [caption needed] |
| Table 3-1 | Operating limits |
| Table 3-2 | Handling limits |
| Table 3-3 | Weekly schedule |
| Table A1-1 | Test results |
| Table A1-2 | Raw readings |
| Table A2-1 | Calibration dates |
| Table B2-1 | Contact roles |

## List of Figures

| Number | Caption |
| --- | --- |
| Figure 2-1 | Equipment layout |
| Figure 3-1 | [caption needed] |
| Figure A1-1 | Pressure over time |
| Figure A2-1 | Calibration setup |
| Figure B1-1 | Site plan |

## Cross-references

| Section | Reads |
| --- | --- |
| Parts and Tools | Table 2-1 |
| Layout | Figure 2-1 |
| Schedule | Table 3-1, then Section 3.2, then Section A1.1 |
| Referenced Documents | Section 2.2, then Section A1 |
| Measured Results | Table A1-1, then Table 2-1 |
| Access Routes | Figure B1-1 |

## Other checks

- Word contains one table of contents. Nothing between `toc:start` and `toc:end`
  is imported.
- The referenced-documents, abbreviations, and revision-record tables have no
  caption, are not reported, and use the template's reference-table text style.
  Captioned tables use its ordinary table text styles.
- The abbreviations table has no header row in Word.
- The Filter cell contains two real bullets in the template's table bullet style.
- Section references omit the heading's trailing period.
- The escaped `Table:` sentence is body text.
- The second numbered list starts at 1.
- The `<br>` cell has two lines.
- The handling-limits table has a full-width `SAMPLE MARKING` row at the top and
  bottom.
- Calibration Records starts on a new page, from the manual page break.
- Only the weekly schedule is on a landscape page. Page numbering continues.
- Image descriptions become alt text, not captions.
- Each appendix starts a new section, with pages numbered A1, A2 and B1, B2.

## Warnings

Draft mode reports these and writes the file. `-Final` refuses to write it.

1. One table caption is still needed (Layout).
2. One figure caption is still needed (Operation).
3. One split-cell review comment remains (Operation).

## Edits

Apply each edit to a fresh copy of `sample.md`.

| Edit | Expected change |
| --- | --- |
| Move the Tool list, with its caption, above the Parts list | Tool list is Table 2-1; Parts list is Table 2-2; both references to the Parts list read Table 2-2 |
| Delete the Test results table, its caption, and the sentence that refers to it | Raw readings is Table A1-1; Table A2-1 does not change |
| Add a captioned table directly below the Calibration Records heading | New table is Table A2-1; Calibration dates is Table A2-2 |
| Add `# Spare Parts {appendix=A}` with a captioned table before the Appendix B title | Heading is A3.; table is Table A3-1; Appendix B does not change |
| Move the whole Procedures chapter above Equipment | Procedures tables are 2-1 to 2-3; Equipment tables are 3-1 to 3-3; table, figure, and section references follow |

## Not covered

Locked placeholders require their own source snapshot. Use the
[locked-object checks](../src/RoundTrip/README.md#locked-objects) for those cases.
For Word review steps and known limitations, see the [fixture guide](README.md).
