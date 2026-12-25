# Installation procedure acceptance checks

These are independent expectations for a future build from Markdown. The
MD numbers identify tests, not linter codes. A fixture check only verifies
the inputs. Use the [capability record](README.md#current-capabilities)
to see what has actually run.

## Positive case

Start with the [procedure](software-installation-procedure.md), its three
local images and the [revision record](revision-history.md). Supply an
approved synthetic installation-guide template when creation is implemented.
Use a fresh output directory. Never use a Word export as the expected result.

| ID | Pass condition |
| --- | --- |
| MD001 | The cover reads Northstar Relay Installation Procedure, SIP-0001, revision A, 2026-12-24, CAGE 00123. The date uses the profile's display format. |
| MD002 | The synthetic Northstar logo occupies the cover logo slot, preserves its proportions and stays out of the figure list. |
| MD003 | The cover marking is SAMPLE, the running header is SAMPLE and the running footer is PUBLIC. Document number and revision agree with the cover everywhere. Required wording and positioning match the profile. |
| MD004 | Only the hardware region is landscape. Its caption and all six table columns fit within the corporate margins. |
| MD005 | Portrait resumes before the installation chapter. The running matter and page numbering continue across both section boundaries. |
| MD006 | Exactly one authored page break precedes Verification. Preserve it on export and flag it for optional review. Exclude automatic pagination. |
| MD007 | Only “Confirm the maintenance window.” has yellow highlighting. Preserve bold, italic, combined emphasis, strikethrough, underline, code, superscript and subscript. |
| MD008 | Lint identifies the highlighted phrase and the red phrase as separate possible corrections. Neither blocks conversion. Approved style colors produce no author-color warning. |
| MD009 | “Replace the temporary site code.” retains RGB FF0000. The help link still targets the example URL. |
| MD010 | Two standalone screen images have live Caption - Figure captions below them, in installation then configuration order. Neither image is inside a table. |
| MD011 | Two body tables have live Caption - Table captions above them, hardware then service checks. Borders, header rules, alignment and cell styles follow the profile. No merged or nested cells. |
| MD012 | Refresh in desktop Word. The TOC includes the body and appendix headings. The table and figure lists each contain the two corresponding captions and correct pages. Place all three lists per template. |
| MD013 | Four caption references and one section reference resolve to their intended objects. Renumber after moving a chapter and verify the links again. |
| MD014 | Export the saved result to a fresh folder. Preserve the intended body, references, images, formatting, list nesting, code and unprefixed directives. Ignore Word-generated bookmark names and line wrapping. |
| MD015 | No new empty cell paragraphs, blank pages, duplicate captions or visible HTML comments appear. Compare the two body tables cell by cell. |
| MD016 | The profile places the revision record once, with one authored entry. Appendices follow the body. Appendix A contains the recovery checklist. |
| MD017 | Each notice keeps its single emoji, bold label and meaning in both formats. The command label stays outside the copyable PowerShell block. |
| MD018 | A second build from unchanged inputs preserves the same content, layout and working destinations. Record Word version, profile and any differences. |

## Negative cases

Run each file as a body fragment with otherwise valid inputs. A future
validator should identify the offending line before generation.

| ID | Case | Expected result |
| --- | --- | --- |
| MD101 | [Unmatched landscape](invalid/unmatched-landscape.md) | Report the opening directive with no closing marker. |
| MD102 | [Nested landscape](invalid/nested-landscape.md) | Reject the second opening directive. |
| MD103 | [Unsupported HTML](invalid/unsupported-html.md) | Reject the unapproved style property. Preserve source text for correction. |
| MD104 | [Invalid directive](invalid/invalid-directive.md) | Flag the misspelled action in the reserved landscape family. Ignore unrelated comments. |
