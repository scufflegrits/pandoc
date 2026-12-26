# Installation procedure acceptance checks

These are independent expectations for a future build from Markdown. The
MD numbers identify tests, not linter codes. A fixture check only verifies
the inputs. Use the [capability record](README.md#current-capabilities)
to see what has actually run.

## Positive case

Start with the [procedure](software-installation-procedure-r1.0.3.md), its five
local images and the [revision record](revision-history.md). Supply an
approved synthetic installation-guide template when creation is implemented.
Use a fresh output directory. Never use a Word export as the expected result.

| ID | Pass condition |
| --- | --- |
| MD001 | The cover reads Northstar Relay Installation Procedure, SIP-0001, revision A, 2026-12-24, CAGE 00123. The date uses the profile's display format. |
| MD002 | The synthetic Northstar logo occupies the cover logo slot, preserves its proportions and stays out of the figure list. |
| MD003 | The cover and running header markings are SAMPLE from the default and the running footer is PUBLIC. Document number and revision agree with the cover everywhere. Required wording and positioning match the profile. |
| MD004 | Only the hardware region is landscape. Its caption and all six table columns fit within the corporate margins. |
| MD005 | Portrait resumes before the installation chapter. The running matter and page numbering continue across both section boundaries. |
| MD006 | Exactly one authored page break precedes Verification. Preserve it on export and flag it for optional review. Exclude automatic pagination. |
| MD007 | Only “Confirm the maintenance window.” has yellow highlighting. Preserve bold, italic, strikethrough, code, superscript and subscript. |
| MD008 | Lint identifies the highlighted phrase and the red phrase as separate possible corrections. Neither blocks conversion. Approved style colors produce no author-color warning. |
| MD009 | “Replace the temporary site code.” retains RGB FF0000. The help link still targets the example URL. |
| MD010 | Four standalone screen images have live Caption - Figure captions below them, in the order installation, configuration, sensor check and restore. No image is inside a table. |
| MD011 | Nine body tables have live Caption - Table captions above them, in the order of the Markdown List of Tables. Six are step tables with Step and Procedure headings. The others are the hardware, service check and recovery record tables. Borders, header rules, alignment and cell styles follow the profile. No merged or nested cells. |
| MD012 | Refresh in desktop Word. The TOC includes the body and appendix headings. The table list contains nine captions and the figure list contains four, with correct pages. Place all three lists per template. Each appears once and nothing between the Markdown contents markers reaches Word. |
| MD013 | Seven caption references and one section reference resolve to their intended objects. Each shows its live number followed by a colon and the target title. Renumber after moving a chapter and verify the links again. |
| MD014 | Export the saved result to a fresh folder. Preserve the intended body, references, images, formatting, step numbers, cell bullets, code and unprefixed directives. Ignore Word-generated bookmark names and line wrapping. |
| MD015 | No new empty cell paragraphs, blank pages, duplicate captions or visible HTML comments appear. Compare the nine body tables cell by cell. |
| MD016 | The profile places the revision record once, with one authored entry. Appendices follow the body. Appendix A contains the recovery checklist and recovery results. |
| MD017 | Each notice keeps its single emoji, bold label with a colon and meaning without visible triple colons. The command label stays outside the copyable PowerShell block. |
| MD018 | A second build from unchanged inputs preserves the same content, layout and working destinations. Record Word version, profile and any differences. |
| MD019 | The items to have ready form a Word bulleted list. The three profile choices form a Word numbered list starting at 1. Neither uses typed characters. |
| MD020 | The time estimate has one live Word footnote with its text at the bottom of that page. |
| MD021 | The 20-step sensor check stays one table with one caption and continuous step numbers. Its header row repeats if the table crosses a page. Its figure follows the table, and step 7 refers to it by live number. |
| MD022 | The recovery results section is numbered A2. Its figure and table captions use appendix numbering, appear in their lists and are reached by their references. |
| MD023 | The Draft status puts one DRAFT watermark behind the text on every page, including the cover, landscape region and appendix. Text and images stay readable. Changing the status to Final and rebuilding removes it. |

In VS Code, confirm that the contents and both lists appear before the first
chapter and that their links reach the right section. Confirm that the package
table has four numbered steps, the configuration table has five and the extended sensor check has 20. The caution precedes the installation choice. The site-code note
precedes configuration and the red correction appears before Save.

## Negative cases

Run each file as a body fragment with otherwise valid inputs. A future
validator should identify the offending line before generation.

| ID | Case | Expected result |
| --- | --- | --- |
| MD101 | [Unmatched landscape](invalid/unmatched-landscape.md) | Report the opening directive with no closing marker. |
| MD102 | [Nested landscape](invalid/nested-landscape.md) | Reject the second opening directive. |
| MD103 | [Unsupported HTML](invalid/unsupported-html.md) | Reject the unapproved style property. Preserve source text for correction. |
| MD104 | [Invalid directive](invalid/invalid-directive.md) | Flag the misspelled action in the reserved landscape family. Ignore unrelated comments. |
