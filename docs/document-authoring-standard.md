# Authoring maintainable Word documents

**Team standard for new and revised documents.** This is the agreed target.
The [current linter](../src/RoundTrip/Lint/README.md) implements part of it.
Use the [preparation guide](document-preparation.md) to review existing files.

Preserve the author's intended content. Apply the corporate presentation
standard. Keep the structure maintainable in Markdown. Sample content in a
template illustrates possibilities. It creates no exception to these rules.

## Organize the document

Choose body chapters and their order for the reader. Purpose, Scope,
References and Acronyms are optional unless the particular deliverable
requires them. Follow the [corporate requirements](corporate-template-requirements.md)
for front matter, generated lists, appendices and page layout.

Use heading styles in order and let Word number the headings. Put process
steps in a numbered table with a heading row. Use **Step** for the first
column and **Procedure** for the second. See the
[step table format](markdown-formatting-standard.md#step-tables).

Keep commands copyable. Give warnings and notes a text label as well as
an icon. Follow the [emoji rules](markdown-formatting-standard.md#emoji).
Keep intentional emphasis, code and reference links through conversion.
Review tracked changes before accepting them. Resolve comments on the
source or keep the original for its review history.

## Write tables the team can edit

Use one header row and consistent columns. Keep a multi-page procedure
in one table and repeat its header through Word. Use landscape for a wide
table. Do not split a table for a page boundary. Use short paragraphs,
lists and working references in cells where the converter supports them.

| Source feature | Author correction before conversion |
| --- | --- |
| Table inside a cell | Move it into the body, give it a caption and insert a cross-reference in the original cell. |
| Merged cells, including marking bands | Redesign as a rectangular table. Preserve all required markings. Ask CM/DM for an approved placement if needed. |
| Image in a cell | Move it into the body as a figure. Add a meaningful caption and refer to it from the step. |
| Text box in a cell or over a figure | Put the explanation in ordinary text or use a labeled source illustration. Preserve the intended meaning and reading order. |
| Other complex embedded content | Ask the author for an editable representation and check that nothing was lost. |

These are source corrections even when a template includes similar examples.
Existing exports may contain locked placeholders or expanded merged cells.
Keep their original files and markers intact. Current converter behavior
does not establish an authoring exception.

## Caption and reference conventions

Give every table and figure a caption, including step tables. The revision
history is exempt because the template places it as front matter.

Use **Caption - Table** above a table and **Caption - Figure** below a
standalone figure. Include the correct label, live chapter and sequence
fields and a descriptive title. Keep captions adjacent. Use Word
cross-references instead of typing a number. Review each generated
`[caption needed]` before publication. Repair broken targets by identifying
the intended destination. Never guess based on a nearby number.

## Decide who makes the change

| Responsibility | Examples |
| --- | --- |
| Automatic preparation on a copy | Apply a recognized caption style, refresh numbering or join a verified continuation table. Stop when preservation is uncertain. |
| Author | Resolve unsupported structures, supply missing titles, confirm reference destinations and review highlighted text, unexpected colors and manual breaks. |
| CM/DM | Correct conflicting template wording, styles, required layout or unclear marking rules. |

Review warnings should identify the section, table or figure, row and cell
when applicable, quote the relevant text locally and explain the correction.
Use a verified page number when available. Never present inferred numbers as
verified. Highlighting, non-black author text and manual page breaks alone
should allow conversion. Preserve them until the author decides otherwise.
