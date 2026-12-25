# Markdown formatting standard

This is the target for Markdown-first authoring. See the
[current syntax reference](markdown-specification.md) before editing an
existing export. The [installation procedure](../fixtures/markdown-authoring/software-installation-procedure.md)
is a proposed source document and a regression fixture.

Use the [built-in VS Code preview](../fixtures/markdown-authoring/README.md#preview-in-vs-code)
as the default reading view on macOS and Windows. Keep instructions readable
without extensions. Use source view to inspect directives and Windows desktop
Word to verify the generated document.

## Structure and metadata

Use UTF-8. Use the existing snake_case frontmatter keys from the
[create-mode proposal](create-mode.md). Quote identifiers, revisions,
dates and CAGE codes to preserve leading zeros. Use `marking` as the
default and mapped overrides for independent locations. Use local relative
paths for the corporate logo, figures and revision history. Keep generated
list settings in YAML. Word supplies the lists, numbering and page layout.
A generated Markdown TOC preview uses the existing `toc:start` and
`toc:end` markers. Do not type page numbers into lists.

Use one H1 per chapter. Nest headings one level at a time. Use ordered
steps and indented sublists. Write rectangular pipe tables. Give captions
stable IDs, attach images as standalone paragraphs and link with
`[Table](#tbl-hardware)`, `[Figure](#fig-install)` or
`[Section](#verification)`. Use the
[existing appendix markers](markdown-specification.md#appendices) for
a single file. A modular outline supplies appendix membership instead.

## Layout directives

| Own-line comment | Intended Word result | Current state |
| --- | --- | --- |
| `<!-- page-break -->` | One explicit manual page break | Supported in the single-file workflow |
| `<!-- landscape:start -->` | Begin a landscape region | Planned |
| `<!-- landscape:end -->` | End the region and restore portrait | Planned |

Use lowercase, descriptive directives without an application prefix. Leave
a blank line around each directive. Keep a table and its caption inside
the same region. A region can span multiple pages. Require matched pairs,
reject nesting and report the offending source line. Treat comment examples
inside code as literal text. Flag unknown actions in reserved families.
Ordinary author comments should be omitted from Word. Current import can
reject them. Never strip existing application-managed markers blindly.

For an existing export, keep `<!-- section:start orientation=landscape -->`
and `<!-- section:end -->` until the shorter syntax is implemented. Keep
current page-break and TOC markers. The new standard does not migrate files.

On Word export preserve explicit manual page breaks, including those an
author might choose to remove. Exclude automatic page flow and style-driven
chapter starts. Flag unexplained section changes separately. Preserve
headers, footers, markings and page numbering through landscape regions.

## Inline conventions

Prefer Markdown. Use a small HTML subset only for the formatting below.
This is a proposed allowlist. The current importer may reject or lose
formatting. See the [measured results](../fixtures/markdown-authoring/README.md#current-capabilities).

| Intent | Example |
| --- | --- |
| Bold, italic, both | `**Save**`, `*previous*`, `***Local installation***` |
| Strikethrough | `~~Express~~` |
| Inline command or path | `` `Get-Content` `` |
| Link | `[Training help](https://example.com/relay)` |
| Underline | `<u>Next</u>` |
| Superscript and subscript | `m<sup>2</sup>`, `CO<sub>2</sub>` |
| Yellow highlight | `<mark>Confirm the maintenance window.</mark>` |
| Author-applied color | `<span style="color:#FF0000">Check site.</span>` |

Allow only a six-digit RGB color declaration on a span. Use no attributes
on the other proposed inline elements. Reject arbitrary CSS and active HTML.
Preserve the existing supported `<br>` convention for line breaks in table
cells. Use fenced code blocks for commands and output. Use the
[semantic notice examples](markdown-specification.md#semantic-formatting)
for labeled warning, caution, note, tip and technical blocks. Keep the emoji
and text label in Word and outside the copyable command.

## Review without changing meaning

Report highlighting, unexpected non-black text and explicit page breaks as
possible corrections. Preserve the author's choices until reviewed. Inventory
colors from styles and direct formatting. Exempt approved template colors
such as mapped hyperlink and heading styles from warnings. A direct override
or unexpected pasted color still needs review. Unsupported colors or effects
need an explicit finding if they cannot be preserved.
