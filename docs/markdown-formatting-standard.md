# Markdown formatting standard

This is the target for Markdown-first authoring. See the
[current syntax reference](markdown-specification.md) before editing an
existing export. The [installation procedure](../fixtures/markdown-authoring/software-installation-procedure-r1.0.3.md)
is a proposed source document and a regression fixture.

Use the [built-in VS Code preview](../fixtures/markdown-authoring/README.md#preview-in-vs-code)
as the default reading view on macOS and Windows. Keep instructions readable
without extensions. Use source view to inspect directives and Windows desktop
Word to verify the generated document.

## Structure and metadata

Use UTF-8. Use the existing snake_case frontmatter keys from the
[create-mode proposal](create-mode.md). Quote identifiers, revisions,
dates and CAGE codes to preserve leading zeros. `marking` applies to every
mapped location. Add `header_marking`, `footer_marking`, `cover_header_marking`
or `cover_footer_marking` only where that location differs. An override wins
for its own location. Use local relative paths for the corporate logo,
figures and revision history. Resolve each path from the folder of the
Markdown file that contains it. The template places the revision history as
a front matter table.

Set `status: "Draft"` to print DRAFT behind the text on every page. Other
status text adds no watermark. This is [planned](create-mode.md#draft-watermark),
along with an option to mark a single review copy.

Keep generated list settings in YAML. Word supplies the lists, numbering and page layout.
See [contents and lists](#contents-and-lists) for the Markdown preview.

Use one H1 per chapter. Nest headings one level at a time. Put procedure
steps in a [step table](#step-tables). Write rectangular pipe tables with
single spaces and no padding to align columns. Attach images as standalone
paragraphs. Add a [caption](#captions) to every table and figure. Name the
target of every [reference](#references). Link with
`[Table](#tbl-hardware)`, `[Figure](#fig-install)` or
`[Section](#verification)`. Use the
[existing appendix markers](markdown-specification.md#appendices) for
a single file. A modular outline supplies appendix membership instead.

### Contents and lists

Put the contents, List of Tables and List of Figures between one pair of
existing markers, directly after the metadata. Import skips everything
between them, so Word shows only its own lists. There are no separate
markers for tables or figures.

```markdown
<!-- toc:start -->

**Contents**

- [Installation](#installation)
  - [Select the package](#select-the-package)

**List of Tables**

- [Package installation steps](#select-the-package)

**List of Figures**

- [Installation options](#select-the-package)

<!-- toc:end -->
```

Use bold labels instead of headings inside the block. Do not type page
numbers. Link each table or figure to the section containing it, because
the VS Code preview has no link target for a caption. Omit an explicit
heading ID that repeats the title, because it changes the preview's target.

Update the lists when a heading or caption changes. Word export regenerates
the contents only. Restore the other two lists afterward. The `generate`
settings request Word's own lists in the proposed create mode.

### Captions

Put a table caption directly above its table and a figure caption directly
below its image. Leave a blank line between them.

```markdown
Table: Hardware requirements {#tbl-hardware}

| Site | Memory |
| --- | --- |
| A | 8 GB |

![Setup with Local installation selected](images/installation-screen.png)

Figure: Installation options {#fig-install}
```

Word supplies the number. Do not type one or end the title with a period
or comma. The ID is needed only when the text links to the caption.
Every authored table and figure needs a caption, including step tables.
The separate revision history is exempt because the template places it as
front matter. Keep `<!-- no caption -->` markers in existing exports.

### References

Follow each reference with a colon and the exact title of its target. A bare
"Figure" does not tell a preview reader which figure to look for.

```markdown
Choose **Local installation** as shown in [Figure](#fig-install): Installation options.
```

The preview shows "Figure: Installation options". Word adds the live number,
as in "Figure 2-1: Installation options". Keep the title outside the brackets,
because import replaces the link text with the number. The title is ordinary
text, so update it when the caption or heading changes.

Table and figure links do not move the built-in VS Code preview, because it
creates link targets only for headings. Scroll or search for the title
instead. Section links work. RoundTrip could add hidden targets for captions
during export, but this is not planned. It currently rejects HTML anchors
such as `<a id="fig-install"></a>`.

### Step tables

Number process steps in a table with the headings Step and Procedure.
Restart at 1 in each table. Use `<br>- ` for substeps inside a cell. They
appear as lines starting with a hyphen in the VS Code preview. In Word they
currently do the same when the cell opens with a sentence. Import creates
real bullets only when the cell itself starts with `- `.

```markdown
Table: Package installation steps

| Step | Procedure |
| --- | --- |
| 1 | Open the training package. |
| 2 | Collect the files.<br>- Use the approved package.<br>- Keep the previous package. |
```

Keep fenced commands and images outside the table and refer to them from
the step. Put a command directly below the table, before any figure. Step numbers are typed text, so check them after moving a step.

Keep a long procedure in one table. Word repeats the header row on each
page. When a figure belongs to a step in the middle, refer to it from that
step and place it directly after the table.

### Lists and footnotes

Use a bulleted list for items without an order, such as materials to have
ready. Use a numbered list outside a table only to rank choices. Put actions
in a [step table](#step-tables). Leave a blank line before the list.

```markdown
Use the first profile that applies.

1. The profile named on the training worksheet
2. The profile that matches the sensor interface
```

Use a footnote for a detail that would interrupt the sentence. Put its text
directly below the paragraph. Word export replaces the name with a number
and moves the text to the end of the file. The built-in VS Code preview
shows the markers as typed.

```markdown
Allow 20 minutes.[^duration]

[^duration]: This time excludes replacing a faulty sensor.
```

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
| Bold and italic | `**Save**`, `*previous*` |
| Strikethrough | `~~Express~~` |
| Inline command or path | `` `Get-Content` `` |
| Link | `[Training help](https://example.com/relay)` |
| Underline, only from a converted document | `<u>Existing text</u>` |
| Superscript and subscript | `m<sup>2</sup>`, `CO<sub>2</sub>` |
| Yellow highlight | `<mark>Confirm the maintenance window.</mark>` |
| Author-applied color | `<span style="color:#FF0000">Check site.</span>` |

Use bold for buttons, menus and other interface labels. Do not add new
underlines, because readers mistake them for links. Avoid combining bold
and italic. Preserve both when a converted document already has them.

Allow only a six-digit RGB color declaration on a span. Use no attributes
on the other proposed inline elements. Reject arbitrary CSS and active HTML.
Preserve the existing supported `<br>` convention for line breaks in table
cells. Use fenced code blocks for commands and output. Use the
[semantic notice examples](markdown-specification.md#semantic-formatting)
for labeled warning, caution, note, tip and technical blocks. Keep the emoji
and text label in Word and outside the copyable command.

## Emoji

Emoji are optional outside notices and command labels. Always include text
that carries the meaning. Never rely on an emoji or its color alone. Use at
most one in a heading or status line. Keep one meaning per emoji throughout
a document. Paste the emoji itself instead of a shortcode such as `:warning:`.

The [semantic formatting](markdown-specification.md#semantic-formatting)
icons are reserved for their labels. For status text, prefer this short list.

| Emoji | Meaning |
| --- | --- |
| ✅ | Complete |
| ❌ | Failed |
| 🚧 | In progress |
| ⏸️ | Paused |
| ⛔ | Blocked |

## Review without changing meaning

Report highlighting, unexpected non-black text and explicit page breaks as
possible corrections. Preserve the author's choices until reviewed. Inventory
colors from styles and direct formatting. Exempt approved template colors
such as mapped hyperlink and heading styles from warnings. A direct override
or unexpected pasted color still needs review. Unsupported colors or effects
need an explicit finding if they cannot be preserved.
