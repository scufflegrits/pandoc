# RoundTrip Markdown authoring reference

Use the status beside each feature to decide what you can write today.
**Supported** means the current single-file converter handles the example.
**Planned** describes a future feature. **Under consideration** means the
syntax or scope still needs a decision. Use UTF-8 throughout.

For the agreed future syntax, see the [formatting standard](markdown-formatting-standard.md)
and [installation example](../fixtures/markdown-authoring/README.md).
The planned `<!-- landscape:start -->` and `<!-- landscape:end -->`
comments are currently rejected. Keep the existing section syntax below.

## Single-file projects · Supported

Edit `body.md` in a Word export folder. Keep the snapshot, hash and media
together. See the [working sample](../fixtures/sample.md) and
[converter guide](../src/RoundTrip/README.md) for the complete workflow.

### Headings, tables, figures and references

Use one `#` for a chapter and add one per level. Leave numbers to Word.
Place a table caption above the table and a figure caption below the image.
Give referenced captions distinct IDs. Write the reference type as the link
text. For section links, use the heading target from the exported contents.

```markdown
# Equipment

## Layout

See [Table](#tbl-parts) and [Figure](#fig-layout).

Table: Parts list {#tbl-parts}

| Part | Quantity |
| ---- | -------- |
| Pump | 1        |

![Pump and tank](media/layout.png)

Figure: Equipment layout {#fig-layout}

Return to [Section](#layout).
```

### Appendices

In the single-file format, use `# Test Data {appendix-title=A}` followed
by `# Results {appendix=A}`. Use only letters supported by the template.

### Repeated section titles

Keep each exported ID with its section when moving it. In a single file,
put the ID and appendix marker together inside the same braces.

```markdown
# Test Data {appendix-title=A}

# Results {#inlet appendix=A}

Inspect the inlet.

# Results {#outlet appendix=A}

Inspect the outlet.
```

Use `[Section](#inlet)` and `[Section](#outlet)` to point to different
instructions. A link to `#results` is ambiguous here. A unique explicit
ID takes precedence over a title-derived link. For ordinary headings
and split files, keep the simpler form `# Results {#inlet}`. The split
outline supplies appendix membership. Pick distinct IDs of at most 37
ASCII letters, digits and hyphens when adding sections. Word treats IDs
that differ only by case or hyphen versus underscore as the same target.

### Layout and preserved content

Use `<!-- page-break -->` on a line by itself for a page break. For the
supported landscape section, put `<!-- section:start orientation=landscape -->`
before the content and `<!-- section:end -->` after it.

The generated list between `<!-- toc:start -->` and `<!-- toc:end -->`
helps readers navigate Markdown. Word uses its own contents field.
Import skips the whole block, so it can also hold a List of Tables and
List of Figures. See [contents and lists](markdown-formatting-standard.md#contents-and-lists).
Keep exported locked markers intact and with their source project.

## Modular projects · Preview and assembly supported

Use [outline](../src/RoundTrip/README.md#outline-preview) to inspect the
order, numbering and declared settings. Use [flatten](../src/RoundTrip/README.md#assemble-a-markdown-body)
to write the body without the settings. [Check](../src/RoundTrip/README.md#check-a-modular-project)
validates internal links and simple inline image paths across modules.
[Modular Word import](../src/RoundTrip/README.md#import-a-modular-handbook)
supports the synthetic Handbook subset, including simple bullets, decimal
steps, `**bold**` and `*italic*`. Preserve standalone locked markers exactly. Use [split export](../src/RoundTrip/README.md#export-a-modular-handbook) for a modular project. A [local logo](../src/RoundTrip/README.md#replace-the-corporate-logo) requires a named picture slot.

Put document settings in the YAML header of `document.md`. The example
uses a relative logo path. Omit that setting to keep the source logo.

```markdown
---
format_version: 1
mode: restructure
template: "handbook"
title: "Pump Handbook"
document_number: "DEMO-001"
cage_code: "00123"
revision: "01"
marking: "EXAMPLE ONLY"
corporate_logo: "media/company-logo.png"
---

# Chapters

- [Installation](chapters/installation.md)
  - [Verification](chapters/verification.md)

# Appendices

- [Test Data](appendices/test-data.md)

# Excluded

- [Legacy setup](chapters/legacy.md)
```

The optional `cage_code` is text. Quote it to keep leading zeros. The example
uses a dummy value. Omit the key to keep the source value. See the
[cover rules](../src/RoundTrip/README.md#import-a-modular-handbook).

For a styled cover, `marking` is the default. Use `header_marking`,
`footer_marking`, `cover_header_marking` and `cover_footer_marking` only
where the source has matching locations. See [independent page markings](architecture/template-profiles.md#independent-page-markings)
before changing a default or override.

Each file starts with one H1 such as `# Verification {#verification}`.
The outline controls order. Indent by two spaces to nest a file. The
file supplies its title. Link to it with `[Section](#verification)`.
Resolve images relative to their Markdown file. The first appendix gets
letter A and its first local H2 becomes A1. Excluded files stay on disk.

Use `normalize` to preserve identity and structure or `restructure` for
intentional edits. [Source comparison](../src/RoundTrip/README.md#compare-a-project-with-its-source)
uses the saved inventory for omitted settings. An explicit blank marking
blocks final validation. With [mapped cover values](../src/RoundTrip/README.md#mapped-cover-values),
set each value once in YAML. The same revision can populate a tagged cover
control, header, custom property and footer field. See [document settings](modular-markdown.md#document-settings)
for additional cover fields and [outline rules](modular-markdown.md#outline-and-file-rules)
for validation.

## Semantic formatting

**Planned after 1.0.**

The [Lua export proposal](architecture/lua-export-filters.md) explores
how a Word paragraph style could become one of these labeled blocks.

Use an ordinary paragraph starting with the emoji and bold label. Put a
colon inside the bold, directly after the word. Leave a blank line before
and after the paragraph. The built-in VS Code preview displays
triple-colon fences literally, so omit them. The text label keeps the
meaning clear in grayscale and when the font lacks an emoji.

```markdown
⚠️ **Warning:** Disconnect power before removing the cover.

🟠 **Caution:** Changing this setting restarts the application.

📝 **Note:** This step applies only to physical servers.

💡 **Tip:** Save the configuration before continuing.
```

The planned Word mapping uses the paired icon and label at the start
of a paragraph. Flag mismatched pairs at the source line. An emoji in
ordinary prose carries no style instruction. Keep the icon exactly once
when exporting back to Markdown.

For technical instructions, put the labeled line before the literal text.
The proposed pairings are 💻 **Command**, 📄 **Code**, 🖥️ **Screen output**
and ⌨️ **User input**. Omit the colon because these
labels stand on their own line. Keep the label outside the code fence in Markdown
and outside the copyable code in Word.

Reserve these eight icons for their labels. See the
[emoji rules](markdown-formatting-standard.md#emoji) for other uses.

````markdown
💻 **Command**

```powershell
Get-Service -Name Spooler
```
````

## Creation and extensions

| Status | Authoring choice |
| --- | --- |
| Planned after 1.0 | Use [create mode](create-mode.md) for an approved template, required metadata, generated lists and authored revision history without an original document. |
| Planned after 1.0 | Keep short properties in YAML and longer revision entries in a Markdown table. Start with proportional image sizing. |
| Under consideration | Explicit image widths, table column widths, odd-page starts and additional profile-specific styles. |
| Under consideration | [Optional prerequisites](document-quality.md#optional-section-prerequisites) visible in Markdown and omitted from Word. |

Document new template extensions here with their supported profiles, examples
and expected Word output before treating them as portable authoring syntax.
