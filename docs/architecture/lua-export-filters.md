# Lua Export Filters — Architectural Proposal

- **Status** — Proposed
- **Target** — After Release 1.0 acceptance
- **First application** — Semantic formatting and emojis
- **Implementation priority** — To be determined

[Architecture index](README.md) · [Current conversion flow](../../src/RoundTrip/README.md#how-roundtrip-builds-a-word-document) · [Roadmap](../roadmap.md#future-releases)

## When to use style mapping, Lua, or C#

RoundTrip uses Lua when rebuilding Word from Markdown. Word-to-Markdown
export currently runs without Lua. Use the question in the first column
to decide where a new export rule belongs.

| Question | Use | Examples |
|---|---|---|
| What does this template call an existing document role? | Style mapping | Recognize custom headings, appendix titles and captions. |
| How should content that Pandoc can see appear in Markdown? | Lua export filter (proposed) | Turn warnings into ⚠️ callouts, normalize inconsistent lists or remove redundant formatting. |
| What must survive the return to Word? | C# and Open XML | Preserve bookmarks and section breaks, extract cover metadata, rebuild cross-references and validate the result. |

Start with [template profiles](template-profiles.md) for conventions a
maintainer should be able to change without rebuilding RoundTrip.
[Phase 5B](../phase-5b.md#style-rename-test) tests this with the current
JSON map. The proposed template-specific filter directories later in this
document are optional ideas. Start with one profile per template version.

### How the decision fits into export

```text
Word document
    ↓
C# reads the style map, identifies roles and protects Word structures
    ↓
Pandoc reads the prepared document
    ↓
Optional Lua filter transforms content Pandoc exposes (future)
    ↓
Pandoc writes Markdown
    ↓
C# organizes and validates the output
```

For example, if a template uses a custom appendix title, map its style
to the existing `SupplementTitle` role in the local profile and rerun
the checks. If a bookmark still has two possible endpoints, C# must
resolve the ambiguity or report it. A filter cannot recover bookmark
positions that Pandoc discarded.

### When to propose an export filter

After Release 1.0 acceptance, review the Markdown from both work PC
documents. Look for a repeated cleanup task that style mapping alone
cannot solve. For example, a profile can identify a warning, while a
filter could give every warning the same Markdown presentation.

Reproduce the issue with synthetic content and confirm Pandoc exposes
the information the filter needs. Write a failing regression test before
implementing the rule. Verify the expected Markdown and the rebuilt Word
document, including a second export to catch duplicated emojis or formatting.

## Original proposal

The original discussion follows verbatim. Its blockquote illustrates how a
warning could look. The [Markdown specification](../markdown-specification.md#semantic-formatting)
uses an emoji and bold label in an ordinary paragraph so the built-in
VS Code preview displays the notice without extra markup.

---

I would introduce Lua into Word-to-Markdown conversion when we need more control over **how Word content is translated into clean, consistent, human-readable Markdown.**

There are several particularly good opportunities for this project.

## 1. Semantic formatting and emojis

This is probably my favorite candidate, especially given our plans for Markdown authoring.

Suppose a Word document contains paragraphs using custom styles named `Warning`, `Caution`, `Note` and `Tip`.

A Lua filter could recognize those styles, provided Pandoc exposes them, and produce standardized Markdown.

**Word**

> WARNING  
> Disconnect power before servicing.

**Markdown**

```markdown
> ⚠️ **WARNING**
>
> Disconnect power before servicing.
```

The reverse conversion could restore the corresponding Word style.

| Word style | Markdown representation |
|---|---|
| Warning | ⚠️ **WARNING** |
| Caution | 🟠 **CAUTION** |
| Note | 📝 **NOTE** |
| Tip | 💡 **TIP** |
| Important | ❗ **IMPORTANT** |
| Prerequisite | 📋 **PREREQUISITE** |
| Verification | ✅ **VERIFICATION** |
| Troubleshooting | 🔧 **TROUBLESHOOTING** |

This would make the Markdown considerably more useful as a standalone document.

These examples show the idea. The [authoring reference](../markdown-specification.md#semantic-formatting)
sets the current label format, such as `⚠️ **Warning:**` in an ordinary paragraph.

## 2. Cleaning up inconsistent formatting

Word documents accumulated over several years often contain inconsistent formatting from copying and pasting.

A Lua export filter could help standardize:

- Empty paragraphs.
- Unnecessary formatting spans.
- Inconsistent line breaks.
- Excessive whitespace.
- Redundant bold and italic formatting.
- Inconsistent list formatting.

We would need to distinguish intentional formatting from accidental formatting and report any potentially destructive changes.

## 3. Standardizing figure and table captions

Consider these variations in a source document.

```text
Figure 3-1: System Architecture
Figure 3-2 - Network Layout
FIGURE 3-3. Hardware Configuration
```

A Lua filter could help normalize recognized captions into our existing Markdown convention.

```markdown
Figure: System Architecture {#fig-system-architecture}

Figure: Network Layout {#fig-network-layout}

Figure: Hardware Configuration {#fig-hardware-configuration}
```

Word would regenerate the numbering during reconstruction.

Our existing C# implementation would continue to handle Word fields, bookmarks and reference identities.

## 4. Improving cross-references

A Lua filter could help standardize references that Pandoc exposes as links.

For example, an existing Word reference might display:

> Refer to Section 4.2.1 for installation instructions.

The corresponding Markdown could become:

```markdown
Refer to [Section](#installation-instructions)
for installation instructions.
```

Moving that section would no longer require manually updating its number.

We already support much of this through C#. Lua could simplify some of the intermediate transformations.

## 5. Improving modular Markdown exports

This becomes particularly interesting given our recent work on Milestone 4.

Lua could help prepare the document for splitting by:

- Normalizing headings.
- Preserving explicit heading identifiers.
- Identifying appendix boundaries.
- Standardizing internal links.
- Recognizing semantic content blocks.
- Identifying content that should remain together.

I would keep file creation, source inventories, checksums and section organization in C#.

## 6. Supporting site-specific installation instructions

This ties directly into our longer-term roadmap.

Imagine a Word paragraph with a recognized custom style or other supported metadata identifying hardware-specific instructions.

A future Lua filter could translate that into something like:

```markdown
<!-- applicability:start -->

- Site A
- Site C
- Hardware: Model 2000

<!-- applicability:end -->

## Configure the network adapter

Install the appropriate network adapter driver.
```

The applicability information could remain visible in Markdown while being omitted from the generated Word document.

This could eventually support our planned document assembly and site-specific content selection features.

## 7. Template-specific conversion rules

Different teams may use different Word templates.

We could eventually support a structure like:

```text
filters/
├── common/
│   ├── cleanup.lua
│   ├── captions.lua
│   └── references.lua
├── export/
│   ├── semantic-styles.lua
│   └── headings.lua
└── import/
    └── roundtrip.lua
```

I would start with one export filter and introduce additional files only when the complexity warrants it.

## Proposed architecture

### Word to Markdown

```text
Source Word Document (.docx)
             ↓
    C# / Open XML SDK
    ├── Inspect document
    ├── Extract cover metadata
    ├── Preserve protected content
    ├── Capture reference identities
    └── Prepare document for Pandoc
             ↓
       Pandoc DOCX Reader
             ↓
       Lua Export Filter
    ├── Normalize formatting
    ├── Convert semantic styles
    ├── Standardize captions
    └── Prepare Markdown elements
             ↓
      Pandoc Markdown Writer
             ↓
    C# Project Organization
    ├── Generate document.md
    ├── Split section files
    ├── Organize media
    ├── Generate source inventory
    └── Validate and report
             ↓
       Markdown Project
```

### Markdown to Word

```text
       Markdown Project
             ↓
    C# Project Assembly
             ↓
      Pandoc Markdown Reader
             ↓
       Lua Import Filter
             ↓
       Intermediate DOCX
             ↓
       C# / Open XML SDK
             ↓
       Final Word Document
```

## What should remain in C#?

Lua only sees the document structure that Pandoc makes available to it. Some Word-specific information may already have been lost by that point.

I would maintain a clear division of responsibilities.

| Responsibility | C# | Lua |
|---|:---:|:---:|
| Word XML manipulation | ✅ | |
| Cover page metadata | ✅ | |
| Headers and footers | ✅ | |
| Word fields and bookmarks | ✅ | |
| Protected objects | ✅ | |
| Source document integrity | ✅ | |
| File and folder management | ✅ | |
| Document assembly | ✅ | |
| Validation and reporting | ✅ | |
| Semantic style conversion | | ✅ |
| Markdown formatting normalization | | ✅ |
| Emoji transformations | | ✅ |
| Pandoc document element transformations | | ✅ |
| Caption presentation | ✅ | ✅ |
| Internal link transformations | ✅ | ✅ |

## My recommendation for the roadmap

I would avoid introducing this into Release 1.0 while we are completing acceptance testing.

| Priority | Deliverable | Recommendation |
|---|---|---|
| 1 | Complete Release 1.0 acceptance | Current priority |
| 2 | Investigate Pandoc's preservation of custom Word styles | Early experiment |
| 3 | Introduce an export Lua filter for semantic formatting | First implementation |
| 4 | Support bidirectional semantic formatting and emojis | High value |
| 5 | Additional formatting normalization | As demonstrated necessary |
| 6 | Applicability and site-specific metadata | Alongside document assembly |
| 7 | Template-specific filter extensions | Future consideration |

The guiding principle should be that **every new Lua transformation must have a demonstrated benefit, a regression test and a verified round trip.**

We have already established a working architecture. Adding an export filter would be an incremental enhancement without requiring a rewrite.

I would document this as an architectural direction in the roadmap now, with semantic formatting as its first practical application.
