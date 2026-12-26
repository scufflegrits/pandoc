# Create a Word document from Markdown

[Release roadmap](roadmap.md) · Proposed follow-up after 1.0

An author should be able to start with an empty project and an approved
template, write all document content in Markdown and build a DOCX without
an original document or a local Word installation. Desktop Word remains
part of final review. The commands and settings below are proposals.

The [hand-authored reference](../fixtures/markdown-authoring/README.md)
collects the proposed settings and body in one file for review. The
modular design below keeps the body in separate files. Both should follow
the [formatting standard](markdown-formatting-standard.md) and
[corporate requirements](corporate-template-requirements.md).

## What belongs where

| Input | Responsibility |
| --- | --- |
| `document.md` | Document identity, template ID, generated lists and assembly order |
| Markdown files and media | Procedures, appendices, figures and revision history |
| `templates/installation-guide/template.docx` | Cover layout, styles, numbering, headers, footers, margins and page sections |
| `templates/installation-guide/profile.yaml` | Required fields, Word destinations, style mappings, insertion points and template version |
| `output/` | Generated Word document, verification results and conversion report |

Use the same profile ID as the [modular format](modular-markdown.md#document-settings).
Resolve it to the local template folder. Keep the template unchanged.
A template supplies presentation and placeholders. No source snapshot,
source hash or source map is required. Record the template version and hash
so the build can be reproduced.

## Author workflow

```powershell
RoundTrip.exe lint-template templates/installation-guide/template.docx
RoundTrip.exe init SiteA --template installation-guide
RoundTrip.exe check SiteA
RoundTrip.exe build SiteA
```

Initialize a fresh folder with the selected profile and template, an outline,
starter sections, media and output folders. Show which fields the author
must fill in. Never overwrite an existing project. An edited outline might read

```markdown
---
format_version: 1
mode: create
template: "installation-guide"
title: "Site A Installation Guide"
document_number: "SII-001"
revision: "03"
revision_date: "2026-12-18"
status: "Draft"
language: "en-US"
marking: "EXAMPLE ONLY"
corporate_logo: "media/logo.png"
revision_history: "frontmatter/revision-history.md"
generate:
  table_of_contents: true
  list_of_tables: true
  list_of_figures: true
---

# Chapters

- [Installation](chapters/installation.md)
- [Verification](chapters/verification.md)

# Appendices

- [Test data](appendices/test-data.md)
```

Only a profile that supports these settings may use them. The profile
places generated Word fields and the revision table. A profile with an
existing body revision record must use that location exactly once.
Authors supply the history explicitly, for example

```markdown
| Revision | Date       | Description                 |
| -------- | ---------- | --------------------------- |
| 02       | 2026-06-20 | Revised network setup       |
| 03       | 2026-12-18 | Added Site A verification   |
```

Keep automatic Git summaries, glossary generation and acronym extraction
outside the first build. Word may need to refresh field results and page
numbers when the document is opened. Report that step as pending.

## Implementation sequence

Start each step with a failing test. Use a synthetic template, dummy logo
and the same project for CLI and later browser tests.

1. **Validate one template.** Extend the existing style mapping for one
   supported profile. Check cover targets, body insertion point, required
   styles, chapter and appendix numbering and requested list fields.
   Report the missing template element separately from missing author input.
2. **Initialize and check.** Require explicit `mode: create`. Reuse outline,
   metadata, media and reference checks. Reject source-bound locked markers,
   template mismatches and missing required fields. Never switch a damaged
   source-based project to create mode automatically.
3. **Build from a clean copy.** Reuse assembly and Word generation. Replace
   mapped placeholders, insert authored blocks, embed the logo and images
   proportionally, and generate native fields once. Preserve template layout.
   Keep `import` working for existing projects. Consider `build` as a common
   entry point for all modes once the shared workflow is proven.
4. **Check the result.** Compare the staged output with the authored project
   and profile. Check text, order, caption and reference targets, images,
   revision entries and generated fields. Reject leftover sample content,
   unexpected omissions and duplicate sections. Report that source comparison
   does not apply. Publish only after verification succeeds.

## Draft watermark

An author can print a review copy for a dry run without it being mistaken
for the official document. The watermark reads DRAFT, runs diagonally behind
the text and appears on every page, including the cover, landscape pages and
appendices. CM/DM has no rules for it.

| Request | Result |
| --- | --- |
| `status: "Draft"` in the settings | Every build has the watermark. |
| `--draft-watermark` on the build command | That copy has the watermark. The Markdown is unchanged. |
| Any other status, such as For Review | The status text is kept. No watermark. |
| Any other status with `--draft-watermark` | That copy has the watermark. |

Match Draft in any letter case. The option can add a watermark but never
remove one that the status requests. Removing it always takes an edit to
the settings.

The watermark is separate from the existing draft and final checks. A draft
import that permits warnings does not add one by itself.

When exporting a Word file that carries RoundTrip's watermark, write
`status: "Draft"` and tell the author. If the cover shows a different
status, report both values. When rebuilding from a saved Word source,
remove RoundTrip's watermark once neither the status nor the option asks
for it. Never remove or change a watermark that someone added in Word.
Report it instead.

Test every header type and section, repeated builds without a second
watermark, and removal after a status change. In Windows desktop Word, check
that the text and images stay readable and that the watermark is easy to see
on a printed page. Keep markings and header text in place.

## Semantic formatting and Word review

See the [Lua export proposal](architecture/lua-export-filters.md) for how
Word styles could map back to Markdown when an author edits the generated
document in Word and exports it again.

Use the [emoji and label examples](markdown-specification.md#semantic-formatting)
as shared tests for the create and restructuring workflows. Map each block
to its profile style. If the profile lacks a style, preserve the visible
emoji, label and content using a documented fallback and report the issue.
Preserve commands exactly, including punctuation and indentation.

On Windows, inspect the Markdown preview and Word document side by side.
Check glyphs, bold labels, line wrapping and grayscale print preview.
Save in Word, export twice and verify one icon and one label per block.
Check that copying a command yields only the command. Test a plain paragraph
with an emoji so it stays ordinary text.

**First release of create mode is complete** when the sample builds offline
without a source document, the template remains unchanged, the output opens
in Windows Word without repair and refreshed lists and references are correct.
Verify that a missing template or failed build leaves prior output intact.
Advanced layout overrides, automatic table sizing and general template
migration can follow independently.
