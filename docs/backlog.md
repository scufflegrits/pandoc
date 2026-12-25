# Unscheduled ideas

Use this list for ideas without a release assignment. Add a short description,
the user benefit and any prerequisite. When an item is scheduled, move it to
its [release brief](roadmap.md) and remove it here.

| Idea | Benefit | What to settle first |
| --- | --- | --- |
| Site-specific installation procedure fixture | Test shared procedures and different hardware choices across sites. | Reuse the [authoring reference](../fixtures/markdown-authoring/README.md) when modular site assembly is ready. |
| Corporate template compliance fixture | Exercise covers, markings, typography, pagination and generated lists independently. | Use an approved synthetic profile and the [presentation checks](corporate-template-requirements.md). |
| Optional batch [visual comparison](../checks/visual/README.md) in the work PC runner (low priority) | Open reports for several rebuilt documents after a review. | Keep Python optional and page images private. |
| Reusable read-only Word structure inspector | Help maintainers diagnose styles, sections, bookmarks and caption fields without exporting document text. | Define a privacy-safe report and verify source integrity. Keep desktop Word optional for conversion. |
| [Lua filters for Word export](architecture/lua-export-filters.md) | Carry warning labels and emojis through both conversions and reduce manual formatting cleanup. | Verify which Word styles Pandoc exposes and test a warning through a full round trip. |
| [Corporate logo from an HTTPS URL](modular-markdown.md#optional-corporate-logo) | Let authors reuse a centrally maintained image. | Make retrieval opt-in. Validate the download, cache a version with its checksum for repeatable offline builds and embed the image in Word. |
| Preserve review comments in Markdown | Keep review notes attached when content moves. | Test comment anchors on paragraphs, tables and figures. See the [marker proposal](../pandoc-plan.md#13-roadmap). |
| Update references typed as ordinary text | Reduce stale section and caption numbers. | Distinguish a real reference from unrelated prose and flag ambiguous matches. |
| Preserve tracked changes | Carry review history through conversion. | Define how insertions, deletions and author details survive edits. |
| Run Windows checks from the Mac with one command | Reduce manual copying and collect results consistently. | Prove the manual package checks and interactive Word session first. |
| [Optional section prerequisites](document-quality.md#optional-section-prerequisites) | Warn when a site guide omits a directly required procedure. | Use the selected outline. Keep this advisory, one level deep and out of Word. |
| Regenerate the List of Tables and List of Figures on export | Remove manual updates to the [Markdown lists](markdown-formatting-standard.md#contents-and-lists) after a round trip through Word. | Extend the existing contents block. Verify that import still omits all three lists and that existing exports remain valid. |
| Turn substeps into bullets when a table cell opens with a sentence | Give substeps in [step tables](markdown-formatting-standard.md#step-tables) real Word bullets instead of typed hyphens. | Import handles only cells that start with a bullet. Distinguish substeps from literal hyphens and verify repeat export. |
