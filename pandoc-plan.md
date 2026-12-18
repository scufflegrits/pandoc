# Feature-Faithful DOCX and Markdown Conversion Plan

## 1. Objective

Build a PowerShell 7 conversion system that supports two complementary
outcomes:

1. A portable, editable Markdown projection of a Word document.
2. A rebuilt DOCX that preserves unsupported Word features by patching the
   original DOCX package instead of regenerating the entire package from
   Markdown.

The system must use Pandoc and Lua for content that has a reliable Pandoc
representation, and use the Open XML SDK for Word-package preservation and
targeted replacement.

The primary source document remains immutable. The rebuilt document is always
written to a separate output path.

## 2. Key Design Decision

Pandoc and Lua are not a lossless DOCX round-trip mechanism. Pandoc transforms
DOCX into a semantic abstract syntax tree and cannot restore original OOXML
parts that its reader does not represent.

Use this architecture:

```text
source.docx
  |-- Open XML inventory --> source.inventory.json
  |-- Provenance-safe Markdown export (Pandoc + Lua) -->
      source.anchor-manifest.json + source.md + source_media/
  |
edited source.md + source.anchor-manifest.json + source.docx
  |-- Pandoc + Lua --> replacement DOCX fragments
  |-- Open XML patcher --> rebuilt.docx
```

The Open XML patcher copies `source.docx`, preserves all untouched package
parts, and replaces only explicitly editable, anchored body regions.

### Template Operating Modes

Support two distinct modes; never treat them as interchangeable:

1. **Style-only reference mode:** Pandoc uses a reference DOCX only for its
   styles, page properties, headers, and footers. The template body is not
   retained and this mode is appropriate only for deliberately generated new
   documents.
2. **Baseline-template mode:** The selected template is the immutable source
   package. The patcher clones it, inventories it, and preserves its cover,
   approval/revision, table-of-contents, section, field, drawing, comment,
   and custom-XML content unless a declared editable slot is proven safe.

`Source-Templates` requires baseline-template mode for feature-faithful output.
Its body content is not a style-only asset. Because the current templates do
not expose Word bookmarks or content controls as editable slots, a future
template-editing workflow must supply a versioned slot manifest or deliberately
authored content controls; it must not infer replacement locations from text or
layout.

## 3. Fidelity Contract

### 3.1 Version 1 Editable and Regenerated Features

The first implementation is intentionally narrow. It supports only complete,
self-contained main-document paragraph or heading anchors that do not touch a
section boundary, a paired range, or unsupported OOXML:

- Paragraphs and headings.
- Basic emphasis, strong emphasis, code, links, and line breaks.
- Named paragraph and character styles only after the source/template style
  compatibility spike passes.
- External URI hyperlinks only after relationship-closure validation passes.

No other feature is editable merely because Pandoc can read or write it.
Features graduate individually only after their dedicated spike and regression
suite pass.

### 3.2 Preserved but Opaque Features

The patcher must preserve these features when they occur outside an edited
anchor. Markdown does not edit them in the first implementation:

- Section properties, page orientation, margins, columns, and page borders.
- Source headers, footers, and their relationships.
- Word comments and threaded comment metadata.
- Tracked revisions, revision authors, and revision timestamps.
- Fields, including TOC, REF, PAGEREF, SEQ, DATE, and custom fields.
- Bookmarks, cross-references, and hyperlinks not contained in an edited
  anchor.
- Text boxes, shapes, SmartArt, charts, OLE objects, embedded files, and
  drawing markup.
- Content controls, document properties, custom XML, and document variables.
- Numbering definitions, theme, fonts, settings, and printer metadata.
- Macro and signature parts, when present in macro-enabled source documents.
- Ordered and unordered lists and all numbering-dependent paragraphs.
- Footnotes and endnotes.
- Tables, captions, figures, internal hyperlinks, and bookmark targets.
- Inline and floating images until their relationship and drawing-ID bridge is
  implemented.

### 3.3 Explicitly Normalized Features

The implementation must report these transformations rather than presenting
them as lossless:

- An edited region containing unsupported Word-only content is rejected or
  retained unchanged; it is never silently flattened.
- An anchor intersecting revisions, comments, fields, bookmarks, range markup,
  drawings, list numbering, footnotes, or section properties is opaque.
- `TrackChangesPolicy` affects a read-only Markdown projection only; it never
  makes revision-bearing source content editable.
- Original caption field codes and cross-reference field codes are not
  recreated by Pandoc native numbering. Future Word `SEQ`, `REF`, and
  `PAGEREF` support requires a dedicated OOXML field generator.
- Direct formatting that is not represented by a named style is not guaranteed
  to survive inside an edited anchor.
- A changed signed package is rejected by default. It may only be emitted as
  explicitly unsigned or re-signed through a separate approved signing flow.

## 4. Phase 0: Establish the Test Corpus and Acceptance Matrix

### Tasks

1. Create a `fixtures/` directory containing small DOCX files with one
   isolated feature per file. Add interaction fixtures for every supported
   feature next to opaque content, repeated identical content, and malformed
   Markdown edits.
2. Include fixtures for:
   - headings, paragraphs, external and internal hyperlinks, lists, and notes;
   - custom paragraph, character, and table styles;
   - horizontal, vertical, and combined table merges;
   - captions above and below tables and figures;
   - numbered captions and cross-references;
   - inline and floating images;
   - comments, threaded comments, insertions, deletions, and moved text;
   - headers, footers, multiple sections, portrait/landscape sections, and
     page breaks;
   - text boxes, shapes, equations, content controls, bookmarks, fields, and
     embedded objects.
3. Build `fixtures/expectations.yaml` with a feature status for every fixture:
   `editable`, `preserved-opaque`, `rejected-in-edit-region`, or
   `normalized`.
4. Record baseline package inventories for every fixture. Create Markdown
   golden files only after a feature's export dialect and spike result are
   approved.
5. For each supported feature, require no-edit preservation, a valid edit, an
   invalid edit, a neighboring-opaque case, and a repeated-run determinism
   case.
6. Add `Template-A.docx` and `Template-B.docx` as separate
   baseline-template fixtures. Record independent style-graph fingerprints,
   body/section topology, field inventory, and package-part inventories; do
   not assume the templates are interchangeable. Keep the real templates and
   everything derived from them out of the public repository.
7. Build synthetic baseline templates for development. A Python generator writes
   the OOXML directly, independently of the Open XML SDK used by the patcher.
   Word for Mac then opens each file, updates fields, and saves a separate copy;
   keep both the generated and Word-saved variants as fixtures. Public fixtures
   use invented style names and definitions. Variants built from real style
   definitions stay in the ignored `private/` directory.
8. Treat synthetic results as development evidence only. The real templates
   must pass the same tests on Windows before release.

### Acceptance Criteria

- Every feature in scope has at least one minimal fixture.
- Every fixture specifies a safety outcome before implementation begins.
- A test result cannot be considered successful solely because a DOCX opens in
  Word.

## 5. Phase 1: Add Dependencies and Runtime Checks

### Required Runtime

- Development on macOS (Apple silicon); release on Windows. A release requires
  the full regression suite to pass on Windows. Word COM finalization is
  Windows-only.
- PowerShell 7.4.0 or later; test the supported baseline and the current
  runtime on each platform.
- .NET 10 (LTS) for `DocxPatcher`.
- The same pinned Pandoc 3.13 version on macOS and Windows, with a separate
  recorded checksum for each platform's binary.
- The existing `Template-B.docx` for new-document initialization or a
  separately approved style-migration mode.
- The .NET Open XML SDK assembly, version pinned in the repository or restored
  by a documented local setup step.

### Dependency Strategy

1. Prefer a repository-local .NET tool or project that references
   `DocumentFormat.OpenXml` at a pinned version.
2. Do not depend on a globally installed assembly.
3. Do not install packages during conversion.
4. Have the PowerShell wrapper locate the built patcher executable or DLL and
   fail with a clear setup message if it is unavailable.
5. Record executable, Lua-filter, patcher, template, and dependency hashes in
   the artifact assigned to each by the Phase 2 manifest schema.
6. Pin the Open XML SDK package and transitive dependencies with a lock file.
7. Compare the detected Pandoc version semantically as a .NET `Version` value
   against the pinned minimum; do not use a string-prefix comparison. Record
   the complete `pandoc --version` output and SHA-256 of the resolved Pandoc
   executable in the anchor and build manifests, never in the immutable
   inventory. The pinned minimum must match the actual deployed binary series.
8. Target `net10.0` in `src/DocxPatcher/DocxPatcher.csproj` and set
   `<RestorePackagesWithLockFile>true</RestorePackagesWithLockFile>` so the
   Open XML SDK dependency graph is reproducible.

### Hostile-Package Preflight

Run a preflight before Open XML parsing, Pandoc, media extraction, hashing, or
Word automation. Reject encrypted or multi-disk archives, duplicate or
case-colliding entry names, invalid OPC part URIs, external relationships under
the default policy, and packages exceeding documented limits for compressed
size, entry count, aggregate uncompressed size, compression ratio, XML size
and depth, relationship count, media count, or conversion time.

Use XML readers with DTD processing prohibited and no external resolver. Treat
all source package paths as logical OPC URIs, never as filesystem paths.

Classify active content before export: VBA, ActiveX, OLE/embedded packages,
external relationships, and OPC/VBA signatures. The default editable-build
policy rejects active or signed content. A later explicit policy may allow an
opaque-copy-only result, intentionally remove signatures, or preserve a
macro-enabled package with a matching `.docm`/`.dotm` type; it must never claim
that a signature remains valid after a relevant package change.

### Deliverables

- `src/DocxPatcher/DocxPatcher.csproj`
- `src/DocxPatcher/Program.cs`
- `scripts/Convert-FeatureFaithfulDocx.ps1`
- `scripts/Test-FeatureFaithfulDocx.ps1`

### First Implementation Milestone

Build the read-only foundation before any Markdown export or package patching:

```text
DocxPatcher preflight --input <template-or-source.docx>
DocxPatcher inventory --input <template-or-source.docx> --output <inventory.json>
```

`Program.cs` first implements only hostile-package preflight and inventory.
It must not modify the input package or invoke Pandoc, Lua, Microsoft Word, or
the patch command. Develop it against the synthetic templates first. The first
two real-template invocations, run on Windows, are:

```text
DocxPatcher inventory --input Source-Templates/Template-A.docx --output baselines/Source-Templates/Template-A.inventory.json
DocxPatcher inventory --input Source-Templates/Template-B.docx --output baselines/Source-Templates/Template-B.inventory.json
```

Use these inventories to finalize Phase 0 fixture expectations and
anchor-provenance cases before creating the broader fixture corpus.

### Acceptance Criteria

- The wrapper rejects unsupported PowerShell, Pandoc, and patcher versions
  before it creates output.
- The wrapper rejects hostile, active, signed, or externally linked packages
  according to the selected explicit policy before running Pandoc.
- Dependency setup is reproducible from repository instructions.

## 6. Phase 2: Inventory the Source DOCX Package

### Tasks

Implement an `inventory` command in `DocxPatcher`:

```text
DocxPatcher inventory --input source.docx --output source.inventory.json
```

The command must open the package read-only and record:

- Package part names, content types, byte sizes, and SHA-256 hashes.
- Package-level and part-level relationships.
- Main-document section properties and their header/footer relationship IDs.
- Style IDs, style names, style types, and inherited styles.
- Numbering definitions and abstract numbering IDs.
- Bookmark names and IDs, including hidden/internal names such as `_Toc`,
  `_Ref`, and `_GoBack` that Word COM may omit from `Document.Bookmarks`.
- Comment, comment-extension, people, and revision-related parts.
- Media, embeddings, ActiveX, custom XML, VBA, and signature parts.
- Every body-level `w:p`, `w:tbl`, and section boundary in document order.
- A feature flag set for each body block: revision markup, comment markers,
  fields, bookmarks, drawing objects, content controls, equations, tables,
  table merges, and unknown child elements.
- Direct `w:numPr` and effective numbering inherited through the complete
  paragraph-style `w:basedOn` chain. A paragraph with either form of numbering
  is opaque until the numbering bridge passes.
- A document-wide interval graph for paired or spanning markup: bookmarks,
  comments, complex fields, revisions/moves, permissions, custom-XML ranges,
  and section properties. Expand opaque boundaries to include each complete
  intersecting range.
- A package-wide registry for relationship IDs, drawing `wp:docPr` IDs,
  bookmark IDs/names, and numbering IDs.
- A section topology record containing every paragraph-level and final-body
  `w:sectPr`, plus its header/footer references and targets.

### Manifest Schema

Write three versioned JSON artifacts rather than a mutable single manifest:

- `source.inventory.json`: immutable package inventory and hashes.
- `source.anchor-manifest.json`: inventory-bound anchor/projection metadata.
- `source.build-manifest.json`: an output-only record of a rebuild.

The immutable inventory has this minimum shape:

```json
{
  "schemaVersion": 1,
  "source": {
    "path": "source.docx",
    "sha256": "..."
  },
  "toolchain": {
    "openXmlSdk": "...",
    "patcherSha256": "..."
  },
  "parts": [],
  "styles": [],
  "numbering": [],
  "warnings": []
}
```

The inventory records only the source and the tools that read it. The anchor
manifest records the export Pandoc version, platform, and hash, plus the export
Lua-filter hash. The build manifest records the import Pandoc version, platform,
and hash, import-filter hash, patcher hash, and any template hash.

The anchor manifest must contain its parent inventory hash, a random
`documentInstanceId` and `exportInstanceId`, strict schema version, Markdown
encoding/newline policy, marker protocol version, and every anchor's kind,
allowed edit operations, parent context, source-range precondition, canonical
export baseline hash, and media references. Source hashes prove source
preconditions; canonical Markdown/AST hashes detect unchanged anchors. Neither
hash is an authentication mechanism.

### Acceptance Criteria

- The inventory command never changes the source package.
- The inventory correctly detects every feature represented in the test corpus.
- Part-payload hashes include relationship and content-type parts, and let
  tests prove that declared untouched parts remain unchanged.

## 7. Phase 3: Prove Anchor Provenance and Define Opaque Boundaries

### Tasks

1. Run an anchor-provenance spike before general Markdown export. A normal
   Pandoc Lua filter cannot infer original OOXML node identity from its AST.
2. Establish identity in one Pandoc pass. Create an export-only staged copy of
   the source, inject a unique styled sentinel paragraph immediately before
   and after every eligible anchor in `word/document.xml`, and add temporary
   styles with collision-proof IDs derived from the export instance and anchor,
   such as `DocxMapStart_<exportInstanceId>_<anchorId>` and
   `DocxMapEnd_<exportInstanceId>_<anchorId>`. Each sentinel has a non-empty,
   unique protocol-only payload such as `docx-map:start:a-000042`.
3. Run Pandoc once against that staged copy with `docx+styles`. The export Lua
   filter recognizes only the temporary style plus exact sentinel payload,
   replaces it with the corresponding Markdown envelope, and removes the
   sentinel from visible content. The patcher generates anchor IDs before this
   pass; Lua emits each envelope as `pandoc.RawBlock('markdown', ...)` so that
   `raw_html` stays disabled; the wrapper validates the result afterward. A spike must prove the sentinel survives
   Pandoc parsing without changing adjacent paragraph semantics.
4. Never infer identity from text, style, or document order. Rendering anchors
   independently is a fallback only for a construct for which the one-pass
   sentinel transport is proven unsafe.
5. Begin version 1 with one complete, ordinary, unsectioned main-body
   paragraph or heading per anchor. Do not split lists, tables, figures, or
   captions. Promote a structural subtree only after its own provenance and
   import tests pass.
6. Mark unsupported blocks and every intersecting interval-graph range opaque.
   A paragraph containing `w:pPr/w:sectPr`, and the final `w:body/w:sectPr`,
   are hard opaque boundaries.
7. Preserve the original OOXML location and canonical subtree precondition of
   every opaque range.
8. Add source-map markers outside complete Markdown blocks:

   ```markdown
   <!-- docx-map:start id="a-000042" export="uuid" v="1" -->

   Editable Markdown content.

   <!-- docx-map:end id="a-000042" -->
   ```

9. Implement a dedicated anchor scanner/splitter before Pandoc import. It
   recognizes only the exact protocol grammar at column zero between blocks;
   it never recognizes marker-like text in code blocks, lists, tables, raw
   HTML, quotes, or normal text.
10. Validate marker order, uniqueness, matching start/end IDs, export ID,
    source/manifest binding, and legal structural placement before rebuild.
11. Reject missing, duplicated, reordered, nested, unknown, stale, or malformed
    markers and user content outside permitted anchors in the first
    implementation.

### Design Rules

- Anchor markers are conversion metadata, not user-visible content. The
  scanner removes only validated marker tokens while retaining block
  boundaries; it never globally strips HTML comments.
- A user may edit text and supported inline formatting only within an anchor.
  Version 1 enforces a strict one-to-one `w:p` replacement: a hard Markdown
  paragraph break, list/table syntax, inserted resource, or structural change
  fails by default. A Pandoc `LineBreak` produced by the approved Markdown
  syntax is allowed and maps to `w:br`; it does not create another paragraph.
  Moving or deleting an envelope also fails.
- An anchor intersecting comments, revisions, fields, bookmarks, drawings,
  content controls, notes, numbering, a section boundary, or unknown XML is
  opaque until a feature-specific patcher is implemented.
- In baseline-template mode, paragraphs using cover, approval, warning,
  revision-record, TOC, classification, header, or footer boilerplate styles
  are opaque by default. All body content before the declared first main-body
  section boundary is also opaque unless a future slot manifest explicitly
  unlocks a verified range.
- Resolve every source range against the untouched copied DOM before mutation,
  verify non-overlap, and patch in reverse document order.

### Acceptance Criteria

- Every editable Markdown range maps to exactly one original body range.
- Identical adjacent paragraphs, empty paragraphs, and repeated structures
  prove distinct identity in the anchor-provenance fixture suite.
- Opaque ranges survive export and rebuild without regeneration.
- A malformed Markdown source map stops the rebuild before output publication.

## 8. Phase 4: Improve the Pandoc Markdown Projection

### Tasks

Use an explicit, pinned Markdown dialect. In baseline mode the anchor scanner
removes metadata before Pandoc reads Markdown, and editable content contains no
raw HTML:

```powershell
pandoc $InputPath `
  -f docx+styles `
  -t markdown-raw_html+fenced_divs+bracketed_spans+pipe_tables+grid_tables `
  --lua-filter $ExportFilter `
  --track-changes=$TrackChangesPolicy `
  --extract-media=$StageMediaDirectory `
  --wrap=none `
  --standalone `
  -o $StageMarkdownPath
```

Implement `lua/docx-export.lua` with these responsibilities:

1. Preserve style attributes using fenced Divs and bracketed spans.
2. Transform only content after the wrapper has established its source identity;
   it never infers OOXML identity from AST order or text.
3. Preserve only candidates admitted by the anchor contract.
4. Do not flatten a merged table; mark it as requiring the table-merge bridge
   until that bridge passes its feasibility tests.
5. Report features found in editable candidates but not safely represented in
   Markdown.

### Style Contract

- Make the copied source package authoritative for output styles. Build the
  fragment reference by staging a copy of the source with its body cleared;
  use that copy as `--reference-doc` for ordinary patching.
- Reserve `Template-B.docx` for new-document initialization or an
  explicit style-migration mode. Do not use it as the default fragment
  reference when its style graph differs from the source.
- A style-migration mode requires a separately approved import/conflict policy
  and a source/template style-graph compatibility check.
- Map styles by type, source style ID, canonical name/alias policy, definition
  fingerprint, and `basedOn`/`next`/`link` dependencies; never by display name
  alone.
- When a style name is compared, use an exact ordinal comparison of
  `w:name/@w:val`. Do not trim, case-fold, Unicode-normalize, or collapse
  internal whitespace: the source templates intentionally contain both single- and
  double-space variants such as `Example Style` and
  `Example  Style`.
- Do not claim preservation of direct formatting, automatic styles, or Word
  list-paragraph styles unless a fixture proves it.

### Acceptance Criteria

- A named custom paragraph style is emitted and read back with the same style
  name.
- A named character style is emitted and read back with the same style name.
- Lua emits the anchor envelopes; the wrapper validates every envelope against
  the anchor manifest before publishing the Markdown.
- Unsupported content is reported and left outside editable anchors.

## 9. Phase 5: Run Focused Feasibility Spikes

Do not implement the full patcher until these independent experiments pass.

### Spike 0: No-Edit, Provenance, and Text-Only Patching

1. Publish a no-edit result as a byte-for-byte source copy without opening the
   package for save.
2. Inject exact styled sentinels into an export-only staged copy and prove one
   full-document Pandoc pass emits the right envelope for adjacent identical
   paragraphs, empty paragraphs, headings, and content next to opaque ranges.
3. Prove sentinel insertion/removal does not alter the surrounding Markdown
   block structure, style wrappers, or paragraph spacing semantics.
4. Patch exactly one ordinary text paragraph and prove that only the declared
   main-document payload changes.
5. Inject failures before and after each backup/publish step and prove the
   documented recovery state.
6. Prove that envelopes emitted as raw Markdown blocks reach the output intact
   and in position with `raw_html` disabled. This is a pass/fail gate.

### Spike A: Custom Style Round Trip

1. Convert a fixture with paragraph, character, and table styles to Markdown.
2. Confirm `custom-style` attributes survive.
3. Convert Markdown to a fragment using a source-compatible reference.
4. Inspect the final destination package to confirm the intended destination
   style IDs, style types, and dependency graph are assigned.

### Spike B: Merged Table Preservation

1. Export a fixture containing `row_span` and `col_span`.
2. Test a versioned, controlled nonstandard representation or an intermediate
   HTML conversion. Ordinary Markdown tables cannot encode arbitrary spans.
3. Use a Lua import filter, if necessary, to parse the representation into a
   Pandoc `Table` with `row_span` and `col_span`.
4. Convert to DOCX and verify `w:gridSpan` and `w:vMerge` in the output XML.
5. Compare cell order, content, width, and merge geometry to the source.

If this spike fails, classify merged tables as opaque rather than expanding
them and losing merge semantics.

### Spike C: Lists, Captions, and Cross-References

1. Test `docx+native_numbering` only for ordered-list `w:numPr` and
   `numbering.xml` behavior: nested lists, restart values, continuation,
   overrides, and anchor boundaries.
2. Keep lists opaque unless a numbering bridge maps complete abstract and
   concrete numbering definitions without collisions.
3. Test captions, `SEQ`, `REF`, and `PAGEREF` separately. Pandoc native
   numbering does not generate these fields.
4. Require a dedicated OOXML field generator, bookmark policy, and field XML
   fixtures before Word caption/cross-reference support is promoted.

### Spike D: Comments and Tracked Revisions

1. Export with `--track-changes=all`.
2. Confirm which comment and revision data reaches Pandoc.
3. Decide whether comments/revisions in editable anchors are:
   - rejected;
   - preserved in a review sidecar;
   - or patched through dedicated OOXML support.

The first release must choose rejection or sidecar preservation, not silently
drop reviewer data.

### Spike E: Relationship, Image, and Note Bridges

1. Admit only inline raster images with no floating layout, crop, shape,
   VML, chart, OLE, or external link. Prove relationship closure, part import,
   content type, and package-wide drawing-ID allocation.
2. Keep footnotes/endnotes opaque until a note-part bridge handles IDs,
   separator notes, note-owned relationships, and referenced media.
3. Reject all resource references outside the generated media root, including
   absolute, UNC, `file:`, remote, `data:`, traversal, and reparse-point paths.

### Exit Criteria

- Record every spike result in `docs/fidelity-matrix.md`.
- Promote only demonstrated features into the editable contract.
- Keep failed features opaque.

## 10. Phase 6: Build the Markdown Import Renderer

### Tasks

Implement a renderer that converts one editable anchor at a time:

```text
anchor Markdown fragment
  --> Pandoc AST / temporary DOCX fragment
  --> normalized Open XML body elements
```

Use a restrictive import dialect:

```powershell
pandoc $AnchorMarkdown `
  -f markdown-raw_html+fenced_divs+bracketed_spans `
  -t docx `
  --reference-doc $SourceCompatibleReference `
  --resource-path $StageMediaDirectory `
  --standalone `
  -o $AnchorFragmentDocx
```

`$SourceCompatibleReference` is the staged, body-cleared copy of the source
package in ordinary patch mode. It is not `Template-B.docx` unless the
explicit style-migration compatibility gate has passed.

Extract only the needed `w:body` children from the temporary DOCX fragment.
Do not copy the fragment's section properties, style definitions, numbering
definitions, or relationship IDs directly into the source package.

### Fragment Normalization

The patcher must:

- Admit only an allowlisted element/attribute subset for the current feature
  contract; recursively reject unknown or unsupported known descendants.
- Map fragment styles to verified destination source styles.
- Compute relationship closure for every accepted fragment reference. Create
  destination-local relationships and rewrite only allowlisted `r:id`,
  `r:embed`, and `r:link` references after their internal/external target has
  passed policy validation.
- For accepted images, import a new hash-addressed media part rather than
  overwriting a source part that opaque content may share. Allocate unique
  `wp:docPr` IDs across all document stories.
- Track converter-created media provenance in the build manifest. Before
  publication, compute references to every media target across all owning
  relationship parts and remove only unreferenced, converter-created media
  parts. Never delete a source-originated part merely because it is currently
  unreferenced.
- Reject internal hyperlinks, bookmarks, notes, lists, tables, captions,
  fields, comments, revisions, controls, sections, and unsupported drawings
  until their dedicated bridges pass.

### Acceptance Criteria

- A changed ordinary paragraph replaces only its mapped original paragraph.
- An admitted inline image gains a valid media part, relationship, content
  type, and drawing ID without changing unrelated relationships.
- Rebuilding one anchor does not alter an opaque body range.

## 11. Phase 7: Patch the Source DOCX Package

### Tasks

Implement:

```text
DocxPatcher patch
  --source source.docx
  --inventory source.inventory.json
  --anchor-manifest source.anchor-manifest.json
  --markdown source.md
  --output rebuilt.docx
```

The patch command uses the staged source-derived reference internally for
ordinary fragment rendering. An optional `--style-migration-template` argument
is accepted only after the explicit style-migration compatibility gate passes.

The command must:

1. Verify source, inventory, anchor-manifest, template, toolchain, and filter
   bindings before opening the package.
2. Copy the source package to a staging output path.
3. Scan, validate, and split Markdown anchors before invoking Pandoc.
4. Compare each anchor's canonical parsed projection to its export baseline;
   leave unchanged source XML untouched.
5. Render and validate only changed anchors.
6. Resolve all changed source ranges against the untouched copied DOM, verify
   disjointness and section topology, then replace in reverse body order.
7. Update only the package parts and relationships required for inserted
   supported content.
8. Save to the staged output and apply layered validation: OPC part/content
   type graph, relationship closure, package-wide ID invariants, section
   topology, Open XML validation for a pinned Office version, and
   fixture-specific semantic checks.
9. Publish only after validation succeeds.

### Safety Rules

- Never modify `InputPath`, the template, or the original media directory.
- Reject output paths that overlap source, template, manifest, or filter files.
- Use a same-volume staging directory and an explicit `-Force` option for
  output replacement.
- Use a private, random, owner-only staging directory below an approved local
  output root. Reject UNC roots and reparse points in source, staging, media,
  backup, and output paths.
- Under `-Force`, back up existing generated targets and restore them if
  publication fails.
- Do not delete backups until the rebuilt package passes validation.
- Keep a transaction journal and retain failed artifacts according to the
  configured sensitive-data retention policy.

### Acceptance Criteria

- In no-edit mode, the output is byte-identical to the source package.
- In edited mode, every undeclared uncompressed part payload, content-type
  item, and relationship part retains its SHA-256 hash. Each edit type has a
  machine-readable mutation allowlist.
- Unchanged opaque body ranges retain a defined canonical XML form; the
  canonicalization algorithm/version and comment policy are pinned. Use
  exclusive XML canonicalization through
  `System.Security.Cryptography.Xml.XmlDsigExcC14NTransform` for both baseline
  and post-patch opaque-range hashes, so namespace-prefix and attribute-order
  serialization changes do not create false failures.
- The output passes relationship, semantic, and Open XML validation. Validator
  success alone is never treated as a fidelity proof.
- The source package hash is unchanged after conversion.

## 12. Phase 8: Add Optional Word Finalization

### Tasks

Provide an opt-in `-FinalizeWithWord` switch:

1. Permit trusted, active-content-free input only after explicit approval.
2. Detect a locally installed Microsoft Word COM server and configure macro
   disabling, no link updates, noninteractive alerts, timeouts, and read-only
   safeguards before opening a document.
3. Open only the staged rebuilt DOCX in an isolated, low-privilege environment
   with network egress blocked where feasible.
4. Update explicitly supported fields and tables of contents, repaginate, then
   update page-dependent fields again.
5. Save a separate finalized artifact, close Word cleanly, and revalidate it.

### Constraints

- This switch is optional and unavailable in headless or non-Windows
  environments.
- The conversion must remain valid without Word finalization.
- The pre-Word structural patch artifact is the only output to which
  package-preservation hashes apply. Word finalization is a separate,
  allowlisted-mutability integration result.
- Word automation is not a document sanitizer and is disabled for untrusted,
  externally linked, macro-enabled, signed, OLE, ActiveX, or field-active
  packages by default.

## 13. Phase 9: Build Regression and Fidelity Tests

### Automated Tests

1. Run export, no-edit rebuild, and edited-anchor rebuild for every fixture.
2. Compare source and rebuilt package inventories.
3. Assert identical hashes for every intentionally untouched part.
4. Canonicalize XML and compare all opaque body ranges.
5. Assert valid media relationships and embedded-media counts.
6. Assert expected styles, numbering, `w:gridSpan`, and `w:vMerge` where
   those features are in the editable contract.
7. Assert that malformed, removed, duplicated, or reordered anchor markers
   fail safely.
8. Assert that unsupported content inside an edited anchor fails before output
   publication.
9. Assert that failed Pandoc conversion and failed patch validation leave prior
   final output unchanged.
10. Assert that `-Force` provides complete replacement or complete rollback.
11. Inject deterministic failures at every staging, backup, publish, restore,
    and validation boundary; assert final, backup, journal, and diagnostics
    states.
12. Test hostile ZIP/XML packages, path traversal, reparse points, external
    relationships, macro/signature policies, oversized media, and Markdown
    resource attempts.
13. Test marker-shaped content in code blocks, raw HTML, tables, lists, and
    quotes; test CRLF/LF, Unicode normalization, stale artifacts, and
    modified manifest bindings.

### Visual Tests

For selected complex fixtures:

1. Produce PDF renderings from source and rebuilt DOCX.
2. Compare page count, section orientation, table geometry, image placement,
   header/footer presence, and caption placement.
3. Open the rebuilt document in Word for a manual checklist.
4. Record accepted rendering differences in the fidelity matrix.

## 14. Phase 10: Update the User-Facing Wrapper and Documentation

### Wrapper Interface

The final wrapper should expose:

| Parameter | Purpose |
| --- | --- |
| `InputPath` | Immutable source DOCX. |
| `MarkdownPath` | Exported editable Markdown projection. |
| `InventoryPath` | Immutable source package inventory. |
| `AnchorManifestPath` | Inventory-bound Markdown anchor manifest. |
| `OutputPath` | Rebuilt DOCX destination. |
| `TemplatePath` | Optional new-document or approved style-migration template; ordinary fragment rendering uses a staged source-derived reference. |
| `MediaDirectory` | Extracted Markdown media directory. |
| `TrackChangesPolicy` | Read-only projection policy; never enables revision edits. |
| `FinalizeWithWord` | Optional Word field-refresh step. |
| `Force` | Explicit permission to replace final generated outputs. |

### Documentation Requirements

Document:

- The editable feature contract and opaque-feature list.
- Required tool versions and dependency setup.
- How to create and edit Markdown anchors safely.
- How to resolve conversion warnings.
- The difference between no-edit package preservation and editable-region
  regeneration.
- The risks of editing marker comments or content inside opaque ranges.
- The optional Microsoft Word finalization requirement.
- Active-content, signature, external-link, media-resource, path, staging,
  ACL, retention, and repository-ignore policies.

## 15. Release Sequence

1. Implement the `net10.0` `DocxPatcher` project, locked dependencies,
   read-only preflight, and read-only inventory command.
2. Run inventory against the synthetic templates, then build and inventory the
   Phase 0 fixtures. Run it against both source templates on Windows as soon as
   they are available. Use their generated inventories to establish baseline
   package, style, bookmark, numbering, section, field, and opaque-range
   expectations.
3. Complete hostile-package policy, byte-identical no-edit, and anchor
   provenance spikes before writing a general patcher.
4. Publish the fidelity matrix and revise the editable contract based on
   demonstrated spike outcomes.
5. Implement one ordinary paragraph patch path, then verified
   paragraph/character styles and external URI hyperlinks.
6. Add inline raster images only after relationship closure, media immutability,
   and drawing-ID tests pass.
7. Add lists, notes, tables, captions, numbering, and cross-references only
   after their dedicated bridges and tests pass.
8. Keep comments, revisions, fields, drawings, controls, sections, signatures,
   macros, and active content opaque or rejected until each has dedicated
   preservation or patch logic.
9. Retire the current full-document Pandoc rebuild only after no-edit and
   changed-anchor regression suites pass.

## 16. Definition of Done

The implementation is complete only when:

- The source document is never modified.
- The source inventory, anchor manifest, Markdown, media, staging, backups,
  and sidecars are protected and retained as sensitive artifacts.
- No-edit rebuilds preserve all declared opaque package parts and body ranges.
- Changed Markdown anchors update only their mapped Word regions.
- Every supported feature has automated package-level tests and a documented
  visual expectation.
- Every unsupported feature is preserved outside edited regions or causes a
  clear, pre-publication error inside an edited region.
- Output publication is staged, validated, and rollback-safe.
- The user-facing documentation accurately states what is editable, preserved,
  normalized, or rejected.

