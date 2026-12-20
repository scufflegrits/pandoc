# Modular Markdown implementation plan

[Release roadmap](roadmap.md) · Release 1.0

Status — [Milestone 1](milestones/1.0-m1.md) and [Milestone 2](milestones/1.0-m2.md) passed. The [outline preview](../src/RoundTrip/README.md#outline-preview),
[body assembly](milestones/1.0-m2b.md), [reference and media checks](milestones/1.0-m2c.md)
and [source comparison](milestones/1.0-m2d.md) are available. The [Word reconstruction tests](milestones/1.0-m3a.md)
now pass for the [Phase 3B pilot](milestones/1.0-m3b.md).
[Phase 3C](milestones/1.0-m3c.md) adds optional CAGE codes, protected
objects and simple formatting. [Phase 3D](milestones/1.0-m3d.md) verifies
mapped cover values, headers, footers and properties. [Milestone 3](milestones/1.0-m3.md) passed the pilot Word review. [Split export](../src/RoundTrip/README.md#export-a-modular-handbook) is available for the pilot.

The goal is to let an editor move a chapter, promote a subsection or reorder
appendices by editing one clickable outline. Keep the existing single-file
workflow as the default. Both workflows must produce the same Word structure
for the same content.

## Workflow selection

Use one reader, validator and Word builder. Select the comparison rules
with `mode` in the YAML header. New modular exports write `normalize`
explicitly. An omitted mode defaults to `normalize` and preview displays
the effective mode. Reject unknown values. Keep single-file behavior unchanged.

| Mode | Starting point | What a successful build proves |
| --- | --- | --- |
| `normalize` | Original Word document and approved template | Content, hierarchy, order, reference targets and document identity survived the supported formatting corrections. |
| `restructure` | Original Word document and approved template | Output matches the edited outline, active Markdown and document settings. The report accounts for differences from the original. |
| `create` (future) | Approved template and authored project | Output matches the authored project without a source snapshot. |

Use `mode: restructure` for the editing examples below. Changing the mode
never resets the source baseline. Allow outline preview without a snapshot,
but require a verified source and matching map for both initial build modes.
Recognize `create` as reserved and give a clear unsupported-mode diagnostic
until its own milestone. Never fall back to it when the source is missing.

Normalization can reapply heading styles, regenerate numbering and repair a
stale displayed reference whose target is known. A change in heading depth,
an ambiguous target or a suspected prose error requires review. Never guess
the intended hierarchy or destination. Block builds with substantive edits
in this mode and identify the edit and the option to use `restructure`.

Restructuring permits explicit additions, edits, moves, exclusions and
identity changes. An unlisted file still blocks final output. Both modes
enforce path safety, valid hierarchy, unique IDs, resolvable active links,
media integrity, marking checks and protected-object safeguards.

## What an editor changes

Export with `RoundTrip.exe export source.docx Handbook --split chapter`.
Open `Handbook/document.md` in a Markdown editor.

```markdown
# Chapters

- [Introduction](chapters/introduction.md)
- [Operation](chapters/operation.md)
  - [Startup](chapters/startup.md)
- [Maintenance](chapters/maintenance.md)

# Appendices

- [Test Data](appendices/test-data.md)
- [Parts](appendices/parts.md)
```

This example shows Startup after it has been split into its own file.
A chapter export initially keeps subsections in their chapter. Use
`--split 2` to separate second-level sections during export.

For example, `chapters/startup.md` could contain

```markdown
# Startup {#startup}

Review [Section](#maintenance) and [Table](#tbl-parts).

## Safety checks

Inspect the housing before applying power.
```

Here Startup is 2.1 and Safety checks is 2.1.1. Outdent Startup one level
and they become 3 and 3.1. Maintenance becomes 4. The files, IDs and links
stay put. Moving Parts above Test Data makes Parts appendix A.

## Document settings

Use optional YAML front matter at the start of `document.md`. See the
[unversioned example](../fixtures/modular/metadata/document.md) for the
compatibility case. New exports include the format version shown below.

```yaml
---
format_version: 1
mode: restructure
title: "Pump Handbook"
subtitle: "Installation and service"
document_number: "DEMO-001"
cage_code: "00123"
revision: "01"
revision_date: "2026-12-18"
status: "Draft"
organization: "Example Organization"
corporate_logo: "media/company-logo.png"
author: "Engineering Department"
prepared_by: "Technical Documentation Team"
approved_by: "Engineering Manager"
marking: "EXAMPLE ONLY"
template: "pump-handbook"
---
```

Write `format_version: 1` on new modular exports. This integer describes
the project layout and is independent of the application version and the
document revision. Treat an unversioned outline as version 1 for the early
fixtures. Leave single-file projects unchanged. Check the version before
interpreting other settings. Reject malformed or unsupported versions with
the supported range and instructions for finding a compatible reader.
Never rewrite a project during preview, validation or import. Future upgrades
must explain the changes, require explicit approval and preserve the original.
Test missing, supported, malformed and newer versions in Milestone 1.

Export the document-wide fields recognized by the Word profile. Include
their effective values in preview with the origin of each value. Parse
document fields as strings, retain leading zeros and reject duplicate or unknown
keys with line numbers. Do not pass front matter into the body converter.

The profile defines required fields and their Word destinations, including
properties, cover controls, headers and footers. Preserve source values
for omitted keys. Never infer a marking from content or use a blank value
to clear one. Surface conflicting source values for review. Block final
output for unresolved required fields, conflicting markings or settings
that cannot be applied consistently. Report intentional edits and verify
each mapped destination after reconstruction and fresh export. Keep
table marking rows and marked figures independent of document settings.
The snapshot still supplies layout, styles and protected objects.

### Word cover and Markdown front matter

On modular export, read the recognized cover values into the YAML header
of `document.md`. Keep the original Word cover in the immutable source
snapshot. On import, start with a copy of that cover and update only the
mapped values that changed. Keep its fonts, tables, spacing, graphics and
page layout. The YAML holds editable data. The source map records where
each value came from and where it appears elsewhere in Word.

Export each mapped value once and update all its destinations together.
Leave everything else on the Word cover in place. No separate inventory,
warnings or approval checks are required for unmapped cover elements.

- **Mac and lab VM.** Use dummy images for logos, signature images, stamps,
  graphics, barcodes and QR codes. Use sample text in text boxes. Match the
  expected dimensions and placement so layout tests are useful.
- **Work PC.** Use the local Word source or template containing the real
  cover elements. Keep those assets out of Git. No YAML entries or manual
  replacement of dummy images are needed when using the real template.

For 1.0, support title, document number, revision and marking on the pilot
profiles. The larger example shows optional fields to add as the profiles
support them. Emit only recognized fields actually present in the source.
Treat `template` as the profile identifier. Changing it does not migrate a
document. A cover revision is separate from the revision history in the body.

The [current importer](../src/RoundTrip/README.md#mapped-cover-values)
reads an explicit profile from the source map. Split export extracts the tagged Handbook profile.

Each supported profile specifies how to find a value and its copies. For
example, a title might use a tagged content control, the document number
a labeled table cell and the revision a custom document property referenced
by a footer field. Verify the expected tag, label or property before writing.
Preserve field instructions so Word can refresh them. If the cover says
revision 03 and the header says 02, show both locations and values. Block
final output until the discrepancy is resolved. Never silently pick one.

In `normalize`, block changed cover values and explain how to switch to
`restructure`. In `restructure`, show the old and proposed values before
applying edits. Digital signing and signature validation remain outside
RoundTrip. A signature image is only a visual element. Apply any required
digital signature to the finished document on the work PC.

### Optional corporate logo

The [pilot](../src/RoundTrip/README.md#replace-the-corporate-logo) accepts `corporate_logo` in the YAML header of
`document.md`. Resolve relative paths from the folder containing
`document.md`. A private project on the work PC can also point to a
local file outside the project, for example

```yaml
corporate_logo: 'C:\Branding\company-logo.png'
```

Use single quotes for Windows paths so backslashes stay literal. Keep
machine-specific settings and real branding out of the public repository.
This setting applies only to the logo. Existing outline path rules still
apply. Limit external file access to a local branding folder explicitly
chosen by the user. Reject network paths and links that escape allowed folders.

- Omit the key to keep the Word cover exactly as supplied. Export leaves
  the key unset by default. Never infer a local path from an embedded image.
- In `restructure`, embed the selected PNG or JPEG at the logo position
  identified by the template profile. Fit it inside the existing space
  without stretching or cropping. Keep unrelated images unchanged, even
  when they share the original image data. Record the change in the report.
- In `normalize`, preserve the original logo. If a replacement would change
  it, explain that the author must switch to `restructure`.
- If the file is missing, unreadable, invalid or outside the allowed folders,
  or if the template has no unambiguous logo position, stop the build and
  identify the setting and remedy. Never silently substitute a dummy logo.
- Keep builds offline. Reject URLs with guidance to save the image locally.
  [URL support](backlog.md) is a future option.

Test with two dummy logos of different proportions. Verify both path forms,
the omitted setting and failure cases. Move the generated DOCX away from
the image file and open it offline in Windows Word to confirm the logo is
embedded and the cover layout is intact.

### Cover milestones and tests

1. **Read and preview.** Use synthetic cover examples first. Show the
   effective values and their sources. Keep revision `"01"` intact.
2. **Validate.** Test missing values, conflicting copies, unknown fields,
   and the same title change in both modes.
3. **Rebuild.** Use a hand-authored map to check that only approved text
   changes. Compare cover layout, fields, dummy images, text boxes, headers
   and footers against the source.
4. **Export.** Extract the map and YAML from each supported profile.
   Re-export the rebuilt Word file and compare values with the intended edits.
5. **Review in Windows Word.** Refresh fields, verify the displayed values
   and inspect both covers for clipping, shifted logos and extra pages.

## Outline and file rules

- Use one required Chapters group followed by optional Appendices and
  Excluded groups, in that order.
  Allow blank lines and comments. Accept only nested bullet lists of local
  Markdown links in each group. Reject unexpected content so prose cannot
  disappear during assembly. Group headings and link labels are editorial.
  The linked file supplies the printed title. Warn on stale labels.
- Use two spaces per nesting level. Visit each file once in outline order,
  emitting its complete content before its listed children. Each child starts
  one level below its listed parent, regardless of the last heading in that
  parent's file. To interleave local and separate subsections, split the
  remaining local subsections into sibling files.
- Start each file with one unnumbered H1. For chapters, add the outline
  nesting depth to each local heading level. Reject skipped levels and
  levels beyond the Word profile's supported range. Keep heading-like text
  inside code blocks intact.
- Treat each top-level appendix H1 as the appendix title. Local H2s and
  direct child files start sections A1, A2 and so on. Translate these into
  the current appendix title and section markers during assembly. Assign
  letters by order. Reserve explicit letter overrides for a later revision
  if fixed external references require them.
- Resolve outline paths from the project root and image paths from the
  containing file. Normalize to project-relative paths before conversion.
  Reject absolute includes, escapes through parent paths or symlinks,
  case collisions, repeated files and recursive outlines. Report unlisted
  Markdown files in the content directories to catch accidental omissions.
- Generate readable filenames without sequence numbers. Resolve duplicate
  names deterministically and respect Windows filename rules. Never rename
  files as a side effect of building.

### Adding and excluding sections

Add a new file such as `chapters/shutdown.md` with a single H1 and link
it beneath Operation after Startup. It becomes 2.2. No original Word
section or source-map entry is required. Apply the destination profile,
validate IDs, media and references, and reject invented locked markers.
Copy external files and their assets into the project before linking them.

Move a file and its nested entries under `# Excluded` to omit that subtree
intentionally. Local subheadings move with their file. To omit one local
subheading independently, split it into its own linked file first.
Keep excluded files on disk and list them in preview and build reports.
Exclude their content from numbering, contents, lists and Word output.
Reinstate them by moving their links back. Still check path safety,
existence and uniqueness across all groups. Block active references to
excluded targets and identify both locations. A missing source-bound
object still requires review under the existing final-output safeguard.
Retain the project for reuse since re-exporting the reduced Word document
cannot recover excluded files.

## Conversion report

Capture a source inventory before export transforms the content. Record
stable identities, parent and order, document settings, text and media
digests, reference targets and protected objects in the versioned map.
Keep generated labels separate from authored text. Flag uncertain matches
for review instead of silently pairing similar headings.

Compare the source to the proposed assembly during validation, then compare
the assembly to the staged DOCX before publishing. The second comparison
must pass in both modes. An approved omission cannot excuse unrelated loss.
For example, excluding Operation should remove Startup and the pump layout,
while preserving the Maintenance text and the spare parts table.

Write a per-run Markdown report alongside the output, including for blocked
builds when the destination is writable. Otherwise explain the failure
directly to the user. Record outcome and verification stage along with

- application version, commit or build ID, operating system and Pandoc version
- template ID and version, project format version and conversion mode
- source DOCX SHA-256 and Word version when Word automation runs

Mark unavailable details explicitly. Keep machine-specific details out of
authored Markdown. Check these fields in Milestone 3.

Summarize preserved items and list each correction, addition, edit, removal,
relocation and unresolved issue with the old and new locations, reason and
severity. Distinguish explicit exclusions from unexplained loss. Use relative
paths and IDs. Avoid copying source paragraphs into the report. On failure
leave existing Word output untouched. Mark field results and pagination
pending until verified in Word.

## Calling RoundTrip from another program

Release 1.0 should let test scripts run the converter unattended. The
[local web application](web-workspace.md) will use the same commands later.
Keep the current commands and human-readable output working. The
[linter](../src/RoundTrip/Lint/README.md) already writes JSON. The following
requirements for the other commands are planned.

- Use consistent arguments and document each command's exit codes. Accept
  paths with spaces. Run without keyboard input, dialogs or a running copy
  of Word. Report missing input instead of waiting for a prompt.
- Offer an optional JSON result file. Include the result format version,
  operation, outcome, output files and findings. Each finding should give
  a stable code, severity, explanation and suggested fix. Include the file,
  section and line or Word location when known. Preserve existing linter
  reports and exit codes.
- Keep progress messages separate from the final result. A caller must be
  able to detect failure even if the program cannot write the result file.
  Detailed progress updates can wait until a caller needs them.
- Give each run its own temporary folder. Prevent competing writes to the
  same destination. Keep validation and conversion rules in .NET so all
  callers get the same decisions.

Test each new command from a script with standard input closed. Check success,
invalid input and an unwritable destination. Verify the exit code, available
JSON and output files agree. Repeat with the packaged Windows executable
before release. No Python server or .NET project split is needed for 1.0.

## Conversion design

Keep shared assets in `media/`. Store the immutable `source.docx`,
`source.sha256` and versioned `document.map.json` under `.roundtrip/`.
The map tracks source identities and protected objects for diagnostics.
The outline alone determines order and nesting. Reuse source integrity
checks, staged export and overwrite safeguards. Reject ambiguous projects
containing both `body.md` and `document.md` at the root.

Build one assembly layer before the existing Markdown checks and Word
conversion. Parse blocks with source locations, resolve the outline, adjust
headings and appendix markers, normalize assets, then validate references
across the whole document. Preserve a mapping from assembled lines to the
original file, line and heading path. Feed the same assembled Markdown to
check, import and flatten. Generate contents and numbering once per build.

Use explicit heading IDs such as `{#startup}` for stable targets. Preserve
existing caption IDs. Generate unique IDs at split export for headings that
lack them and rewrite known internal links while the original targets are
available. Keep legacy slug resolution for unambiguous links. Detect duplicate
IDs and collisions after Word bookmark normalization and truncation. Verify
that IDs survive Word import and fresh export using the bookmark and projection
code. Never resolve an ambiguous target by choosing the first match.

Split only at complete block boundaries. Keep comments attached to their
targets, captions with their objects and locked markers with their original
source identities. Preserve material before the first heading through the
existing front matter handling. If a requested split crosses a protected
range or leaves content without a destination, stop with the source location
and a suggested coarser split. Never discard content silently.

## Milestone 0 — Test fixtures and acceptance criteria

See the [test runner and baseline results](../fixtures/modular/README.md).

Before writing production code, establish a passing single-file baseline
and a failing test for the first modular behavior.

1. Run `checks/check_sample.py`, `checks/check_errors.py` and
   `checks/check_locked.py` with their existing inputs. Record tool versions,
   expected warnings and any pre-existing failures. Resolve discrepancies
   before treating the results as a baseline.
2. Hand-author the Handbook example and its single-file equivalent.
   Write expected outlines, diagnostic locations and reference targets
   independently of the future exporter. Give every case a stable name.
3. Build a test runner that compares ordered headings, paragraph and table
   content, image identities, captions, bookmark targets, field instructions
   and protected objects in DOCX XML and package relationships. Ignore
   incidental differences such as ZIP timestamps and generated relationship
   IDs while checking the content those relationships resolve to.
4. Prove the comparator catches a deleted paragraph, a swapped reference
   target and a missing protected object in deliberately altered copies.
   Check that an unchanged baseline passes.

### Planned fixtures

| Under `fixtures/modular/` | Cases |
| --- | --- |
| `valid/` | Chapter and nested outlines, duplicate titles with distinct IDs, media, captions, comments and appendices |
| `invalid/` | Missing, repeated, circular and unsafe includes, filename collisions, invalid depths, broken links, duplicate IDs and damaged markers |
| `expected/` | Reviewed outlines, flattened Markdown, diagnostics and Word content inventories keyed by case name |
| `reorganization/` | Before and after outlines for moves, promotion, demotion, insertion, deletion and appendix swaps |
| `roundtrip/` | Single-file controls and reproducible DOCX inputs with cross-references and protected objects |

**Exit criteria.** The baseline and comparator self-tests pass. The first
preview test expects Startup at 2.1 and fails because the outline command
is absent. A missing executable, dependency or fixture is a setup failure.
Keep future cases explicitly pending until their milestone and report
them separately from passing tests.

Run the [paired workflow cases](../fixtures/modular/expected/workflows.json)
against the same source in both modes. Compare the decision and report
entries. Keep them pending until validation and reconstruction are available.

## Milestones 1–5

For each behavior, run the test first and verify the reason for failure.
Implement the smallest change that passes, then refactor and rerun the
single-file suite and all active modular cases. Advance only when they pass.

**Zero silent data loss.** Account for every source block and protected
object as preserved, intentionally transformed or explicitly reported.
For reorganization tests, compare against the reviewed list of intended
changes. Any unexplained omission, duplication or retargeted reference
fails the test, even when total counts match.

1. **Reader and outline preview.** Use the Milestone 0 fixtures to build a project
   loader and a location-aware outline parser. Add `RoundTrip.exe outline Handbook`
   to display effective mode, resolved numbering, titles, paths, counts and warnings.
   Verify reorder, promotion, invalid nesting and path handling before Word
   generation is involved.
2. **Assembly and validation.** Add `RoundTrip.exe check Handbook` for modular
   projects. Compare against a fixture map and preview the mode-specific
   report. Extend MarkdownCheck and Contents to consume assembled content
   and map errors back to files. Add `RoundTrip.exe flatten Handbook handbook.md`
   for inspection. Rebase image paths for the destination and document that
   media and protected objects still depend on the project. Verify the
   flattened result against a hand-authored single-file equivalent.
3. **Word reconstruction.** Route `RoundTrip.exe import Handbook rebuilt.docx`
   through the shared layer. Adapt Draft, Assembly, Supplements, References,
   Projection and the Lua filter where needed. Verify bookmarks, cross-file
   links, appendix resets, locked objects and existing `-Final` behavior.
   Verify staged output and write the conversion report.
4. **Split export.** Add `--split chapter` as an alias for depth 1 and
   `--split N` for depths 1 through 6. Count appendix titles as depth 1.
   Capture the source inventory and emit the default mode. Split the
   existing projection at eligible headings through the requested
   depth. Retain deeper headings locally. If six numbered levels occur
   below an appendix title, split its first numbered sections into files
   even at depth 1 to avoid a seventh Markdown level. Validate the staged project before
   publishing it. Compare export, import and fresh export for both layouts.
   Require byte-identical authored Markdown from two exports of the same input.
5. **Release checks and guides.** Add CLI help, README examples, linter
   guidance and a Windows review checklist. Explain that after edits in Word,
   users should export to a fresh project. Automatic merging and shared
   includes across projects are outside the first release. Complete the
   [release checks](roadmap.md#release-10-boundary) with a representative real
   document in both modes on Windows. Follow the [Phase 5B plan](phase-5b.md)
   for template compatibility and final acceptance. Use the
   [testing strategy](testing-strategy.md) throughout development.

## Milestone 2 sub-phases

Use the [test commands and report contract](../fixtures/modular/README.md#phase-2-assembly-tests)
to run each group independently. Keep the previous groups passing.

| Sub-phase | Deliverable |
| --- | --- |
| 2A | Prepare fixtures and executable acceptance tests. Confirm the CLI rejects the two new command forms for the expected reason. |
| 2B | Implement body assembly and safe, repeatable flattening. |
| 2C | Resolve references and media across files. Map diagnostics back to the original section, file and line. |
| 2D | Compare the edited project with the source inventory. Test workflow rules and report decisions. |
| 2E | Repeat the full regression suite on macOS and the packaged Windows build. Require all Phase 2 cases to pass. |

## Later milestone — Create from scratch

See the [create-mode implementation plan](create-mode.md) and the
[Markdown authoring reference](markdown-specification.md). During 1.0, keep
source comparisons separate from outline assembly and output verification.
Keep template layout separate from authored content. This lets a future
build reuse those steps without relaxing source checks for existing modes.

Require an explicit `create` mode and approved template. Initialize an
outline and required settings without a source map. Reject source-bound
locked markers. Verify the finished document against the authored project
and record that no source comparison applied.

## Acceptance checks

| Scenario | Required result |
| --- | --- |
| Existing single-file projects | Existing sample, error and locked-object checks still pass. Existing commands and folder layout remain available. |
| Normalize an unchanged cover | Recognized values appear in YAML. The rebuilt cover retains the original values and formatting. |
| Restructure with a new title and number | The cover, mapped properties, headers and footers agree after Word refresh and fresh export. Unmapped content survives. |
| Cover conflict or unsupported mapping | Report affected locations and block final output until required values can be applied consistently. |
| Sample at depths 1 and 2 | Preserve four main headings, both appendices, 15 captions, 10 references and the expected warnings. Compare semantic structure and field targets. |
| Move, promote and rename Startup | Only the outline and intentional title edit change. Numbering updates and references still reach the same target after re-export. |
| Swap appendices | Letters, section numbering, captions and references follow the new order. |
| Add Shutdown from a new file | Section 2.2 uses the project styles and links to Maintenance without a source-map entry. |
| Exclude Operation and Startup | Maintenance becomes 2. Preview lists both omissions. Restoring both entries reproduces the original outline. |
| Exclude Maintenance alone | Startup line 3 reports a reference to an excluded target and blocks assembly. |
| Missing file, duplicate ID, broken image or invalid heading | Block import before writing output. Identify the file, line, section and corrective action. Include both locations for conflicts. |
| Unlisted file or missing locked marker | Warn during drafting and block final output. Reject duplicate or unknown locked identities. |
| Corrupt source hash, unsafe include or interrupted export | Leave existing files intact and publish no incomplete project. |
| Development and acceptance | Run quick checks on the Mac. On Windows, run the full suite at each milestone and verify Word fields, contents, lists, numbering and navigation after reconstruction. |

Example diagnostic

```text
chapters/startup.md:3 — 2.1 Startup
Unknown table target #tbl-parts. Check the caption ID and whether
appendices/parts.md is listed in document.md.
```

Keep Word automation optional. The preview, validation, flattening and
conversion steps must run without launching Word.
