# Modular Markdown test controls

Run from the repository root with Python 3, lxml, .NET 10 and Pandoc 3.13
on PATH or PANDOC set to the executable.

```sh
dotnet build src/RoundTrip
python3 checks/check_modular.py
python3 checks/check_modular.py --preview
```

To exercise the packaged Windows build instead of the Debug DLL, use
PowerShell at the checkout root with Python 3, lxml and Pandoc 3.13.
Set PANDOC to the extracted executable if needed. The test scripts run
on the test machine and do not require a .NET SDK in this mode.

```powershell
$env:PYTHONUTF8 = '1'
Remove-Item Env:ROUNDTRIP_STYLES -ErrorAction SilentlyContinue
python checks/check_modular.py --exe .\tools\windows\RoundTrip.exe
python checks/check_modular.py --exe .\tools\windows\RoundTrip.exe --preview
```

The default run generates fresh inputs in a temporary directory using
make_thin.py and make_locked.py. It runs the sample, error and protected
object checks, compares warnings to roundtrip/warnings.txt, compares two
imports and tests deliberate mutations. The comparison covers ordered
Word body XML and referenced payloads. It ignores ZIP metadata and
relationship IDs. It is strict about XML structure and does not check
pagination, unreferenced parts or Word-rendered fields.

The preview command verifies the numbered entries in expected/outline.txt
and runs check_outline.py against disposable copies. It checks reorganization,
metadata, invalid paths, warnings, heading levels and JSON reports without
a source snapshot. The file symlink case runs on macOS. For a Windows
junction check, point a test project's subdirectory at a separate synthetic
content folder using New-Item -ItemType Junction. Including a file through
that junction must fail at the referring outline line.

## Phase 2 assembly tests

From the repository root, use Python 3.10 or later with Pandoc on PATH or
set PANDOC to the absolute executable path. Use the same build as above.

```sh
python3 checks/check_assembly.py --fixtures-only
python3 checks/check_assembly.py
python3 checks/check_flatten.py
python3 checks/check_workflows.py
python3 checks/check_references.py
```

For the packaged Windows CLI use

```powershell
python checks/check_assembly.py --exe .\tools\windows\RoundTrip.exe
python checks/check_flatten.py (Resolve-Path .\tools\windows\RoundTrip.exe).Path
python checks/check_workflows.py (Resolve-Path .\tools\windows\RoundTrip.exe).Path
python checks/check_references.py (Resolve-Path .\tools\windows\RoundTrip.exe).Path
```

The full run covers phases B, C and D. The three companion scripts add 21 focused checks.
The [runner](../../checks/check_assembly.py) prepares 48 disposable projects.
Use `--phase B`, `--phase C` or `--phase D` to isolate a group.

| Group | Cases | What must hold |
| --- | ---: | --- |
| B | 8 | Flatten the Handbook and five edited outlines, produce identical bytes twice and preserve existing output. |
| C | 16 | Resolve cross-file links and media, handle renames and code fences, report both ends of conflicts and reject a broken flatten without writing output. |
| D | 24 | Enforce source integrity, metadata, locked markers, section boundaries, draft and final rules and seven paired workflow decisions. |

Exit 0 means all selected checks passed. Exit 1 means failed assertions or
missing modular commands. Exit 2 means the setup or harness failed. The
fixture-only run builds the inputs and tests the comparison helpers without
running RoundTrip. It cannot establish feature support. The normal run first
checks that the Phase 1 Handbook preview works. When it sees the legacy usage
exception, it reports the command once and marks the dependent cases blocked.
An unsupported command never counts as a correct validation failure.

### Test contract

- Pandoc creates a temporary DOCX from [the reviewed body](expected/flat.md).
  The [map fixture](expected/source-map.json) supplies section identities,
  settings and expected links. The runner fills in SHA-256 values before
  applying edits. Text hashes use UTF-8 with LF endings. The temporary
  DOCX is a source integrity control for Phase 2. It has no corporate
  template, approval data or Word-rendered field results.
- `flatten PROJECT OUTPUT.md` writes only the assembled body. Compare exact
  text after normalizing line endings. Resolve image links from the output
  folder. On refusal, preserve all existing files and identify the problem.
- `check PROJECT --report FILE.json [-Final]` uses the outline report's
  version 1 envelope. A blocked validation returns 1 and an error finding.
  Include a code, severity, message, fix and source location. Refer to
  [the negative cases](expected/diagnostics.json) for expected tokens,
  section titles and related locations. Report files relative to the project
  and lines starting at 1, including any YAML header.
- The comparison report uses `changes` entries with `kind` and
  `target` and effective `settings` entries with a `value`. Report edits
  even when the chosen mode blocks them. The test runner checks the
  decision independently of the report text.

## Milestone 3 reconstruction tests

Use the same dependencies and CLI as the assembly suite. From the repository
root, check the synthetic controls first, then run the import tests.

~~~sh
python3 checks/check_reconstruction.py --fixtures-only
python3 checks/check_reconstruction.py
python3 checks/check_modular_content.py
python3 checks/check_cover.py
~~~

~~~powershell
python checks/check_reconstruction.py --exe .\tools\windows\RoundTrip.exe --fixtures-only
python checks/check_reconstruction.py --exe .\tools\windows\RoundTrip.exe
python checks/check_modular_content.py --exe .\tools\windows\RoundTrip.exe
python checks/check_cover.py --exe .\tools\windows\RoundTrip.exe
~~~

Here `--fixtures-only` runs the Phase 2 final check for each workflow and
verifies the Word comparator. It requires a working CLI. The complete run
also calls `import PROJECT OUTPUT.docx -Final` with standard input closed.
The [initial failures](../../docs/milestones/1.0-m3a.md) are now covered by the
[Phase 3B results](../../docs/milestones/1.0-m3b.md). The 16 workflow cases produce
eight verified DOCX files and eight expected refusals. Four additional
CAGE cases test a labeled value, a standalone value, inheritance and a
blocked normalization edit. The [content tests](../../checks/check_modular_content.py)
check protected blocks, related payloads, invalid markers and formatting.

The [cover suite](../../checks/check_cover.py) checks synchronized updates,
inherited settings, conflicting copies and invalid selectors. It includes
both simple fields and the run-based form Word can write on save.

For desktop review, add `--review-dir` with a fresh private folder. The
additional staged-loss test requires the .NET 10 SDK and builds a temporary
copy that changes a mapped header, deletes the parts table or changes a chart value before verification.

~~~sh
python3 checks/check_reconstruction.py --review-dir private/handbook-review
python3 checks/check_staged_loss.py private/handbook-review
~~~

The tests create a disposable DOCX from the synthetic shell, give it two
identically titled headings with distinct bookmarks and bind its checksum
to the map. They check the project stays unchanged. The Markdown
report beside `OUTPUT.docx` is `OUTPUT.report.md`. Both successful and
blocked attempts must identify the workflow, change kind and targets.
Desktop field review and fault injection run separately.

### Pending Word cases

For [workflow comparisons](expected/workflows.json), start with a clean
Handbook Word control and the settings in metadata/document.md. Apply any
sourceEdit before capturing the baseline. Apply outline or settings changes
after export. Run each case twice, overriding only mode in the header.
Inject stagedEdit only in the test harness before output verification.
Check the final-build decision and require the listed report item even
on blocked builds. For stale-number verify the regenerated field still
targets tbl-parts and check its displayed number after Word refresh.
For unchanged verify every source item survives. Separately verify that
omitting mode selects normalize and that create is rejected until supported.

Use a fresh copy of valid/Handbook for each case. Replace document.md
with one outline from invalid/ or reorganization/. For insert only, also
copy reorganization/chapters/shutdown.md into chapters/. Never edit a map
to register it. The references in Startup must still work. For exclude,
check both Operation and Startup are reported as excluded, then restore
the original outline and compare to the original preview.

expected/cases.json records changed outline entries, target IDs and
diagnostic locations. Numeric locations are one-based. Diagnostics default
to document.md unless another file is named. expected/flat.md is the
hand-authored body control with media paths relative to the project root.

Use metadata/document.md as a separate replacement outline. Check the same
numbering, exact revision string including the leading zero, and the
document settings described in the [plan](../../docs/modular-markdown.md).
The metadata block must never appear as body text. Use the stale-number result for the desktop field check. The separate
fault-injection test covers post-assembly deletion in both modes.

## First baseline

macOS, .NET SDK 10.0.405, Python 3.15.2, lxml 6.2.1 and Pandoc 3.13.
The sample, 22 diagnostics, seven protected-object checks and three expected
warnings matched. Repeat import and relationship renaming compared equal.
Paragraph deletion, swapped REF instructions, changed image bytes and
chart removal were detected.

## Publication checks

Run `python checks/check_publication.py` from the repository root. On Windows
append `--exe tools/windows/RoundTrip.exe`. On the development Mac also run
`python checks/check_interruption.py` with the SDK and Pandoc available.
It modifies disposable builds to interrupt publication, simulate a full
disk and introduce a competing writer.

## Split export

Run `python checks/check_split.py` after building locally or add
`--exe tools/windows/RoundTrip.exe` on Windows. Add `--review-dir` with a
new private directory to keep the synthetic source and both layouts.
Use `rebuilt1.docx` and `promoted.docx` for the Word review. Expect
revisions 01 and 02 respectively and Maintenance numbers 3 and 4.

## Release checks

[Handbook.docx](Handbook.docx) is a synthetic Word example generated by
`make_handbook` in [check_release.py](../../checks/check_release.py).
It has mapped cover fields and a picture named CorporateLogo that shares
the pump diagram's image part. The two tiny square test images in
`fixtures/media` have different proportions from the original slot.
[Try it on Windows](../../tools/windows/README.md#try-split-export).

Run `python checks/check_release.py` after a local build or append
`--exe tools/windows/RoundTrip.exe` on Windows. Use a new `--review-dir`
to keep the outputs. Review output6.docx (PNG) and output7.docx (JPEG).
Look for a square cover image and an unchanged wide body diagram.

## Appendix bookmark regressions

With the usual Python and Pandoc setup, run from the repository root.
Use a fresh output directory. On macOS omit the `--exe` option to use
the Debug build.

~~~powershell
python checks/check_template_cases.py --exe tools/windows/RoundTrip.exe --review-dir private/ranges
python checks/check_boundaries.py --exe tools/windows/RoundTrip.exe
~~~

The first script tests the overlapping bookmarks in both layouts. It also
checks six-level appendix export, repeated headings and the outstanding
caption finding described in the [5B plan](../../docs/phase-5b.md).
The historical `--baseline` option is for the pre-5B.2 binary only.

In a signed-in Windows session with desktop Word, refresh a synthetic
rebuild and test its saved positions through another export and rebuild.

~~~powershell
.\checks\Invoke-WordFieldReview.ps1 -Source private/ranges/partial-split.docx -Output private/ranges/word.docx -Passes 2 -ReviewHandbook
python checks/check_template_cases.py --exe tools/windows/RoundTrip.exe --word-saved private/ranges/word.docx
~~~

## Template style profiles

Run from the repository root. Use fresh output directories and the same
setup as the appendix bookmark tests.

~~~powershell
python checks/check_profiles.py --exe tools/windows/RoundTrip.exe --review-dir private/profiles
~~~

Omit `--exe tools/windows/RoundTrip.exe` to use the macOS Debug build.
The test compares the same content with default styles and two different
sets of style IDs. It checks single-file export, split depths 1, 2 and 6,
reconstruction, the deepest reference, caption fields and fresh export.
It also rejects invalid maps. For desktop Word verification, refresh
`Example-2.docx` and `Renamed-2.docx` in the review directory using the
same review script as above and separate output names. Confirm the deepest
reference displays A1.1.1.1.1.1 and the parts table displays B1 followed by
the separator and 1 in both outputs.

## Repeated heading tests

Run from the repository root with the synthetic Handbook prerequisites.
Choose a new review folder. Omit the executable option for the Mac Debug build.

~~~powershell
python checks/check_repeated_headings.py --exe tools/windows/RoundTrip.exe --review-dir private/repeated
~~~

Both Results headings have different instructions. The test swaps them,
checks bookmark destinations and rebuilds from a fresh export. It also
covers headings without prior bookmarks and refuses conflicting IDs.
Use the Word review script above on `linked-single.docx` and
`linked-split.docx`. After refresh, verify the inlet reference reads A2
and leads to the inlet instructions. The outlet reference should read A1
and lead to the outlet instructions.

## Appendix caption tests

Run from the repository root with a fresh review folder.

```powershell
python checks/check_appendix_captions.py --exe tools/windows/RoundTrip.exe --review-dir private/captions
```

On macOS omit `--exe` and its value to use the Debug build. Both layouts
must report two corrections and pass a fresh lint. The negative cases
cover missing, conflicting and unmapped headings and a wrong sequence.
In desktop Word, update fields twice in copies of `normal-split.docx`
and `second-split.docx`. Check that the table and figure each show B1‑1
in the first copy and B2‑1 in the second. The table link must agree.

## Shared image tests

Run from the repository root with a fresh output folder.

```powershell
python checks/check_reused_images.py --exe tools/windows/RoundTrip.exe --review-dir private/reused
python checks/check_modular_content.py --exe tools/windows/RoundTrip.exe
python checks/check_template_cases.py --exe tools/windows/RoundTrip.exe
```

On macOS omit the executable arguments to use the Debug build. The first
test generates an EMF rectangle and reuses one part for the cover and two
body drawings. Check the original bytes, IDs and widths after two imports
in each layout. Use copies of `single1.docx` and `split1.docx` for desktop
Word refresh. The second body drawing should be half the first one's width.
The other checks cover numbering order, footnote notices, nested formatting,
table structure and live references following a repeated bookmark target.

## Visual style regression

Run `python checks/check_visual_styles.py --exe tools/windows/RoundTrip.exe`
on Windows or omit the executable arguments for the Mac Debug build.
Two synthetic style sets exercise single-file and split import. Check that
the [example caption map](../../checks/work-pc/captions.example.json) and
renamed roles preserve both caption styles across two cycles. Verify that
first paragraph styles survive, edited cell text replaces
the original, and an unchanged table shape retains widths, grid borders,
header rules and column styles. Adding a row must keep the new content
without copying the old row layout by position.
