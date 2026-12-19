# RoundTrip release roadmap

## Current status

**Release 1.0 · Milestone 3 is in progress. Phase 3E is next.**

[Phase 3D passed](milestones/1.0-m3d.md). The pilot can rebuild a Word
document from a modular Markdown project and keep mapped cover values,
headers, footers and document properties in sync. A prepared source
inventory is still required. Automatic split export comes in Milestone 4.

**Next up** — Check that conversion reports explain what changed and
that a failed publication leaves existing files intact.

## Release 1.0 progress

| Milestone | Objective | Status |
| --- | --- | --- |
| [0](#milestone-0-breakdown) | Establish test documents and acceptance criteria | ✅ Complete |
| [1](#milestone-1-breakdown) | Read a modular outline and preview the document structure | ✅ Complete |
| [2](#milestone-2-breakdown) | Assemble Markdown and validate content, links and images | ✅ Complete |
| [3](#milestone-3-breakdown) | Rebuild and verify a Word document | 🟡 In progress |
| 4 | Export Word into separate Markdown files | ⬜ Planned |
| 5 | Verify release readiness and finish user guides | ⬜ Planned |

## Milestone 3 breakdown

| Phase | Objective | Status |
| --- | --- | --- |
| [3A](milestones/1.0-m3a.md) | Build reconstruction tests and confirm the original import failures | ✅ Complete |
| [3B](milestones/1.0-m3b.md) | Rebuild the modular Handbook and verify the staged Word file | ✅ Complete |
| [3C](milestones/1.0-m3c.md) | Preserve protected objects, CAGE codes and basic formatting | ✅ Complete |
| [3D](milestones/1.0-m3d.md) | Synchronize mapped cover values, headers, footers and properties | ✅ Complete |
| 3E | Verify conversion reports and handle publication failures | ⏭️ Next |
| 3F | Complete the Windows Word review and close Milestone 3 | ⬜ Planned |

## What remains

- **Phase 3E** — Check [conversion reports](modular-markdown.md#conversion-report)
  for successful and blocked builds. Test locked destinations, unwritable
  folders and interrupted writes. Verify that no partial DOCX is published.
- **Phase 3F** — Run the full Windows regression suite. In desktop Word,
  check navigation, numbering, links, layout and field refresh. The Phase 3D
  save checks left visual review and independent footer recalculation open.
- **Milestone 4** — Generate `document.md`, separate section files, media
  and the source inventory from Word. Extract recognized cover settings
  and mappings. Rebuild and export again to check that content survives.
- **Milestone 5** — Finish CLI help, examples, linter guidance and the
  Windows checklist. Measure performance, test the distribution package
  and complete the [release checks](#release-10-boundary).

See the [implementation plan](modular-markdown.md#milestones-15) for the
detailed sequence and the [testing strategy](testing-strategy.md) for
the Mac and Windows checks.

## Completed milestones

The phase labels for Milestones 0 and 1 group the work retrospectively.
Each had one completion report. Milestone 2 follows the original phase plan.

### Milestone 0 breakdown

| Phase | Objective | Status |
| --- | --- | --- |
| [0A](../fixtures/modular/README.md) | Create the synthetic Handbook and hand-write the expected outline and combined Markdown | ✅ Complete |
| [0B](milestones/1.0-m0.md#results) | Establish the single-file baseline for numbering, references, diagnostics and protected objects | ✅ Complete |
| [0C](milestones/1.0-m0.md#results) | Prove the comparison catches missing text, redirected references, changed images and deleted charts | ✅ Complete |
| [0D](milestones/1.0-m0.md#handoff) | Confirm the first preview test fails because the CLI lacks the outline command | ✅ Complete |

[Milestone 0 report](milestones/1.0-m0.md) · All 47 baseline checks passed on both platforms.

### Milestone 1 breakdown

| Phase | Objective | Status |
| --- | --- | --- |
| [1A](milestones/1.0-m1.md) | Read document settings, chapter links, appendices and exclusions from `document.md` | ✅ Complete |
| [1B](milestones/1.0-m1.md) | Preview heading order, nesting and numbering without Word or a source snapshot | ✅ Complete |
| [1C](milestones/1.0-m1.md) | Report invalid paths, heading errors and warnings in the console and JSON | ✅ Complete |
| [1D](milestones/1.0-m1.md) | Verify the preview, file safety and existing conversion workflow on Mac and packaged Windows builds | ✅ Complete |

[Milestone 1 report](milestones/1.0-m1.md) · The preview placed Startup at 2.1 under Operation, passing the test introduced in Milestone 0.

### Milestone 2 breakdown

| Phase | Objective | Status |
| --- | --- | --- |
| [2A](milestones/1.0-m2a.md) | Prepare 48 acceptance cases and confirm which commands were missing | ✅ Complete |
| [2B](milestones/1.0-m2b.md) | Combine active sections into one Markdown file without overwriting existing work | ✅ Complete |
| [2C](milestones/1.0-m2c.md) | Check cross-file references and images and identify the source section, file and line | ✅ Complete |
| [2D](milestones/1.0-m2d.md) | Compare edits with the source and enforce normalization, restructuring and final checks | ✅ Complete |
| [2E](milestones/1.0-m2.md) | Repeat the full regression suite on macOS and the packaged Windows build | ✅ Complete |

[Milestone 2 report](milestones/1.0-m2.md) · All 48 acceptance cases and 21 additional checks passed on both platforms.

## Future releases

The order below is proposed. No delivery dates have been set.

| Release | User outcome | Stopping point |
| --- | --- | --- |
| [1.1 · Site installation guides](site-guides.md) | Select procedures from several documents and build one guide per site. | Three guides share one procedure and retain distinct hardware instructions. |
| [1.2 · Document quality](document-quality.md) | Check an existing document against team standards and review proposed changes. | A reviewer can locate each issue and compare the proposed result before publishing. |
| [1.3 · Team distribution](team-distribution.md) | Hand a reproducible project to a teammate. | A second machine can verify and rebuild it offline. |
| [2.0 · Local web application](web-workspace.md) | Launch a Python application on a Windows workstation and assemble a guide in the browser, offline. | Browser and command line produce equivalent documents and diagnostics. |

After 1.0, evaluate [creation from Markdown](create-mode.md) alongside
the site guide pilot. Prioritize independent templates, generated lists,
revision history, image sizing and [emoji-labeled instructions](markdown-specification.md#semantic-formatting).
Keep the 1.1 pilot independent of the create-mode delivery date.

The first graphical interface will run on one person's computer. During
1.x, keep the [command line usable from other programs](modular-markdown.md#calling-roundtrip-from-another-program).
Python packaging and browser work belong to 2.0. Consider shared hosting
in 2.x only if the team needs it.

## Release 1.0 boundary

Start with one source DOCX and a supported template profile. Keep the existing
single-file workflow. Add modular export, a clickable outline, document settings,
source linting, assembly checks and a report of actual changes.
For supported templates, [extract cover values into Markdown](modular-markdown.md#word-cover-and-markdown-front-matter)
and reuse the original Word cover layout when rebuilding. Use dummy cover
images for development and the actual local template on the work PC.
Allow an optional [local corporate logo](modular-markdown.md#optional-corporate-logo)
when restructuring. Keep URL downloads in the backlog.

- **Normalize** preserves authored content, order and identity while correcting
  supported styles, numbering and references with known targets.
- **Restructure** accepts intentional edits, new sections, exclusions and
  reordering. Verify the rebuilt document against the edited project.

### Release acceptance criteria

Ship Release 1.0 when all of the following are verified.

- Both workflows complete on a representative real document on an authorized Windows work PC.
- Desktop Word opens the results without repair. Refreshed fields and references are correct.
- Independent re-export shows no unexplained loss. Two unchanged exports produce byte-identical authored Markdown.
- Unsafe final builds are blocked and known limitations are documented.

## Keeping the work bounded

- During 1.0, add work only to fix defects, prevent loss or meet the stated
  release checks. Keep new ideas in the relevant brief or the
  [unscheduled backlog](backlog.md).
- Keep Word automation optional and validation callable independently of
  the CLI. Version the project format, keep authored files separate from
  outputs and use portable relative paths. Give referenced items stable IDs.
- Expand the next brief into tests and milestones only after the current
  release passes. A real installation guide should drive the 1.1 design.
  Defer general frameworks, inline conditional logic and service integrations
  until a concrete use case requires them.

## Reference documents

- [README](../README.md) and [Markdown authoring reference](markdown-specification.md)
- [Test fixtures and baseline](../fixtures/modular/README.md) and [milestone report template](milestone-report.md)
- [Engineering plan and earlier Word review evidence](../pandoc-plan.md)
