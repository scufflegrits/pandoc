# RoundTrip release roadmap

Help teams maintain technical procedures in Markdown and deliver reliable Word
documents using approved templates. The first release should be useful even
if development stops there.

The [README](../README.md) describes what works today. The
[engineering plan](../pandoc-plan.md) records converter design and Word review
evidence. This roadmap sets priorities. Later versions express a proposed
order, with no delivery dates. The [Markdown authoring reference](markdown-specification.md)
distinguishes working features from proposals.

**Release 1.0 — Milestone 3 in progress.** [Milestone 2 passed](milestones/1.0-m2.md).
The [Handbook pilot](milestones/1.0-m3b.md) now supports
[optional CAGE codes, protected objects and simple formatting](milestones/1.0-m3c.md).
Next, verify cover values across profile-defined destinations, including
headers, footers and document properties.
Use the
[milestone report template](milestone-report.md) for future reviews.

| Release | User outcome | Stopping point |
| --- | --- | --- |
| [1.0 · Reliable reconstruction](modular-markdown.md) | Correct or restructure one existing document. | Both workflows pass the release checks below. |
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

Follow [Milestones 0–5](modular-markdown.md) in order. The
[baseline and first preview test](../fixtures/modular/README.md) start the work.
Write a failing acceptance test for each behavior, keep previous checks passing
and finish each milestone with a working build.

Follow the [testing strategy](testing-strategy.md) for quick checks on the
Mac and final checks on Windows at each sub-phase and milestone.

**Ship when** a representative real document completes both workflows on
Windows, desktop Word opens the results without repair, refreshed fields
and references are correct, and independent re-export finds no unexplained
loss. Two unchanged exports must produce byte-identical authored Markdown.
Record known limitations and verify that unsafe final builds are blocked.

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
