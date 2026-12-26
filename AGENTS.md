# Working on RoundTrip

These instructions apply throughout the repository. Follow the user's current
request. A roadmap entry describes future work and does not start that work.

## Start here

When resuming interrupted work, check for a local `private/HANDOFF.md`.
Use it as context after checking the current request and working tree.
Keep it current by replacing outdated content. Keep it out of Git.

1. Read the [README](README.md) for current capabilities and the
   [roadmap](docs/roadmap.md) for the active milestone and release boundary.
2. Check `git status --short` and review relevant changes before editing.
   Preserve unrelated work, including untracked files.
3. For 1.0, use the [implementation plan](docs/modular-markdown.md) and
   [testing strategy](docs/testing-strategy.md). Check the latest linked
   milestone report for outstanding failures. The [engineering notes](pandoc-plan.md)
   describe earlier converter work with a separate milestone sequence.
4. Before changing the conversion architecture, consult the
   [architecture index](docs/architecture/README.md) and the
   [Lua export proposal](docs/architecture/lua-export-filters.md).
   Verify current behavior against the code. Proposals remain unscheduled
   until the user approves implementation.

Keep planning requests in documentation. Put unscheduled ideas in the
[backlog](docs/backlog.md). Keep the existing single-file workflow working.
Add only what the current task needs.

## Preserve content and enforce corporate presentation

Preserve the author's intended content. Apply the corporate presentation
standard. Require a structure the team can maintain in Markdown.

- Follow the [authoring standard](docs/document-authoring-standard.md)
  and [corporate requirements](docs/corporate-template-requirements.md).
  Template examples are illustrative. Never infer a required body chapter
  or complex table technique from a sample.
- Automate predictable mechanical fixes on copies. Identify nested tables,
  merged cells, images in cells and unsupported text boxes for author
  correction. Preserve existing compatibility tests. Do not silently drop
  content or introduce new locked-object workarounds for these cases.
- Preserve intentional supported formatting, manual breaks and landscape
  regions. Treat unexpected color, highlighting and manual breaks as review
  suggestions. Use the [formatting standard](docs/markdown-formatting-standard.md)
  for proposed syntax. Keep existing exports working.
- Check source readiness, intended content and corporate presentation
  separately. Update the [authoring fixture](fixtures/markdown-authoring/README.md)
  and expected results before implementing new syntax. Distinguish planned
  behavior from features verified on Windows.

## Choose where a conversion rule belongs

Before adding a transformation, review
[When to use style mapping, Lua, or C#](docs/architecture/lua-export-filters.md#when-to-use-style-mapping-lua-or-c).

- Keep supported template conventions configurable without recompiling.
  Map template-specific style IDs to existing roles in a local profile.
  Follow [template profiles](docs/architecture/template-profiles.md) and
  require the [style rename test](docs/phase-5b.md#style-rename-test) for
  mapping changes. Preserve defaults when no profile is supplied.
- Keep Word structure, preservation, validation and reconstruction in C#.
- Consider Lua for semantic formatting and Markdown cleanup only when real
  exports demonstrate a repeatable need. Export filters remain proposed.
- Write a failing regression test first and verify the round trip.

Use the built-in VS Code Markdown preview as the default renderer on macOS
and Windows. Follow the [preview checklist](fixtures/markdown-authoring/README.md#preview-in-vs-code)
for author-facing Markdown changes. Record extension dependencies and
preview limitations separately from converter and Word results.

## Develop and verify

- For a behavior change, write a test first, confirm it fails for the intended
  reason, implement the change, then refactor and rerun affected checks.
  Treat missing tools and broken fixtures as setup problems.
- Start with quick checks on macOS. See the [fixture guide](fixtures/README.md)
  and [modular checks](fixtures/modular/README.md) for commands. Use fresh
  output folders. Compare against reviewed expectations independent of the
  converter. Never silently drop content or weaken a test to get a pass.
- Windows and desktop Word determine acceptance. Run relevant Windows checks
  after a sub-phase and the full suite at milestone completion. Exercise the
  packaged executable. Follow the [Windows review](docs/windows-review.md)
  when Word output changes. Keep Word automation optional for the converter.
- For documentation-only edits, verify links and examples and run
  `git diff --check`. Check new files too. Avoid unnecessary VM or Word runs.

## Reuse review scripts

Check `checks/`, `scripts/` and `private/review-scripts/` before writing a helper.
Keep reusable scripts with their checks. Save lab scripts in
`private/review-scripts/` and briefly index their purpose and cleanup needs.
Leave credentials and document content out of scripts.

## Protect the user's documents

Use synthetic documents, profiles and images on the development Mac and
lab VM. Keep real templates, their extracted XML, style maps and derived
outputs on the authorized work PC, outside Git. Use disposable copies.
Keep lab details and reports private. Never put credentials in scripts
or reports. Use the local
`private/windows-test-environment.md` and `private/word-automation-and-samples.md`
when available.

This GitHub repository is public. Before each commit, review staged paths
and diffs for private files, logs, personal identifiers, real template or
style names and document text. Commit with the user's GitHub no-reply
address. It is set per clone, so check `git config user.email` in a new
clone first. Ask the user before every push.

## Close each phase and milestone

Update affected guides and examples with behavior changes. Separate planned
commands from working ones. At every phase or milestone close, include these
documentation updates in the same change.

1. Write a completion report under `docs/milestones/` using the
   [report template](docs/milestone-report.md). Record what was tested,
   the results, outstanding issues and any skipped checks with reasons.
2. Update [Current status](docs/roadmap.md#current-status) with the active
   release, milestone, last completed phase and next action.
3. Keep the release progress table and current milestone breakdown in sync.
   Link the completed row to its report. Mark the next phase clearly.
4. Update **What remains** with unresolved issues, their effect and the
   checks needed to close them. Keep required failures and skipped acceptance
   checks open. Mark a milestone complete only when its required checks pass.
5. Verify the report links and section anchors. Keep the roadmap brief,
   use plain language and report progress by completed work without
   percentage estimates.

When a milestone closes, move its full breakdown under
[Completed milestones](docs/roadmap.md#completed-milestones) as a level-three
heading in chronological order. Preserve phase descriptions, statuses and
report links. Put the next milestone's breakdown under a level-two heading
immediately after the release progress table. Update the current status and
next action, then verify the table links still reach both breakdowns.
