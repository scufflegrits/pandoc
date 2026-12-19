# Working on RoundTrip

These instructions apply throughout the repository. Follow the user's current
request. A roadmap entry describes future work and does not start that work.

## Start here

1. Read the [README](README.md) for current capabilities and the
   [roadmap](docs/roadmap.md) for the active milestone and release boundary.
2. Check `git status --short` and review relevant changes before editing.
   Preserve unrelated work, including untracked files.
3. For 1.0, use the [implementation plan](docs/modular-markdown.md) and
   [testing strategy](docs/testing-strategy.md). Check the latest linked
   milestone report for outstanding failures. The [engineering notes](pandoc-plan.md)
   describe earlier converter work with a separate milestone sequence.

Keep planning requests in documentation. Put unscheduled ideas in the
[backlog](docs/backlog.md). Keep the existing single-file workflow working.
Add only what the current task needs.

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

## Protect the user's documents

Use synthetic documents, profiles and images on the development Mac and
lab VM. Keep real templates, their extracted XML, style maps and derived
outputs on the authorized work PC, outside Git. Use disposable copies.
Keep lab details and reports private. Never put credentials in scripts
or reports. Use the local
`private/windows-test-environment.md` and `private/word-automation-and-samples.md`
when available. Do not publish private files or logs. Review staged paths
and diffs before committing.

## Leave a clear handoff

Update affected guides and examples with behavior changes. Separate planned
commands from working ones. At milestone close, use the
[report template](docs/milestone-report.md), link the report from the roadmap
and update the current milestone there. Keep required failures and skipped
acceptance checks open. Say what was tested, what remains and why.
