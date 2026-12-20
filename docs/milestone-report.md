# Milestone report template

Copy this template to `docs/milestones/1.0-mN.md` using the milestone
number for N. Link it from the [roadmap](roadmap.md). Keep raw evidence
private. Use a run ID so someone can find it without publishing a path.

## Release and milestone

- Date and scope of this review
- Outcome — open, blocked or passed
- Commit, local changes and Windows package hash
- Test environment and tool versions
- What the user can do now

## Checks

| Check | Passed | Failed | Skipped | Evidence or reason |
| --- | --- | --- | --- | --- |
| macOS development checks | | | | |
| Windows regression suite | | | | |
| Packaged Windows executable | | | | |
| Word field checks | | | | |
| Visual review | | | | |

Explain any check that does not apply. List expected test failures separately
with the behavior they demonstrate. A missing dependency is never an expected
failure. Leave the milestone open if a required check has no passing result.

For the 1.0 release review, link each [acceptance item](release-1.0-acceptance.md#acceptance-checklist)
to evidence. Summarize accepted layout differences separately from
intentional edits, automatic corrections and unresolved losses.

## Handoff

- Known limitations and their effect on users
- Remaining blockers and how to reproduce them
- Deferred work and links to the backlog
- Next action and the condition for advancing
