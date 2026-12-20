# Release 1.0 definition of done

**An author can take either supported Word document, make meaningful changes
in Markdown and deliver a trustworthy Word document using the published
instructions.** Routine edits should require no knowledge of Word XML,
Pandoc, Lua or C#.

Use this checklist with the [Phase 5B plan](phase-5b.md). It describes
the required evidence. Record results in the [milestone report](milestone-report.md).

## What the author should be able to do

1. Check a disposable Word copy. Locate each issue by section and excerpt.
   Understand what RoundTrip can correct, what needs a template setting,
   what requires an author decision and what the converter cannot handle.
2. Export to Markdown. In a split project, use `document.md` for the outline
   and settings, chapter and appendix files for text, and media files for
   images. Leave the saved source and internal project files alone.
3. Choose the workflow below. Rebuild a new DOCX, refresh fields in desktop
   Word and compare the result with the intended document.

| Workflow | What counts as correct |
| --- | --- |
| **Normalize** | Preserve authored content, order, identity, cover values and reference targets. Correct supported numbering and formatting where the intent is clear. Explain each correction. |
| **Restructure** | Follow the edited outline and settings. Verify additions, omissions, moves, revised instructions and supported changes to title, revision, markings or local logo against the author's plan. Account for every change. |

For example, removing a chapter deliberately in Restructure is a successful
edit if the output reflects that decision and remaining references resolve.
Losing the same chapter during Normalize is a failure.

## Acceptance checklist

For each item, record a pass, failure or missing result and the supporting
run or review. Keep detailed comparisons private. A successful lint run
alone tells us nothing about the fidelity of the rebuilt document.

- [ ] Both source copies pass required checks. Findings identify the location,
      impact and next action. Retain evidence of any author-approved fixes.
- [ ] Both templates export and rebuild through the single-file and split
      checks. Normalize and Restructure each produce the intended document.
- [ ] Original file hashes remain unchanged. Unsafe builds are blocked.
- [ ] Desktop Word opens each result without repair. Refresh fields, save
      and reopen. Check the contents list, lists of tables and figures,
      captions, numbering and actual reference destinations where present.
- [ ] Compare the original, intended edits, rebuilt Word file and fresh export.
      Check paragraphs, heading hierarchy, lists, tables and cell relationships,
      images and labels, supported notes, cover values, markings, headers and
      footers. Account for every omission, addition and correction.
- [ ] Two unchanged exports produce byte-identical authored Markdown.
      Review any Word-generated changes separately from this repeatability test.
- [ ] The [style rename test](phase-5b.md#style-rename-test) passes using
      the same executable. The default workflow still works without a map.
- [ ] The Windows distribution and packaged executable pass regression checks.
      Complete the VM review and the [work PC run](../checks/work-pc/work-pc-test-plan.md)
      for both templates. Record manual findings alongside the runner results.
- [ ] User instructions match the shipped commands, required tools, supported
      features and observed limitations. A teammate can follow them unaided.

## Acceptable layout differences

The team does not normally author the two constructions below. Exact
reproduction of these sample layouts is outside the Release 1.0 requirements.
Use the same judgment for similar layout differences.

| Example | Acceptable result | What to verify |
| --- | --- | --- |
| Figure 2-2 with two text boxes over an image | The labels may be part of the image or appear as a clearly keyed legend. Separate editable text boxes and exact positions are optional. | The image is readable, both labels still identify the right features, and the caption and references point to the figure. |
| Table 2-2 with merged cells in the first and last rows | The Markdown table may use ordinary cells. The rebuilt Word table may keep those rows unmerged. | The first and last row text remains readable, its scope is clear, and values still belong to the correct rows and columns. |

Pagination, line wrapping and Word's internal identifiers can also change.
Accept a difference when the reader can recover the same information and
relationships without guessing. If a label disappears, a row loses meaning
or a link reaches the wrong target, leave the check open.

Record the item, difference, effect and decision in the private review notes.
For example, “Table 2-2 — first and last rows unmerged. Verified all values,
row labels and column associations. Accepted.” Summarize the category in
the release report. A layout allowance applies to manual comparison. It
cannot turn a failed conversion or missing test into a pass.

## Release boundary

Prioritize reliable editing of one source document, configurable template
conventions and a repeatable Windows workflow. Use synthetic regression
tests when new conversion problems appear. Leave multi-document site guides,
creation entirely from Markdown, richer profiles, export filters and a local
web interface on the [future roadmap](roadmap.md#future-releases).
