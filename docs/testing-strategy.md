# How we test RoundTrip

We develop on a Mac. The team uses Windows and desktop Word, so **Windows
decides whether a change is ready**. Use the Mac to catch mistakes quickly.
Use the Windows test machine to check what the team will actually run.

## When to run tests

| When | On the Mac | On the Windows test machine |
| --- | --- | --- |
| While editing code | Run the smallest test that exercises the change. | No routine run needed. |
| After fixing a bug | Add a test that fails before the fix and passes afterward. | Recheck the fix when the work is complete. Reproduce Windows-only bugs here first. |
| At the end of a sub-phase | Run all available automated checks. | Run the checks for the features that changed and anything that depends on them. |
| At the end of a milestone | Run all available automated checks. | Run the full regression suite against the Windows build. |
| Before release | Repeat the automated checks and investigate differences. | Test the exact package the team will receive. Complete the Word review below. |

For example, after changing how an outline reads file paths, try spaces,
long paths and filenames that differ only by case on Windows. No need to
open Word for that change. If a change affects the generated DOCX, use
Word on the Mac for a quick check when useful and test it in Windows Word
before closing the sub-phase.

## What to check on Windows

Start with the [fixture guide](../fixtures/README.md) and the
[Windows review instructions](windows-review.md). Run the checks for
completed milestones again so a new feature cannot quietly break an old one.
The table describes the planned checks as each feature becomes available.

| Milestone | What must work |
| --- | --- |
| 0 · Test setup | The existing sample, error and protected-object checks pass. The comparison tests detect deliberate damage. Record the expected failure for the missing outline command separately. |
| 1 · Outline | Windows reads the files in the right order. Invalid paths, names and nesting produce useful messages. |
| 2 · Assembly | The combined text, links and images match the selected sections. Missing files and broken references are reported. |
| 3 · Word output | Word opens the result without repair. Check styles, numbering, links and the conversion report. Confirm that a locked output file is handled safely. |
| 4 · Round trip | Open, refresh, save and export again. Compare the result with the intended content and check that repeated exports are stable. |
| 5 · Release | Test both workflows on representative documents. Check the packaged program on Windows and complete the visual review. |

## Test the program the team will receive

The [modular regression runner](../fixtures/modular/README.md) uses the
Debug DLL by default. For Windows acceptance, pass the packaged executable
with `--exe`. This also selects it for the diagnostic and locked-object
checks. Compare outputs, exit codes and messages with the expected results.
Record which checks used each build.

Before release, use a clean Windows account without administrator rights
on a machine with desktop Word and no development tools. Copy only the
distribution package and test inputs. Run from a path containing spaces.
Confirm the program finds the bundled tools, checks a source, exports,
validates and rebuilds both workflows. Review the results on the test
machine or transfer them to the development machine for comparison.
Record the package hash so the team receives the tested build.

## Check how failures are handled

Use disposable copies in a test folder. Keep a known output and compare
its hash and the source hash before and after each failed attempt. Require
a clear error, a nonzero exit status for a failed command and a safe retry
in a fresh folder. Never publish a partial document as a successful build.

| Test | Expected result |
| --- | --- |
| Word locks the destination or the folder is read-only | Identify the affected path and suggest closing the file or choosing a writable location. |
| The template or an image is missing | Name the missing file. For an image, point to the section and Markdown line. |
| The outline or source map is damaged | Identify the file and explain how to restore or correct it. |
| Disk space runs out or the conversion is interrupted | Simulate a full disk without filling the machine. In a separate test, stop the converter during a write. Check that existing files survive and unfinished work is clearly separate. |
| Word automation stops responding | Apply a time limit to the test run, preserve logs and report the last completed step. Leave unrelated Word sessions alone. |

## Record a performance baseline before release

Try representative documents of roughly 10, 100 and 500 or more pages on
the same Windows machine. Record page and image counts, build, elapsed
conversion time, peak memory, output size and Word refresh time separately.
Compare repeated runs on the same inputs before investigating a slowdown.
These are measurements for future comparisons. No speed target has been set.

## What still needs a person

The [Word field check](windows-review.md#repeatable-word-com-field-check)
can update fields and record their results. A passing script cannot tell
you whether a page looks right. Before release, use disposable copies of
both original templates on the authorized work PC and follow the two-cycle
Windows review. Keep the lab VM limited to synthetic probes. Check the
cover, headers, footers, page breaks, landscape pages, appendices, table
of contents, lists of tables and figures, and cross-references. Record any
repair prompts, stale values or layout changes.

## When the work is done

Use the [milestone report template](milestone-report.md) for the final
summary. Link the completed report from the [roadmap](roadmap.md).

Record the build or commit, any local changes, Windows and Word versions,
tests run, skipped checks, results and the location of the evidence. Keep
documents and detailed logs private.

If a required Windows check fails or cannot run, leave the phase open.
Fix the problem and repeat the affected checks on the new build. A passing
Mac test alone cannot close it. Investigate Mac failures for shared defects
or lost content. A problem confined to Mac Word automation can be recorded
for later when the Windows checks pass.

Use the [Release 1.0 checklist](release-1.0-acceptance.md) for final
verification. Apply its layout allowances during manual review and
record what changed and how the reviewer verified the meaning.

## Repeat the Windows performance check

From the repository root, run the [split checks](../fixtures/modular/README.md#split-export)
with a fresh `--review-dir`. In the signed-in lab desktop, use the resulting
unchanged `depth1` project and a new private destination. Use the absolute
path of the extracted Pandoc 3.13 executable.

~~~powershell
.\checks\measure_windows.ps1 -Project .\private\split\depth1 -Destination .\private\timing -Exe .\tools\windows\RoundTrip.exe -Pandoc $env:PANDOC
~~~

The script launches Word. It makes two builds for each text length, checks
the last paragraph after export, and refreshes fields twice per copy.
Read `results.jsonl` for elapsed milliseconds, sampled CLI peak working
set in bytes, DOCX size and actual Word page counts. Word time includes
opening and saving a copy. Keep the entire folder private.
