# Fixtures and checks

The [Markdown-first installation procedure](markdown-authoring/README.md)
defines future creation tests. The current Word-based sample remains the
working conversion fixture.

See the [modular Markdown controls](modular/README.md) for the Milestone 0
baseline, document comparison probes and the first outline test.

The [sample](sample.md) contains invented pump data. Its [answer key](expected.md) defines the target numbers, references, layout checks and five edits. Keep both files in sync. Run commands from the repository root with the [development prerequisites](../README.md#try-the-sample).

## Independent count

To check the linter summary and the HTML report's filtered count, run
`node checks/check_lint_counts.mjs` after a Debug build. On Windows, use
`node checks/check_lint_counts.mjs .\tools\windows\RoundTrip.exe` to test
the packaged build. Node.js is only needed for this development check.

```sh
python3 checks/check_sample.py
```

This parses Markdown with Pandoc and counts headings, captions and references independently. It cannot establish Word field behavior.

## Converter checks

Build the Debug project and generate the [demo export](../README.md#try-the-sample) first. These commands use a separate export so that existing edits are safe.

```sh
dotnet run --project src/RoundTrip --no-build -- export private/demo/pump.docx private/demo/full
cp fixtures/sample.md private/demo/full/body.md
cp fixtures/media/*.png private/demo/full/media/
python3 checks/check_errors.py private/demo/full
dotnet run --project src/RoundTrip --no-build -- check private/demo/full private/demo/full/body.md
dotnet run --project src/RoundTrip --no-build -- import private/demo/full private/demo/full.docx
```

The error harness checks 22 exit statuses and diagnostic lines against the [error index](errors/README.md). The full draft should report two incomplete captions and a merge review. See the [warning index](warnings/README.md) for isolated examples. Review the saved warning file before another check replaces it.

For [locked object checks](../src/RoundTrip/README.md#locked-objects), generate a separate fixture with the nested table, marked image, chart and embedded document. The checker uses disposable copies. It compares XML structure and payloads, moves a chart, rejects duplicated and foreign markers, and checks deletion in draft and final modes.

## Word review

Update fields in the generated DOCX, save and export again. Compare the next cycle with the previous one, including actual list numbering and reference targets. Word may rename images and rewrite chart XML. Compare image bytes and chart values separately. Repeat each answer-key edit from a fresh sample. Report any difference between the expected result and what Word actually displays.
