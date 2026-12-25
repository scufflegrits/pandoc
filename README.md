# Word and Markdown round trips

RoundTrip exports a Word document to editable Markdown and rebuilds a new DOCX from the edited body and a saved copy of the source. It uses .NET 10, the Open XML SDK, Pandoc 3.13 and Lua.

See [how Pandoc, Lua and C# work together](src/RoundTrip/README.md#how-roundtrip-builds-a-word-document) for a diagram of the conversion and examples of what the Lua filter handles.

[Compare two Word documents side by side](checks/visual/README.md) and highlight layout changes in a local browser report.

**Status as of 2026-12-24** — Windows pilot with optional split export. Two Word for Mac cycles produced identical Markdown for each of two synthetic documents built with different template definitions. The original templates still need acceptance on the authorized work PC. See the [roadmap](docs/roadmap.md). Complete package safety checks and loss reporting remain open.

Use the generated example for development. The converter accepts supported tracked changes, removes comment threads and splits merged data cells. Keep the original DOCX and review the [conversion limits](docs/tradeoffs.md) before editing.

**Before sharing an export**, read [Comments and Track Changes](src/RoundTrip/README.md#comments-and-track-changes).
The Markdown reflects supported edits and omits comments. The saved
Word snapshot still contains the original review history.

## Work with separate chapters

After [setting up the Windows tools](tools/windows/README.md#run-from-a-checkout),
run `.\RoundTrip.exe --help` in `tools\windows`. For a supported Handbook,
try the [included Word sample](tools/windows/README.md#try-split-export) or follow the [split example](src/RoundTrip/README.md#export-a-modular-handbook).
Use `normalize` to keep the content and order or `restructure` to edit the
outline, settings and [logo](src/RoundTrip/README.md#replace-the-corporate-logo).
After saving Word edits, export again into a new folder. Follow the
[logged work PC test plan](checks/work-pc/work-pc-test-plan.md) before release.
To [review saved test results](checks/work-pc/work-pc-test-plan.md#show-the-saved-results)
without rerunning tests, run `.\checks\work-pc\Show-WorkPCResults.ps1` from the repository root.

## Preview a modular outline

From the repository root, run the [Handbook example](fixtures/modular/valid/Handbook/document.md)
on Windows with `./tools/windows/RoundTrip.exe outline fixtures/modular/valid/Handbook`
or from source with `dotnet run --project src/RoundTrip -- outline fixtures/modular/valid/Handbook`.
The [preview](src/RoundTrip/README.md#outline-preview) reads Markdown only.
To [check references and images](src/RoundTrip/README.md#check-a-modular-project), run
`./tools/windows/RoundTrip.exe check fixtures/modular/valid/Handbook`.
The example has no source snapshot, so a draft warning is expected.
[Final validation](src/RoundTrip/README.md#compare-a-project-with-its-source) requires a source inventory.
To [assemble the body](src/RoundTrip/README.md#assemble-a-markdown-body), run
`./tools/windows/RoundTrip.exe flatten fixtures/modular/valid/Handbook handbook.md`.
[Modular Word import](src/RoundTrip/README.md#import-a-modular-handbook)
is available for the synthetic pilot with a saved snapshot and map. The
checked-in outline alone cannot generate Word output. Use [split export](src/RoundTrip/README.md#export-a-modular-handbook) to create a complete project from the supported Handbook profile. Omit `--split` for the single-file workflow.

## Check a Word source first

Start with the [Windows linter quick start](docs/linter-quick-start.md)
for all lint options and a PowerShell example that saves Word comments,
HTML and JSON together. To try just the annotated copy, run this from
the repository root with a new output filename.

```powershell
.\tools\windows\RoundTrip.exe lint .\tools\windows\pump.docx --annotate "$env:TEMP\pump-review.docx"
```

Run `dotnet run --project src/RoundTrip -- lint source.docx --report issues.html` to locate likely conversion problems by heading and paragraph. The [linter guide](src/RoundTrip/Lint/README.md) covers JSON, Word review comments, exit codes and future Word automation.

## Try the sample

From the repository root, use a shell with the .NET 10 SDK, Python 3 with lxml, and Pandoc 3.13 on PATH. Alternatively set `PANDOC` to the absolute executable path. The initial restore needs the NuGet packages. Choose a fresh working directory for each run.

```sh
mkdir -p private/demo
dotnet build src/RoundTrip
python3 checks/make_thin.py private/demo/pump.docx
dotnet run --project src/RoundTrip --no-build -- export private/demo/pump.docx private/demo/edit
```

Edit `private/demo/edit/body.md` using [the sample](fixtures/sample.md) as a syntax reference. Leave the snapshot and hash together. Then run the following commands.

```sh
dotnet run --project src/RoundTrip --no-build -- check private/demo/edit private/demo/edit/body.md
dotnet run --project src/RoundTrip --no-build -- import private/demo/edit private/demo/rebuilt.docx
```

Open the rebuilt copy in Word. Select all, update fields and choose **Update entire table** when prompted. Recheck pagination and repeat if needed. Save the reviewed document and export that copy to a fresh folder before the next Markdown edit. There is no merge for simultaneous Word and Markdown changes.

## Documentation

| Task | Guide |
| --- | --- |
| Edit headings, captions, images, notes or locked objects | [Converter guide](src/RoundTrip/README.md) |
| Check available and proposed Markdown syntax | [Markdown authoring reference](docs/markdown-specification.md) |
| Prepare an existing document | [Preparation workflow](docs/document-preparation.md) and [authoring standard](docs/document-authoring-standard.md) |
| Check corporate presentation | [Template requirements](docs/corporate-template-requirements.md) |
| Explore the proposed authoring format | [Formatting standard](docs/markdown-formatting-standard.md) and [sample installation procedure](fixtures/markdown-authoring/software-installation-procedure-r1.0.2.md) |
| Review the plan for writing a document from scratch | [Create mode](docs/create-mode.md) |
| Understand what changes or can be lost | [Tradeoffs and evidence](docs/tradeoffs.md) |
| Run checks and interpret the sample | [Fixture guide](fixtures/README.md) and [answer key](fixtures/expected.md) |
| Decide what to test on the Mac and Windows | [Testing strategy](docs/testing-strategy.md) |
| Check whether the CLI runs on a work PC | [Work PC checklist](checks/windows-check/pccheck.md) |
| Test one Word document and report results by ID | [Single-document guide](checks/document-review/README.md) |
| Run the Windows CLI and a sample from a checkout | [Windows x64 tools](tools/windows/README.md) |
| Run the private Windows pilot | [Windows review](docs/windows-review.md) |
| Rebuild the standalone unsigned launch check | [WindowsCheck](checks/windows-check/README.md) |
| See release priorities and planned capabilities | [Release roadmap](docs/roadmap.md) |
| Explore the proposed offline browser interface | [Local web application plan](docs/web-workspace.md) |
| Resume development or record a milestone | [Project instructions](AGENTS.md) and [report template](docs/milestone-report.md) |
| Review design decisions and remaining milestones | [Engineering plan](pandoc-plan.md) and [1.0 implementation plan](docs/modular-markdown.md) |

## Working with templates

Use synthetic documents and assets on the Mac and Windows lab VM. Keep real
templates, style maps, extracts and results on the authorized work PC outside
Git. The optional [PowerShell extractor](scripts/Export-TemplateParts.ps1)
writes selected XML and a part inventory. The XML retains document text.
