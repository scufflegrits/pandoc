# Markdown-first installation procedure

Start with [Northstar Relay](software-installation-procedure-r1.0.2.md) and its
[revision history](revision-history.md). All names, values, screenshots
and procedures are synthetic. The document demonstrates the target
[formatting standard](../../docs/markdown-formatting-standard.md).
It cannot yet generate a standalone corporate DOCX with RoundTrip.

The r1.0.2 filename identifies the fixture version. The document remains
revision A, dated 2026-12-24. Both `check.py` and `probe.py` use r1.0.2.
It puts every process step in a captioned Step and Procedure table and adds
navigation lists that [stay out of Word](../../docs/markdown-formatting-standard.md#contents-and-lists).

Earlier versions remain for comparison. [r1.0.1](software-installation-procedure-r1.0.1.md)
uses numbered lists for some steps. The [original](software-installation-procedure.md)
reproduces the visible triple-colon preview issue.

This single-file example combines the proposed create-mode metadata with
a complete body for readability. It is independent of the modular
`document.md` outline. The profile name is illustrative. The list switches
stand in for Word-generated lists. The fixture needs no corporate files.

## Preview in VS Code

Open [the procedure](software-installation-procedure-r1.0.2.md) in VS Code. Use
**Markdown: Open Preview to the Side** from the Command Palette, or press
**⌘K**, then **V** on macOS or **Ctrl+K**, then **V** on Windows.
Use the built-in preview as the baseline without Markdown rendering extensions.

1. Check that both setup screens load and that the captions are readable.
2. Check the six-column hardware table, the five step tables and the
   PowerShell block. Substeps in cells appear as lines starting with a hyphen.
3. Check emphasis, color, highlighting and emoji labels. Record anything
   missing or distracting, including visible caption IDs. No triple colons should appear.
4. Confirm page-break and landscape comments are visible only in source.
5. Check that every contents, table and figure list entry reaches its
   section. Check whether other internal links navigate as intended. Record unresolved
   RoundTrip references separately from broken local image paths.

Record the OS, VS Code version and results by number. Use desktop Word
for pagination, logo placement, generated lists and live references.
A browser-style preview cannot verify those features.

## Current capabilities

In this table, “check” means the RoundTrip CLI command. The separate
`check.py` script validates the proposed sample syntax, including features
that the CLI still rejects.

Baseline measured on macOS with the Debug CLI at `7d373f7`, .NET 10 and
Pandoc 3.13. The [answer key](expected-results.md) defines future acceptance.
**Supported** means a current workflow exercised that feature. **Partial**
means some behavior works or the workflow still requires a Word source.
**Planned** awaits implementation. **Unsupported** is outside the standard.

| Tests | Status | Evidence and remaining check |
| --- | --- | --- |
| MD001–003, MD016 | Partial | Snapshot-based modular edits support selected cover settings, local logo and independent markings. No standalone template, revision history or create-mode build is available. |
| MD004–005 | Planned | The older section syntax passed check. The short landscape opener was rejected. Verify portrait restoration in Word once implemented. |
| MD006 | Supported | The isolated explicit break survived import and re-export in the pump project. The proposed review warning remains planned. |
| MD007 | Partial | Bold, italic, strikethrough and code survived the subset round trip. Underline, superscript, subscript and highlight examples failed check. Combined emphasis remains unverified here. |
| MD008–009 | Planned | The color span passed check, then lost its color markup on re-export. Color and highlight review rules are planned. The help link needs verification. |
| MD010–013 | Partial | Existing [Word-based fixtures](../expected.md) exercise captions, lists and references. The new sample cannot yet test its own rendering. |
| MD011, MD014 substeps | Partial | On macOS, the Preparation steps table reached Word with its caption and survived re-export. Its substeps stayed typed hyphens because the cell opens with a sentence. |
| MD012 navigation lists | Partial | On macOS, a small synthetic document omitted all three Markdown lists and kept one Word contents field. Word placement and page numbers remain unverified. |
| MD014–015, MD018 | Planned | Standalone import requested a source snapshot. Full sample check and import against a synthetic snapshot rejected inline markup. Word layout, full fidelity and repeat generation remain unverified. |
| MD017 | Partial | The emoji and bold warning label survived the subset round trip. The new sample uses ordinary labeled paragraphs. Test styles and copyability separately. |
| MD101–102, MD104 | Planned | Current check rejected the short markers as unknown. It did not distinguish pairing or nesting errors. |
| MD103 | Unsupported | Font-size CSS is outside the allowlist. Current check accepted it. A targeted diagnostic is planned. |

Current check also rejected an ordinary comment. Do not use the proposed
directives in production exports yet. Continue using the
[working Markdown reference](../../docs/markdown-specification.md).

## Repeat the checks

Run from the repository root with Python 3. The first check needs only the
standard library. It verifies the sample's metadata, directives, references,
images, captions, step tables, formatting examples and negative cases.
It also compares the three navigation lists with the body. It does not invoke Word.

```sh
python3 fixtures/markdown-authoring/check.py
```

To verify that navigation lists stay out of the generated DOCX, use the
[development prerequisites](../../README.md#try-the-sample) and run the
converter check. It uses a small synthetic document because RoundTrip cannot
build this sample yet. An unmarked control confirms the check can fail.

```sh
python3 checks/check_contents_lists.py
```

For a capability probe, use the [development prerequisites](../../README.md#try-the-sample).
Set PANDOC to the absolute Pandoc 3.13 executable path if necessary.

```sh
dotnet build src/RoundTrip
python3 fixtures/markdown-authoring/probe.py
```

The probe prints CLI exit codes and the re-exported subset. Some failures
are expected. It creates and removes a temporary pump export, leaving the
sample untouched. Review changes against the answer key. A successful
syntax check alone cannot establish formatting fidelity.

The three committed PNGs can be regenerated on macOS with
`swift fixtures/markdown-authoring/render.swift`. Regeneration overwrites
only the fixture PNGs. No generator or Swift installation is needed to use
them. Once standalone creation exists, use the answer key for desktop Word
review on Windows.
