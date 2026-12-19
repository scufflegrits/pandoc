# Modular Markdown test controls

Run from the repository root with Python 3, lxml, .NET 10 and Pandoc 3.13
on PATH or PANDOC set to the executable.

```sh
dotnet build src/RoundTrip
python3 checks/check_modular.py
python3 checks/check_modular.py --preview
```

To exercise the packaged Windows build instead of the Debug DLL, use
PowerShell at the checkout root with Python 3, lxml and Pandoc 3.13.
Set PANDOC to the extracted executable if needed. The test scripts run
on the test machine and do not require a .NET SDK in this mode.

```powershell
$env:PYTHONUTF8 = '1'
Remove-Item Env:ROUNDTRIP_STYLES -ErrorAction SilentlyContinue
python checks/check_modular.py --exe .\tools\windows\RoundTrip.exe
python checks/check_modular.py --exe .\tools\windows\RoundTrip.exe --preview
```

The default run generates fresh inputs in a temporary directory using
make_thin.py and make_locked.py. It runs the sample, error and protected
object checks, compares warnings to roundtrip/warnings.txt, compares two
imports and tests deliberate mutations. The comparison covers ordered
Word body XML and referenced payloads. It ignores ZIP metadata and
relationship IDs. It is strict about XML structure and does not check
pagination, unreferenced parts or Word-rendered fields.

The preview command verifies the numbered entries in expected/outline.txt
and runs check_outline.py against disposable copies. It checks reorganization,
metadata, invalid paths, warnings, heading levels and JSON reports without
a source snapshot. The file symlink case runs on macOS. For a Windows
junction check, point a test project's subdirectory at a separate synthetic
content folder using New-Item -ItemType Junction. Including a file through
that junction must fail at the referring outline line.

## Pending cases

For [workflow comparisons](expected/workflows.json), start with a clean
Handbook Word control and the settings in metadata/document.md. Apply any
sourceEdit before capturing the baseline. Apply outline or settings changes
after export. Run each case twice, overriding only mode in the header.
Inject stagedEdit only in the test harness before output verification.
Check the final-build decision and require the listed report item even
on blocked builds. For stale-number verify the regenerated field still
targets tbl-parts and check its displayed number after Word refresh.
For unchanged verify every source item survives. Separately verify that
omitting mode selects normalize and that create is rejected until supported.

Use a fresh copy of valid/Handbook for each case. Replace document.md
with one outline from invalid/ or reorganization/. For insert only, also
copy reorganization/chapters/shutdown.md into chapters/. Never edit a map
to register it. The references in Startup must still work. For exclude,
check both Operation and Startup are reported as excluded, then restore
the original outline and compare to the original preview.

expected/cases.json records changed outline entries, target IDs and
diagnostic locations. Numeric locations are one-based. Diagnostics default
to document.md unless another file is named. expected/flat.md is the
hand-authored body control with media paths relative to the project root.

Use metadata/document.md as a separate replacement outline. Check the same
numbering, exact revision string including the leading zero, and the
document settings described in the [plan](../../docs/modular-markdown.md).
The metadata block must never appear as body text. These cases are pending
until their corresponding commands are implemented.

## First baseline

macOS, .NET SDK 10.0.405, Python 3.15.2, lxml 6.2.1 and Pandoc 3.13.
The sample, 22 diagnostics, seven protected-object checks and three expected
warnings matched. Repeat import and relationship renaming compared equal.
Paragraph deletion, swapped REF instructions, changed image bytes and
chart removal were detected.
