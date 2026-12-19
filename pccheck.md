# Will RoundTrip run on my work PC?

**Have only the Git checkout?** Follow the [Windows tools guide](tools/windows/README.md)
to run RoundTrip, Pandoc and a full sample conversion without the private kit.
For a minimal launch test alone, use the standalone check below.

Use your normal Windows account. Checks A through E test whether the PC
allows the packaged tools to run. The document test then checks whether
they work together. No administrator access should be needed.

## Quick start with just the repository

For check B alone, open PowerShell at the root of your work PC checkout.
The standalone program is unsigned and needs no SDK, private kit or Word.
Use it only where your workplace permits unsigned programs.

```powershell
git pull --ff-only
$exe = '.\checks\windows-check\WindowsCheck.exe'
$expected = ((Get-Content -LiteralPath "$exe.sha256" -Raw) -split '\s+')[0]
if ((Get-FileHash -LiteralPath $exe -Algorithm SHA256).Hash -ne $expected) {
    throw 'WindowsCheck checksum mismatch'
}
& $exe
```

Look for `Result: program started successfully`. Keep the local path
private. If blocked, record the message and stop. This tests only the
standalone .NET executable. The public guide also covers checks C and D
using the extracted Pandoc path. Check E and the pilot template test
require the private kit. Keep its own copy of WindowsCheck in place
because the kit verifies its own checksums.

## Get ready for the full kit

1. On the Mac, find `private/WindowsReview-x64.zip` under the repository
   root. The private package is distributed separately from the public code.
2. Transfer the ZIP by an approved method to a Windows x64 PC. Extract
   **all files** into a fresh, writable local folder. Keep the kit, documents
   and results private. The kit contains template-specific information.
3. Open PowerShell 7.4 or later in the extracted folder containing
   `RoundTrip.exe`. Run the commands below one at a time in that window.

The review script needs PowerShell 7.4 or later. The kit includes the .NET
runtime and Pandoc. You do not need Python, developer tools or internet
access. Desktop Word is needed to inspect the rebuilt document.

**If Windows blocks execution**, stop and record the exact message and
which command triggered it. Leave security settings unchanged. A blocked
PowerShell script and a blocked executable are separate findings.

## Quick checks

### A. Check the environment

```powershell
[Environment]::OSVersion.VersionString
[Environment]::Is64BitOperatingSystem
$PSVersionTable.PSVersion
Get-ExecutionPolicy -List
```

Record the versions and policies. The 64-bit check should return `True`.
If PowerShell reports version 5.1, check whether PowerShell 7 is available
before trying the review script.

### B. Launch the unsigned .NET test program

```powershell
.\WindowsCheck.exe
```

Look for `Result: program started successfully`. Keep the printed local
path private. This check applies only to this executable.

### C. Check the bundled Pandoc

```powershell
.\pandoc.exe --version
```

The first line should identify Pandoc 3.13.

### D. Launch the actual converter

```powershell
.\RoundTrip.exe lint --help
$LASTEXITCODE
```

Expect usage text beginning with `RoundTrip lint source.docx` and exit
code `0`. This step needs no document.

### E. Run the packaged review script

```powershell
.\Invoke-WindowsReview.ps1
```

Without document arguments, the script checks the kit's file hashes,
runs WindowsCheck and prints the Pandoc version. Look for
`Launch check only. Template cycles pending.` A new `Review-` folder
contains `results.txt`. Stop if a checksum fails and obtain a fresh kit.

## Test one document

Use a trusted, disposable copy of a DOCX based on one of the supported
pilot templates. The kit does not include an original document. Name the
copy `test.docx`, put it beside the executable and close it in Word.
For a repeat run, use a fresh extraction folder and another disposable copy.

### Check the Word source

```powershell
$env:ROUNDTRIP_STYLES = (Resolve-Path .\styles.json).Path
$env:PANDOC = (Resolve-Path .\pandoc.exe).Path
.\RoundTrip.exe lint .\test.docx --report .\issues.html
$LASTEXITCODE
```

| Exit code | What to do |
| --- | --- |
| 0 | Open `issues.html`, review any warnings and continue. |
| 1 | The linter ran and found document problems. Review the report, correct the copy and repeat with a fresh report name. |
| 2 | The scan could not finish. Check the error, input path, permissions and style map before retrying. |

The report can contain document text. Keep it with the test copy.

### Export, check and rebuild

Run each block separately. **Continue only if the exit code is 0.**
Record any warnings, even when the command succeeds.

```powershell
.\RoundTrip.exe export .\test.docx .\test-export
$LASTEXITCODE
```

Check that `test-export\body.md` exists. Leave the snapshot and hash
in the export folder. For this first test, leave the Markdown unchanged.

```powershell
.\RoundTrip.exe check .\test-export .\test-export\body.md
$LASTEXITCODE
```

```powershell
.\RoundTrip.exe import .\test-export .\rebuilt.docx
$LASTEXITCODE
```

Open `rebuilt.docx` in desktop Word. If Word asks to repair the file or
load external content, stop and record the prompt. Otherwise compare the
headings, tables and pictures with the source. This confirms a basic
round trip. Use the [full Windows review](docs/windows-review.md) for
field updates, layout checks and two cycles with each template.

## Record the results

Use pass, fail or skipped for each check. Include the exit code or reason
where relevant. Remove private paths and document details before sharing.

| Check | Result or version |
| --- | --- |
| Windows version and architecture | |
| PowerShell version and execution policies | |
| WindowsCheck.exe | |
| Pandoc | |
| RoundTrip.exe help | |
| Review script and checksums | |
| Linter and HTML report | |
| Markdown export | |
| Markdown check | |
| Word reconstruction | |
| Opened in desktop Word without repair | |

## Future checks

The [local web application](docs/web-workspace.md) will need separate
checks for packaged Python, a local web server and browser access to
localhost. Test Word automation separately if needed. The CLI already
launches Pandoc as a child process during conversion, so record any
policy message at that step even if Pandoc ran successfully on its own.
