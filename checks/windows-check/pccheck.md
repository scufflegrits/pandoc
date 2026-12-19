# Will RoundTrip run on my work PC?

## Test the supplied pump.docx

The repository includes [pump.docx](../../tools/windows/pump.docx) beside
`RoundTrip.exe`. Use your regular Windows account. From the repository
root, run these commands in PowerShell to test the linter alone.

```powershell
Set-Location .\tools\windows
Remove-Item Env:ROUNDTRIP_STYLES -ErrorAction SilentlyContinue
$report = Join-Path $env:TEMP ("pump-" + [guid]::NewGuid() + ".html")
.\RoundTrip.exe lint .\pump.docx --report $report
$LASTEXITCODE
Write-Output $report
```

Expect exit code 0 and **1 warning** (DOCX201) in section 2, Procedure.
The sample contains a deliberate tracked edit. Open the printed path and
look for **1 finding shown**. Each HTML file is a snapshot. After updating
the executable, generate a new report and open that file.

For the full sample conversion, start at the repository root and follow
the [Windows tools guide](../../tools/windows/README.md). It uses the same
`pump.docx` for lint and export. No private kit, style map or file rename
is needed. Record your results [below](#record-the-results).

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
   and results private. The refreshed kit includes synthetic probes only.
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

## Optional private template review

Follow the [Windows review](../../docs/windows-review.md) with the two
synthetic probes. Use a separate work-PC-only kit and matching map for
real templates. The public pump sample needs no style map.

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

## Modular release check

Once the sample works, use the [work PC checklist](../../docs/windows-review.md#modular-release-checklist)
for both real templates. Record only pass or fail, tool versions and rule
codes outside the authorized PC.

## Future checks

The [local web application](../../docs/web-workspace.md) will need separate
checks for packaged Python, a local web server and browser access to
localhost. Test Word automation separately if needed. The CLI already
launches Pandoc as a child process during conversion, so record any
policy message at that step even if Pandoc ran successfully on its own.
