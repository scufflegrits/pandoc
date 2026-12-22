# Windows x64 command-line tools

Use your regular Windows account on a PC where unsigned executables are
permitted. This folder includes a self-contained RoundTrip build, its Lua
filter, the official Pandoc ZIP and a synthetic pump handbook. No separate
.NET SDK, Python, Pandoc or template configuration is needed for this test.
Keep the files together. The private pilot kit is separate.

## Preview the Handbook

From the repository root, run
`.\tools\windows\RoundTrip.exe outline .\fixtures\modular\valid\Handbook`.
This [outline preview](../../src/RoundTrip/README.md#outline-preview) uses
only the executable and Markdown. Pandoc extraction is for conversion.

To [check links and images](../../src/RoundTrip/README.md#check-a-modular-project), run
`.\tools\windows\RoundTrip.exe check .\fixtures\modular\valid\Handbook`.
Expect a draft warning because this example has no source snapshot.
See [source comparison](../../src/RoundTrip/README.md#compare-a-project-with-its-source)
for the requirements of `-Final`.

To assemble the same example, run
`.\tools\windows\RoundTrip.exe flatten .\fixtures\modular\valid\Handbook .\handbook.md`.
Choose a new filename each time. See [assembly limits](../../src/RoundTrip/README.md#assemble-a-markdown-body).

## Run from a checkout

For a Word copy with diagnostic comments, see the
[linter quick start and all lint options](../../docs/linter-quick-start.md).
Its examples start at the repository root.

Open PowerShell in the repository root. Run each block in the same window.
Stop on any error or security prompt and record the message. Leave the
computer's security settings unchanged.

```powershell
git pull --ff-only
Set-Location .\tools\windows
Get-Content .\SHA256SUMS | ForEach-Object {
    $expected, $name = $_ -split '  ', 2
    if ((Get-FileHash -LiteralPath $name -Algorithm SHA256 -ErrorAction Stop).Hash -ne $expected) {
        throw "Checksum mismatch for $name"
    }
}
```

Extract Pandoc into a fresh local test folder. The source archive is for
reference and does not need extraction. These settings last for this
PowerShell session. The sample uses its own styles.

```powershell
$work = Join-Path $env:LOCALAPPDATA ("RoundTrip-Test-" + [guid]::NewGuid())
Expand-Archive -LiteralPath .\pandoc-3.13-windows-x86_64.zip -DestinationPath $work
$env:PANDOC = Join-Path $work 'pandoc-3.13\pandoc.exe'
Remove-Item Env:ROUNDTRIP_STYLES -ErrorAction SilentlyContinue
Write-Output $work
```

Check that Pandoc prints version 3.13 and RoundTrip prints the linter usage.

```powershell
& $env:PANDOC --version
.\RoundTrip.exe --help
.\RoundTrip.exe lint --help
```

Run one command at a time. Expect exit code 0 after each. The sample has
one intentional tracked edit. The linter should warn that export accepts it.

```powershell
.\RoundTrip.exe lint .\pump.docx --report "$work\issues.html"
$LASTEXITCODE
.\RoundTrip.exe export .\pump.docx "$work\edit"
$LASTEXITCODE
.\RoundTrip.exe check "$work\edit" "$work\edit\body.md"
$LASTEXITCODE
.\RoundTrip.exe import "$work\edit" "$work\rebuilt.docx"
$LASTEXITCODE
```

Inspect the report and open the rebuilt document in desktop Word. Expect
no repair prompt. Check that the table and picture survived. Keep work
documents and results outside Git. Close this PowerShell window when done.
Use the [work PC checklist](../../checks/windows-check/pccheck.md) to record results.

## Try split export

Keep the same PowerShell window in `tools\windows` after setup. The
[synthetic Handbook](../../fixtures/modular/Handbook.docx) includes the
mapped cover and logo slot needed for this example. Run one line at a time.

~~~powershell
$demo = Join-Path $work 'Handbook'
.\RoundTrip.exe export ..\..\fixtures\modular\Handbook.docx $demo --split 2
.\RoundTrip.exe check $demo -Final
.\RoundTrip.exe import $demo "$work\Handbook-rebuilt.docx" -Final
~~~

Expect nine files, ten headings, zero warnings and a new Word document.
Open `$demo\document.md` to see the settings and chapter links. To try an
edit, change the mode to `restructure` and outdent Startup. Check again
and import to a new name. Maintenance should become chapter 4 after Word
refreshes its fields. Keep the [work PC acceptance review](../../docs/windows-review.md#modular-release-checklist)
separate from this synthetic check.

## Package contents and provenance

- RoundTrip was built from the [converter source](../../src/RoundTrip/)
  at revision 5d99b4d plus the review cleanup and reference table changes in this update
  with .NET SDK 10.0.405 for Windows x64. The executable is unsigned.
  The bundled runtime is 10.0.16. See [licenses](licenses/) for .NET,
  System.IO.Packaging 8.0.1 and Open XML SDK 3.3.0 notices.
- The [Pandoc 3.13 Windows ZIP](https://github.com/jgm/pandoc/releases/download/3.13/pandoc-3.13-windows-x86_64.zip)
  includes pandoc.exe, COPYING.rtf, COPYRIGHT.txt and the manual.
  The accompanying [source archive](https://github.com/jgm/pandoc/archive/refs/tags/3.13.tar.gz)
  contains the upstream 3.13 source tree.
- [image.lua](../../src/RoundTrip/image.lua) comes from the converter.
  [make_thin.py](../../checks/make_thin.py) generated the sample with
  Pandoc 3.13 and synthetic content.

For a fresh build, run this from the repository root with the .NET SDK.
Review the build and its dependencies before updating the packaged files,
notices, revision and checksums. Editing source does not update this copy.

```powershell
dotnet publish src/RoundTrip -c Release -r win-x64 --self-contained true -p:PublishSingleFile=true -p:IncludeNativeLibrariesForSelfExtract=true -p:DebugType=None -p:DebugSymbols=false -p:NuGetLockFilePath="$PWD/src/RoundTrip/obj/windows.lock.json" -o src/RoundTrip/bin/windows-kit
```
