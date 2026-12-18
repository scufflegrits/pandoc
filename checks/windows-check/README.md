# Standalone Windows launch check

Use this small unsigned console program to establish whether the work PC
can run a self-contained .NET executable. It prints operating system,
architecture, runtime, executable path and a success line. Treat the path
as private. The check does not run Word, Pandoc or the converter.

If you have the private kit, follow the [Windows pilot](../../docs/windows-review.md).
The runner performs this check before the template review.

## Build separately

From this directory with the .NET 10 SDK and access to the Windows runtime
packs, run the following command.

```sh
dotnet publish WindowsCheck.csproj -c Release -r win-x64 --self-contained true -p:PublishSingleFile=true -p:IncludeNativeLibrariesForSelfExtract=true -p:PublishTrimmed=true -o dist
```

Copy `dist/WindowsCheck.exe` to the Windows x64 PC. From the folder
containing the copy, run `.\WindowsCheck.exe` in PowerShell.
Record the success line or the exact policy message. Windows execution
is pending. A successful launch covers only this executable.
