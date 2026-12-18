# Windows x64 launch check

Copy only dist/WindowsCheck.exe to the work PC. In PowerShell from that
folder run `.\WindowsCheck.exe`. Record the success line or exact block
message. The unsigned build includes .NET 10. No SDK installation is needed.

Rebuild from this directory with the .NET 10 SDK.

```
dotnet publish WindowsCheck.csproj -c Release -r win-x64 --self-contained true -p:PublishSingleFile=true -p:IncludeNativeLibrariesForSelfExtract=true -p:PublishTrimmed=true -o dist
```
