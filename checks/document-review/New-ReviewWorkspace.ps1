#Requires -Version 7.4
param([Parameter(Mandatory)][string]$Source)
$ErrorActionPreference = 'Stop'
$file = Get-Item -LiteralPath $Source
if ($file.PSIsContainer -or $file.Extension -ne '.docx') { throw 'Select a DOCX file.' }
$tools = (Resolve-Path "$PSScriptRoot/../../tools/windows").Path
Get-Content "$tools/SHA256SUMS" | ForEach-Object {
    $expected, $name = $_ -split '  ', 2
    if ((Get-FileHash -LiteralPath (Join-Path $tools $name)).Hash -ne $expected) {
        throw "Checksum mismatch for $name"
    }
}
$rt = Join-Path $tools 'RoundTrip.exe'
$review = Join-Path $file.DirectoryName 'review'
$cache = Join-Path $review 'tools'
$archive = Join-Path $tools 'pandoc-3.13-windows-x86_64.zip'
$entry = 'pandoc-3.13/pandoc.exe'
$pandoc = Join-Path $cache $entry

# Check the cached executable against the verified ZIP on every run.
$zip = [IO.Compression.ZipFile]::OpenRead($archive)
try {
    $stream = $zip.GetEntry($entry).Open()
    try { $expected = (Get-FileHash -InputStream $stream).Hash }
    finally { $stream.Dispose() }
} finally { $zip.Dispose() }
if (!(Test-Path -LiteralPath $pandoc)) {
    Expand-Archive -LiteralPath $archive -DestinationPath $cache
}
if ((Get-FileHash -LiteralPath $pandoc).Hash -ne $expected) {
    throw "Cached Pandoc checksum mismatch. Stop and review the cache at $cache"
}

$started = Get-Date
$id = $started.ToString('yyyyMMdd-HHmmss') + '-' + [guid]::NewGuid().ToString('N').Substring(0,8)
$work = Join-Path $review $file.BaseName $id
New-Item -ItemType Directory -Path $work | Out-Null
$copy = Join-Path $work 'source.docx'
$hash = (Get-FileHash -LiteralPath $file.FullName).Hash
Copy-Item -LiteralPath $file.FullName -Destination $copy
if ((Get-FileHash -LiteralPath $copy).Hash -ne $hash) { throw 'Source changed during copy.' }
$commit = git -C $PSScriptRoot rev-parse HEAD 2>$null
if ($LASTEXITCODE -ne 0) { $commit = 'unknown' }
[ordered]@{
    started = $started.ToString('o')
    commit = $commit
    sourceHash = $hash
    roundTripHash = (Get-FileHash -LiteralPath $rt).Hash
    pandocHash = $expected
} | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $work 'run.json')
[pscustomobject]@{ Work=$work; Copy=$copy; OriginalHash=$hash; Pandoc=$pandoc; RoundTrip=$rt }
