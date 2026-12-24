#requires -Version 7.4
param([switch]$KeepFiles)
$testRoot=if ($KeepFiles) {Join-Path $HOME "RoundTrip-TestFiles/Preservation"} else {[IO.Path]::GetTempPath()}
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/Preservation.ps1"
$folder = New-Item -ItemType Directory -Path (Join-Path $testRoot ([guid]::NewGuid()))
function New-Sample($Path,$Body,$Image='private-image') {
    $zip = [IO.Compression.ZipFile]::Open($Path,'Create')
    try {
        $parts = @{
            'word/document.xml' = '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><w:body>'+ $Body +'</w:body></w:document>'
            'word/_rels/document.xml.rels' = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="img" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/p.png"/><Relationship Id="link" TargetMode="External" Target="https://example.invalid/private"/></Relationships>'
            'word/media/p.png' = $Image
        }
        foreach($key in $parts.Keys) {
            $writer = [IO.StreamWriter]::new($zip.CreateEntry($key).Open())
            try { $writer.Write($parts[$key]) } finally { $writer.Dispose() }
        }
    } finally { $zip.Dispose() }
}
try {
    $pic = '<w:p><w:r><w:drawing><a:blip r:embed="img"/></w:drawing></w:r></w:p>'
    $table = "<w:tbl><w:tr><w:tc>$pic</w:tc></w:tr></w:tbl>"
    $linked = '<w:p><a:blip r:link="link"/></w:p>'
    $a = "$folder/a.docx"
    $b = "$folder/b.docx"
    New-Sample $a "<w:del>$pic</w:del><w:moveFrom>$pic</w:moveFrom>$table$pic$linked"
    New-Sample $b $pic
    $old = Get-PreservationData $a
    $new = Get-PreservationData $b
    $result = Compare-ImagePlacements $old $new
    if ($old.Counts.Images -ne 5 -or $old.Counts.DeletedImages -ne 1 -or $old.Counts.MoveSources -ne 1 -or
        $old.Counts.UnresolvedImages -ne 1 -or $result.LiveUnmatched -ne 1 -or $result.LiveMatched -ne 1 -or
        $result.DeletedUnmatched -ne 1 -or $result.MoveSourceUnmatched -ne 1) {throw 'Placement accounting'}
    New-Sample "$folder/c.docx" $pic 'changed'
    $result = Compare-ImagePlacements $new (Get-PreservationData "$folder/c.docx")
    if ($result.LiveUnmatched -ne 1 -or $result.NewUnmatched -ne 1) {throw 'Replacement at equal count'}
    . "$PSScriptRoot/RevisionIsolation.ps1"
    New-Sample "$folder/left.docx" $table
    New-Sample "$folder/right.docx" $table 'other bytes'
    $difference=Compare-ReviewCandidates (Get-TableSnapshot "$folder/left.docx") (Get-TableSnapshot "$folder/right.docx") 1 1
    if ($difference -notmatch 'media=different' -or $difference -notmatch 'images=1/1') {throw 'Candidate image replacement missed'}
    $nested = "<w:tbl><w:tr><w:trPr><w:del/></w:trPr><w:tc>$table</w:tc></w:tr></w:tbl>"
    New-Sample "$folder/d.docx" $nested
    $d = Get-PreservationData "$folder/d.docx"
    if ($d.Counts.DeletedImages -ne 1 -or $d.Counts.NestedTables -ne 1) {throw 'Deleted row or nested table'}
    if ($result.NewUnmatched -ne 1) {throw 'Unexpected image replacement'}
    $oldTitles = @{tableInventory=@(@{caption='Table 3-17  Title';mergedRegions=@()},@{caption='Table 3-18  Title';mergedRegions=@()})}
    $newTitles = @{tableInventory=@(@{caption='Table 4‑1  Title';mergedRegions=@()})}
    $titles = Compare-Occurrences (Get-TableTitles $oldTitles) (Get-TableTitles $newTitles)
    if ($titles.Missing -ne 1 -or $titles.Added -ne 0) {throw 'Renumbered and repeated titles'}
    if ((Compare-Occurrences $d.Nested $new.Nested).Missing -ne 1) {throw 'Missing nested table'}
    'PASS duplicate placements, tracked deletions, moves, external links, changed image and nested table'
} finally { if ($KeepFiles) { Write-Host "Saved synthetic test files in $folder" } else { Remove-Item -LiteralPath $folder -Recurse -Force } }
