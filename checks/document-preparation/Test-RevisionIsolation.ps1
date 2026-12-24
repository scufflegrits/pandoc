#requires -Version 7.4
param([switch]$KeepFiles)
$testRoot=if ($KeepFiles) {Join-Path $HOME "RoundTrip-TestFiles/RevisionIsolation"} else {[IO.Path]::GetTempPath()}
# Synthetic known outcomes, independent of Word's output.
$ErrorActionPreference='Stop'
$root=(Resolve-Path "$PSScriptRoot/../..").Path
$dir=New-Item -ItemType Directory -Path (Join-Path $testRoot ([guid]::NewGuid()))
function New-RowXml([string]$Text,[int]$Deleted=0,[string]$Inner='') {
    $props = if ($Deleted) { '<w:trPr><w:del w:id="'+$Deleted+'" w:author="Tester" w:date="2025-01-01T00:00:00Z"/></w:trPr>' }
    "<w:tr>$props<w:tc><w:p><w:r><w:t>$Text</w:t></w:r></w:p>$Inner<w:p/></w:tc></w:tr>"
}
function New-TableXml($Rows) {
    '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3600"/></w:tblGrid>'+ $Rows +'</w:tbl>'
}
function New-SampleDoc($Path,$Content,[switch]$OnlyContent) {
    Copy-Item "$root/tools/windows/pump.docx" $Path
    $zip=[IO.Compression.ZipFile]::Open($Path,'Update')
    try {
        $entry=$zip.GetEntry('word/document.xml')
        $r=[IO.StreamReader]::new($entry.Open())
        try {$xml=$r.ReadToEnd()} finally {$r.Dispose()}
        if ($OnlyContent) { $xml=$xml -replace '(?s)<w:body>.*</w:body>','<w:body></w:body>' }
        $entry.Delete()
        $w=[IO.StreamWriter]::new($zip.CreateEntry('word/document.xml').Open())
        try {$w.Write($xml.Replace('<w:body>',"<w:body>$Content<w:p/>"))} finally {$w.Dispose()}
    } finally {$zip.Dispose()}
}
try {
    $a="$dir/source.docx"; $b="$dir/accepted.docx"; $c="$dir/prepared.docx"
    $nested=New-TableXml (New-RowXml 'private nested')
    $gone=New-TableXml (New-RowXml 'private gone' 510 $nested)
    $one=New-RowXml 'first'
    $two=New-RowXml 'second'
    $pair=(New-TableXml $one)+'<w:p/>'+(New-TableXml $two)
    $partial=New-TableXml ($one+(New-RowXml 'obsolete' 511))
    New-SampleDoc $a ($gone+'<w:p/>'+$partial+'<w:p/>'+(New-TableXml $two))
    New-SampleDoc $b $pair
    New-SampleDoc $c (New-TableXml ($one+$two))
    . "$PSScriptRoot/Preservation.ps1"
    . "$PSScriptRoot/RevisionIsolation.ps1"
    $source=Get-TableSnapshot $a
    $accepted=Get-TableSnapshot $b
    $prepared=Get-TableSnapshot $c
    $left=Compare-TableSnapshots $source $accepted
    $right=Compare-TableSnapshots $accepted $prepared
    if ($source.Counts.DeletedRows -ne 2 -or $source.Counts.WholeMarked -ne 1 -or
        $source.Counts.NestedMarked -ne 1 -or $left.Exact -ne 3 -or $left.Unresolved -ne 0) {throw 'Deleted table, row or nested attribution'}
    if ($right.JoinBoundaries -ne 1 -or $right.Unresolved -ne 0) {throw 'Two tables joined'}
    New-SampleDoc "$dir/repeated.docx" ((New-TableXml $one)+'<w:p/>'+(New-TableXml $one))
    $duplicate=Get-TableSnapshot "$dir/repeated.docx"
    if ((Compare-TableSnapshots $duplicate $accepted).Ambiguous -ne 2) {throw 'Ambiguous duplicate'}
    if ((Compare-TableSnapshots $prepared $accepted).Unresolved -ne 1) {throw 'Unresolved table'}
    $three=New-RowXml 'third'
    New-SampleDoc "$dir/chain.docx" ($pair+'<w:p/>'+(New-TableXml $three))
    New-SampleDoc "$dir/combined.docx" (New-TableXml ($one+$two+$three))
    $chain=Get-TableSnapshot "$dir/chain.docx"
    $combined=Get-TableSnapshot "$dir/combined.docx"
    if ((Compare-TableSnapshots $chain $combined).JoinBoundaries -ne 2) {throw 'Three-table chain'}
    New-SampleDoc "$dir/overlap.docx" ((New-TableXml ($one+$two))+'<w:p/>'+(New-TableXml ($two+$three)))
    $overlap=Compare-TableSnapshots $chain (Get-TableSnapshot "$dir/overlap.docx")
    if ($overlap.Ambiguous -ne 3 -or $overlap.JoinBoundaries) {throw 'Overlapping candidates'}
    New-SampleDoc "$dir/boundary.docx" ((New-TableXml $one)+'<w:p><w:r><w:t>Separate</w:t></w:r></w:p>'+(New-TableXml $two))
    $boundary=Compare-TableSnapshots (Get-TableSnapshot "$dir/boundary.docx") $prepared
    if ($boundary.JoinBoundaries -ne 0 -or $boundary.Unresolved -ne 2) {throw 'Text between tables'}
    if ($source.Counts.RevisionMarkers -lt 2) {throw 'Missing revision marker counts'}
    . "$PSScriptRoot/Test-SemanticComparison.ps1"
    . "$PSScriptRoot/Test-ReferenceReview.ps1"
    if ($IsWindows) {
        $trial="$dir/single.docx"
        New-SampleDoc $trial ($revision.Replace('<w:pPr/>','<w:pPr><w:jc w:val="center"/></w:pPr>')) -OnlyContent
        $trialHash=(Get-FileHash $trial).Hash
        $split="$dir/split.docx"
        $page='<w:p><w:r><w:br w:type="page"/></w:r></w:p>'
        New-SampleDoc $split ($h1+(New-TableXml $one)+$page+(New-TableXml $two)+'<w:p/>'+$revision) -OnlyContent
        $before=(Get-FileHash $split).Hash
        foreach ($pass in 1,2) {
            $out="$dir/out$pass.docx"
            & "$root/scripts/Normalize-WordDocument.ps1" -InputFile $split -OutputFile $out -ReportPath "$out.json" -Operations 1,2,6 *> $null
            $report=Get-Content "$out.json" -Raw | ConvertFrom-Json
            $snapshot=Get-TableSnapshot $out
            if ($report.continuationTablesMerged -ne (2-$pass) -or $snapshot.Counts.TopLevel -ne 1 -or
                $snapshot.Counts.Rows -ne 2 -or $snapshot.Counts.RevisionMarkers -or !$report.revisionCleanup.verified -or
                $before -ne (Get-FileHash $split).Hash) {throw "Saved join verification failed on pass $pass, merged $($report.continuationTablesMerged), verified $($report.revisionCleanup.verified)"}
            $split=$out
            $before=(Get-FileHash $split).Hash
        }
        $app=New-Object -ComObject Word.Application
        try {
            $app.AutomationSecurity=3
            $app.DisplayAlerts=0
            $app.Visible=$false
            New-SampleDoc "$dir/loc.docx" ($h1+(New-TableXml $one)) -OnlyContent
            $location=Get-UnmatchedLocation $app "$dir/loc.docx" 1 1
            if ($location -notmatch 'table 1, physical page 1, Word section 1') {throw "Unexpected table location $location"}
            Copy-Item $trial "$dir/probe.docx"
            $outcome=Invoke-SingleRevisionProbe $app "$dir/probe.docx"
            if ($outcome -ne 'remaining in memory 0, after reopen 0, saved markers 0' -or $trialHash -ne (Get-FileHash $trial).Hash) {
                throw "Individual acceptance trial: $outcome"
            }
            'PASS individual revision trial, save and reopen'
        } finally { $app.Quit(0) }
        $hashes=Get-FileHash -LiteralPath $a,$c
        $result = & "$root/scripts/Compare-WordDocuments.ps1" -Original $a -Prepared $c -IsolateRevisions | Out-String
        $result
        if ($result -notmatch 'Semantic comparison' -or $result -notmatch 'TopLevel\s+4\s+3\s+2\s+-1\s+-1' -or
            $result -notmatch 'Nested\s+1\s+0\s+0' -or $result -notmatch 'JoinBoundaries\s+0\s+1' -or
            $result -match 'private|\.docx|[a-f0-9]{64}') { throw 'Word isolation or privacy failure' }
        foreach ($h in $hashes) { if ((Get-FileHash -LiteralPath $h.Path).Hash -ne $h.Hash) {throw 'Input changed'} }
    }
    'PASS revision isolation'
} finally {if ($KeepFiles) { Write-Host "Saved synthetic test files in $dir" } else { Remove-Item -LiteralPath $dir -Recurse -Force }}
