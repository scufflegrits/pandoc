#requires -Version 7.4
param([switch]$KeepFiles)
$testRoot=if ($KeepFiles) {Join-Path $HOME "RoundTrip-TestFiles/FreshNormalization"} else {[IO.Path]::GetTempPath()}
$ErrorActionPreference='Stop'
$root=(Resolve-Path "$PSScriptRoot/../..").Path
$dir=New-Item -ItemType Directory -Path (Join-Path $testRoot ([guid]::NewGuid()))
try {
    $src=Join-Path $dir 'original.docx'
    $img=Join-Path $dir 'image.gif'
    [IO.File]::WriteAllBytes($img,[Convert]::FromBase64String('R0lGODlhAQABAIAAAAAAAP///ywAAAAAAQABAAACAUwAOw=='))
    $word=New-Object -ComObject Word.Application
    try {
        $word.DisplayAlerts=0
        $doc=$word.Documents.Add()
        $doc.Content.Text="Example`rX`rBody`rY`rFigure 1-5  Original title`rTable 1-1  Retain me`r`rEnd`r"
        $doc.Paragraphs.Item(1).Range.Style='Heading 1'
        $doc.Paragraphs.Item(5).Range.Style='Caption'
        foreach ($kind in 'Table','Figure') {
            try {$null=$doc.Styles.Item("Caption - $kind")} catch {$null=$doc.Styles.Add("Caption - $kind",1)}
        }
        foreach ($n in 4,2) {
            $r=$doc.Paragraphs.Item($n).Range
            $r.End--
            $null=$doc.InlineShapes.AddPicture($img,$false,$true,$r)
        }
        $doc.Paragraphs.Item(6).Range.Style='Caption - Table'
        $doc.Paragraphs.Item(7).Range.Style='Body Text'
        $at=$doc.Paragraphs.Item(8).Range
        $at.Collapse(1)
        $tbl=$doc.Tables.Add($at,1,1)
        $tbl.Cell(1,1).Range.Text='test cell'
        $at=$doc.Paragraphs.Last.Range
        $at.Text="Keep this introduction`r"
        $at=$doc.Paragraphs.Last.Range
        $at.Collapse(1)
        $bare=$doc.Tables.Add($at,2,2)
        $bare.Cell(1,1).Range.Text='Header'
        $bare.Cell(2,1).Range.Text='Preserved'
        $destination=$doc.Paragraphs.Item(1).Range
        $destination.End--
        $null=$doc.Bookmarks.Add('PrivateTestHeading',$destination)
        $reference=$doc.Paragraphs.Item(3).Range
        $reference.End--
        $reference.Collapse(0)
        $null=$doc.Fields.Add($reference,-1,'PAGEREF PrivateTestHeading \h',$false)
        $doc.SaveAs2($src,16)
        $doc.Close(0)
    } finally {$word.Quit(0)}
    $hash=(Get-FileHash $src).Hash
    . "$PSScriptRoot/Preservation.ps1"
    . "$PSScriptRoot/RevisionIsolation.ps1"
    & "$root/scripts/Normalize-WordDocument.ps1" -InputFile $src -OutputFile "$dir/table.docx" -Operations 1,2,4 *> $null
    $prior=Get-TableSnapshot $src
    $captioned=Get-TableSnapshot "$dir/table.docx"
    if ($prior.Tables.Count -ne 2 -or $captioned.Tables.Count -ne 2) {throw 'Expected two separate tables'}
    if ($prior.Tables[1].Semantic -ne $captioned.Tables[1].Semantic) {throw 'Table caption insertion changed cell content or paragraphs'}
    if ((Get-Content "$dir/table.docx.normalization.json" -Raw|ConvertFrom-Json).tableCaptionsAdded -ne 1) {throw 'Expected one new table caption'}
    & "$root/scripts/Normalize-WordDocument.ps1" -InputFile $src -OutputFile "$dir/check.docx" -Operations 1,2,5 *> $null
    function Assert-Figures($path,$tables=0) {
        $zip=[IO.Compression.ZipFile]::OpenRead($path)
        try {
            $reader=[IO.StreamReader]::new($zip.GetEntry('word/document.xml').Open())
            try {$xml=$reader.ReadToEnd()} finally {$reader.Dispose()}
        } finally {$zip.Dispose()}
        # Word may split a title across runs on save. Preserve paragraph boundaries.
        $paragraphs=foreach ($p in ([xml]$xml).GetElementsByTagName('w:p')) {
            ($p.GetElementsByTagName('w:t') | ForEach-Object InnerText) -join ''
        }
        $visible=$paragraphs -join "`n"
        if ($paragraphs -cnotcontains 'Keep this introduction' -or $paragraphs -cnotcontains 'Table 1-1  Retain me' -or $paragraphs -cnotcontains 'test cell') {throw 'Table content or title lost'}
        if ([regex]::Matches($xml,'SEQ\s+Figure').Count -ne 2 -or [regex]::Matches($xml,'STYLEREF').Count -ne (2+$tables) -or
            $visible -notmatch 'Original title' -or [regex]::Matches($visible,'\[caption needed\]').Count -ne (1+$tables)) {throw 'Expected two live figure captions with retained title'}
    }
    Assert-Figures "$dir/check.docx"
    $result=& "$root/scripts/Compare-WordDocuments.ps1" -Original $src -NormalizeFresh | Out-String
    $result
    $fresh=Get-ChildItem $dir -Directory -Filter 'review-*'
    $reviewFile=Join-Path $fresh.FullName 'comparison.txt'
    if (!$result.TrimEnd().EndsWith("Review file: $reviewFile")) {throw 'Missing final absolute review path'}
    $saved=Get-Content -LiteralPath $reviewFile -Raw
    if ($saved -notmatch 'PAGEREF destinations' -or $saved -notmatch 'DOCX006 evidence' -or $saved -notmatch 'Lint pass 2' -or $saved -notmatch 'DOCX[0-9]{3}\s+\d+\s+\d+' -or $saved -notmatch 'Field stream unchanged' -or $saved.Contains($fresh.FullName)) {throw 'Incomplete report or private path in report'}
    if ($saved -notmatch 'Pass1=1 Pass2=1 .*Unchanged=1' -or $saved -match 'PrivateTestHeading') {throw 'Word page reference missing, changed or disclosed'}
    $note=Get-Content "$($fresh.FullName)/prepared.docx.normalization.json" -Raw | ConvertFrom-Json
    if ($note.tableCaptionsAdded -ne 1) { throw 'Duplicated caption across a Body Text spacer' }
    if ($result -notmatch 'Repeat structural check: stable' -or $result -notmatch 'Lint pass 1' -or $result -notmatch 'Lint pass 2') {throw 'Missing repeat and lint verification'}
    Assert-Figures (Join-Path $fresh.FullName 'second.docx') 1
    Assert-Figures (Join-Path $fresh.FullName 'prepared.docx') 1
    if ($result -notmatch 'Semantic comparison' -or $result -notmatch 'verified=True' -or (Get-FileHash $src).Hash -ne $hash) {throw 'Fresh review failed'}
    & "$root/scripts/Normalize-WordDocument.ps1" -InputFile "$dir/check.docx" -OutputFile "$dir/repeat.docx" -Operations 1,2,5 *> $null
    Assert-Figures "$dir/repeat.docx"
    'PASS fresh normalization'
} finally {if ($KeepFiles) { Write-Host "Saved synthetic test files in $dir" } else { Remove-Item -LiteralPath $dir -Recurse -Force }}
