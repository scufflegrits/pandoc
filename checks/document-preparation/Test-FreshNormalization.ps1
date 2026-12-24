#requires -Version 7.4
$ErrorActionPreference='Stop'
$root=(Resolve-Path "$PSScriptRoot/../..").Path
$dir=New-Item -ItemType Directory -Path (Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid()))
try {
    $src=Join-Path $dir 'original.docx'
    $img=Join-Path $dir 'image.gif'
    [IO.File]::WriteAllBytes($img,[Convert]::FromBase64String('R0lGODlhAQABAIAAAAAAAP///ywAAAAAAQABAAACAUwAOw=='))
    $word=New-Object -ComObject Word.Application
    try {
        $word.DisplayAlerts=0
        $doc=$word.Documents.Add()
        $doc.Content.Text="Example`rX`rBody`rY`rFigure 1-5  Original title`r"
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
        $doc.SaveAs2($src,16)
        $doc.Close(0)
    } finally {$word.Quit(0)}
    $hash=(Get-FileHash $src).Hash
    & "$root/scripts/Normalize-WordDocument.ps1" -InputFile $src -OutputFile "$dir/check.docx" -Operations 1,2,5 *> $null
    function Assert-Figures($path) {
        $zip=[IO.Compression.ZipFile]::OpenRead($path)
        try {
            $reader=[IO.StreamReader]::new($zip.GetEntry('word/document.xml').Open())
            try {$xml=$reader.ReadToEnd()} finally {$reader.Dispose()}
        } finally {$zip.Dispose()}
        if ([regex]::Matches($xml,'SEQ\s+Figure').Count -ne 2 -or [regex]::Matches($xml,'STYLEREF').Count -ne 2 -or
            $xml -notmatch 'Original title' -or [regex]::Matches($xml,'\[caption needed\]').Count -ne 1) {throw 'Expected two live figure captions with retained title'}
    }
    Assert-Figures "$dir/check.docx"
    $result=& "$root/scripts/Compare-WordDocuments.ps1" -Original $src -NormalizeFresh | Out-String
    $result
    $fresh=Get-ChildItem $dir -Directory -Filter 'review-*'
    Assert-Figures (Join-Path $fresh.FullName 'prepared.docx')
    if ($result -notmatch 'Semantic comparison' -or $result -notmatch 'verified=True' -or (Get-FileHash $src).Hash -ne $hash) {throw 'Fresh review failed'}
    & "$root/scripts/Normalize-WordDocument.ps1" -InputFile "$dir/check.docx" -OutputFile "$dir/repeat.docx" -Operations 1,2,5 *> $null
    Assert-Figures "$dir/repeat.docx"
    'PASS fresh normalization'
} finally {Remove-Item -LiteralPath $dir -Recurse -Force}
