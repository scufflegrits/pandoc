# Only classify a single unambiguous inserted or removed empty paragraph.
function Add-ParagraphEvidence($Stats,$Old,$New) {
    $a=$Old.Parts; $b=$New.Parts
    if ([Math]::Abs($a.Count-$b.Count) -ne 1) { $Stats.ParagraphUnknown++; return }
    $added=$b.Count -gt $a.Count
    if (!$added) { $a,$b=$b,$a }
    $i=0
    while ($i -lt $a.Count -and $a[$i] -ceq $b[$i]) { $i++ }
    if ($b[$i] -notin 'blank','formatted' -or ($i -and $b[$i-1] -ceq $b[$i])) {
        $Stats.ParagraphUnknown++; return
    }
    for ($j=$i; $j -lt $a.Count; $j++) {
        if ($a[$j] -cne $b[$j+1]) { $Stats.ParagraphUnknown++; return }
    }
    if ($added) { $Stats.EmptyAdded++ } else { $Stats.EmptyRemoved++ }
    if ($i -eq 0) { $Stats.EmptyFirst++ }
    elseif ($i -eq $a.Count) { $Stats.EmptyLast++ }
    else { $Stats.EmptyMiddle++ }
    if ($b[$i] -eq 'formatted') { $Stats.EmptyFormatted++ }
}

function Get-ImageSignatures($Archive) {
    $map=@{}
    if (!$Archive.GetEntry('word/_rels/document.xml.rels')) {return $map}
    $rels=Read-WordPart $Archive 'word/_rels/document.xml.rels'
    foreach ($rel in $rels.DocumentElement.ChildNodes) {
        if ($rel.Type -notlike '*/image' -or $rel.TargetMode -eq 'External') {continue}
        $uri=[uri]::new([uri]'https://package.invalid/word/document.xml',[string]$rel.Target)
        if ($uri.Host -ne 'package.invalid') {continue}
        $entry=$Archive.GetEntry([uri]::UnescapeDataString($uri.AbsolutePath.TrimStart('/')))
        if (!$entry) {continue}
        $stream=$entry.Open()
        try {$map[$rel.Id]=[Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($stream))}
        finally {$stream.Dispose()}
    }
    return $map
}

function Get-ReviewShape($Node,$Ns,$Media) {
    $images=@(foreach ($image in $Node.SelectNodes('.//*[local-name()="blip" or local-name()="imagedata"][not(ancestor::mc:Fallback)]',$Ns)) {
        $id=$image.SelectSingleNode('@*[local-name()="embed" or local-name()="id"]').Value
        if ($id -and $Media[$id]) { $Media[$id] } else { '?' }
    })
    # Field instructions can be split over several runs on save.
    $codes=[Text.StringBuilder]::new()
    foreach ($field in $Node.SelectNodes('.//w:instrText|.//w:fldSimple/@w:instr|.//w:fldChar/@w:fldCharType',$Ns)) {
        if ($field.LocalName -eq 'instrText') { [void]$codes.Append($field.InnerText) }
        elseif ($field.LocalName -eq 'instr') {
            $sep=[string][char]30
            [void]$codes.Append($sep+'begin'+$sep+$field.Value+$sep+'separate'+$sep+$sep+'end'+$sep)
        } else { [void]$codes.Append([char]30).Append($field.Value).Append([char]30) }
    }
    $text=@(foreach ($p in $Node.SelectNodes('.//w:p',$Ns)) { Get-TextDigest (Get-VisibleWords $p $Ns) })
    $layout=@(foreach ($n in $Node.SelectNodes('.//w:tbl|.//w:tr|.//w:tc|.//w:p|.//w:gridSpan|.//w:vMerge|.//w:pStyle',$Ns)) {
        $n.LocalName+'='+$n.GetAttribute('val',$Ns.LookupNamespace('w'))
    })
    [ordered]@{
        rows=$Node.SelectNodes('./w:tr',$Ns).Count
        cells=$Node.SelectNodes('./w:tr/w:tc',$Ns).Count
        nested=$Node.SelectNodes('.//w:tbl',$Ns).Count
        images=$images.Count
        media=($images -join ',')
        fields=Get-TextDigest ($codes.ToString())
        text=Get-TextDigest ($text -join '')
        layout=Get-TextDigest ($layout -join ',')
    }
}

function Get-ShapeChanges($A,$B) {
    foreach ($key in $A.Keys) {
        if ($key -eq 'media' -and ($A.media+$B.media).Contains('?')) { 'media=unknown' }
        elseif ($A[$key] -is [int]) { "$key=$($A[$key])/$($B[$key])" }
        elseif ($A[$key] -ceq $B[$key]) { "$key=same" }
        else { "$key=different" }
    }
}

function Compare-ReviewCandidates($Before,$After,$Left,$Right) {
    $a=$Before.Tables.Where({!$_.Nested -and $_.Ordinal -eq $Left},'First')[0]
    $b=$After.Tables.Where({!$_.Nested -and $_.Ordinal -eq $Right},'First')[0]
    if (!$a -or !$b) {return 'Candidate evidence unavailable'}
    'Candidates only: '+((Get-ShapeChanges $a.Shape $b.Shape) -join ' ')
}

function Compare-RepeatStructure($Before,$After) {
    $changes=@(foreach ($key in $Before.Shape.Keys) {
        if ($Before.Shape[$key] -cne $After.Shape[$key]) { $key }
    })
    if (($Before.Shape.media+$After.Shape.media).Contains('?')) {$changes+='unresolved images'}
    if ($Before.Counts.RevisionMarkers -ne $After.Counts.RevisionMarkers) {$changes+='revisions'}
    if ($changes.Count) {return 'review '+($changes -join ', ')}
    'stable'
}
