# Only classify a single unambiguous inserted or removed empty paragraph.
function Add-ParagraphEvidence($Stats,$Old,$New) {
    $a=$Old.Parts; $b=$New.Parts
    if ([Math]::Abs($a.Count-$b.Count) -ne 1) { $Stats.MultipleParagraphs++; $Stats.ParagraphUnknown++; return }
    $added=$b.Count -gt $a.Count
    if (!$added) { $a,$b=$b,$a }
    $i=0
    while ($i -lt $a.Count -and $a[$i] -ceq $b[$i]) { $i++ }
    if ($b[$i] -notin 'blank','formatted' -or ($i -and $b[$i-1] -ceq $b[$i])) {
        if ($b[$i] -in 'blank','formatted') { $Stats.RepeatedBlank++ }
        else { $Stats.ContentBoundary++ }
        $Stats.ParagraphUnknown++; return
    }
    for ($j=$i; $j -lt $a.Count; $j++) {
        if ($a[$j] -cne $b[$j+1]) { $Stats.ContentBoundary++; $Stats.ParagraphUnknown++; return }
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
    # Keep cell boundaries and include nested cells. Blank paragraphs carry no words.
    $wording=@(foreach ($cell in $Node.SelectNodes('.//w:tc',$Ns)) {
        $parts=foreach ($para in $cell.SelectNodes('./w:p',$Ns)) {
            $part=Get-VisibleWords $para $Ns
            if ($part) { $part }
        }
        Get-TextDigest (($parts -join ' ') -replace '\s+',' ')
    })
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
        wording=Get-TextDigest ($wording -join '')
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

# Keep targets and instructions private. Only known field names leave this function.
function Get-FieldInventory($Body,$Ns,$Positions=$null) {
    $stack=[Collections.Generic.Stack[object]]::new()
    $items=[Collections.Generic.List[object]]::new()
    foreach ($n in $Body.SelectNodes('.//w:instrText|.//w:fldSimple/@w:instr|.//w:fldChar/@w:fldCharType',$Ns)) {
        if ($n.LocalName -eq 'instr') {
            $items.Add(@{Code=$n.Value; Closed=$true; First=$n.OwnerElement; Last=$n.OwnerElement})
        } elseif ($n.LocalName -eq 'instrText') {
            if ($stack.Count) { $stack.Peek().Code+=$n.InnerText }
            else { $items.Add(@{Code='';Closed=$false; First=$n.OwnerElement ?? $n}) }
        } elseif ($n.Value -eq 'begin') {
            $item=@{Code='';Closed=$false; First=$n.OwnerElement ?? $n}
            $items.Add($item)
            $stack.Push($item)
        } elseif ($n.Value -eq 'end') {
            if ($stack.Count) { $closed=$stack.Pop(); $closed.Closed=$true; $closed.Last=$n.OwnerElement }
            else { $items.Add(@{Code='';Closed=$false; First=$n.OwnerElement ?? $n}) }
        }
    }
    foreach ($item in $items) {
        $code=$item.Code.Trim()
        $kind='OTHER'
        if (!$item.Closed -or !$code) { $kind='MALFORMED' }
        elseif ($code -match '^(REF|PAGEREF|STYLEREF|SEQ|PAGE|NUMPAGES|TOC|HYPERLINK|DATE|TIME|DOCPROPERTY|NOTEREF|IF|MERGEFIELD)\b') {
            $kind=$Matches[1].ToUpperInvariant()
        }
        # Preserve spaces within quoted arguments.
        $tokens=[regex]::Matches($code,'"[^"]*"|[^"\s]+|"')
        $normalized=($tokens | ForEach-Object Value) -join [char]31
        $arg=''
        $tail=''
        if ($kind -in 'REF','PAGEREF','SEQ','STYLEREF','NOTEREF','DOCPROPERTY' -and $tokens.Count -gt 1) {
            if (!$tokens[1].Value.StartsWith('\')) {
                $arg=$tokens[1].Value
                $tail=($tokens | Select-Object -Skip 2 | ForEach-Object Value) -join [char]31
            }
        }
        if ($Positions) {
            $target=$arg.Trim('"')
            [pscustomobject]@{
                Kind=$kind; First=$Positions[$item.First]; Last=if ($item.Last) {$Positions[$item.Last]}
                Target=if ($target) {Get-TextDigest $target.ToUpperInvariant()}
                Generated=($target -match '^_Toc')
            }
            continue
        }
        [pscustomobject]@{
            Kind=$kind; Raw=Get-TextDigest $item.Code; Normal=Get-TextDigest $normalized
            Argument=Get-TextDigest $arg; Switches=Get-TextDigest $tail
        }
    }
}

function Get-FieldCounts($Items,$Property) {
    $counts=@{}
    foreach ($item in $Items) { $counts[$item.$Property]++ }
    return $counts
}

function Compare-FieldEvidence($Before,$After) {
    $kinds=@($Before.Fields.Kind)+@($After.Fields.Kind) | Where-Object {$_} | Sort-Object -Unique
    foreach ($kind in $kinds) {
        $old=@($Before.Fields | Where-Object Kind -eq $kind)
        $new=@($After.Fields | Where-Object Kind -eq $kind)
        $raw=Compare-Occurrences (Get-FieldCounts $old Raw) (Get-FieldCounts $new Raw)
        $norm=Compare-Occurrences (Get-FieldCounts $old Normal) (Get-FieldCounts $new Normal)
        $spacing=$raw.Missing-$norm.Missing
        $changed=[Math]::Min($norm.Missing,$norm.Added)
        $removed=$norm.Missing-$changed
        $added=$norm.Added-$changed
        if ($raw.Missing -or $raw.Added -or $kind -eq 'MALFORMED' -or ($old.Raw -join '') -cne ($new.Raw -join '')) {
            $argsDiff=Compare-Occurrences (Get-FieldCounts $old Argument) (Get-FieldCounts $new Argument)
            $switchDiff=Compare-Occurrences (Get-FieldCounts $old Switches) (Get-FieldCounts $new Switches)
            $argument=[Math]::Min($argsDiff.Missing,$argsDiff.Added)
            $switches=[Math]::Min($switchDiff.Missing,$switchDiff.Added)
            $reordered=(!$raw.Missing -and !$raw.Added -and ($old.Raw -join '') -cne ($new.Raw -join ''))
            "Field $kind instruction=$changed spacing=$spacing added=$added removed=$removed argument=$argument switches=$switches reordered=$reordered count=$($old.Count)/$($new.Count)"
        }
    }
    if ($Before.Shape.fields -ne $After.Shape.fields) { 'Field stream differs. Check order or field boundaries if counts match.' }
    else { 'Field stream unchanged.' }
}

function Format-LintCodes($First,$Second) {
    'Diagnostic            Pass 1   Pass 2   Change'
    foreach ($key in (@($First.Keys)+@($Second.Keys) | Sort-Object -Unique)) {
        if ($key -cnotmatch '^(Error|Warning|Info) DOCX[0-9]{3}$') { continue }
        $x=[long]$First[$key]; $y=[long]$Second[$key]
        '{0,-20} {1,7} {2,8} {3,8:+0;-0;0}' -f $key,$x,$y,($y-$x)
    }
}
