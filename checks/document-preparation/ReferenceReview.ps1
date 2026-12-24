# XML-only, main story. Positions and digests stay local to the comparison.
function Get-ReferenceReview($Path,$Findings) {
    $zip=[IO.Compression.ZipFile]::OpenRead($Path)
    try { $doc=Read-WordPart $zip 'word/document.xml' } finally { $zip.Dispose() }
    $ns=[Xml.XmlNamespaceManager]::new($doc.NameTable)
    $w=$doc.DocumentElement.NamespaceURI
    $ns.AddNamespace('w',$w)
    $body=$doc.SelectSingleNode('/w:document/w:body',$ns)
    $blocks=@($body.SelectNodes('./*',$ns))
    $stats=[ordered]@{Findings=0; Unmapped=0; Blocks=0; Tables=0; Nested=0; Images=0; Hyperlinks=0
        ContainedBlocks=0; BoundaryBlocks=0; InvalidBlocks=0; NoBookmarkBlocks=0; LinkedBlocks=0
        Internal=0; Crossing=0; Enclosing=0; InvalidBookmarks=0; FieldCrossing=0
        Local=0; Inbound=0; Outbound=0; UnresolvedLinks=0}
    $affected=@{}
    foreach ($finding in $Findings) {
        if ($finding.code -ne 'DOCX006') {continue}
        $stats.Findings++
        $i=[int]$finding.block
        if ($i -lt 1 -or $i -gt $blocks.Count) { $stats.Unmapped++; continue }
        if ($affected.ContainsKey($i)) {continue}
        $affected[$i]=@{Class='NoBookmarkBlocks'; Linked=$false}
        $stats.Blocks++
        $node=$blocks[$i-1]
        if ($node.LocalName -eq 'tbl') {$stats.Tables++}
        if ($node.SelectSingleNode('.//w:tbl',$ns)) {$stats.Nested++}
        if ($node.SelectSingleNode('.//*[local-name()="blip" or local-name()="imagedata"]',$ns)) {$stats.Images++}
        if ($node.SelectSingleNode('.//w:hyperlink',$ns)) {$stats.Hyperlinks++}
    }
    $positions=@{}; $ranges=@{}; $names=@{}; $hashes=@{}
    $links=[Collections.Generic.List[object]]::new()
    $order=0; $i=0
    foreach ($block in $blocks) {
        $i++
        if (!$block.SelectSingleNode('descendant-or-self::*[self::w:bookmarkStart or self::w:bookmarkEnd or self::w:fldSimple or self::w:fldChar or self::w:instrText or self::w:hyperlink]',$ns)) {continue}
        $text=[Text.StringBuilder]::new()
        foreach ($node in $block.SelectNodes('descendant-or-self::w:*',$ns)) {
            $kind=$node.LocalName
            if ($kind -eq 't') { [void]$text.Append($node.InnerText); continue }
            if ($kind -in 'p','tc','tr','tab','br','drawing','object','pict','noBreakHyphen') {
                [void]$text.Append([char]30).Append($kind).Append([char]30)
                continue
            }
            if ($kind -notin 'bookmarkStart','bookmarkEnd','fldSimple','fldChar','instrText','hyperlink') {continue}
            $order++
            $point=@{Block=$i; Offset=$text.Length; Order=$order}
            $positions[$node]=$point
            if ($kind -eq 'hyperlink') {
                $anchor=$node.GetAttribute('anchor',$w)
                if ($anchor) { $links.Add(@{First=$point;Target=Get-TextDigest $anchor.ToUpperInvariant()}) }
            }
            if ($kind -notin 'bookmarkStart','bookmarkEnd') {continue}
            $id=$node.GetAttribute('id',$w)
            if (!$ranges.ContainsKey($id)) { $ranges[$id]=@{Points=[Collections.Generic.List[object]]::new()} }
            $range=$ranges[$id]
            $range.Points.Add($point)
            if ($kind -eq 'bookmarkStart') {
                $name=$node.GetAttribute('name',$w)
                $key=Get-TextDigest $name.ToUpperInvariant()
                if ($names.ContainsKey($key)) { $names[$key].Bad=$true; $range.Bad=$true }
                if (!$name -or !$id -or $node.HasAttribute('colFirst',$w) -or $node.HasAttribute('colLast',$w)) { $range.Bad=$true }
                $names[$key]=$range
                $range.Start=$point
            } else { $range.End=$point }
        }
        $hashes[$i]=Get-TextDigest $text.ToString()
    }
    foreach ($range in $ranges.Values) {
        $a=$range.Start; $b=$range.End
        if ($range.Bad -or !$a -or !$b -or $range.Points.Count -ne 2 -or $a.Order -ge $b.Order) {
            $range.Bad=$true
            $touches=$false
            foreach ($point in $range.Points) {
                if ($affected.ContainsKey($point.Block)) {
                    $affected[$point.Block].Class='InvalidBlocks'
                    $touches=$true
                }
            }
            if ($touches) {$stats.InvalidBookmarks++}
            continue
        }
        foreach ($i in $affected.Keys) {
            if ($i -lt $a.Block -or $i -gt $b.Block) {continue}
            if ($a.Block -eq $i -and $b.Block -eq $i) {
                $stats.Internal++
                if ($affected[$i].Class -eq 'NoBookmarkBlocks') { $affected[$i].Class='ContainedBlocks' }
                continue
            }
            if ($affected[$i].Class -ne 'InvalidBlocks') { $affected[$i].Class='BoundaryBlocks' }
            if ($a.Block -eq $i -or $b.Block -eq $i) { $stats.Crossing++ }
            elseif ($a.Block -lt $i -and $b.Block -gt $i) { $stats.Enclosing++ }
        }
        if ($a.Block -eq $b.Block) {
            $range.Signature="$($a.Block)/$($a.Offset)/$($b.Offset)/$($hashes[$a.Block])"
        }
    }
    $pages=@{}; $ordinal=@{}
    foreach ($field in (Get-FieldInventory $body $ns $positions)) {
        $i=$field.First.Block
        $j=$field.Last.Block
        if ($affected.ContainsKey($i)) {
            $key='Field'+$field.Kind
            $stats[$key]=1+[int]$stats[$key]
        }
        if ($j -and $i -ne $j) {
            foreach ($idx in $affected.Keys) { if ($i -le $idx -and $j -ge $idx) { $stats.FieldCrossing++ } }
        }
        if ($field.Kind -notin 'REF','PAGEREF','NOTEREF') {continue}
        $links.Add($field)
        if ($field.Kind -ne 'PAGEREF') {continue}
        $ordinal[$i]++
        $slot="$i/$($ordinal[$i])"
        $range=if ($field.Target) {$names[$field.Target]}
        $state=if (!$field.Target -or $i -ne $j) {'Unresolved'} elseif (!$range) {'Missing'}
            elseif ($range.Bad -or !$range.Signature) {'Unresolved'} else {'Resolved'}
        $pages[$slot]=@{State=$state; Target=$field.Target; Generated=$field.Generated
            Destination=$range.Signature; Source="$($field.First.Offset)/$($hashes[$i])"}
    }
    foreach ($link in $links) {
        $i=$link.First.Block
        $range=if ($link.Target) {$names[$link.Target]}
        if (!$range -or $range.Bad) {
            if ($affected.ContainsKey($i)) { $stats.UnresolvedLinks++ }
            continue
        }
        $j=$range.Start.Block
        if ($affected.ContainsKey($i)) {
            if ($i -eq $j -and $i -eq $range.End.Block) {$stats.Local++} else {$stats.Outbound++; $affected[$i].Linked=$true}
        }
        if ($i -ne $j -and $affected.ContainsKey($j)) { $stats.Inbound++; $affected[$j].Linked=$true }
    }
    foreach ($item in $affected.Values) {
        $stats[$item.Class]++
        if ($item.Linked) { $stats.LinkedBlocks++ }
    }
    @{Pages=$pages;Stats=$stats}
}

function Compare-PageTargets($Before,$After) {
    $counts=[ordered]@{Pass1=$Before.Pages.Count; Pass2=$After.Pages.Count; RenamedSame=0; Generated=0
        Unchanged=0; Different=0; Missing=0; Unresolved=0; Unpaired=0}
    foreach ($key in (@($Before.Pages.Keys)+@($After.Pages.Keys) | Sort-Object -Unique)) {
        $a=$Before.Pages[$key]; $b=$After.Pages[$key]
        if (!$a -or !$b -or $a.Source -ne $b.Source) { $counts.Unpaired++ }
        elseif ('Missing' -in $a.State,$b.State) { $counts.Missing++ }
        elseif ('Unresolved' -in $a.State,$b.State) { $counts.Unresolved++ }
        elseif ($a.Destination -ne $b.Destination) { $counts.Different++ }
        elseif ($a.Target -eq $b.Target) { $counts.Unchanged++ }
        else {
            $counts.RenamedSame++
            if ($a.Generated -and $b.Generated) { $counts.Generated++ }
        }
    }
    $counts
}

function Format-ReferenceReview($Before,$After) {
    $counts=Compare-PageTargets $Before $After
    'PAGEREF destinations'
    ($counts.Keys | ForEach-Object {"$_=$($counts[$_])"}) -join ' '
    'DOCX006 evidence          Pass 1   Pass 2'
    foreach ($key in (@($Before.Stats.Keys)+@($After.Stats.Keys) | Select-Object -Unique)) {
        '{0,-24} {1,7} {2,8}' -f $key,[int]$Before.Stats[$key],[int]$After.Stats[$key]
    }
}
