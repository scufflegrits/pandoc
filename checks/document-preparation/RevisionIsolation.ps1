. "$PSScriptRoot/ReferenceReview.ps1"
. "$PSScriptRoot/RepeatReview.ps1"
. "$PSScriptRoot/SemanticTables.ps1"

# Compare main-body table row sequences. Keep signatures and text in memory only.
function Get-TableSnapshot([string]$Path,[string]$ProbeKind='pPrChange') {
    $archive = [IO.Compression.ZipFile]::OpenRead($Path)
    try { $doc = Read-WordPart $archive 'word/document.xml'; $media=Get-ImageSignatures $archive } finally { $archive.Dispose() }
    $ns = [Xml.XmlNamespaceManager]::new($doc.NameTable)
    $ns.AddNamespace('w',$doc.DocumentElement.NamespaceURI)
    $ns.AddNamespace('mc','http://schemas.openxmlformats.org/markup-compatibility/2006')
    $body = $doc.SelectSingleNode('/w:document/w:body',$ns)
    $counts = [ordered]@{TopLevel=0; Nested=0; Rows=0; DeletedRows=0; WholeMarked=0; NestedMarked=0; PartialTables=0}
    $markers = $body.SelectNodes(
        './/w:ins|.//w:del|.//w:moveFrom|.//w:moveTo|.//w:pPrChange|.//w:rPrChange|.//w:cellDel|.//w:cellIns|.//w:cellMerge',$ns)
    $counts.RevisionMarkers = $markers.Count
    if ($markers.Count -eq 1) { $ProbeKind=$markers[0].LocalName }
    $residual=@(Get-RevisionSignatures $body $ns $ProbeKind)
    $tables = [Collections.Generic.List[object]]::new()
    $index = @{}
    $prior = $null
    $priorIndex = -1
    $headings=@{}
    $heading=''
    foreach ($block in $body.ChildNodes) {
        if ($block.LocalName -eq 'p') {
            $style=$block.SelectSingleNode('./w:pPr/w:pStyle/@w:val',$ns)
            if ($style.Value -match '^(Heading[1-9]|SupplementTitle|Supplement[A-Z]Level[1-9])$') {
                $heading=Get-TextDigest (Get-VisibleWords $block $ns)
            }
        } elseif ($block.LocalName -eq 'tbl') { $headings[$block]=$heading }
    }
    foreach ($table in $body.SelectNodes('.//w:tbl',$ns)) {
        $nested = $null -ne $table.SelectSingleNode('ancestor::w:tbl',$ns)
        if ($nested) { $counts.Nested++ } else { $counts.TopLevel++ }
        $rows = $table.SelectNodes('./w:tr',$ns)
        $counts.Rows += $rows.Count
        $deleted = $table.SelectNodes('./w:tr/w:trPr/w:del',$ns).Count
        $counts.DeletedRows += $deleted
        if (($rows.Count -gt 0 -and $rows.Count -eq $deleted) -or
            $table.SelectSingleNode('ancestor::w:del|ancestor::w:tr/w:trPr/w:del|ancestor::w:tc/w:tcPr/w:cellDel',$ns)) {
            if ($nested) { $counts.NestedMarked++ } else { $counts.WholeMarked++ }
            continue
        }
        if ($deleted) { $counts.PartialTables++ }
        $parts = [Collections.Generic.List[string]]::new()
        $meaning = [Text.StringBuilder]::new()
        $cells = @{}
        $hasText = $false
        foreach ($row in $rows) {
            if ($row.SelectSingleNode('./w:trPr/w:del',$ns)) { continue }
            $normalized = [Text.StringBuilder]::new()
            $text = [Text.StringBuilder]::new()
            $column=0
            foreach ($cell in $row.SelectNodes('./w:tc',$ns)) {
                $position="$($parts.Count)/$column"
                $column++
                $detail=@{Parts=[Collections.Generic.List[string]]::new(); Paragraphs=0; Breaks=0; Codes=""}
                $semanticCell=Get-CellSignature $cell $table $ns $detail
                [void]$normalized.Append($semanticCell).Append([char]31)
                $offset=$text.Length
                foreach ($t in $cell.SelectNodes('.//w:t[not(ancestor::w:del or ancestor::w:moveFrom)]',$ns)) {
                    if ($t.SelectSingleNode('ancestor::w:tbl[1]',$ns) -ne $table) { continue }
                    if ($t.InnerText.Trim()) { $hasText = $true }
                    [void]$text.Append($t.InnerText)
                }
                $rawCell=$text.ToString($offset,$text.Length-$offset)
                $cells[$position]=@{Parts=$detail.Parts; Raw=Get-TextDigest ($rawCell -replace '\s+',' '); Semantic=Get-TextDigest $semanticCell; Code=Get-TextDigest $detail.Codes; Paragraphs=$detail.Paragraphs; Breaks=$detail.Breaks; Opaque=$semanticCell.StartsWith("opaque:")}
                [void]$text.Append([char]31)
            }
            $bytes = [Text.Encoding]::UTF8.GetBytes(($text.ToString() -replace '\s+',' '))
            [void]$meaning.Append((Get-TextDigest $normalized.ToString()))
            $parts.Add([Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($bytes)))
        }
        $key = $(if ($nested) {'N'} else {'T'}) + ($parts -join '')
        $previous = $table.SelectSingleNode('preceding-sibling::*[not(self::w:p[not(.//w:t or .//w:drawing or .//w:sectPr or .//w:fldChar)])][1]',$ns)
        # Retain only signatures and adjacency indices, not the entire XML tree.
        $previousIndex = if ($prior -and $previous -eq $prior) { $priorIndex } else { -1 }
        $type=if ($nested) {'N'} else {'T'}
        $caption=if (!$nested) { Get-CaptionParts $table $ns }
        $item = [pscustomobject]@{Shape=Get-ReviewShape $table $ns $media; Ordinal=$counts.TopLevel; Cells=$cells; Semantic=($type+$meaning.ToString()); Caption=$caption; Heading=$headings[$table]; Key=$key; Nested=$nested; Known=$hasText; Node=$tables.Count; Previous=$previousIndex}
        if (!$nested) { $prior = $table; $priorIndex = $tables.Count }
        $tables.Add($item)
        if (!$index.ContainsKey($key)) { $index[$key] = [Collections.Generic.List[object]]::new() }
        $index[$key].Add($item)
    }
    return @{Fields=@(Get-FieldInventory $body $ns); Shape=Get-ReviewShape $body $ns $media; Counts=$counts; Tables=$tables; Index=$index; Residual=$residual}
}

function Compare-TableSnapshots($Before,$After,$Pairs=@{},$Joins=@{},$Uncertain=@{}) {
    $stats = [ordered]@{Exact=0; NestedExact=0; JoinBoundaries=0; Ambiguous=0; Unresolved=0; NestedUnresolved=0; TargetUnmatched=0}
    $used = [Collections.Generic.HashSet[string]]::new()
    $pending = [Collections.Generic.List[object]]::new()
    foreach ($t in $Before.Tables) {
        if (!$t.Known -or $Before.Index[$t.Key].Count -gt 1 -or $After.Index[$t.Key].Count -gt 1) {
            $Uncertain[$t.Node]=$true
            $stats.Ambiguous++
        } elseif ($After.Index.ContainsKey($t.Key)) {
            $Pairs[$t.Node]=$After.Index[$t.Key][0].Node
            [void]$used.Add($t.Key)
            if ($t.Nested) { $stats.NestedExact++ } else { $stats.Exact++ }
        } elseif ($t.Nested) { $stats.NestedUnresolved++ }
        else { $pending.Add($t) }
    }
    # A join candidate must retain the exact ordered rows of adjacent tables.
    $candidates = @{}
    $participation = @{}
    $maxLength = 0
    foreach ($key in $After.Index.Keys) { $maxLength = [Math]::Max($maxLength,$key.Length) }
    for ($i=0; $i -lt $pending.Count; $i++) {
        $key = $pending[$i].Key
        for ($j=$i+1; $j -lt $pending.Count; $j++) {
            if ($pending[$j].Previous -ne $pending[$j-1].Node) { break }
            $key += $pending[$j].Key.Substring(1)
            if ($key.Length -gt $maxLength) { break }
            if (!$After.Index.ContainsKey($key)) { continue }
            if (!$candidates.ContainsKey($key)) { $candidates[$key] = @() }
            $candidates[$key] += ,($i..$j)
            foreach ($n in $i..$j) { $participation[$n]++ }
        }
    }
    $joined = 0
    foreach ($key in $candidates.Keys) {
        if ($used.Contains($key) -or $candidates[$key].Count -ne 1 -or $After.Index[$key].Count -ne 1) { continue }
        $range = $candidates[$key][0]
        if (@($range | Where-Object { $participation[$_] -gt 1 }).Count) { continue }
        foreach ($i in $range) { $Joins[$pending[$i].Node]=$After.Index[$key][0].Node }
        $joined += $range.Count
        $stats.JoinBoundaries += $range.Count - 1
        [void]$used.Add($key)
    }
    foreach ($i in $participation.Keys) {
        if (!$Joins.ContainsKey($pending[$i].Node)) { $Uncertain[$pending[$i].Node]=$true }
    }
    $stats.Ambiguous += $participation.Count - $joined
    $stats.Unresolved = $pending.Count - $participation.Count
    $stats.TargetUnmatched = $After.Tables.Count - $used.Count
    return $stats
}

# Only use an ordinal when Word and the XML agree on top-level table count.
function Get-UnmatchedLocation($Word,$Path,$Ordinal,$Expected) {
    $doc=$null
    $fallback="table $Ordinal, page unavailable"
    try {
        $doc=$Word.Documents.Open($Path,$false,$true,$false)
        if (!$doc -or $doc.Tables.Count -ne $Expected) { return $fallback }
        $doc.Repaginate()
        $range=$doc.Tables.Item($Ordinal).Range.Duplicate
        $range.Collapse(1)
        $page=$range.Information(3)
        $section=$range.Information(2)
        if ($page -lt 1 -or $section -lt 1) { return $fallback }
        "table $Ordinal, physical page $page, Word section $section"
    } catch { $fallback }
    finally { if ($doc) { $doc.Close(0) } }
}

function Invoke-RevisionIsolation([string]$Original,[string]$Prepared) {
    if (!$IsWindows) { throw 'Revision isolation requires Windows desktop Word.' }
    $a = Get-Item -LiteralPath $Original
    $b = Get-Item -LiteralPath $Prepared
    if ($a.Extension -ne '.docx' -or $b.Extension -ne '.docx' -or $a.FullName -eq $b.FullName) {
        throw 'Choose two distinct DOCX files.'
    }
    $hashes = Get-FileHash -LiteralPath $a.FullName,$b.FullName
    $temp = New-Item -ItemType Directory -Path (Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid()))
    $copy = Join-Path $temp.FullName 'accepted.docx'
    try {
        Copy-Item -LiteralPath $a.FullName -Destination $copy
        (Get-Item -LiteralPath $copy).IsReadOnly = $false
        $word = $doc = $links = $null
        try {
            $word = New-Object -ComObject Word.Application
            $word.Visible = $false
            $word.AutomationSecurity = 3
            $word.DisplayAlerts = 0
            $links = $word.Options.UpdateLinksAtOpen
            $word.Options.UpdateLinksAtOpen = $false
            $doc = $word.Documents.Open($copy,$false,$false,$false)
            if (!$doc -or $doc.ReadOnly -or $doc.FullName -ne $copy) { throw 'Word could not edit the disposable copy.' }
            $doc.AcceptAllRevisions()
            $residual = $doc.Revisions.Count
            $doc.Save()
            $doc.Close(0)
            $doc=$null
            $middle=Get-TableSnapshot $copy
            $probeKind=''
            if ($middle.Counts.RevisionMarkers -eq 1) { $probeKind=$middle.Residual[0].Kind }
            $retry='skipped'
            if ($residual -eq 1 -or $probeKind) {
                $probe=Join-Path $temp.FullName 'single-revision.docx'
                Copy-Item -LiteralPath $copy -Destination $probe
                $retry=Invoke-SingleRevisionProbe $word $probe
            }
            $final = Get-TableSnapshot $b.FullName $probeKind
            $preparedStats = Compare-SemanticTables $middle $final
            $locations=@()
            if ($preparedStats.SourceOrdinal) {
                $locations+='Unmatched accepted '+(Get-UnmatchedLocation $word $copy $preparedStats.SourceOrdinal $middle.Counts.TopLevel)
            }
            if ($preparedStats.TargetOrdinal) {
                $targetCopy=Join-Path $temp.FullName 'prepared.docx'
                Copy-Item -LiteralPath $b.FullName -Destination $targetCopy
                $locations+='Unmatched prepared '+(Get-UnmatchedLocation $word $targetCopy $preparedStats.TargetOrdinal $final.Counts.TopLevel)
            }
        } finally {
            try { if ($doc) { $doc.Close(0) } }
            finally {
                if ($word) {
                    try { if ($null -ne $links) { $word.Options.UpdateLinksAtOpen = $links } }
                    finally { $word.Quit(0) }
                }
            }
        }
        $source = Get-TableSnapshot $a.FullName $probeKind
        $initial = Compare-SemanticTables $source $middle
        $left = Compare-TableSnapshots $source $middle
        $right = Compare-TableSnapshots $middle $final
        foreach ($hash in $hashes) {
            if ((Get-FileHash -LiteralPath $hash.Path).Hash -ne $hash.Hash) { throw 'An input changed. Discard this run.' }
        }
        'Table structure   Original  Accepted  Prepared   Step 1   Step 2'
        foreach ($key in $source.Counts.Keys) {
            $x=$source.Counts[$key]; $y=$middle.Counts[$key]; $z=$final.Counts[$key]
            '{0,-17} {1,8} {2,9} {3,9} {4,8:+0;-0;0} {5,8:+0;-0;0}' -f $key,$x,$y,$z,($y-$x),($z-$y)
        }
        ''
        'Row text matching     Step 1   Step 2'
        foreach ($key in $left.Keys) { '{0,-20} {1,8} {2,8}' -f $key,$left[$key],$right[$key] }
        ''
        'Semantic comparison    Step 1   Step 2'
        foreach ($key in $initial.Keys) { '{0,-20} {1,8} {2,8}' -f $key,$initial[$key],$preparedStats[$key] }
        $locations
        if ($preparedStats.SourceOrdinal -and $preparedStats.TargetOrdinal) {
            Compare-ReviewCandidates $middle $final $preparedStats.SourceOrdinal $preparedStats.TargetOrdinal
        }
        Get-JoinEvidence $a.FullName $b.FullName $preparedStats
        Get-ResidualEvidence $source $middle $final
        if ($retry -ne 'skipped') { "Single revision trial: $retry" }
        'Step 1 = accept revisions in Word. Step 2 = compare with prepared.'
        if ($residual -or $middle.Counts.RevisionMarkers) {
            "Review incomplete: residual markers in bulk acceptance baseline. Word reports $residual revisions."
        }
        'Both input hashes unchanged.'
    } finally {
        Remove-Item -LiteralPath $temp.FullName -Recurse -Force
    }
}
