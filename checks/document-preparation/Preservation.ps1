# Counts only. Media hashes, field text and locations stay in memory.
function Read-WordPart($Package, [string]$Name) {
    $part = $Package.GetEntry($Name)
    if (!$part) { throw "Missing $Name" }
    $stream = $part.Open()
    try {
        $doc = [Xml.XmlDocument]::new()
        $doc.XmlResolver = $null
        $reader = [Xml.XmlReader]::Create($stream, [Xml.XmlReaderSettings]@{DtdProcessing='Prohibit'})
        try { $doc.Load($reader) } finally { $reader.Dispose() }
        return $doc
    } finally { $stream.Dispose() }
}

function Get-PreservationData([string]$Path) {
    $zip = [IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $doc = Read-WordPart $zip 'word/document.xml'
        $ns = [Xml.XmlNamespaceManager]::new($doc.NameTable)
        $ns.AddNamespace('w',$doc.DocumentElement.NamespaceURI)
        $ns.AddNamespace('mc','http://schemas.openxmlformats.org/markup-compatibility/2006')
        $targets = @{}
        if ($zip.GetEntry('word/_rels/document.xml.rels')) {
            $rels = Read-WordPart $zip 'word/_rels/document.xml.rels'
            foreach ($rel in $rels.DocumentElement.ChildNodes) {
                if ($rel.LocalName -ne 'Relationship' -or $rel.TargetMode -eq 'External') { continue }
                $uri = [uri]::new([uri]'https://package.invalid/word/document.xml',[string]$rel.Target)
                if ($uri.Host -eq 'package.invalid') { $targets[$rel.Id] = [uri]::UnescapeDataString($uri.AbsolutePath.TrimStart('/')) }
            }
        }
        $body = $doc.SelectSingleNode('/w:document/w:body',$ns)
        $counts = [ordered]@{
            Images=0; TableImages=0; DeletedImages=0; MoveSources=0; InsertedImages=0
            UnresolvedImages=0; LiveEmbedded=0; DistinctLiveImages=0
            TopLevelTables=$body.SelectNodes('.//w:tbl[not(ancestor::w:tbl)]',$ns).Count
            NestedTables=$body.SelectNodes('.//w:tbl[ancestor::w:tbl]',$ns).Count
            SectionBreaks=$body.SelectNodes('./w:p/w:pPr/w:sectPr',$ns).Count
            Insertions=$body.SelectNodes('.//w:ins',$ns).Count
            Deletions=$body.SelectNodes('.//w:del',$ns).Count
            ParagraphFormat=$body.SelectNodes('.//w:pPrChange',$ns).Count
            CharacterFormat=$body.SelectNodes('.//w:rPrChange',$ns).Count
        }
        $nested = @{}
        foreach ($table in $body.SelectNodes('.//w:tbl[ancestor::w:tbl]',$ns)) {
            $text = [Text.StringBuilder]::new()
            foreach ($cell in $table.SelectNodes('./w:tr/w:tc',$ns)) {
                foreach ($node in $cell.SelectNodes('.//w:t[not(ancestor::w:del or ancestor::w:moveFrom)]',$ns)) {
                    [void]$text.Append($node.InnerText)
                }
                [void]$text.Append([char]31)
            }
            $nested[($text.ToString() -replace '\s+',' ')]++
        }
        $hashes = @{}
        $groups = @{Live=@{}; Deleted=@{}; Moved=@{}}
        $locations = @{}
        foreach ($node in $body.SelectNodes('.//*[local-name()="blip" or local-name()="imagedata"][not(ancestor::mc:Fallback)]',$ns)) {
            $counts.Images++
            $cell = $node.SelectSingleNode('ancestor::w:tc[1]',$ns)
            if ($cell) { $counts.TableImages++ }
            $kind = 'Live'
            if ($node.SelectSingleNode('ancestor::w:del|ancestor::w:tr/w:trPr/w:del|ancestor::w:tc/w:tcPr/w:cellDel',$ns)) {
                $kind = 'Deleted'
                $counts.DeletedImages++
            } elseif ($node.SelectSingleNode('ancestor::w:moveFrom',$ns)) {
                $kind = 'Moved'
                $counts.MoveSources++
            } elseif ($node.SelectSingleNode('ancestor::w:ins|ancestor::w:tr/w:trPr/w:ins',$ns)) {
                $counts.InsertedImages++
            }
            $id = $node.SelectSingleNode('@*[local-name()="embed" or local-name()="id"]').Value
            $target = $targets[[string]$id]
            $part = if ($target) { $zip.GetEntry($target) }
            if (!$part) { $counts.UnresolvedImages++; continue }
            if (!$hashes.ContainsKey($target)) {
                $stream = $part.Open()
                try { $hashes[$target] = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($stream)) }
                finally { $stream.Dispose() }
            }
            $digest = $hashes[$target]
            $groups[$kind][$digest]++
            if ($kind -eq 'Live') {
                $counts.LiveEmbedded++
                $location = if ($cell) {
                    $row = $cell.SelectSingleNode('ancestor::w:tr[1]',$ns)
                    $table = $cell.SelectSingleNode('ancestor::w:tbl[1]',$ns)
                    '{0}/{1}/{2}' -f $table.SelectNodes('preceding::w:tbl',$ns).Count,
                        $row.SelectNodes('preceding-sibling::w:tr',$ns).Count,$cell.SelectNodes('preceding-sibling::w:tc',$ns).Count
                } else { 'outside' }
                $locations[$digest] = $location
            }
        }
        $counts.DistinctLiveImages = $groups.Live.Count
        return @{Nested=$nested; Counts=$counts; Groups=$groups; Locations=$locations}
    } finally { $zip.Dispose() }
}

function Compare-ImagePlacements($Before,$After) {
    # Match active placements first. A tracked deletion must never consume a live match.
    $remaining = $After.Groups.Live.Clone()
    $result = [ordered]@{LiveMatched=0; LiveUnmatched=0; NewUnmatched=0; DeletedUnmatched=0
        MoveSourceUnmatched=0; UniquePositionChanges=0; RepeatedLiveMatches=0}
    foreach ($kind in 'Live','Deleted','Moved') {
        foreach ($key in $Before.Groups[$kind].Keys) {
            $old = [int]$Before.Groups[$kind][$key]
            $available = [int]$remaining[$key]
            $used = [Math]::Min($old,$available)
            $remaining[$key] = $available - $used
            switch ($kind) {
                Live {
                    $result.LiveMatched += $used
                    $result.LiveUnmatched += $old - $used
                    if ($old -eq 1 -and $available -eq 1) {
                        if ($Before.Locations[$key] -ne $After.Locations[$key]) { $result.UniquePositionChanges++ }
                    } else { $result.RepeatedLiveMatches += $used }
                }
                Deleted { $result.DeletedUnmatched += $old - $used }
                Moved { $result.MoveSourceUnmatched += $old - $used }
            }
        }
    }
    foreach ($value in $remaining.Values) { $result.NewUnmatched += $value }
    return $result
}

function Get-DiagnosticBreakdown($Report) {
    # Only fixed labels and integer values leave this function. A finding can
    # match several causes, for example an image and a field in the same table.
    $patterns = @{
        DOCX006 = [ordered]@{Image='embedded image';Nested='nested table';Field='\bfield';Bookmark='bookmark'
            Hyperlink='hyperlink';Revision='tracked edit';Comment='comment'}
        DOCX007 = [ordered]@{Portrait='with portrait';Landscape='with landscape';Unspecified='orientation unspecified'
            NextPage='Next Page break';Continuous='Continuous break';Appendix='following style SupplementTitle'}
        DOCX021 = [ordered]@{Chapter='Missing STYLEREF|Both live';Counter='Missing SEQ|Both live';Extra='Extra caption'
            REF='\bREF field';Order='field order';Sequence='Unrecognized sequence|conflicts with';Label='invalid visible label'}
        DOCX025 = [ordered]@{Duplicate='Another caption';Break='section break';Text='paragraph containing';Heading='heading follows'}
        DOCX035 = [ordered]@{MissingREF='REF target'}
        DOCX201 = [ordered]@{Paragraph='paragraph formatting';Character='character formatting'
            Insert='insertion';Delete='deletion';Move='text moved'}
    }
    $counts = [ordered]@{}
    foreach ($finding in $Report.findings) {
        $code = $finding.code
        if (!$patterns.ContainsKey($code)) { continue }
        $prefix = $code.Substring(4)
        $matched = $false
        foreach ($label in $patterns[$code].Keys) {
            if ($finding.issue -match $patterns[$code][$label]) {
                $counts["$prefix $label"]++
                $matched = $true
            }
        }
        if (!$matched) { $counts["$prefix Other"]++ }
    }
    $counts['CaptionedTables'] = 0
    foreach ($table in $Report.tableInventory) {
        if ($table.caption) { $counts['CaptionedTables']++ }
        foreach ($region in $table.mergedRegions) {
            $width = [int]$region.columns
            $counts["Merge width $width"]++
        }
    }
    return $counts
}

function Get-NormalizationRecord($Original,$Prepared) {
    $path = "$Prepared.normalization.json"
    if (Test-Path -LiteralPath $path -PathType Leaf) {
        try {
            $sidecar = Get-Content -LiteralPath $path -Raw -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
            if ([IO.Path]::GetFullPath($sidecar.source) -eq [IO.Path]::GetFullPath($Original) -and
                [IO.Path]::GetFullPath($sidecar.output) -eq [IO.Path]::GetFullPath($Prepared)) {
                $values = [ordered]@{'Reported joins'=$sidecar.continuationTablesMerged
                    'Added table captions'=$sidecar.tableCaptionsAdded
                    'Added figure captions'=$sidecar.figureCaptionsAdded}
                foreach ($n in $values.Values) {
                    if (($n -isnot [long] -and $n -isnot [int]) -or $n -lt 0) { throw 'Invalid counter' }
                }
                return @{Values=$values; Actions=$sidecar.actions}
            }
        } catch { } # Older normalizers may have no compatible report.
    }
}

function Get-NormalizationTotals($Original,$Prepared) {
    $record=Get-NormalizationRecord $Original $Prepared
    if ($record) {
        foreach ($key in $record.Values.Keys) { '{0,-25} {1,8}' -f $key,$record.Values[$key] }
        return
    }
    'Normalizer counts unavailable (no matching report).'
}

function Format-PreservationDelta($Before,$After,$Original,$Prepared) {
    'Image placements by exact bytes'
    $matches = Compare-ImagePlacements $Before $After
    foreach ($key in $matches.Keys) { '{0,-25} {1,8}' -f $key,$matches[$key] }
    $titles = Compare-Occurrences $Before.Titles $After.Titles
    $tables = Compare-Occurrences $Before.Nested $After.Nested
    'Nested text unmatched     {0,8}' -f $tables.Missing
    'Nested text new           {0,8}' -f $tables.Added
    'Table titles unmatched    {0,8}' -f $titles.Missing
    'Table titles new          {0,8}' -f $titles.Added
    Get-NormalizationTotals $Original $Prepared
    ''
    'Document counts and diagnostic causes (causes can overlap)'
    Format-PreparationComparison $Before.Counts $After.Counts | Select-Object -SkipLast 2
}

function Get-TableTitles($Report) {
    $titles = @{}
    foreach ($t in $Report.tableInventory) {
        if (!$t.caption) { continue }
        $title = $t.caption -replace '^Table\s+[A-Z]?\d+(?:[-‑–.]\d+)*[.:]?\s*',''
        $titles[($title.Trim() -replace '\s+',' ')]++
    }
    return $titles
}

function Compare-Occurrences($Left,$Right) {
    $missing = $added = 0
    foreach ($key in $Left.Keys) { $missing += [Math]::Max(0, [int]$Left[$key] - [int]$Right[$key]) }
    foreach ($key in $Right.Keys) { $added += [Math]::Max(0, [int]$Right[$key] - [int]$Left[$key]) }
    return @{Missing=$missing;Added=$added}
}

function Get-ReviewEvidence([string]$Path,[string]$Folder) {
    $data = Get-PreservationData $Path
    $report = Get-Content -LiteralPath "$Folder/issues.json" -Raw | ConvertFrom-Json -Depth 100
    $data.Titles = Get-TableTitles $report
    $details = Get-DiagnosticBreakdown $report
    foreach ($key in $details.Keys) { $data.Counts[$key] = $details[$key] }
    return $data
}
