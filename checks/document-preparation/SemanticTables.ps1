# These comparisons produce aggregate evidence only. No field execution or updates.
function Get-TextDigest([string]$Text) {
    [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData([Text.Encoding]::UTF8.GetBytes($Text)))
}

function Get-CellSignature($Cell,$Table,$Ns,$Detail) {
    $builder = [Text.StringBuilder]::new()
    $depth = 0
    $code = ''
    $skip = $false
    $unsupported = $false
    $word = $Ns.LookupNamespace('w')
    $nodes = $Cell.SelectNodes('.//*[self::w:t or self::w:instrText or self::w:fldChar or self::w:fldSimple or self::w:tab or self::w:br or self::w:noBreakHyphen or self::w:p][not(ancestor::w:del or ancestor::w:moveFrom)]',$Ns)
    foreach ($node in $nodes) {
        if ($node.SelectSingleNode('ancestor::w:tbl[1]',$Ns) -ne $Table) {continue}
        if ($node.LocalName -eq 'p') {
            $Detail.Paragraphs++
            if ($node.SelectSingleNode('./*[not(self::w:pPr or self::w:r)]|./w:r/*[not(self::w:rPr)]',$Ns)) {
                $Detail.Parts.Add((Get-TextDigest (Get-VisibleWords $node $Ns)))
            } elseif ($node.SelectSingleNode('./w:pPr/*|./w:r/w:rPr/*',$Ns)) { $Detail.Parts.Add('formatted') }
            else { $Detail.Parts.Add('blank') }
        }
        if ($node.LocalName -in 'br','tab','noBreakHyphen') { $Detail.Breaks++ }
        $field = ''
        switch ($node.LocalName) {
            'fldSimple' {
                if ($depth) { $unsupported=$true }
                $field = $node.GetAttribute('instr',$word).Trim()
                if (!$field) { $unsupported=$true }
            }
            'fldChar' {
                switch ($node.GetAttribute('fldCharType',$word)) {
                    'begin' { $depth++; $code=''; if ($depth -gt 1) { $unsupported=$true } }
                    'separate' { $field=$code.Trim(); if (!$depth -or !$field) { $unsupported=$true } }
                    'end' { $depth--; $skip=$false; if ($depth -lt 0) { $unsupported=$true } }
                }
            }
            'instrText' { $code += $node.InnerText }
            default {
                if ($skip) {continue}
                $simple = $node.SelectSingleNode('ancestor::w:fldSimple[1]',$Ns)
                if ($simple -and $simple.GetAttribute('instr',$word).Trim() -match '^(REF|PAGEREF|STYLEREF|SEQ|PAGE|NUMPAGES)\b') {continue}
                $value = switch ($node.LocalName) {
                    't' { $node.InnerText }
                    'noBreakHyphen' { '‑' }
                    'p' { [char]30 }
                    default { ' ' }
                }
                [void]$builder.Append([string]$value)
            }
        }
        if ($field) {
            $Detail.Codes += [char]29 + $field
            # Preserve targets and switches. Ignore only recognized cached results.
            [void]$builder.Append([char]29).Append($field).Append([char]29)
            $skip = $depth -gt 0 -and $field -match '^(REF|PAGEREF|STYLEREF|SEQ|PAGE|NUMPAGES)\b'
        }
    }
    if ($unsupported -or $depth) { return 'opaque:'+(Get-TextDigest $Cell.OuterXml) }
    return ($builder.ToString() -replace '\s+',' ').Trim()
}

function Get-VisibleWords($P,$Ns) {
    $text=[Text.StringBuilder]::new()
    foreach ($node in $P.SelectNodes('.//*[self::w:t or self::w:noBreakHyphen or self::w:br or self::w:tab][not(ancestor::w:del or ancestor::w:moveFrom)]',$Ns)) {
        $part = switch ($node.LocalName) { 't' {$node.InnerText} 'noBreakHyphen' {'‑'} default {' '} }
        [void]$text.Append([string]$part)
    }
    $text.ToString().Trim()
}

function Get-CaptionParts($Table,$Ns,[switch]$Single) {
    $p=$Table.PreviousSibling
    while ($p -and $p.LocalName -eq 'p') {
        $raw=Get-VisibleWords $p $Ns
        if ($raw) {break}
        if ($p.SelectSingleNode('.//w:sectPr|.//w:drawing|.//w:fldChar|.//w:fldSimple',$Ns)) {return}
        $p=$p.PreviousSibling
    }
    if (!$p -or $p.LocalName -ne 'p' -or $raw -notmatch '^(?<prefix>\([^)]+\)\s*)?(?<label>Table|Figure)\s+(?<num>[A-Z]?\d+(?:[.‑–-]\d+)*)(?<sep>[.:–-]?\s+|$)(?<rest>.*)$') {return}
    $number=$Matches.num -replace '[‑–]','-'
    $mark=([string]$Matches.prefix).Trim()
    $label=$Matches.label
    $title=$Matches.rest
    $sep=$Matches.sep
    if ($title -match '^(\([^)]+\))\s*(.*)$') { $mark+=$Matches[1]; $title=$Matches[2] }
    $words=($title -replace '\s+',' ').Trim()
    $earlier=$false
    if (!$Single -and $words -match '\[caption needed\]') {
        $earlier=[bool](Get-CaptionParts $p $Ns -Single)
    }
    return @{Earlier=$earlier; Number=$number; Mark=$mark; Label=$label; Words=$words; Title=$title; Separator=$sep
        Plain=($words -replace '[.:;,]+$',''); Placeholder=($words -match '\[caption needed\]')}
}

function Get-SemanticIndex($Snapshot,$Reserved) {
    $index=@{}
    $tables=foreach ($t in $Snapshot.Tables) {
        if ($Reserved.ContainsKey($t.Node)) { continue }
        $row=[pscustomobject]@{Key=$t.Semantic; Known=$t.Known; Node=$t.Node; Previous=$t.Previous; Nested=$t.Nested}
        if (!$index.ContainsKey($row.Key)) { $index[$row.Key]=[Collections.Generic.List[object]]::new() }
        $index[$row.Key].Add($row)
        $row
    }
    return @{Tables=@($tables); Index=$index}
}

function Compare-SemanticTables($Before,$After) {
    $pairs=@{}; $joins=@{}; $uncertain=@{}
    # A new caption or a rewritten field instruction cannot erase a unique
    # visible row match. Keep these pairs and still inspect the field targets.
    $reserved=@{}
    $recovered=0
    foreach ($t in $Before.Tables) {
        if (!$t.Known -or $t.Nested -or $Before.Index[$t.Key].Count -ne 1 -or
            $After.Index[$t.Key].Count -ne 1) { continue }
        $dest=$After.Index[$t.Key][0]
        $pairs[$t.Node]=$dest.Node
        $reserved[$dest.Node]=$true
        if ($t.Semantic -ne $dest.Semantic) { $recovered++ }
    }
    $stats=Compare-TableSnapshots (Get-SemanticIndex $Before $pairs) (Get-SemanticIndex $After $reserved) $pairs $joins $uncertain
    $result=[ordered]@{RepeatedBlank=0; MultipleParagraphs=0; ContentBoundary=0; EmptyAdded=0; EmptyRemoved=0; EmptyFirst=0; EmptyMiddle=0; EmptyLast=0; EmptyFormatted=0; ParagraphUnknown=0
        PairedTables=0; FieldCode=0; Paragraphs=0; SpecialChars=0; VisibleText=0; OpaqueXml=0; CellLayout=0; OtherCell=0
        SourceOrdinal=0; TargetOrdinal=0; PlaceholderNew=0; PlaceholderKept=0; PlaceholderReplaced=0; PlaceholderOther=0; EarlierCaption=0; OtherWording=0
         ExactRecovered=$recovered; NoText=0; NoMatch=0; Conflicting=0; FieldResults=0; CellChanges=0; RefreshedCells=0; ChangedCells=0; JoinedSources=$joins.Count; Unpaired=0; Ambiguous=0
        SameTitles=0; WordingChanges=0; Renumbered=0; MarkChanges=0; LabelChanges=0
        Spacing=0; Punctuation=0; CaptionsAdded=0; CaptionsRemoved=0; Placeholders=0
        JoinBoundaries=$stats.JoinBoundaries; NetTableDrop=($Before.Counts.TopLevel-$After.Counts.TopLevel)}
    $used=@{}
    foreach ($id in (@($pairs.Values)+@($joins.Values))) { $used[$id]=$true }
    # Only rescue a unique pairing within a heading. Never choose by ordinal.
    foreach ($mode in 'Semantic','Title') {
        $groups=@{}
        foreach ($side in 'Old','New') {
            $items=if ($side -eq 'Old') {$Before.Tables} else {$After.Tables}
            foreach ($t in $items) {
                if ($t.Nested -or !$t.Known -or ($side -eq 'Old' -and ($pairs.ContainsKey($t.Node) -or $joins.ContainsKey($t.Node))) -or
                    ($side -eq 'New' -and $used.ContainsKey($t.Node))) {continue}
                if ($mode -eq 'Title' -and (!$t.Caption.Plain -or $t.Caption.Placeholder)) {continue}
                $token=if ($mode -eq 'Title') {$t.Caption.Plain} else {$t.Semantic}
                $key=$t.Heading+'|'+$token
                if (!$groups.ContainsKey($key)) { $groups[$key]=@{Old=@();New=@()} }
                $groups[$key][$side]+=$t.Node
            }
        }
        foreach ($g in $groups.Values) {
            if ($g.Old.Count -eq 1 -and $g.New.Count -eq 1) {
                $pairs[$g.Old[0]]=$g.New[0]
                $used[$g.New[0]]=$true
            }
        }
    }
    foreach ($t in $After.Tables) { if (!$t.Nested -and $t.Caption.Placeholder) { $result.Placeholders++; if ($t.Caption.Earlier) { $result.EarlierCaption++ } } }
    $targets=@($After.Tables | Where-Object { !$_.Nested -and !$used.ContainsKey($_.Node) })
    if ($targets.Count -eq 1) { $result.TargetOrdinal=$targets[0].Ordinal }
    $result.PlaceholderOther=$result.Placeholders
    foreach ($a in $Before.Tables) {
        if ($a.Nested -or $joins.ContainsKey($a.Node)) {continue}
        if (!$pairs.ContainsKey($a.Node)) {
            $result.Unpaired++
            $result.SourceOrdinal=$a.Ordinal
            if (!$a.Known) { $result.NoText++ }
            elseif ($uncertain.ContainsKey($a.Node) -or $Before.Index[$a.Key].Count -gt 1 -or $After.Index[$a.Key].Count -gt 1) { $result.Ambiguous++ }
            elseif ($After.Tables.Where({$_.Semantic -eq $a.Semantic},'First').Count) { $result.Conflicting++ }
            else { $result.NoMatch++ }
            continue
        }
        $b=$After.Tables[$pairs[$a.Node]]
        $result.PairedTables++
        if ($a.Semantic -cne $b.Semantic) { $result.CellChanges++ }
        elseif ($a.Key -cne $b.Key) { $result.FieldResults++ }
        foreach ($pos in $a.Cells.Keys) {
            if (!$b.Cells.ContainsKey($pos) -or $a.Cells[$pos].Semantic -ne $b.Cells[$pos].Semantic) {
                $result.ChangedCells++
                $u=$a.Cells[$pos]; $v=$b.Cells[$pos]
                if (!$v) { $result.CellLayout++ }
                elseif ($u.Opaque -or $v.Opaque) { $result.OpaqueXml++ }
                elseif ($u.Code -ne $v.Code) { $result.FieldCode++ }
                elseif ($u.Raw -ne $v.Raw) { $result.VisibleText++ }
                elseif ($u.Paragraphs -ne $v.Paragraphs) { $result.Paragraphs++; Add-ParagraphEvidence $result $u $v }
                elseif ($u.Breaks -ne $v.Breaks) { $result.SpecialChars++ }
                else { $result.OtherCell++ }
            } elseif ($a.Cells[$pos].Raw -ne $b.Cells[$pos].Raw) { $result.RefreshedCells++ }
        }
        foreach ($pos in $b.Cells.Keys) {
            if (!$a.Cells.ContainsKey($pos)) { $result.ChangedCells++; $result.CellLayout++ }
        }
        $x=$a.Caption; $y=$b.Caption
        if ($y.Placeholder) {
            $result.PlaceholderOther--
            if (!$x) { $result.PlaceholderNew++ }
            elseif ($x.Placeholder) { $result.PlaceholderKept++ }
            else { $result.PlaceholderReplaced++ }
        }
        if ($x -and $y -and !$y.Placeholder -and $x.Plain -cne $y.Plain) { $result.OtherWording++ }
        if (!$x) { if ($y) { $result.CaptionsAdded++ }; continue }
        if (!$y) { $result.CaptionsRemoved++; continue }
        if ($x.Number -cne $y.Number) { $result.Renumbered++ }
        if ($x.Mark -cne $y.Mark) { $result.MarkChanges++ }
        if ($x.Label -cne $y.Label) { $result.LabelChanges++ }
        if ($x.Plain -cne $y.Plain) { $result.WordingChanges++ } else { $result.SameTitles++ }
        if (($x.Words -cne $y.Words -and $x.Plain -ceq $y.Plain) -or $x.Separator.Trim() -ne $y.Separator.Trim()) { $result.Punctuation++ }
        if (($x.Words -ceq $y.Words -and $x.Title -cne $y.Title) -or ($x.Separator -replace '\S','') -cne ($y.Separator -replace '\S','')) { $result.Spacing++ }
    }
    if ($result.Unpaired -ne 1) { $result.SourceOrdinal=0 }
    return $result
}

function Get-RevisionSignatures($Body,$Ns,[string]$Kind) {
    $result=[Collections.Generic.List[object]]::new()
    if ($Kind -notin 'pPrChange','rPrChange','ins','del','moveFrom','moveTo','cellDel','cellIns','cellMerge') {return}
    foreach ($node in $Body.SelectNodes(".//w:$Kind",$Ns)) {
        $p=$node.SelectSingleNode('ancestor::w:p[1]',$Ns)
        $context=if ($p) { Get-VisibleWords $p $Ns } else {''}
        $anchor=$node
        $path=''
        while ($anchor -and $anchor -ne $Body) {
            $name=$anchor.LocalName
            $ordinal=1
            if ($name -in 'p','tbl','tr','tc','r') {
                $ordinal+=$anchor.SelectNodes("preceding-sibling::w:$name",$Ns).Count
            }
            if ($name -notin 'p','tbl','tr','tc','r','pPr','rPr','trPr','tcPr','sdt','sdtContent','hyperlink',$Kind) { $name='container' }
            $path="/$name[$ordinal]"+$path
            $anchor=$anchor.ParentNode
        }
        $key=Get-TextDigest ($context+[char]31+$node.OuterXml)
        $copy=$node.CloneNode($true)
        $copy.RemoveAttribute('id',$Ns.LookupNamespace('w'))
        $stable=Get-TextDigest ($context+[char]31+$copy.OuterXml)
        $where=if ($node.SelectSingleNode('ancestor::w:tc',$Ns)) {'table cell'}
            elseif ($p -and $p.SelectSingleNode('./w:pPr/w:sectPr',$Ns)) {'section boundary'}
            elseif ($context -match '^(Table|Figure)\s+\d') {'caption candidate'}
            else {'paragraph'}
        $result.Add(@{Kind=$Kind; Key=$key; Stable=$stable; Path=$path; Context=$where})
    }
    return $result.ToArray()
}

function Get-ResidualEvidence($Source,$Accepted,$Prepared) {
    if (!$Accepted.Counts.RevisionMarkers) {return 'Residual XML markers: 0'}
    if ($Accepted.Counts.RevisionMarkers -ne 1) {return "Residual XML markers: $($Accepted.Counts.RevisionMarkers) (multiple, no unique probe)"}
    $r=$Accepted.Residual[0]
    "Residual: $($r.Kind) in $($r.Context) at body$($r.Path)"
    foreach ($label in 'Original','Prepared') {
        $snapshot=if ($label -eq 'Original') {$Source} else {$Prepared}
        $hits=@($snapshot.Residual | Where-Object { $_.Key -eq $r.Key })
        $near=@($snapshot.Residual | Where-Object { $_.Stable -eq $r.Stable })
        $status=if ($hits.Count -eq 1) {'present'} elseif ($near.Count -gt 1) {'ambiguous'}
            elseif ($near.Count -eq 1) {'context match (ID differs)'} else {'absent'}
        "$label signature: $status"
    }
}

function Get-JoinEvidence($Original,$Prepared,$Comparison) {
    $record=Get-NormalizationRecord $Original $Prepared
    if (!$record) {return 'Join report unavailable.'}
    $reported=$record.Values['Reported joins']
    $actions=@($record.Actions | Where-Object { $_.ObjectType -eq 'Table' -and $_.Action -eq 'Merged' })
    $located=@($actions | Where-Object { $_.Page -gt 0 -and $_.Section -gt 0 })
    $repeated=if ($located.Count -eq $reported) {
        $located.Count - @($located | Group-Object Section,Page).Count
    } else {'unknown'}
    "Reported joins: $reported | Beyond row matches: $($reported-$Comparison.JoinBoundaries) | Beyond net drop: $($reported-$Comparison.NetTableDrop)"
    "Repeated locations: $repeated (same section and page, not proof of duplicate actions)"
}

function Invoke-SingleRevisionProbe($Word,[string]$Path) {
    $Path=[IO.Path]::GetFullPath($Path)
    $probe=$null
    try {
        $probe=$Word.Documents.Open($Path,$false,$false,$false)
        if (!$probe -or $probe.ReadOnly -or $probe.FullName -ne $Path) {return 'unavailable'}
        if ($probe.Revisions.Count -ne 1) {return "reopened count $($probe.Revisions.Count), skipped"}
        $probe.Revisions.Item(1).Accept()
        $memory=$probe.Revisions.Count
        $probe.Save()
        $probe.Close(0)
        $probe=$null
        $probe=$Word.Documents.Open($Path,$false,$true,$false)
        $remaining=$probe.Revisions.Count
        $probe.Close(0)
        $probe=$null
        $markers=(Get-TableSnapshot $Path).Counts.RevisionMarkers
        return "remaining in memory $memory, after reopen $remaining, saved markers $markers"
    } catch { return 'failed' }
    finally { if ($probe) { $probe.Close(0) } }
}
