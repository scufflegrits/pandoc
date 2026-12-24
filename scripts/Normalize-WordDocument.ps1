<#
.SYNOPSIS
    Creates a normalized DOCX copy for RoundTrip conversion.

.DESCRIPTION
    Prompts for an input DOCX and a new output DOCX when parameters are not
    supplied. The source remains unchanged. The output path must be new so an
    existing document is never overwritten.

    Removes comment anchors from Word stories and removes the associated
    comments, threaded-comment metadata, and package relationships. It uses
    desktop Word to accept all revisions safely, disables Word's Track Changes
    setting, and adds placeholder captions where the main document has no
    caption above a table or below a figure. The source file remains unchanged.

.EXAMPLE
    .\Normalize-WordDocument.ps1

.EXAMPLE
    .\Normalize-WordDocument.ps1 -InputFile C:\docs\source.docx -OutputFile C:\docs\source-normalized.docx
#>
[CmdletBinding()]
param(
    [string]$InputFile,
    [string]$OutputFile,
    [string]$ReportPath,
    [int[]]$Operations
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$WordprocessingNamespace = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

<#
    Formats elapsed time for terminal progress messages.
#>
function Format-Elapsed([TimeSpan]$Elapsed) {
    return $Elapsed.ToString('hh\:mm\:ss\.fff')
}

<#
    Records and displays a completed phase or substep duration.
#>
function Add-NormalizationTiming($Kind, [string]$Code, [string]$Name, $Stopwatch) {
    if (-not $Stopwatch) { return }
    $Stopwatch.Stop()
    $entry = [pscustomobject]@{
        kind = $Kind
        code = $Code
        name = $Name
        durationMs = [Math]::Round($Stopwatch.Elapsed.TotalMilliseconds, 3)
    }
    if ($Kind -eq 'phase') {
        $script:NormalizationTiming.phases.Add($entry)
        Write-Information "[$Code/7] Completed in $(Format-Elapsed $Stopwatch.Elapsed)" -InformationAction Continue
    } else {
        $script:NormalizationTiming.substeps.Add($entry)
        Write-Information "  [$Code] Completed in $(Format-Elapsed $Stopwatch.Elapsed)" -InformationAction Continue
    }
}

<#
    Starts a named substep after closing the preceding substep timer.
#>
function Write-NormalizationSubstep([string]$Code, [string]$Name) {
    if (-not $script:NormalizationTiming) { return }
    Add-NormalizationTiming -Kind 'substep' -Code $script:NormalizationTiming.activeSubstepCode `
        -Name $script:NormalizationTiming.activeSubstepName -Stopwatch $script:NormalizationTiming.activeSubstep
    $script:NormalizationTiming.activeSubstepCode = $Code
    $script:NormalizationTiming.activeSubstepName = $Name
    $script:NormalizationTiming.activeSubstep = [Diagnostics.Stopwatch]::StartNew()
    Write-Information "  [$Code] $Name..." -InformationAction Continue
}

<#
    Prompts for and validates the selected normalization actions.
#>
function Resolve-NormalizationOperation([int[]]$Selected) {
    $all = @(1, 2, 3, 4, 5, 6)
    $valid = @(1, 2, 3, 4, 5, 6, 7, 8)
    if (-not $Selected -or $Selected.Count -eq 0) {
        Write-Information 'Normalization actions: 1=accept revisions, 2=disable Track Changes, 3=remove comments, 4=add table captions, 5=add figure captions, 6=merge continuation tables, 7=continue body page numbering, 8=refresh TOC and lists.' -InformationAction Continue
        $answer = Read-Host 'Choose actions (for example 1,2,3,5,6; blank for all)'
        if ([string]::IsNullOrWhiteSpace($answer)) { return $all }
        try {
            $Selected = @($answer -split '[,\s]+' | Where-Object { $_ } | ForEach-Object { [int]$_ })
        } catch {
            throw 'Enter action numbers separated by commas or spaces.'
        }
    }
    $invalid = @($Selected | Where-Object { $_ -notin $valid })
    if ($invalid.Count -gt 0) {
        throw "Unknown normalization action(s): $($invalid -join ', '). Choose numbers 1 through 8."
    }
    $resolved = @($Selected | Sort-Object -Unique)
    if ($resolved -contains 6 -and (-not ($resolved -contains 1) -or -not ($resolved -contains 2))) {
        throw 'Action 6 requires actions 1 and 2 so continuation tables are merged without tracked revisions.'
    }
    if ($resolved -contains 7 -and -not ($resolved -contains 2)) {
        throw 'Action 7 requires action 2 so page-numbering changes are not tracked as revisions.'
    }
    return $resolved
}

<#
    Tests whether a selected action is enabled for this run.
#>
function Test-NormalizationOperation([int]$Operation) {
    return $script:SelectedNormalizationOperations -contains $Operation
}

<#
    Advances the top-level progress display and starts its phase timer.
#>
function Write-NormalizationPhase([int]$Number, [string]$Status) {
    $total = 7
    $percent = [int](($Number / $total) * 100)
    if ($script:NormalizationTiming) {
        Add-NormalizationTiming -Kind 'substep' -Code $script:NormalizationTiming.activeSubstepCode `
            -Name $script:NormalizationTiming.activeSubstepName -Stopwatch $script:NormalizationTiming.activeSubstep
        $script:NormalizationTiming.activeSubstep = $null
        Add-NormalizationTiming -Kind 'phase' -Code $script:NormalizationTiming.activePhaseCode `
            -Name $script:NormalizationTiming.activePhaseName -Stopwatch $script:NormalizationTiming.activePhase
        $script:NormalizationTiming.activePhaseCode = $Number
        $script:NormalizationTiming.activePhaseName = $Status
        $script:NormalizationTiming.activePhase = [Diagnostics.Stopwatch]::StartNew()
    }
    $message = "[$Number/$total] $Status"
    Write-Information $message -InformationAction Continue
    Write-Progress -Id 1 -Activity 'Normalizing Word document' -Status $Status -PercentComplete $percent
}

<#
    Closes any active timers after success or failure.
#>
function Complete-NormalizationTiming {
    if (-not $script:NormalizationTiming -or $script:NormalizationTiming.completed) { return }
    Add-NormalizationTiming -Kind 'substep' -Code $script:NormalizationTiming.activeSubstepCode `
        -Name $script:NormalizationTiming.activeSubstepName -Stopwatch $script:NormalizationTiming.activeSubstep
    Add-NormalizationTiming -Kind 'phase' -Code $script:NormalizationTiming.activePhaseCode `
        -Name $script:NormalizationTiming.activePhaseName -Stopwatch $script:NormalizationTiming.activePhase
    $script:NormalizationTiming.total.Stop()
    $script:NormalizationTiming.completed = $true
}

<#
    Resolves an existing DOCX path without modifying the source file.
#>
function Resolve-InputDocx([string]$Value) {
    $path = $Value.Trim().Trim('"', "'")
    if (-not $path -or -not (Test-Path -LiteralPath $path -PathType Leaf)) {
        return $null
    }
    $resolved = (Resolve-Path -LiteralPath $path).ProviderPath
    if ([IO.Path]::GetExtension($resolved) -ine '.docx') { return $null }
    return $resolved
}

<#
    Loads a package XML entry with external entities disabled.
#>
function Read-XmlEntry($Entry) {
    $settings = New-Object System.Xml.XmlReaderSettings
    $settings.DtdProcessing = [System.Xml.DtdProcessing]::Prohibit
    $settings.XmlResolver = $null
    $document = New-Object System.Xml.XmlDocument
    $document.PreserveWhitespace = $true
    $document.XmlResolver = $null
    $stream = $Entry.Open()
    try {
        $reader = [System.Xml.XmlReader]::Create($stream, $settings)
        $document.Load($reader)
    } finally {
        if ($reader) { $reader.Dispose() }
        $stream.Dispose()
    }
    return ,$document
}

<#
    Writes a changed XML package entry using UTF-8 without a BOM.
#>
function Save-XmlEntry($Entry, $Document) {
    $settings = New-Object System.Xml.XmlWriterSettings
    $settings.Encoding = New-Object System.Text.UTF8Encoding($false)
    $settings.CloseOutput = $false
    $stream = $Entry.Open()
    try {
        $stream.SetLength(0)
        $writer = [System.Xml.XmlWriter]::Create($stream, $settings)
        try {
            $Document.Save($writer)
        } finally {
            $writer.Dispose()
        }
    } finally {
        $stream.Dispose()
    }
}

<#
    Releases a Word COM wrapper when this script owns its lifetime.
#>
function Clear-ComReference($ComObject) {
    if ($null -ne $ComObject -and [Runtime.InteropServices.Marshal]::IsComObject($ComObject)) {
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($ComObject)
    }
}

<#
    Classifies an adjacent paragraph as existing, ambiguous, or missing caption text.
#>
function Get-CaptionState($Range, [string]$Kind) {
    if (-not $Range -or $Range.Paragraphs.Count -eq 0) {
        return [pscustomobject]@{ State = 'Missing'; Title = '' }
    }
    $paragraph = $Range.Paragraphs.Item(1).Range
    $style = $null
    try {
        $text = $paragraph.Text.Trim([char]13, [char]7, ' ')
        $style = $paragraph.Style
        $expectedStyle = "Caption - $Kind"
        if ($style.NameLocal -eq $expectedStyle) {
            return [pscustomobject]@{ State = 'ExistingCorrect'; Title = $text }
        }
        if ($style.NameLocal -eq 'Caption') {
            return [pscustomobject]@{ State = 'ExistingNeedsStyle'; Title = $text }
        }
        if ($text -notmatch "^(?i)$Kind\b") {
            return [pscustomobject]@{ State = 'Missing'; Title = '' }
        }
        $fields = $paragraph.Fields
        try {
            foreach ($field in $fields) {
                try {
                    if ($field.Code.Text -match "(?i)\bSEQ\s+$Kind\b") {
                        return [pscustomobject]@{ State = 'ExistingNeedsStyle'; Title = $text }
                    }
                } finally {
                    Clear-ComReference -ComObject $field
                }
            }
        } finally {
            Clear-ComReference -ComObject $fields
        }
        # Caption-like prose with an unrecognized style or field is preserved
        # for author review rather than silently restyled or duplicated.
        return [pscustomobject]@{ State = 'Ambiguous'; Title = $text }
    } finally {
        Clear-ComReference -ComObject $style
        Clear-ComReference -ComObject $paragraph
    }
}

<#
    Returns the Word section and adjusted page for a safe report location.
#>
function Get-WordRangeLocation($Range) {
    try {
        return [pscustomobject]@{
            Section = $Range.Information(2) # wdActiveEndSectionNumber
            Page = $Range.Information(1) # wdActiveEndAdjustedPageNumber
        }
    } catch {
        Write-Verbose 'Word could not resolve a section or page for this range.'
        return [pscustomobject]@{ Section = 0; Page = 0 }
    }
}

<#
    Detects table-bound ranges, including Word end-of-row edge cases.
#>
function Test-WordRangeInTable($Range) {
    try {
        return [bool]$Range.Information(12) # wdWithInTable
    } catch {
        # Word raises for end-of-row anchors; treat these as table-bound ranges.
        return $true
    }
}

<#
    Records why a figure was skipped instead of captioned.
#>
function Add-SkippedFigureAction($Actions, $Range, [int]$BodyStart) {
    $reason = if ($Range.Start -lt $BodyStart) { 'Cover page' } else { 'Figure in table cell' }
    Add-NormalizationAction -Actions $Actions -Kind 'Figure' -Action 'Skipped' -Reason $reason -Range $Range
}

<#
    Adds a deferred report action while retaining a range for final pagination.
#>
function Add-NormalizationAction($Actions, [string]$Kind, [string]$Action, [string]$Reason, $Range, [double]$DurationMs = 0) {
    $Actions.Add([pscustomobject]@{
        ObjectType = $Kind
        Action = $Action
        Reason = $Reason
        DurationMs = [Math]::Round($DurationMs, 3)
        TargetRange = if ($Range) { $Range.Duplicate } else { $null }
    })
}

<#
    Resolves final report locations after Word finishes repaginating the document.
#>
function Complete-NormalizationAction($Document, $Actions) {
    $Document.Repaginate()
    $completed = @()
    foreach ($action in $Actions) {
        $location = if ($action.TargetRange) { Get-WordRangeLocation -Range $action.TargetRange } else { $null }
        $completed += [pscustomobject]@{
            ObjectType = $action.ObjectType
            Action = $action.Action
            Reason = $action.Reason
            DurationMs = $action.DurationMs
            Section = if ($location) { $location.Section } else { 0 }
            Page = if ($location) { $location.Page } else { 0 }
        }
        Clear-ComReference -ComObject $action.TargetRange
    }
    return $completed
}

<#
    Finds the first range with an exact Word style name after a character position.
#>
function Find-FirstStyledRange($Document, [int]$Start, [string]$StyleName) {
    $range = $Document.Range($Start, $Document.Content.End)
    $find = $range.Find
    try {
        $find.ClearFormatting()
        $find.Replacement.ClearFormatting()
        $find.Text = ''
        $find.Forward = $true
        $find.Wrap = 0 # wdFindStop
        $find.Format = $true
        try {
            $find.Style = $StyleName
        } catch {
            Write-Verbose "The '$StyleName' style is unavailable in this document."
            return $null
        }
        if ($find.Execute()) {
            return [pscustomobject]@{ Start = $range.Start; End = $range.End }
        }
        return $null
    } finally {
        Clear-ComReference -ComObject $find
        Clear-ComReference -ComObject $range
    }
}

<#
    Chooses the first Heading 1 after TOC Title, or the first Heading 1 fallback.
#>
function Get-BodyStart($Document) {
    Write-NormalizationSubstep -Code '3.1' -Name 'Finding the TOC Title style'
    $tocTitle = Find-FirstStyledRange -Document $Document -Start 0 -StyleName 'TOC Title'
    if ($tocTitle) {
        Write-NormalizationSubstep -Code '3.2' -Name 'Finding the first Heading 1 after the contents'
        $heading = Find-FirstStyledRange -Document $Document -Start $tocTitle.End -StyleName 'Heading 1'
        if ($heading) { return $heading.Start }
        return $null
    }
    Write-NormalizationSubstep -Code '3.2' -Name 'Falling back to the first Heading 1 style'
    $fallback = Find-FirstStyledRange -Document $Document -Start 0 -StyleName 'Heading 1'
    if ($fallback) { return $fallback.Start }
    return $null
}

<#
    Preserves the front-matter/body restart, then changes later body sections
    from "Start at 1" to "Continue from previous section." This keeps needed
    section breaks for headers, footers, margins, and orientation while making
    TOC and List-of-Tables page references continuous.
#>
function Set-ContinuousBodyPageNumber {
    [CmdletBinding(SupportsShouldProcess)]
    [OutputType([int])]
    param($Document, [int]$BodyStart, $Actions)
    Write-NormalizationSubstep -Code '3.3' -Name 'Continuing page numbers across later body sections'
    $bodyRange = $Document.Range($BodyStart, [Math]::Min($BodyStart + 1, $Document.Content.End))
    try {
        $bodySection = $bodyRange.Information(2) # wdActiveEndSectionNumber
    } finally {
        Clear-ComReference -ComObject $bodyRange
    }
    $changed = 0
    for ($index = $bodySection + 1; $index -le $Document.Sections.Count; $index++) {
        $section = $Document.Sections.Item($index)
        $range = $section.Range
        $header = $section.Headers.Item(1) # wdHeaderFooterPrimary
        try {
            if ($header.PageNumbers.RestartNumberingAtSection) {
                # Do not remove the section break. Only change its numbering
                # mode so following pages continue the preceding body section.
                if ($PSCmdlet.ShouldProcess("Section $index", 'Continue page numbering from previous section')) {
                    $header.PageNumbers.RestartNumberingAtSection = $false
                    Add-NormalizationAction -Actions $Actions -Kind 'Section' -Action 'PageNumberingContinued' `
                        -Reason "Section $index now continues the previous page number" -Range $range
                    $changed++
                }
            } else {
                Add-NormalizationAction -Actions $Actions -Kind 'Section' -Action 'Kept' `
                    -Reason "Section $index already continues page numbering" -Range $range
            }
        } finally {
            Clear-ComReference -ComObject $header
            Clear-ComReference -ComObject $range
            Clear-ComReference -ComObject $section
        }
    }
    return $changed
}

function Add-FigureNumber($Document, [int]$Start) {
    # Work right to left so field expansion cannot move the insertion point.
    $null = $Document.Fields.Add($Document.Range($Start,$Start),12,' Figure \* ARABIC \s 1 ',$false)
    $Document.Range($Start,$Start).Text = [string][char]0x2011
    $null = $Document.Fields.Add($Document.Range($Start,$Start),10,' 1 \s ',$false)
}

function Repair-FigureNumber($Document, $Range) {
    $p = $Range.Paragraphs.Item(1).Range
    if ($p.Fields.Count -or $p.Bookmarks.Count -or $p.ContentControls.Count -or
        $p.InlineShapes.Count -or $p.Revisions.Count -or $p.Comments.Count -or $p.Information(12)) { return $false }
    if ($p.Text -match '^Figure[ ]+([0-9]+(?:[-‑–][0-9]+)?)(?= |[.:] |\r)') {
        $number = [regex]::Match($p.Text,'[0-9]+(?:[-‑–][0-9]+)?')
        $start = $p.Start + $number.Index
        $null = $Document.Range($start,($start+$number.Length)).Delete()
    } elseif ($p.Text.TrimEnd() -eq 'Figure: [caption needed]') {
        $start = $p.Start + 7
        $Document.Range(($start-1),$start).Text = ' '
    } else { return $false }
    Add-FigureNumber $Document $start
    return $true
}

<#
    Inserts a live Figure caption at a safe body character position.
#>
function Add-FigureCaption($Document, [int]$Start, [string]$Kind, [string]$StyleName) {
    $documentEnd = $Document.Content.End
    if ($Start -ge $documentEnd) {
        $endRange = $Document.Range([Math]::Max(0, $documentEnd - 1), [Math]::Max(0, $documentEnd - 1))
        try {
            $endRange.InsertParagraphAfter()
        } finally {
            Clear-ComReference -ComObject $endRange
        }
        $Start = $Document.Content.End - 1
    }
    $text = "Figure  [caption needed]$([char]13)"
    $target = $Document.Range($Start, $Start)
    $caption = $null
    try {
        $target.Text = $text
        $caption = $Document.Range($Start, $Start + $text.Length)
        try {
            $caption.Style = $StyleName
            Add-FigureNumber $Document ($Start + 7)
        } catch {
            throw "The '$StyleName' style is required to add a $Kind caption."
        }
    } finally {
        Clear-ComReference -ComObject $caption
        Clear-ComReference -ComObject $target
    }
}

<#
    Fails early when an enabled caption action lacks its required template style.
#>
function Test-RequiredCaptionStyle($Document, [string]$StyleName, [int]$Operation) {
    if (-not (Test-NormalizationOperation -Operation $Operation)) { return }
    $style = $null
    try {
        $style = $Document.Styles.Item($StyleName)
    } catch {
        throw "The '$StyleName' style is required in this document for action $Operation."
    } finally {
        Clear-ComReference -ComObject $style
    }
}

<#
    Returns a preceding caption range without crossing a nested-table cell boundary.
#>
function Get-SpacedTableCaption($Document,$Before,$BodyStart) {
    if (!$Before -or $Before.Information(12)) {return}
    $gap=$Before.Paragraphs.Item(1).Range
    if ($gap.Start -le $BodyStart -or $gap.Text -notmatch '^ *\r$') {return}
    $candidate=$Document.Range(($gap.Start-1),$gap.Start)
    if ($candidate.Information(12)) {return}
    $state=Get-CaptionState $candidate 'Table'
    if ($state.State -eq 'Missing') {return}
    $p=$candidate.Paragraphs.Item(1).Range
    if ($state.State -eq 'Ambiguous' -or $p.Text -notmatch '^\s*(?:\([^)]+\)\s*)?Table\s+\d' -or
        $gap.Style.NameLocal -notin 'Normal','Body Text' -or $gap.Bookmarks.Count -or
        $gap.Fields.Count -or $gap.ContentControls.Count -or $gap.Comments.Count -or
        $gap.Revisions.Count -or $gap.InlineShapes.Count -or $gap.ParagraphFormat.PageBreakBefore -or
        $gap.Sections.Count -ne 1 -or $gap.ListFormat.ListType -ne 0) {
        return 'Skipped'
    }
    return 'Kept'
}

function Get-PrecedingCaptionRange($Range, [int]$NestingLevel, [int]$BodyStart) {
    if ($Range.Start -le $BodyStart) { return $null }
    $before = $Range.Duplicate
    $before.Collapse(1) # wdCollapseStart
    [void]$before.MoveStart(1, -1) # wdCharacter
    if ($NestingLevel -le 1) { return $before }

    # A nested table can begin a cell. In that case a backward move can land
    # in a preceding cell, where a caption must not be read or converted.
    if ($before.Cells.Count -eq 0) { return $null }
    $cellRange = $before.Cells.Item(1).Range
    try {
        if ($cellRange.Start -gt $Range.Start -or $cellRange.End -lt $Range.End) {
            return $null
        }
        return $before
    } finally {
        Clear-ComReference -ComObject $cellRange
    }
}

<#
    Applies the required template style to an existing plain caption paragraph.
#>
function Set-PlainCaptionStyle {
    [CmdletBinding(SupportsShouldProcess)]
    param($CaptionRange, [string]$StyleName)
    $paragraph = $CaptionRange.Paragraphs.Item(1).Range
    try {
        if ($PSCmdlet.ShouldProcess($StyleName, 'Apply caption style')) {
            $paragraph.Style = $StyleName
        }
    } catch {
        throw "The '$StyleName' style is required to normalize this caption."
    } finally {
        Clear-ComReference -ComObject $paragraph
    }
}

<#
    Creates a chapter-numbered live Table caption before a table.
#>
function Add-LiveTableCaption($Document, $TableRange, [int]$NestingLevel, [int]$BodyStart) {
    # Inserting at Table.Range can create a paragraph in the first cell.
    # Split the preceding body paragraph immediately before its end mark.
    $start=$TableRange.Start
    $original=[string]$TableRange.Text
    $mark=$Document.Range(($start-1),$start)
    if ($NestingLevel -ne 1 -or $start -le $BodyStart -or $mark.Information(12) -or $mark.Text -ne "`r") {
        return $false
    }
    $mark.InsertBefore("`r")
    $captionRange=$Document.Range($start,($start+1))
    $paragraph=$captionRange.Paragraphs.Item(1).Range
    if ($paragraph.Start -ne $start -or $paragraph.Text -ne "`r" -or $paragraph.Information(12)) {
        throw 'Could not isolate an empty caption paragraph outside the table.'
    }
    $prefix = $null
    $chapterFieldRange = $null
    $chapterField = $null
    $hyphen = $null
    $hyphenStart = 0
    $sequenceFieldRange = $null
    $sequenceField = $null
    $suffix = $null
    try {
        $paragraph.End = $paragraph.End - 1
        $paragraph.Text = ''
        $paragraph.Style = 'Caption - Table'
        # Build right-to-left at one fixed paragraph position. Word mutates
        # field result ranges as fields are inserted, so they are not stable
        # anchors for a following sequence field.
        $hyphenStart = $paragraph.Start
        $suffix = $Document.Range($hyphenStart, $hyphenStart)
        $suffix.Text = '  [caption needed]'
        $sequenceFieldRange = $Document.Range($hyphenStart, $hyphenStart)
        $sequenceField = $Document.Fields.Add($sequenceFieldRange, 12, ' Table \* ARABIC \s 1 ', $false) # wdFieldSequence
        $hyphen = $Document.Range($hyphenStart, $hyphenStart)
        $hyphen.Text = [string][char]0x2011
        $chapterFieldRange = $Document.Range($hyphenStart, $hyphenStart)
        $chapterField = $Document.Fields.Add($chapterFieldRange, 10, ' 1 \s ', $false) # wdFieldStyleRef
        $prefix = $Document.Range($hyphenStart, $hyphenStart)
        $prefix.Text = 'Table '
        # Field insertion can apply Word's Cambria Math default directly to
        # generated runs. Reset it so Caption - Table controls the body and
        # List-of-Tables typography.
        $paragraph.Font.Reset()
    } catch {
        throw "A 'Caption - Table' paragraph with STYLEREF and SEQ Table fields is required to add a Table caption."
    } finally {
        Clear-ComReference -ComObject $suffix
        Clear-ComReference -ComObject $sequenceField
        Clear-ComReference -ComObject $sequenceFieldRange
        Clear-ComReference -ComObject $hyphen
        Clear-ComReference -ComObject $chapterField
        Clear-ComReference -ComObject $chapterFieldRange
        Clear-ComReference -ComObject $prefix
        Clear-ComReference -ComObject $paragraph
        Clear-ComReference -ComObject $captionRange
    }
    if (![string]::Equals($original,[string]$TableRange.Text,[StringComparison]::Ordinal)) {
        throw 'Table text changed during caption insertion. Discarding temporary output.'
    }
    return $true
}

<#
    Snapshots top-level main-story table metadata for continuation-table analysis.
#>
function Get-TopLevelMainTable($Document) {
    $items = @()
    $tables = $Document.Tables
    try {
        foreach ($table in $tables) {
            $range = $table.Range
            if ($range.StoryType -eq 1 -and $table.NestingLevel -eq 1) {
                $items += [pscustomobject]@{
                    Table = $table
                    Range = $range
                    Start = $range.Start
                    End = $range.End
                    Columns = $table.Columns.Count
                }
            } else {
                Clear-ComReference -ComObject $range
                Clear-ComReference -ComObject $table
            }
        }
    } finally {
        Clear-ComReference -ComObject $tables
    }
    return @($items | Sort-Object Start)
}

<#
    Joins conservatively detected page-split continuation tables in the same section.
#>
function Merge-ContinuationTable($Document, [int]$BodyStart, $Actions) {
    Write-NormalizationSubstep -Code '4.0' -Name 'Merging continuation tables split at page boundaries'
    $Document.Repaginate()
    $reportedCandidates = New-Object 'System.Collections.Generic.HashSet[string]'
    while ($true) {
        $tables = @(Get-TopLevelMainTable -Document $Document)
        $merged = $false
        for ($index = 0; $index -lt $tables.Count - 1; $index++) {
            $first = $tables[$index]
            $second = $tables[$index + 1]
            $candidateKey = "$($first.Start):$($second.Start)"
            $between = $Document.Range($first.End, $second.Start)
            try {
                $separatorText = $between.Text
                if ($first.Start -lt $BodyStart -or $first.Columns -ne $second.Columns) {
                    continue
                }
                $rejection = $null
                # A section break is rejected below by the section comparison.
                # A manual page break with no other separator content is the
                # editor workaround this action is intended to remove.
                if ($between.Bookmarks.Count -gt 0 -or $between.Fields.Count -gt 0 -or
                    $between.ContentControls.Count -gt 0) {
                    $rejection = 'Separator contains bookmarks, fields, or content controls'
                } elseif ($between.Paragraphs.Count -gt 1) {
                    $rejection = "Separator contains $($between.Paragraphs.Count) paragraphs"
                }
                $bodyText = $separatorText -replace "[\s$([char]12)]", ''
                $firstEnd = $Document.Range([Math]::Max(0, $first.End - 1), $first.End)
                $secondStart = $Document.Range($second.Start, [Math]::Min($second.Start + 1, $Document.Content.End))
                try {
                    $firstPage = $firstEnd.Information(1) # wdActiveEndAdjustedPageNumber
                    $secondPage = $secondStart.Information(1)
                    $firstSection = $firstEnd.Information(2) # wdActiveEndSectionNumber
                    $secondSection = $secondStart.Information(2)
                    if (-not $rejection -and $firstSection -ne $secondSection) {
                        $rejection = 'Tables are in different Word sections'
                    } elseif (-not $rejection -and $bodyText.Length -ne 0) {
                        $rejection = 'Meaningful text exists between tables'
                    } elseif (-not $rejection -and $secondPage -ne ($firstPage + 1)) {
                        $rejection = "Tables are on pages $firstPage and $secondPage, not immediate next pages"
                    }
                    if (-not $rejection) {
                        # Keep a repeated second header row for now. It can be
                        # useful for printed procedures and remains editor-owned.
                        if ($between.Start -ge $between.End) { continue }
                        $expectedRows = $first.Table.Rows.Count + $second.Table.Rows.Count
                        $expectedText = [string]$first.Range.Text + [string]$second.Range.Text
                        $null = $between.Delete()
                        $Document.Repaginate()
                        $after = @(Get-TopLevelMainTable -Document $Document)
                        # Word can remove the page break and leave its paragraph.
                        if ($after.Count -eq $tables.Count -and $after[$index].Start -eq $first.Start) {
                            $gap = $Document.Range($after[$index].End, $after[$index + 1].Start)
                            try {
                                if ($gap.End -gt $gap.Start -and ($gap.End - $gap.Start) -lt ($second.Start - $first.End) -and
                                    $gap.Text -match '^\s+$' -and !$gap.Bookmarks.Count -and !$gap.Fields.Count -and
                                    !$gap.ContentControls.Count -and !$gap.Comments.Count -and !$gap.InlineShapes.Count) {
                                    $null = $gap.Delete()
                                    $Document.Repaginate()
                                    $after = @(Get-TopLevelMainTable -Document $Document)
                                }
                            } finally { Clear-ComReference -ComObject $gap }
                        }
                        if ($after.Count -ne ($tables.Count - 1) -or
                            $after[$index].Start -ne $first.Start -or
                            $after[$index].Table.Rows.Count -ne $expectedRows -or
                            ![string]::Equals($expectedText, $after[$index].Range.Text, [StringComparison]::Ordinal)) {
                            throw "Join verification failed. Tables $($tables.Count) to $($after.Count), start $($first.Start) to $($after[$index].Start), rows $expectedRows vs $($after[$index].Table.Rows.Count), length $($expectedText.Length) vs $($after[$index].Range.Text.Length). Discarding temporary output."
                        }
                        Add-NormalizationAction -Actions $Actions -Kind 'Table' -Action 'Merged' `
                            -Reason 'Continuation table on the next page' -Range $first.Range
                        $merged = $true
                        break
                    } elseif ($reportedCandidates.Add($candidateKey)) {
                        Add-NormalizationAction -Actions $Actions -Kind 'Table' -Action 'MergeCandidateRejected' `
                            -Reason $rejection -Range $first.Range
                    }
                } finally {
                    Clear-ComReference -ComObject $firstEnd
                    Clear-ComReference -ComObject $secondStart
                }
            } finally {
                Clear-ComReference -ComObject $between
            }
        }
        foreach ($item in $tables) {
            Clear-ComReference -ComObject $item.Range
            Clear-ComReference -ComObject $item.Table
        }
        if (-not $merged) { return }
    }
}

<#
    Restyles or adds plain table captions after continuation tables are merged.
#>
function Add-MissingTableCaption($Document, [int]$BodyStart, $Actions) {
    # Snapshot table metadata once so sorting and later checks do not repeatedly
    # cross the Word COM process boundary for Range and NestingLevel properties.
    $tablesCollection = $Document.Tables
    $tableItems = @()
    Write-NormalizationSubstep -Code '4.1' -Name 'Snapshotting table metadata'
    try {
        foreach ($table in $tablesCollection) {
            $range = $table.Range
            if ($range.StoryType -eq 1) {
                $tableItems += [pscustomobject]@{
                    Table = $table
                    Range = $range
                    Start = $range.Start
                    NestingLevel = $table.NestingLevel
                }
            } else {
                Clear-ComReference -ComObject $range
                Clear-ComReference -ComObject $table
            }
        }
    } finally {
        Clear-ComReference -ComObject $tablesCollection
    }

    # Work backwards because each inserted paragraph changes later ranges.
    Write-NormalizationSubstep -Code '4.2' -Name 'Classifying and normalizing table captions'
    foreach ($item in @($tableItems | Sort-Object Start -Descending)) {
        $table = $item.Table
        $range = $item.Range
        $before = $null
        try {
            if ($item.Start -lt $BodyStart) {
                Add-NormalizationAction -Actions $Actions -Kind 'Table' -Action 'Skipped' -Reason 'Cover page' -Range $range
                continue
            }
            $before = Get-PrecedingCaptionRange -Range $range -NestingLevel $item.NestingLevel -BodyStart $BodyStart
            $caption = Get-CaptionState -Range $before -Kind 'Table'
            if ($caption.State -eq 'Missing' -and $item.NestingLevel -eq 1) {
                $spaced=Get-SpacedTableCaption $Document $before $BodyStart
                if ($spaced) {
                    Add-NormalizationAction -Actions $Actions -Kind 'Table' -Action $spaced -Reason 'Earlier caption across spacer preserved for review' -Range $range
                    continue
                }
            }
            if ($caption.State -eq 'ExistingCorrect') {
                Add-NormalizationAction -Actions $Actions -Kind 'Table' -Action 'Kept' -Reason 'Existing caption already uses Caption - Table' -Range $range
                continue
            }
            if ($caption.State -eq 'ExistingNeedsStyle') {
                Set-PlainCaptionStyle -CaptionRange $before -StyleName 'Caption - Table'
                Add-NormalizationAction -Actions $Actions -Kind 'Table' -Action 'Restyled' -Reason 'Existing caption text' -Range $range
                continue
            }
            if ($caption.State -eq 'Ambiguous') {
                Add-NormalizationAction -Actions $Actions -Kind 'Table' -Action 'Skipped' -Reason 'Ambiguous caption-like text' -Range $range
                continue
            }
            $operation = [Diagnostics.Stopwatch]::StartNew()
            if (!(Add-LiveTableCaption -Document $Document -TableRange $range -NestingLevel $item.NestingLevel -BodyStart $BodyStart)) {
                Add-NormalizationAction -Actions $Actions -Kind 'Table' -Action 'Skipped' -Reason 'No safe body paragraph before table' -Range $range
                continue
            }
            $operation.Stop()
            Add-NormalizationAction -Actions $Actions -Kind 'Table' -Action 'Added' -Reason '[caption needed]' -Range $range -DurationMs $operation.Elapsed.TotalMilliseconds
        } finally {
            Clear-ComReference -ComObject $before
            Clear-ComReference -ComObject $range
            Clear-ComReference -ComObject $table
        }
    }
}

<#
    Restyles or adds live figure captions outside table cells and front matter.
#>
function Add-MissingFigureCaption($Document, [int]$BodyStart, $Actions) {
    $anchors = @{}
    $inlineShapes = $Document.InlineShapes
    Write-NormalizationSubstep -Code '5.1' -Name 'Snapshotting inline figure anchors'
    try {
        foreach ($shape in $inlineShapes) {
            $shapeRange = $null
            $paragraph = $null
            $anchor = $null
            try {
                $shapeRange = $shape.Range
                if ($shapeRange.StoryType -ne 1) { continue }
                if (Test-WordRangeInTable -Range $shapeRange) {
                    Add-SkippedFigureAction -Actions $Actions -Range $shapeRange -BodyStart $BodyStart
                    continue
                }
                try {
                    $paragraph = $shapeRange.Paragraphs.Item(1)
                    $anchor = $paragraph.Range
                } catch {
                    Add-NormalizationAction -Actions $Actions -Kind 'Figure' -Action 'Skipped' `
                        -Reason 'Figure anchor cannot be resolved safely' -Range $shapeRange
                    continue
                }
                if ($anchors.ContainsKey($anchor.Start)) {
                    Clear-ComReference -ComObject $anchor
                } else {
                    $anchors[$anchor.Start] = [pscustomobject]@{
                        Start = $anchor.Start
                        Range = $anchor
                    }
                    $anchor = $null
                }
            } finally {
                Clear-ComReference -ComObject $anchor
                Clear-ComReference -ComObject $paragraph
                Clear-ComReference -ComObject $shapeRange
                Clear-ComReference -ComObject $shape
            }
        }
    } finally {
        Clear-ComReference -ComObject $inlineShapes
    }

    $shapes = $Document.Shapes
    Write-NormalizationSubstep -Code '5.2' -Name 'Snapshotting floating figure anchors'
    try {
        foreach ($shape in $shapes) {
            $shapeAnchor = $null
            $paragraph = $null
            $anchor = $null
            try {
                $shapeAnchor = $shape.Anchor
                if ($shapeAnchor.StoryType -ne 1) { continue }
                if (Test-WordRangeInTable -Range $shapeAnchor) {
                    Add-SkippedFigureAction -Actions $Actions -Range $shapeAnchor -BodyStart $BodyStart
                    continue
                }
                try {
                    $paragraph = $shapeAnchor.Paragraphs.Item(1)
                    $anchor = $paragraph.Range
                } catch {
                    Add-NormalizationAction -Actions $Actions -Kind 'Figure' -Action 'Skipped' `
                        -Reason 'Figure anchor cannot be resolved safely' -Range $shapeAnchor
                    continue
                }
                if ($anchors.ContainsKey($anchor.Start)) {
                    Clear-ComReference -ComObject $anchor
                } else {
                    $anchors[$anchor.Start] = [pscustomobject]@{
                        Start = $anchor.Start
                        Range = $anchor
                    }
                    $anchor = $null
                }
            } finally {
                Clear-ComReference -ComObject $anchor
                Clear-ComReference -ComObject $paragraph
                Clear-ComReference -ComObject $shapeAnchor
                Clear-ComReference -ComObject $shape
            }
        }
    } finally {
        Clear-ComReference -ComObject $shapes
    }

    $documentEnd = $Document.Content.End
    Write-NormalizationSubstep -Code '5.3' -Name 'Classifying and normalizing figure captions'
    foreach ($item in @($anchors.Values | Sort-Object Start -Descending)) {
        $anchor = $item.Range
        $after = $null
        try {
            if ($anchor.Start -lt $BodyStart) {
                Add-NormalizationAction -Actions $Actions -Kind 'Figure' -Action 'Skipped' -Reason 'Cover page' -Range $anchor
                continue
            }
            $after = if ($anchor.End -lt $documentEnd) {
                $Document.Range($anchor.End, [Math]::Min($anchor.End + 1, $documentEnd))
            } else { $null }
            $caption = Get-CaptionState -Range $after -Kind 'Figure'
            if ($caption.State -in 'ExistingCorrect','ExistingNeedsStyle' -and (Repair-FigureNumber $Document $after)) {
                Set-PlainCaptionStyle -CaptionRange $after -StyleName 'Caption - Figure'
                Add-NormalizationAction -Actions $Actions -Kind 'Figure' -Action 'Repaired' -Reason 'Converted typed figure number to live fields' -Range $anchor
                continue
            }
            if ($caption.State -eq 'ExistingCorrect') {
                Add-NormalizationAction -Actions $Actions -Kind 'Figure' -Action 'Kept' -Reason 'Existing caption already uses Caption - Figure' -Range $anchor
                continue
            }
            if ($caption.State -eq 'ExistingNeedsStyle') {
                Set-PlainCaptionStyle -CaptionRange $after -StyleName 'Caption - Figure'
                Add-NormalizationAction -Actions $Actions -Kind 'Figure' -Action 'Restyled' -Reason 'Existing caption text' -Range $anchor
                continue
            }
            if ($caption.State -eq 'Ambiguous') {
                Add-NormalizationAction -Actions $Actions -Kind 'Figure' -Action 'Skipped' -Reason 'Ambiguous caption-like text' -Range $anchor
                continue
            }
            $operation = [Diagnostics.Stopwatch]::StartNew()
            Add-FigureCaption -Document $Document -Start $anchor.End -Kind 'Figure' -StyleName 'Caption - Figure'
            $operation.Stop()
            Add-NormalizationAction -Actions $Actions -Kind 'Figure' -Action 'Added' -Reason '[caption needed]' -Range $anchor -DurationMs $operation.Elapsed.TotalMilliseconds
        } finally {
            Clear-ComReference -ComObject $after
            Clear-ComReference -ComObject $anchor
        }
    }
}

# Called only on the disposable output after all other Word and package edits.
function Complete-NormalizationRevisions([string]$Path) {
    $word = $doc = $links = $null
    try {
        $word = New-Object -ComObject Word.Application
        $word.Visible = $false
        $word.DisplayAlerts = 0
        $word.AutomationSecurity = 3
        $links = $word.Options.UpdateLinksAtOpen
        $word.Options.UpdateLinksAtOpen = $false
        $doc = $word.Documents.Open($Path,$false,$false,$false)
        if (!$doc -or $doc.ReadOnly -or $doc.FullName -ne $Path) { throw 'Cannot verify temporary document.' }
        $before = $doc.Revisions.Count
        for ($i = $before; $i -gt 0; $i--) {
            if ($i -le $doc.Revisions.Count) { $doc.Revisions.Item($i).Accept() }
        }
        if ($before) {
            $doc.Save()
            $doc.Close(0)
            $doc = $null
            $doc = $word.Documents.Open($Path,$false,$true,$false)
        }
        $remaining = $doc.Revisions.Count
    } finally {
        try { if ($doc) { $doc.Close(0) } }
        finally {
            try { if ($null -ne $links) { $word.Options.UpdateLinksAtOpen = $links } }
            finally { if ($word) { $word.Quit(0) } }
        }
    }
    $zip = [IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $xml = Read-XmlEntry ($zip.GetEntry('word/document.xml'))
        $ns = [System.Xml.XmlNamespaceManager]::new($xml.NameTable)
        $ns.AddNamespace('w','http://schemas.openxmlformats.org/wordprocessingml/2006/main')
        $markers = $xml.SelectNodes('//w:ins|//w:del|//w:moveFrom|//w:moveTo|//w:pPrChange|//w:rPrChange|//w:cellDel|//w:cellIns|//w:cellMerge|//w:tblPrChange|//w:trPrChange|//w:tcPrChange|//w:sectPrChange',$ns).Count
    } finally { $zip.Dispose() }
    $verified = ($remaining -eq 0 -and $markers -eq 0)
    if (!$verified) { Write-Warning "Revision review incomplete after reopen. Word revisions $remaining, body markers $markers." }
    [pscustomobject]@{
        beforeIndividual = $before
        individualAccepted = [Math]::Max(0, ($before - $remaining))
        afterReopen = $remaining
        savedMarkers = $markers
        verified = $verified
    }
}

<#
    Runs all selected Word automation actions against the disposable DOCX copy.
#>
function Invoke-WordNormalization([string]$Path) {
    $word = $null
    $document = $null
    $noSave = 0
    $screenUpdating = $null
    try {
        $word = New-Object -ComObject Word.Application
        $word.Visible = $false
        $word.DisplayAlerts = 0
        $word.AutomationSecurity = 3
        $screenUpdating = $word.ScreenUpdating
        $word.ScreenUpdating = $false
        Write-NormalizationPhase -Number 2 -Status 'Opening Word and accepting tracked revisions'
        Write-NormalizationSubstep -Code '2.1' -Name 'Opening the disposable copy in Word'
        $document = $word.Documents.Open($Path, $false, $false, $false)
        if (-not $document -or $document.ReadOnly) {
            throw 'Word did not open the temporary copy for editing.'
        }
        Test-RequiredCaptionStyle -Document $document -StyleName 'Caption - Table' -Operation 4
        Test-RequiredCaptionStyle -Document $document -StyleName 'Caption - Figure' -Operation 5
        Write-NormalizationSubstep -Code '2.2' -Name 'Accepting tracked revisions and disabling Track Changes'
        $revisionCount = 0
        if (Test-NormalizationOperation -Operation 1) {
            $revisionCount = $document.Revisions.Count
            $document.AcceptAllRevisions()
            $revisionCount -= $document.Revisions.Count
        }
        if (Test-NormalizationOperation -Operation 2) {
            $document.TrackRevisions = $false
        }
        if ((Test-NormalizationOperation -Operation 1) -or (Test-NormalizationOperation -Operation 2)) {
            Write-NormalizationSubstep -Code '2.3' -Name 'Performing initial Word repagination'
            $document.Repaginate()
        }
        $actions = New-Object 'System.Collections.Generic.List[object]'
        if ((Test-NormalizationOperation -Operation 4) -or (Test-NormalizationOperation -Operation 5) -or
            (Test-NormalizationOperation -Operation 6) -or (Test-NormalizationOperation -Operation 7)) {
            Write-NormalizationPhase -Number 3 -Status 'Locating TOC Title and the first following Heading 1'
            $bodyStart = Get-BodyStart -Document $document
            if ($null -eq $bodyStart) {
                $actions.Add([pscustomobject]@{
                    ObjectType = 'Document'; Action = 'Skipped'; Reason = 'No main-body heading found'; TargetRange = $null
                })
                Write-NormalizationPhase -Number 4 -Status 'Skipping table captions because no main-body heading was found'
                Write-NormalizationPhase -Number 5 -Status 'Skipping figure captions because no main-body heading was found'
            } else {
                $bodySectionsPageNumberingContinued = 0
                if (Test-NormalizationOperation -Operation 7) {
                    $bodySectionsPageNumberingContinued = Set-ContinuousBodyPageNumber -Document $document -BodyStart $bodyStart -Actions $actions
                }
                Write-NormalizationPhase -Number 4 -Status 'Normalizing table captions'
                if (Test-NormalizationOperation -Operation 6) {
                    Merge-ContinuationTable -Document $document -BodyStart $bodyStart -Actions $actions
                }
                if (Test-NormalizationOperation -Operation 4) {
                    Add-MissingTableCaption -Document $document -BodyStart $bodyStart -Actions $actions
                } elseif (-not (Test-NormalizationOperation -Operation 6)) {
                    Write-NormalizationSubstep -Code '4.1' -Name 'Skipping table captions by user selection'
                }
                Write-NormalizationPhase -Number 5 -Status 'Normalizing figure captions'
                if (Test-NormalizationOperation -Operation 5) {
                    Add-MissingFigureCaption -Document $document -BodyStart $bodyStart -Actions $actions
                } else {
                    Write-NormalizationSubstep -Code '5.1' -Name 'Skipping figure captions by user selection'
                }
            }
        } else {
            $bodySectionsPageNumberingContinued = 0
            Write-NormalizationPhase -Number 3 -Status 'Skipping body-boundary detection by user selection'
            Write-NormalizationPhase -Number 4 -Status 'Skipping table captions by user selection'
            Write-NormalizationPhase -Number 5 -Status 'Skipping figure captions by user selection'
        }
        Write-NormalizationSubstep -Code '5.4' -Name 'Performing final Word pagination'
        if ((Test-NormalizationOperation -Operation 4) -or (Test-NormalizationOperation -Operation 5)) {
            $null = $document.Fields.Update()
        }
        $completedActions = Complete-NormalizationAction -Document $document -Actions $actions
        if (Test-NormalizationOperation -Operation 1) {
            # Word can create a paragraph-property revision during later
            # normalization work. Accept it before saving so a completed run
            # does not leave a revision for the next run to consume.
            $finalRevisionCount = $document.Revisions.Count
            if ($finalRevisionCount -gt 0) {
                $document.AcceptAllRevisions()
                $revisionCount += ($finalRevisionCount - $document.Revisions.Count)
            }
        }
        $document.Save()
        $tableCaptionsAdded = @($completedActions | Where-Object { $_.ObjectType -eq 'Table' -and $_.Action -eq 'Added' }).Count
        $continuationTablesMerged = @($completedActions | Where-Object { $_.ObjectType -eq 'Table' -and $_.Action -eq 'Merged' }).Count
        $figureCaptionsAdded = @($completedActions | Where-Object { $_.ObjectType -eq 'Figure' -and $_.Action -eq 'Added' }).Count
        $bodySectionsPageNumberingContinued = @($completedActions | Where-Object { $_.ObjectType -eq 'Section' -and $_.Action -eq 'PageNumberingContinued' }).Count
        return [pscustomobject]@{
            RevisionsAccepted = $revisionCount
            TableCaptionsAdded = $tableCaptionsAdded
            ContinuationTablesMerged = $continuationTablesMerged
            FigureCaptionsAdded = $figureCaptionsAdded
            BodySectionsPageNumberingContinued = $bodySectionsPageNumberingContinued
            Actions = @($completedActions)
        }
    } finally {
        try {
            if ($document) { $document.Close([ref]$noSave) }
        } finally {
            if ($word -and $null -ne $screenUpdating) {
                try {
                    $word.ScreenUpdating = $screenUpdating
                } catch {
                    Write-Verbose 'Could not restore Word screen updating before the application closed.'
                }
            }
            if ($word) { $word.Quit([ref]$noSave) }
            Clear-ComReference -ComObject $document
            Clear-ComReference -ComObject $word
            [GC]::Collect()
            [GC]::WaitForPendingFinalizers()
        }
    }
}

<#
    Reopens the package after XML cleanup and refreshes only the generated
    TOC and List-of-Tables/Figures fields. It intentionally does not update
    arbitrary document fields that may be external, locked, or template-owned.
#>
function Update-DocumentIndex {
    [CmdletBinding(SupportsShouldProcess)]
    param([string]$Path)
    $word = $null
    $document = $null
    $noSave = 0
    try {
        $word = New-Object -ComObject Word.Application
        $word.Visible = $false
        $word.DisplayAlerts = 0
        $word.AutomationSecurity = 3
        $document = $word.Documents.Open($Path, $false, $false, $false)
        if (-not $document -or $document.ReadOnly) {
            throw 'Word did not open the temporary copy for index refresh.'
        }
        if (-not $PSCmdlet.ShouldProcess($Path, 'Refresh TOC and List-of-Tables/Figures fields')) {
            return [pscustomobject]@{ ContentsUpdated = 0; ListsUpdated = 0 }
        }
        $contentsUpdated = 0
        foreach ($toc in $document.TablesOfContents) {
            $toc.Update()
            $contentsUpdated++
        }
        $listsUpdated = 0
        foreach ($list in $document.TablesOfFigures) {
            $list.Update()
            $listsUpdated++
        }
        $document.Repaginate()
        $document.Save()
        return [pscustomobject]@{
            ContentsUpdated = $contentsUpdated
            ListsUpdated = $listsUpdated
        }
    } finally {
        try {
            if ($document) { $document.Close([ref]$noSave) }
        } finally {
            if ($word) { $word.Quit([ref]$noSave) }
            Clear-ComReference -ComObject $document
            Clear-ComReference -ComObject $word
            [GC]::Collect()
            [GC]::WaitForPendingFinalizers()
        }
    }
}

<#
    Removes WordprocessingML comment anchors from a changed XML story part.
#>
function Clear-CommentAnchor($Document) {
    $removed = 0
    $namespaces = New-Object System.Xml.XmlNamespaceManager($Document.NameTable)
    $namespaces.AddNamespace('w', $WordprocessingNamespace)
    $anchors = @($Document.SelectNodes(
        '//w:commentRangeStart | //w:commentRangeEnd | //w:commentReference', $namespaces))
    foreach ($anchor in $anchors) {
        $run = $anchor.ParentNode
        [void]$run.RemoveChild($anchor)
        $removed++
        # A comment reference normally has its own otherwise-empty run.
        if ($run -and $run.LocalName -eq 'r' -and $run.ChildNodes.Count -eq 0) {
            [void]$run.ParentNode.RemoveChild($run)
        }
    }
    return $removed
}

<#
    Removes explicit Office comment and people relationship types from a .rels part.
#>
function Clear-CommentRelationship($Document) {
    $removed = 0
    foreach ($relationship in @($Document.SelectNodes('//*[local-name()="Relationship"]'))) {
        $type = $relationship.GetAttribute('Type')
        if ($type -match '/(comments|commentsExtended|commentsExtensible|commentsIds|person|people)$') {
            [void]$relationship.ParentNode.RemoveChild($relationship)
            $removed++
        }
    }
    return $removed
}

<#
    Removes Word's direct Cambria Math font override from generated live
    Table captions so Caption - Table controls List-of-Tables typography.
#>
function Clear-GeneratedCaptionFont($Document) {
    $removed = 0
    $namespaces = New-Object System.Xml.XmlNamespaceManager($Document.NameTable)
    $namespaces.AddNamespace('w', $WordprocessingNamespace)
    foreach ($paragraph in @($Document.SelectNodes(
        '//w:p[w:pPr/w:pStyle[@w:val="Caption-Table"]]', $namespaces))) {
        if ($paragraph.InnerText -notlike '*[caption needed]*') { continue }
        foreach ($font in @($paragraph.SelectNodes('.//w:rPr/w:rFonts', $namespaces))) {
            [void]$font.ParentNode.RemoveChild($font)
            $removed++
        }
    }
    return $removed
}

<#
    Coordinates input validation, selected actions, temporary-copy processing,
    reporting, and cleanup for one normalization run.
#>
function Invoke-NormalizationMain {
param(
    [string]$InputFile,
    [string]$OutputFile,
    [string]$ReportPath,
    [int[]]$Operations
)
if ($InputFile) {
    $source = Resolve-InputDocx $InputFile
    if (-not $source) {
        if (Test-Path -LiteralPath $InputFile -PathType Leaf) {
            throw 'The input file must have a .docx extension.'
        }
        throw "Input file not found: $InputFile"
    }
} else {
    do {
        $answer = Read-Host 'Input DOCX path (blank to cancel)'
        if ([string]::IsNullOrWhiteSpace($answer)) {
            Write-Information 'Cancelled.' -InformationAction Continue
            return
        }
        $source = Resolve-InputDocx $answer
        if (-not $source) { Write-Warning "Enter the path to an existing .docx file: $answer" }
    } until ($source)
}

if (-not $OutputFile) {
    $OutputFile = Read-Host 'New output DOCX path (blank to cancel)'
    if ([string]::IsNullOrWhiteSpace($OutputFile)) {
        Write-Information 'Cancelled.' -InformationAction Continue
        return
    }
}
$output = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath(
    $OutputFile.Trim().Trim('"', "'"))
if ([IO.Path]::GetExtension($output) -ine '.docx') {
    throw 'The output file must have a .docx extension.'
}
if (-not (Test-Path -LiteralPath (Split-Path -Parent $output) -PathType Container)) {
    throw "Output directory does not exist: $(Split-Path -Parent $output)"
}
if (Test-Path -LiteralPath $output) {
    throw "Output file already exists. Choose a new path: $output"
}
if ([IO.Path]::GetFullPath($source) -ieq [IO.Path]::GetFullPath($output)) {
    throw 'Choose a different output file so the source remains unchanged.'
}
if (-not $ReportPath) {
    $ReportPath = $output + '.normalization.json'
}
$report = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath(
    $ReportPath.Trim().Trim('"', "'"))
if (Test-Path -LiteralPath $report) {
    throw "Normalization report already exists. Choose a new path: $report"
}
if (-not (Test-Path -LiteralPath (Split-Path -Parent $report) -PathType Container)) {
    throw "Report directory does not exist: $(Split-Path -Parent $report)"
}
if ([IO.Path]::GetFullPath($output) -ieq [IO.Path]::GetFullPath($report)) {
    throw 'Choose a report path different from the output DOCX path.'
}
$script:SelectedNormalizationOperations = Resolve-NormalizationOperation -Selected $Operations
Write-Information "Selected normalization actions: $($script:SelectedNormalizationOperations -join ', ')" -InformationAction Continue

$temporary = Join-Path (Split-Path -Parent $output) ('.remove-comments-' + [guid]::NewGuid().ToString('N') + '.docx')
$script:NormalizationTiming = [pscustomobject]@{
    total = [Diagnostics.Stopwatch]::StartNew()
    phases = New-Object 'System.Collections.Generic.List[object]'
    substeps = New-Object 'System.Collections.Generic.List[object]'
    activePhase = $null
    activePhaseCode = ''
    activePhaseName = ''
    activeSubstep = $null
    activeSubstepCode = ''
    activeSubstepName = ''
    completed = $false
}
try {
    Write-NormalizationPhase -Number 1 -Status 'Validating input and preparing a disposable copy'
    Write-NormalizationSubstep -Code '1.1' -Name 'Copying the source and clearing its read-only attribute'
    [IO.File]::Copy($source, $temporary)
    [IO.File]::SetAttributes($temporary, [IO.FileAttributes]::Normal)
    if ((Test-NormalizationOperation -Operation 1) -or (Test-NormalizationOperation -Operation 2) -or
        (Test-NormalizationOperation -Operation 4) -or (Test-NormalizationOperation -Operation 5) -or
        (Test-NormalizationOperation -Operation 6) -or (Test-NormalizationOperation -Operation 7)) {
        $normalization = Invoke-WordNormalization -Path $temporary
    } else {
        Write-NormalizationPhase -Number 2 -Status 'Skipping Word actions by user selection'
        Write-NormalizationPhase -Number 3 -Status 'Skipping body-boundary detection by user selection'
        Write-NormalizationPhase -Number 4 -Status 'Skipping table captions by user selection'
        Write-NormalizationPhase -Number 5 -Status 'Skipping figure captions by user selection'
        $normalization = [pscustomobject]@{
            RevisionsAccepted = 0
            TableCaptionsAdded = 0
            ContinuationTablesMerged = 0
            FigureCaptionsAdded = 0
            BodySectionsPageNumberingContinued = 0
            Actions = @()
        }
    }

    $anchorsRemoved = 0
    $relationshipsRemoved = 0
    $captionFontOverridesRemoved = 0
    $indexRefresh = [pscustomobject]@{ ContentsUpdated = 0; ListsUpdated = 0 }
    if ((Test-NormalizationOperation -Operation 3) -or (Test-NormalizationOperation -Operation 4)) {
        Write-NormalizationPhase -Number 6 -Status 'Updating DOCX package metadata and generated caption formatting'
        Write-NormalizationSubstep -Code '6.1' -Name 'Opening the DOCX package'
        $archive = [IO.Compression.ZipFile]::Open($temporary, [IO.Compression.ZipArchiveMode]::Update)
        try {
            Write-NormalizationSubstep -Code '6.2' -Name 'Clearing comments and generated caption font overrides'
            foreach ($entry in @($archive.Entries)) {
                if ($entry.FullName -notmatch '\.(xml|rels)$') { continue }
                $xml = Read-XmlEntry $entry
                $removedAnchors = 0
                $removedRelationships = 0
                $removedFonts = 0
                if (Test-NormalizationOperation -Operation 3) {
                    $removedAnchors = Clear-CommentAnchor -Document $xml
                    $anchorsRemoved += $removedAnchors
                }
                if ((Test-NormalizationOperation -Operation 3) -and $entry.FullName -like '*.rels') {
                    $removedRelationships = Clear-CommentRelationship -Document $xml
                    $relationshipsRemoved += $removedRelationships
                }
                if (Test-NormalizationOperation -Operation 4) {
                    $removedFonts = Clear-GeneratedCaptionFont -Document $xml
                    $captionFontOverridesRemoved += $removedFonts
                }
                if ($removedAnchors -gt 0 -or $removedRelationships -gt 0 -or $removedFonts -gt 0) {
                    Save-XmlEntry $entry $xml
                }
            }

            if (Test-NormalizationOperation -Operation 3) {
                Write-NormalizationSubstep -Code '6.3' -Name 'Removing comment parts and updating content types'
                $commentParts = @($archive.Entries | Where-Object {
                    $_.FullName -match '(^|/)(comments[^/]*|people)\.xml$'
                })
                $partNames = @($commentParts | ForEach-Object { '/' + $_.FullName })
                $contentTypes = $archive.GetEntry('[Content_Types].xml')
                if ($contentTypes) {
                    $xml = Read-XmlEntry $contentTypes
                    foreach ($override in @($xml.SelectNodes('//*[local-name()="Override"]'))) {
                        if ($partNames -contains $override.GetAttribute('PartName')) {
                            [void]$override.ParentNode.RemoveChild($override)
                        }
                    }
                    Save-XmlEntry $contentTypes $xml
                }
                foreach ($part in $commentParts) {
                    $directory = (Split-Path -Parent $part.FullName) -replace '\\', '/'
                    $relationshipName = if ($directory) {
                        "$directory/_rels/$([IO.Path]::GetFileName($part.FullName)).rels"
                    } else {
                        "_rels/$([IO.Path]::GetFileName($part.FullName)).rels"
                    }
                    $relationshipPart = $archive.GetEntry($relationshipName)
                    if ($relationshipPart) { $relationshipPart.Delete() }
                }
                foreach ($part in $commentParts) { $part.Delete() }
            } else {
                Write-NormalizationSubstep -Code '6.3' -Name 'Keeping comments by user selection'
            }
        } finally {
            if ($archive) { $archive.Dispose() }
        }
    } else {
        Write-NormalizationPhase -Number 6 -Status 'Skipping comment removal by user selection'
    }
    if (Test-NormalizationOperation -Operation 8) {
        if (-not ((Test-NormalizationOperation -Operation 3) -or (Test-NormalizationOperation -Operation 4))) {
            Write-NormalizationPhase -Number 6 -Status 'Refreshing TOC and generated lists'
        }
        Write-NormalizationSubstep -Code '6.4' -Name 'Refreshing TOC and List-of-Tables/Figures fields'
        $indexRefresh = Update-DocumentIndex -Path $temporary
    }
    $cleanup = $null
    if (Test-NormalizationOperation -Operation 1) {
        $cleanup = Complete-NormalizationRevisions $temporary
        $normalization.RevisionsAccepted += $cleanup.individualAccepted
    }
    [IO.File]::Move($temporary, $output)
    Write-NormalizationPhase -Number 7 -Status 'Writing the normalization report'
    Write-NormalizationSubstep -Code '7.1' -Name 'Serializing the normalization report'
    $reportData = [pscustomobject]@{
        source = $source
        output = $output
        selectedOperations = @($script:SelectedNormalizationOperations)
        revisionCleanup = $cleanup
        revisionsAccepted = $normalization.RevisionsAccepted
        commentsRemoved = $anchorsRemoved
        commentRelationshipsRemoved = $relationshipsRemoved
        generatedCaptionFontOverridesRemoved = $captionFontOverridesRemoved
        tablesOfContentsUpdated = $indexRefresh.ContentsUpdated
        tablesOfFiguresUpdated = $indexRefresh.ListsUpdated
        tableCaptionsAdded = $normalization.TableCaptionsAdded
        continuationTablesMerged = $normalization.ContinuationTablesMerged
        figureCaptionsAdded = $normalization.FigureCaptionsAdded
        bodySectionsPageNumberingContinued = $normalization.BodySectionsPageNumberingContinued
        actions = @($normalization.Actions)
        phaseTimings = $script:NormalizationTiming.phases.ToArray()
        substepTimings = $script:NormalizationTiming.substeps.ToArray()
        totalDurationMs = [Math]::Round($script:NormalizationTiming.total.Elapsed.TotalMilliseconds, 3)
        slowestCaptionOperations = @($normalization.Actions |
            Where-Object { $_.DurationMs -ge 500 } |
            Sort-Object DurationMs -Descending |
            Select-Object -First 10)
    }
    $reportJson = $reportData | ConvertTo-Json -Depth 5
    [IO.File]::WriteAllText($report, $reportJson, (New-Object System.Text.UTF8Encoding($false)))
    Complete-NormalizationTiming
    $reportData.phaseTimings = $script:NormalizationTiming.phases.ToArray()
    $reportData.substepTimings = $script:NormalizationTiming.substeps.ToArray()
    $reportData.totalDurationMs = [Math]::Round($script:NormalizationTiming.total.Elapsed.TotalMilliseconds, 3)
    $reportJson = $reportData | ConvertTo-Json -Depth 5
    [IO.File]::WriteAllText($report, $reportJson, (New-Object System.Text.UTF8Encoding($false)))
    if (Test-NormalizationOperation -Operation 3) {
        Write-Information "Removed $anchorsRemoved comment anchor(s) and $relationshipsRemoved comment relationship(s)." -InformationAction Continue
    }
    if (Test-NormalizationOperation -Operation 1) {
        Write-Information "Accepted $($normalization.RevisionsAccepted) tracked revision(s)." -InformationAction Continue
    }
    if (Test-NormalizationOperation -Operation 2) {
        Write-Information 'Disabled Track Changes.' -InformationAction Continue
    }
    if (Test-NormalizationOperation -Operation 4) {
        Write-Information "Added $($normalization.TableCaptionsAdded) live table caption(s) and removed $captionFontOverridesRemoved direct caption font override(s)." -InformationAction Continue
    }
    if (Test-NormalizationOperation -Operation 6) {
        Write-Information "Merged $($normalization.ContinuationTablesMerged) continuation table pair(s)." -InformationAction Continue
    }
    if (Test-NormalizationOperation -Operation 7) {
        Write-Information "Changed $($normalization.BodySectionsPageNumberingContinued) later body section(s) to continue page numbering." -InformationAction Continue
    }
    if (Test-NormalizationOperation -Operation 8) {
        Write-Information "Refreshed $($indexRefresh.ContentsUpdated) table(s) of contents and $($indexRefresh.ListsUpdated) table(s) of figures." -InformationAction Continue
    }
    if (Test-NormalizationOperation -Operation 5) {
        Write-Information "Added $($normalization.FigureCaptionsAdded) live figure caption(s)." -InformationAction Continue
    }
    Write-Information "Created: $output" -InformationAction Continue
    Write-Information "Normalization report: $report" -InformationAction Continue
} finally {
    Complete-NormalizationTiming
    Write-Progress -Id 1 -Activity 'Normalizing Word document' -Completed
    if (Test-Path -LiteralPath $temporary) {
        [IO.File]::Delete($temporary)
    }
}
}

Invoke-NormalizationMain -InputFile $InputFile -OutputFile $OutputFile -ReportPath $ReportPath -Operations $Operations
