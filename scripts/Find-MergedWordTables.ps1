#requires -Version 5.1
<#
.SYNOPSIS
    Lists Word tables with merged cells, including their section and page.

.DESCRIPTION
    Opens a DOCX read-only in desktop Word, repaginates it, then checks every
    Word story (body, headers, footers, notes, and text boxes). A table is
    reported when its WordprocessingML contains a horizontal grid span or a
    vertical merge. The source document is never saved or changed.

    After reporting, the script can create a new copy and split vertical merges.
    It does not automatically split horizontal grid spans: Word's Cell.Split
    expands that table grid rather than reliably normalizing the span.

    Page numbers use Word's adjusted page numbering, so they respect section
    page-number restarts.

.EXAMPLE
    .\Find-MergedWordTables.ps1

.EXAMPLE
    .\Find-MergedWordTables.ps1 -InputFile C:\tmp\sip.docx
#>
[CmdletBinding()]
param(
    [string]$InputFile
)

$ErrorActionPreference = 'Stop'

function Resolve-InputDocx([string]$Value) {
    $path = $Value.Trim().Trim('"', "'")
    if (-not $path -or -not (Test-Path -LiteralPath $path -PathType Leaf)) {
        return $null
    }
    $resolved = (Resolve-Path -LiteralPath $path).ProviderPath
    if ([IO.Path]::GetExtension($resolved) -ine '.docx') {
        throw 'The input file must have a .docx extension.'
    }
    return $resolved
}

function Get-StoryName([int]$StoryType) {
    switch ($StoryType) {
        1 { 'Main document' }
        2 { 'Footnotes' }
        3 { 'Endnotes' }
        4 { 'Comments' }
        5 { 'Text frames' }
        6 { 'Even-page header' }
        7 { 'Primary header' }
        8 { 'Even-page footer' }
        9 { 'Primary footer' }
        10 { 'First-page header' }
        11 { 'First-page footer' }
        default { "Story $StoryType" }
    }
}

function Get-MergedCellLayout($Table) {
    $wordNamespace = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    $xml = New-Object System.Xml.XmlDocument
    $xml.LoadXml($Table.Range.WordOpenXML)
    $namespaces = New-Object System.Xml.XmlNamespaceManager($xml.NameTable)
    $namespaces.AddNamespace('w', $wordNamespace)
    $tableXml = $xml.SelectSingleNode('//w:tbl', $namespaces)
    if (-not $tableXml) { return @() }

    $activeVerticalMerges = @{}
    $merges = New-Object 'System.Collections.Generic.List[object]'
    $rowNumber = 0
    foreach ($row in $tableXml.SelectNodes('./w:tr', $namespaces)) {
        $rowNumber++
        $before = $row.SelectSingleNode('./w:trPr/w:gridBefore', $namespaces)
        $columnNumber = if ($before) { [int]$before.GetAttribute('val', $wordNamespace) + 1 } else { 1 }
        $cellNumber = 0
        foreach ($cell in $row.SelectNodes('./w:tc', $namespaces)) {
            $cellNumber++
            $properties = $cell.SelectSingleNode('./w:tcPr', $namespaces)
            $spanNode = if ($properties) { $properties.SelectSingleNode('./w:gridSpan', $namespaces) } else { $null }
            $columnSpan = if ($spanNode) { [int]$spanNode.GetAttribute('val', $wordNamespace) } else { 1 }
            $verticalMerge = if ($properties) { $properties.SelectSingleNode('./w:vMerge', $namespaces) } else { $null }
            $verticalValue = if ($verticalMerge) { $verticalMerge.GetAttribute('val', $wordNamespace) } else { '' }
            $key = "$columnNumber/$columnSpan"

            if ($verticalMerge -and $verticalValue -ne 'continue' -and $verticalValue -ne '') {
                $merge = [pscustomobject]@{
                    Row = $rowNumber
                    Cell = $cellNumber
                    Column = $columnNumber
                    Rows = 1
                    Columns = $columnSpan
                    Kind = if ($columnSpan -gt 1) { 'Vertical grid span' } else { 'Vertical merge' }
                }
                $activeVerticalMerges[$key] = $merge
                $merges.Add($merge)
            } elseif ($verticalMerge -and $activeVerticalMerges.ContainsKey($key)) {
                $activeVerticalMerges[$key].Rows++
            } elseif ($columnSpan -gt 1) {
                $merges.Add([pscustomobject]@{
                    Row = $rowNumber
                    Cell = $cellNumber
                    Column = $columnNumber
                    Rows = 1
                    Columns = $columnSpan
                    Kind = 'Horizontal grid span'
                })
            }
            $columnNumber += $columnSpan
        }
    }
    return @($merges | Where-Object { $_.Rows -gt 1 -or $_.Columns -gt 1 })
}

function Get-NewOutputDocx([string]$Source) {
    do {
        $answer = Read-Host 'New DOCX path for the copy with split cells (blank to cancel)'
        if ([string]::IsNullOrWhiteSpace($answer)) { return $null }
        $output = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath(
            $answer.Trim().Trim('"', "'"))
        if ([IO.Path]::GetExtension($output) -ine '.docx') {
            Write-Warning 'The output file must have a .docx extension.'
        } elseif (-not (Test-Path -LiteralPath (Split-Path -Parent $output) -PathType Container)) {
            Write-Warning "Output directory does not exist: $(Split-Path -Parent $output)"
        } elseif (Test-Path -LiteralPath $output) {
            Write-Warning "Output file already exists: $output"
        } elseif ([IO.Path]::GetFullPath($Source) -ieq [IO.Path]::GetFullPath($output)) {
            Write-Warning 'Choose a different output file so the source remains unchanged.'
        } else {
            return $output
        }
    } while ($true)
}

function Split-MergedCells([string]$Source, [string]$Output) {
    [IO.File]::Copy($Source, $Output)
    $word = $null
    $document = $null
    $noSave = 0
    try {
        $word = New-Object -ComObject Word.Application
        $word.Visible = $false
        $word.DisplayAlerts = 0
        $word.AutomationSecurity = 3
        $document = $word.Documents.Open($Output, $false, $false, $false)
        if (-not $document -or $document.ReadOnly) {
            throw 'Word did not open the output copy for editing.'
        }

        $split = 0
        foreach ($firstStory in $document.StoryRanges) {
            $story = $firstStory
            while ($story) {
                foreach ($table in @($story.Tables)) {
                    # Address Word's physical cell collection, not its grid coordinates.
                    # Work from the bottom-right so a split cannot shift a merge still
                    # to be processed.
                    $merges = @(Get-MergedCellLayout $table |
                        Where-Object { $_.Kind -eq 'Vertical merge' } |
                        Sort-Object @{ Expression = 'Row'; Descending = $true },
                                    @{ Expression = 'Cell'; Descending = $true })
                    foreach ($merge in $merges) {
                        $cell = $table.Cell($merge.Row, $merge.Cell)
                        $cell.Split($merge.Rows, $merge.Columns)
                        $split++
                    }
                }
                $story = $story.NextStoryRange
            }
        }
        $document.Save()
        $remaining = 0
        foreach ($firstStory in $document.StoryRanges) {
            $story = $firstStory
            while ($story) {
                foreach ($table in $story.Tables) {
                    $remaining += @(Get-MergedCellLayout $table).Count
                }
                $story = $story.NextStoryRange
            }
        }
        return [pscustomobject]@{ Split = $split; Remaining = $remaining }
    } finally {
        try {
            if ($document) { $document.Close([ref]$noSave) }
        } finally {
            if ($word) { $word.Quit([ref]$noSave) }
        }
    }
}

if ($InputFile) {
    $source = Resolve-InputDocx $InputFile
    if (-not $source) { throw "Input file not found: $InputFile" }
} else {
    do {
        $answer = Read-Host 'Word document path (blank to cancel)'
        if ([string]::IsNullOrWhiteSpace($answer)) { Write-Host 'Cancelled.'; return }
        $source = Resolve-InputDocx $answer
        if (-not $source) { Write-Warning "File not found: $answer" }
    } until ($source)
}

$word = $null
$document = $null
$noSave = 0
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $word.AutomationSecurity = 3
    $document = $word.Documents.Open($source, $false, $true, $false)
    if (-not $document -or -not $document.ReadOnly) {
        throw 'Word did not open the document read-only.'
    }

    $document.Repaginate()
    $results = New-Object 'System.Collections.Generic.List[object]'
    $tableNumber = 0
    foreach ($firstStory in $document.StoryRanges) {
        $story = $firstStory
        while ($story) {
            foreach ($table in $story.Tables) {
                $tableNumber++
                $merges = @(Get-MergedCellLayout $table)
                if ($merges.Count -eq 0) { continue }
                $range = $table.Range
                $results.Add([pscustomobject]@{
                    Table = $tableNumber
                    Story = Get-StoryName $story.StoryType
                    Section = $range.Information(2) # wdActiveEndSectionNumber
                    Page = $range.Information(1)    # wdActiveEndAdjustedPageNumber
                    MergedCells = $merges.Count
                    GridSpans = @($merges | Where-Object { $_.Kind -ne 'Vertical merge' }).Count
                    Rows = $table.Rows.Count
                    Columns = $table.Columns.Count
                })
            }
            $story = $story.NextStoryRange
        }
    }

    if ($results.Count -eq 0) {
        Write-Host 'No tables with merged cells were found.'
    } else {
        $results | Format-Table -AutoSize
        Write-Host "Found $($results.Count) table(s) with merged cells."
        $gridSpanCount = ($results | Measure-Object -Property GridSpans -Sum).Sum
        if ($gridSpanCount -gt 0) {
            Write-Warning "$gridSpanCount horizontal grid span(s) need manual table reconstruction. Automatic splitting is disabled to avoid adding columns."
        } else {
            $answer = Read-Host 'Create a new copy with the vertical merges split? (y/N)'
            if ($answer -match '^(?i)y(?:es)?$') {
                $output = Get-NewOutputDocx $source
                if ($output) {
                    $result = Split-MergedCells $source $output
                    if ($result.Remaining -eq 0) {
                        Write-Host "Split $($result.Split) merged cell area(s). Created: $output"
                    } else {
                        Write-Warning "Split $($result.Split) area(s), but $($result.Remaining) merge(s) remain. Review the copy before using it: $output"
                    }
                } else {
                    Write-Host 'No output document created.'
                }
            }
        }
    }
} finally {
    try {
        if ($document) { $document.Close([ref]$noSave) }
    } finally {
        if ($word) { $word.Quit([ref]$noSave) }
    }
}
