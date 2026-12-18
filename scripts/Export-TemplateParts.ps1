<#
.SYNOPSIS
    Extracts cleaned XML parts of a Word template for analysis.
.DESCRIPTION
    Prompts for the template when -Path is not given. Enter a full path, a
    relative path, or just the filename if the file is in the current directory.
    The extension may be omitted. The template is opened read-only.

    Extracts the document body, headers, footers, settings, styles, numbering,
    notes, theme, charts, and relationships, keeping Word's folder structure.

    Removed:
      - comments, replies, and reviewer lists
      - tracked changes (treated as accepted), with their authors and dates
      - document properties and custom XML
      - editing permissions, document variables, mail-merge settings, and
        protection password hashes
      - external link targets, and user paths and email addresses in attributes
        and field codes
      - known author and reviewer names found in the remaining text

    NOT REMOVED: ordinary document text. Names that are typed in the document
    but never used as an author or reviewer, such as on an approval page, remain.
    Handle the output exactly like the original document.

    Every part is listed in parts-list.csv. Images are extracted only with
    -IncludeImages and are not cleaned. Embedded files are never extracted.

    Output goes to private/template-parts/<template name>/ under the current
    directory unless -OutputDirectory is given. Nothing is written if any target
    file already exists, unless -Force is used.

    Works in Windows PowerShell 5.1 and PowerShell 7+.
.EXAMPLE
    ./Export-TemplateParts.ps1
.EXAMPLE
    ./Export-TemplateParts.ps1 -Path Template.docx -Force
#>
[CmdletBinding()]
param(
    [string]$Path,
    [string]$OutputDirectory,
    [switch]$IncludeImages,
    [switch]$Force
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
$AllowedParts = '^(\[Content_Types\]\.xml|_rels/\.rels|word/(glossary/)?(_rels/[^/]+\.rels|(document|styles|stylesWithEffects|numbering|settings|webSettings|fontTable|footnotes|endnotes|header\d*|footer\d*)\.xml)|word/(theme|charts|diagrams)/(_rels/)?[^/]+\.(xml|rels))$'

function Resolve-TemplatePath([string]$Value) {
    # Remove the quotes added by Explorer's "Copy as path".
    $clean = $Value.Trim().Trim('"', "'")
    if (-not $clean) { return $null }
    foreach ($candidate in $clean, "$clean.docx", "$clean.dotx") {
        if (Test-Path -LiteralPath $candidate -PathType Leaf) {
            return (Resolve-Path -LiteralPath $candidate).ProviderPath
        }
    }
    return $null
}

function Read-XmlPart($Entry) {
    $settings = New-Object System.Xml.XmlReaderSettings
    $settings.DtdProcessing = [System.Xml.DtdProcessing]::Prohibit
    $settings.XmlResolver = $null
    $doc = New-Object System.Xml.XmlDocument
    $doc.PreserveWhitespace = $true
    $doc.XmlResolver = $null
    $stream = $Entry.Open()
    try {
        $reader = [System.Xml.XmlReader]::Create($stream, $settings)
        $doc.Load($reader)
    } catch {
        throw "Cannot read part '$($Entry.FullName)': $($_.Exception.Message)"
    } finally { $stream.Dispose() }
    return , $doc
}

function Find-Nodes($Node, [string]$XPath) {
    $owner = if ($Node -is [System.Xml.XmlDocument]) { $Node } else { $Node.OwnerDocument }
    $ns = New-Object System.Xml.XmlNamespaceManager($owner.NameTable)
    $ns.AddNamespace('w', $W)
    foreach ($found in @($Node.SelectNodes($XPath, $ns))) { $found }
}

function Remove-Node($Node) {
    if ($Node.ParentNode) { [void]$Node.ParentNode.RemoveChild($Node) }
}

function Expand-Node($Node) {
    # Replace an element with its children.
    $parent = $Node.ParentNode
    if (-not $parent) { return }
    while ($Node.FirstChild) { [void]$parent.InsertBefore($Node.FirstChild, $Node) }
    [void]$parent.RemoveChild($Node)
}

function Get-NextElement($Node) {
    $next = $Node.NextSibling
    while ($next -and $next.NodeType -ne [System.Xml.XmlNodeType]::Element) { $next = $next.NextSibling }
    return $next
}

function Clear-TrackedChanges($Doc) {
    # Deleted rows and cells.
    foreach ($row in Find-Nodes $Doc '//w:tr[w:trPr/w:del]') { Remove-Node $row }
    foreach ($cell in Find-Nodes $Doc '//w:tc[w:tcPr/w:cellDel]') { Remove-Node $cell }
    foreach ($row in Find-Nodes $Doc '//w:tr[not(.//w:tc)]') { Remove-Node $row }
    foreach ($table in Find-Nodes $Doc '//w:tbl[not(.//w:tr)]') { Remove-Node $table }

    # Deleted content, except paragraph-mark flags, which are handled next.
    foreach ($node in Find-Nodes $Doc '//*[self::w:del or self::w:moveFrom][not(parent::w:rPr/parent::w:pPr)]') {
        Remove-Node $node
    }

    # Formatting history and range markers. Removed first, so they do not separate paragraphs
    # that need joining.
    $markers = 'rPrChange', 'pPrChange', 'sectPrChange', 'tblPrChange', 'tblPrExChange', 'tblGridChange',
        'trPrChange', 'tcPrChange', 'numberingChange', 'cellIns', 'cellMerge',
        'moveFromRangeStart', 'moveFromRangeEnd', 'moveToRangeStart', 'moveToRangeEnd',
        'customXmlInsRangeStart', 'customXmlInsRangeEnd', 'customXmlDelRangeStart', 'customXmlDelRangeEnd',
        'customXmlMoveFromRangeStart', 'customXmlMoveFromRangeEnd',
        'customXmlMoveToRangeStart', 'customXmlMoveToRangeEnd'
    foreach ($name in $markers) {
        foreach ($node in Find-Nodes $Doc "//w:$name") { Remove-Node $node }
    }

    # A deleted paragraph mark joins the paragraph to the next one.
    foreach ($para in Find-Nodes $Doc '//w:p[w:pPr/w:rPr/w:del or w:pPr/w:rPr/w:moveFrom]') {
        $next = Get-NextElement $para
        $hasSection = @(Find-Nodes $para 'w:pPr/w:sectPr').Count -gt 0
        if (-not $hasSection -and $next -and $next.LocalName -eq 'p' -and $next.NamespaceURI -eq $W) {
            $nextProps = @(Find-Nodes $next 'w:pPr')
            $anchor = if ($nextProps.Count) { $nextProps[0] } else { $null }
            foreach ($child in @($para.ChildNodes)) {
                if ($child.LocalName -eq 'pPr') { continue }
                if ($anchor) { [void]$next.InsertAfter($child, $anchor) } else { [void]$next.PrependChild($child) }
                $anchor = $child
            }
            Remove-Node $para
        }
    }
    foreach ($flag in Find-Nodes $Doc '//w:pPr/w:rPr/*[self::w:del or self::w:moveFrom]') { Remove-Node $flag }

    # Inserted content is kept; the markup around it is not.
    foreach ($node in Find-Nodes $Doc '//*[self::w:ins or self::w:moveTo]') { Expand-Node $node }
}

function Clear-Metadata($Doc) {
    # Comment anchors, including the run that holds only the reference mark.
    foreach ($node in Find-Nodes $Doc '//w:commentRangeStart | //w:commentRangeEnd') { Remove-Node $node }
    foreach ($ref in Find-Nodes $Doc '//w:commentReference') {
        $run = $ref.ParentNode
        Remove-Node $ref
        if ($run -and $run.LocalName -eq 'r' -and @(Find-Nodes $run '*[not(self::w:rPr)]').Count -eq 0) { Remove-Node $run }
    }
    # Editing permissions can name individual users.
    foreach ($node in Find-Nodes $Doc '//w:permStart | //w:permEnd | /w:settings/w:docVars | /w:settings/w:mailMerge') {
        Remove-Node $node
    }
    foreach ($attr in Find-Nodes $Doc '//@w:author | //@w:initials | //@w:date | //w:documentProtection/@*[local-name()="hash" or local-name()="salt" or local-name()="hashValue" or local-name()="saltValue"] | //w:writeProtection/@*') {
        if ($attr.OwnerElement) { [void]$attr.OwnerElement.RemoveAttributeNode($attr) }
    }
}

function Clear-ExternalTargets($Doc) {
    foreach ($rel in Find-Nodes $Doc '//*[local-name()="Relationship"][@TargetMode="External"]') {
        $scheme = 'file'
        if ($rel.GetAttribute('Target') -match '^(https?|mailto):') { $scheme = $Matches[1].ToLowerInvariant() }
        $rel.SetAttribute('Target', "${scheme}:removed")
    }
}

function Hide-PersonalText($Doc, [string[]]$Names) {
    $count = 0
    $personal = '(?i)([a-z]:|file:/*[a-z]:|\\\\[^\\/\s"]+)[\\/][^"<>|]*|[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}'
    foreach ($node in Find-Nodes $Doc '//@*[namespace-uri()!="http://www.w3.org/2000/xmlns/"] | //w:instrText/text() | //@w:instr') {
        $new = [regex]::Replace($node.Value, $personal, 'REMOVED')
        if ($new -ne $node.Value) { $node.Value = $new; $count++ }
    }
    foreach ($node in Find-Nodes $Doc '//text() | //@*[namespace-uri()!="http://www.w3.org/2000/xmlns/"]') {
        $new = $node.Value
        foreach ($name in $Names) {
            $new = [regex]::Replace($new, '(?<!\w)' + [regex]::Escape($name) + '(?!\w)', '[NAME REMOVED]', 'IgnoreCase')
        }
        if ($new -ne $node.Value) { $node.Value = $new; $count++ }
    }
    return $count
}

function Get-KnownNames($Entries) {
    $found = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    foreach ($entry in $Entries) {
        $partName = $entry.FullName.Replace('\', '/')
        if ($partName -notmatch '^(word/.*|docProps/(core|app))\.xml$') { continue }
        $doc = Read-XmlPart $entry
        $xpath = '//@*[local-name()="author"]'
        if ($partName -like 'docProps/*') {
            $xpath = '//*[local-name()="creator" or local-name()="lastModifiedBy" or local-name()="Manager"]'
        }
        foreach ($node in Find-Nodes $doc $xpath) {
            $value = if ($node -is [System.Xml.XmlAttribute]) { $node.Value } else { $node.InnerText }
            foreach ($name in $value -split ';') {
                $name = $name.Trim()
                if ($name.Length -lt 4) { continue }
                [void]$found.Add($name)
                # Also match "First Last" for "Last, First (extra)", and the reverse.
                $plain = ($name -replace '\s*[\(\[].*$', '').Trim()
                if ($plain -match '^([^,]+),\s*(.+)$') { [void]$found.Add("$($Matches[2]) $($Matches[1])"); [void]$found.Add($plain) }
                elseif ($plain -match '^(\S+)\s+(\S+)$') { [void]$found.Add("$($Matches[2]), $($Matches[1])"); [void]$found.Add($plain) }
            }
        }
    }
    return @($found | Sort-Object Length -Descending)
}

if ($Path) {
    $source = Resolve-TemplatePath $Path
    if (-not $source) { throw "File not found: $Path" }
} else {
    Write-Host "Current directory: $($PWD.ProviderPath)"
    do {
        $answer = Read-Host 'Template path or filename (blank to cancel)'
        if ([string]::IsNullOrWhiteSpace($answer)) { Write-Host 'Cancelled.'; return }
        $source = Resolve-TemplatePath $answer
        if (-not $source) { Write-Warning "File not found: $answer" }
    } until ($source)
}

if (-not $OutputDirectory) {
    $name = [IO.Path]::GetFileNameWithoutExtension($source)
    $OutputDirectory = Join-Path (Join-Path (Join-Path $PWD.ProviderPath 'private') 'template-parts') $name
}
$OutputDirectory = [IO.Path]::GetFullPath(
    $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputDirectory))
$root = $OutputDirectory.TrimEnd([IO.Path]::DirectorySeparatorChar) + [IO.Path]::DirectorySeparatorChar

try {
    $zip = [IO.Compression.ZipFile]::OpenRead($source)
} catch {
    throw "Cannot read '$source' as a DOCX package. It may be open in Word, encrypted, rights-protected, or not a .docx file. $($_.Exception.Message)"
}

try {
    if (-not $zip.GetEntry('word/document.xml')) {
        throw "'$source' has no word/document.xml, so it is not a standard Word document."
    }

    $parts = foreach ($entry in $zip.Entries) {
        $partName = $entry.FullName.Replace('\', '/')
        if ($partName.EndsWith('/')) { continue }
        $target = [IO.Path]::GetFullPath((Join-Path $OutputDirectory $partName))
        if (-not $target.StartsWith($root, [StringComparison]::OrdinalIgnoreCase)) {
            throw "Unsafe part name in '$source': $partName"
        }
        $status = 'Not extracted'
        if ($partName -match $AllowedParts) { $status = 'Cleaned' }
        elseif ($IncludeImages -and $partName -match '^word/media/[^/]+$') { $status = 'Copied, not cleaned' }
        [pscustomobject]@{ Entry = $entry; Part = $partName; Bytes = $entry.Length; Target = $target; Status = $status; Doc = $null }
    }
    $selected = @($parts | Where-Object { $_.Status -ne 'Not extracted' })
    $listPath = Join-Path $OutputDirectory 'parts-list.csv'

    if (-not $Force) {
        $existing = @(@($selected | ForEach-Object { $_.Target }) + $listPath |
            Where-Object { Test-Path -LiteralPath $_ })
        if ($existing.Count -gt 0) {
            throw "$($existing.Count) output file(s) already exist in '$OutputDirectory'. Nothing was written. Use -Force to replace them."
        }
    }

    # Clean and check everything in memory before writing anything.
    $knownNames = @(Get-KnownNames $zip.Entries)
    $hidden = 0
    $splitNames = @()
    foreach ($item in $selected | Where-Object { $_.Status -eq 'Cleaned' }) {
        $doc = Read-XmlPart $item.Entry
        Clear-TrackedChanges $doc
        Clear-Metadata $doc
        Clear-ExternalTargets $doc
        $hidden += Hide-PersonalText $doc $knownNames

        $left = @(Find-Nodes $doc '//w:ins | //w:del | //w:moveFrom | //w:moveTo | //w:delText | //w:commentReference | //@w:author').Count
        if ($left -gt 0) { throw "Cleaning failed for $($item.Part): $left item(s) remain. Nothing was written." }
        # A name split across differently formatted text is not caught above.
        foreach ($para in Find-Nodes $doc '//w:p') {
            $text = (@(Find-Nodes $para './/w:t') | ForEach-Object { $_.InnerText }) -join ''
            foreach ($name in $knownNames) {
                if ($text.IndexOf($name, [StringComparison]::OrdinalIgnoreCase) -ge 0) { $splitNames += $item.Part; break }
            }
        }
        $item.Doc = $doc
    }

    [IO.Directory]::CreateDirectory($OutputDirectory) | Out-Null
    foreach ($item in $selected) {
        [IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($item.Target)) | Out-Null
        if ($item.Doc) {
            $writerSettings = New-Object System.Xml.XmlWriterSettings
            $writerSettings.Encoding = New-Object System.Text.UTF8Encoding($false)
            $writer = [System.Xml.XmlWriter]::Create($item.Target, $writerSettings)
            try { $item.Doc.Save($writer) } finally { $writer.Dispose() }
        } else {
            [IO.Compression.ZipFileExtensions]::ExtractToFile($item.Entry, $item.Target, $true)
        }
    }
    $parts | Sort-Object Part | Select-Object Part, Bytes, Status |
        Export-Csv -LiteralPath $listPath -NoTypeInformation -Encoding UTF8
} finally {
    $zip.Dispose()
}

$names = @($parts | ForEach-Object { $_.Part })
Write-Host "Extracted $($selected.Count) of $(@($parts).Count) parts to: $OutputDirectory"
Write-Host "  Headers: $(@($names -match '^word/header\d*\.xml$').Count)  Footers: $(@($names -match '^word/footer\d*\.xml$').Count)"
Write-Host "  Removed comments, tracked changes, and properties. Hid $hidden name, path, or email value(s)."
Write-Host '  Parts left out are marked "Not extracted" in parts-list.csv.'
foreach ($expected in 'word/styles.xml', 'word/numbering.xml', 'word/settings.xml', 'word/_rels/document.xml.rels') {
    if ($names -notcontains $expected) { Write-Warning "Not in this template: $expected" }
}
if ($splitNames.Count -gt 0) {
    Write-Warning "A known author or reviewer name is still in the text of: $(($splitNames | Sort-Object -Unique) -join ', '). Check these files."
}
if ($IncludeImages) { Write-Warning 'Images were copied without cleaning and may contain metadata.' }
Write-Warning 'The document text is still included. Other typed names may remain. Handle the output like the original document.'
