# Runs inside Test-RevisionIsolation with the same disposable sample builder.
function New-ReferenceCase($Name,$Content,$Blocks=@()) {
    $path=Join-Path $dir "$Name.docx"
    New-SampleDoc $path $Content -OnlyContent
    $findings=@(foreach ($number in $Blocks) { @{code='DOCX006';block=$number} })
    Get-ReferenceReview $path $findings
}
$start='<w:bookmarkStart w:id="7" w:name="_TocPrivate1"/>'
$end='<w:bookmarkEnd w:id="7"/>'
$label='<w:r><w:t>Secret label</w:t></w:r>'
$dest="<w:p>$start$label$end</w:p>"
$entry='<w:p><w:fldSimple w:instr=" PAGEREF _TocPrivate1 \h "><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>'
$renamed='<w:p>'+$refB.Replace(' RE',' PAGE').Replace('F target','REF &quot;_TocPrivate2&quot; \h').Replace('>8<','>1<')+'</w:p>'
$base=New-ReferenceCase baseRef ($entry+$dest)
$updated=$dest.Replace('Private1','Private2')
$equal=New-ReferenceCase updatedRef ($renamed+$updated)
$match=Compare-PageTargets $base $equal
if ($match.RenamedSame -ne 1 -or $match.Generated -ne 1) {throw 'Generated target rename'}
foreach ($case in @(
    @{Name='shifted'; Body=$renamed+'<w:p/>'+$updated; Key='Different'}
    @{Name='offset'; Body=$renamed+"<w:p>$label"+$start.Replace('Private1','Private2')+'</w:p>'; Key='Unresolved'}
    @{Name='missing'; Body=$renamed; Key='Missing'}
    @{Name='ambiguous'; Body=$renamed+$updated+$updated; Key='Unresolved'}
    @{Name='changed'; Body=$renamed+$updated.Replace('Secret','Other'); Key='Different'}
    @{Name='removed'; Body=$updated; Key='Unpaired'}
)) {
    $other=New-ReferenceCase $case.Name $case.Body
    if ((Compare-PageTargets $base $other)[$case.Key] -ne 1) {throw "Target evidence $($case.Name)"}
}
$innerRef=$refA.Replace('target','_TocPrivate1')
$object=New-TableXml (New-RowXml 'outer' 0 ($nested+"<w:p>$start$label$end$innerRef</w:p>"))
$blocked=New-ReferenceCase blocked ($entry+$object) @(2,2)
$cross=New-ReferenceCase crossing ("<w:p>$start</w:p>"+$object.Replace($start,'')) @(2)
if ($blocked.Stats.Blocks -ne 1 -or $blocked.Stats.Findings -ne 2 -or $blocked.Stats.Internal -ne 1 -or
    $blocked.Stats.Inbound -ne 1 -or $blocked.Stats.Local -ne 1 -or $blocked.Stats.Nested -ne 1 -or
    $blocked.Stats.FieldREF -ne 1 -or $cross.Stats.Crossing -ne 1) {throw 'Protected block ranges'}
$summary=Format-ReferenceReview $blocked $cross | Out-String
if ($summary -match 'Secret|_TocPrivate|\.docx|[a-f0-9]{64}' -or $summary -notmatch 'DOCX006') {throw 'Reference report privacy'}

$wrapped=New-ReferenceCase wrapped ("<w:p>$start</w:p>"+(New-TableXml $one)+"<w:p>$end</w:p>") @(2)
if ($wrapped.Stats.Enclosing -ne 1) {throw 'Enclosing bookmark missed'}
$before=New-ReferenceCase before ("<w:p>$start$label$end</w:p>"+$object.Replace($start,'').Replace($end,'')) @(2)
if ($before.Stats.Outbound -ne 1) {throw 'Outbound link missed'}
$moved=New-ReferenceCase moved ($renamed+"<w:p>$label"+$start.Replace('Private1','Private2')+"$end</w:p>")
if ((Compare-PageTargets $base $moved).Different -ne 1) {throw 'Different offset with identical paragraph text'}
$span=New-ReferenceCase span ("<w:p>$start</w:p>"+$object.Replace($start,'').Replace($end,'')+"<w:p>$end</w:p>") @(2)
if ($span.Stats.BoundaryBlocks -ne 1 -or $blocked.Stats.ContainedBlocks -ne 1 -or $blocked.Stats.LinkedBlocks -ne 1) {
    throw 'Bookmark boundary or reference block grouping'
}
$sourceSet=[Text.StringBuilder]::new()
foreach ($n in 1..531) {
    [void]$sourceSet.Append(($entry+$dest).Replace('Private1',"Private$n").Replace('id="7"', "id=`"$n`""))
}
$setA=New-ReferenceCase tocBefore $sourceSet.ToString()
$setB=New-ReferenceCase tocAfter ($sourceSet.ToString().Replace('_TocPrivate','_TocRenamed'))
$totals=Compare-PageTargets $setA $setB
if ($totals.RenamedSame -ne 531 -or $totals.Generated -ne 531) {throw 'Large renamed bookmark set'}
'PASS reference and protected range evidence'
if (!$IsWindows) {return}
$review=& "$PSScriptRoot/Invoke-PreparationReview.ps1" -Original "$dir/blocked.docx" -Prepared "$dir/crossing.docx" -Quiet
$realReport=Get-Content "$review/Original/issues.json" -Raw|ConvertFrom-Json
$actual=Get-ReferenceReview "$dir/blocked.docx" $realReport.findings
if ($actual.Stats.Findings -lt 1 -or $actual.Stats.Internal -ne 1 -or $actual.Stats.FieldREF -ne 1) {throw 'Real lint block correlation failed'}
