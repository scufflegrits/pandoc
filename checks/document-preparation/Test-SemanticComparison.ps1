#requires -Version 7.4
# Called in Test-RevisionIsolation with disposable synthetic Word fixtures.
$captionA='<w:p><w:r><w:t>Table 2‑1. (U) Pump </w:t></w:r><w:del><w:r><w:delText>old</w:delText></w:r></w:del><w:ins><w:r><w:t>setup</w:t></w:r></w:ins></w:p>'
$captionB='<w:p><w:r><w:t>Table 4-3  (X) Pump setup.</w:t></w:r></w:p><w:p/>'
$refA='<w:fldSimple w:instr=" REF target "><w:r><w:t>1</w:t></w:r></w:fldSimple>'
$refB='<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> RE</w:instrText></w:r><w:r><w:instrText>F target </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>8</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'
$revision='<w:p><w:pPr><w:pPrChange w:id="712" w:author="secret"><w:pPr/></w:pPrChange></w:pPr><w:r><w:t>Private</w:t></w:r></w:p>'
$sample=(New-TableXml (New-RowXml 'install')).Replace('</w:p>','FIELD</w:p>')
function New-Case($name,$content) {
    $path="$dir/$name.docx"
    New-SampleDoc $path $content -OnlyContent
    Get-TableSnapshot $path
}
$x=New-Case x ($revision+$captionA+$sample.Replace('FIELD',$refA))
$y=New-Case y ($revision+$captionB+$sample.Replace('FIELD',$refB))
$report=Compare-SemanticTables $x $y
if ($report.FieldResults -ne 1 -or $report.MarkChanges -ne 1 -or $report.Renumbered -ne 1 -or
    $report.Punctuation -ne 1 -or $report.WordingChanges) {throw 'Field refresh or caption classification'}
$z=New-Case z ($captionB.Replace('setup','shutdown')+$sample.Replace('FIELD',$refB))
if ((Compare-SemanticTables $x $z).WordingChanges -ne 1) {throw 'Changed wording'}
$other=New-Case other ($captionA+$sample.Replace('FIELD',$refA.Replace('target','different')))
if ((Compare-SemanticTables $x $other).FieldResults -or !(Compare-SemanticTables $x $other).CellChanges) {throw 'Changed field target hidden'}
$placeholder=New-Case placeholder ($captionA.Replace('Pump ','[caption needed]')+(New-TableXml $one))
if (!(Compare-SemanticTables $accepted $placeholder).Placeholders) {throw 'Placeholder'}
$joined=Compare-SemanticTables $accepted $prepared
if ($joined.JoinBoundaries -ne 1 -or $joined.NetTableDrop -ne 1) {throw 'Join reconciliation'}
if ((Compare-SemanticTables $duplicate $accepted).Ambiguous -lt 2) {throw 'Duplicate ambiguity'}
$evidence=Get-ResidualEvidence $x $y $z | Out-String
if ($evidence -notmatch 'pPrChange' -or $evidence -notmatch 'Original signature: present' -or
    $evidence -notmatch 'Prepared signature: absent' -or $evidence -match 'secret|Private') {throw 'Residual evidence'}
$cellEdit=New-Case cellEdit ($captionA+$sample.Replace('FIELD',$refA).Replace('install','remove'))
$changed=Compare-SemanticTables $x $cellEdit
if ($changed.ChangedCells -ne 1 -or $changed.FieldResults) {throw 'Changed cell count'}
if ($report.RefreshedCells -ne 1) {throw 'Field-only cell count'}
'PASS semantic tables, captions, joins and revision evidence'
$note=@{source=$b;output=$c;continuationTablesMerged=2;tableCaptionsAdded=0;figureCaptionsAdded=0
    actions=@(@{ObjectType='Table';Action='Merged';Page=5;Section=2},@{ObjectType='Table';Action='Merged';Page=5;Section=2})}
$note|ConvertTo-Json -Depth 4|Set-Content "$c.normalization.json"
$summary=Get-JoinEvidence $b $c $joined |Out-String
if ($summary -notmatch 'Beyond row matches: 1' -or $summary -notmatch 'Repeated locations: 1') {throw 'Reported join discrepancy'}
Remove-Item -LiteralPath "$c.normalization.json"
$h1='<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>One</w:t></w:r></w:p>'
$h2=$h1.Replace('One','Two')
$twins=New-Case twins ($h1+$captionA+(New-TableXml $one)+$h2+$captionA+(New-TableXml $one))
$flipped=New-Case flipped ($h2+$captionB+(New-TableXml $one)+$h1+$captionA+(New-TableXml $one))
$matched=Compare-SemanticTables $twins $flipped
if ($matched.PairedTables -ne 2 -or $matched.Ambiguous -or $matched.MarkChanges -ne 1) {throw 'Heading did not resolve repeated captions'}
if ($joined.Unpaired -ne 0 -or $joined.JoinedSources -ne 2) {throw 'Joined tables counted as unresolved'}
$renumbered=New-Case revised ($revision.Replace('712','714')+$captionB+$sample.Replace('FIELD',$refB))
$evidence=Get-ResidualEvidence $x $y $renumbered | Out-String
if ($evidence -notmatch 'Prepared signature: context match' -or $evidence -notmatch 'body/p\[1\]/pPr\[1\]/pPrChange\[1\]') {throw 'Revision ID changed'}
# The same row text with different field targets and newly generated captions.
$oldRows = $newRows = ''
foreach ($i in 1..56) {
    $row = $sample.Replace('install',"instruction $i")
    $oldRows += '<w:p/>'+$row.Replace('FIELD',$refA)
    $newRows += "<w:p><w:r><w:t>Table 1-$i  [caption needed]</w:t></w:r></w:p>"+$row.Replace('FIELD',$refA.Replace('target','updated'))
}
$loss=Compare-SemanticTables (New-Case oldRows $oldRows) (New-Case newRows $newRows)
if ($loss.ExactRecovered -ne 56 -or $loss.CaptionsAdded -ne 56 -or $loss.CellChanges -ne 56 -or
    $loss.Unpaired -or $loss.Placeholders -ne 56) {throw 'Exact text evidence lost for generated captions'}
$unknown=Compare-SemanticTables $duplicate $accepted
if ($unknown.Unpaired -ne ($unknown.Ambiguous+$unknown.NoText+$unknown.NoMatch+$unknown.Conflicting)) {
    throw 'Unpaired source classification'
}
if ($loss.FieldCode -ne 56 -or $loss.PlaceholderNew -ne 56) {throw 'Field target and placeholder evidence'}
$ph='<w:p><w:r><w:t>Table 1-2. [caption needed]</w:t></w:r></w:p>'
$old=New-Case oldTitle ($captionB+(New-TableXml $one))
$new=New-Case newTitle ($ph+(New-TableXml ($one.Replace('<w:p/>','<w:p/><w:p/>'))))
$delta=Compare-SemanticTables $old $new
if ($delta.Paragraphs -ne 1 -or $delta.PlaceholderReplaced -ne 1 -or $delta.WordingChanges -ne 1) {throw 'Paragraph or caption replacement'}
$missing=Compare-SemanticTables $old (New-Case otherTitle ($ph+(New-TableXml $two)))
if ($missing.SourceOrdinal -ne 1 -or $missing.TargetOrdinal -ne 1 -or $missing.PlaceholderOther -ne 1) {throw 'Unmatched location'}
$both=New-Case bothTitles ($captionB+$ph+(New-TableXml $one))
if ((Compare-SemanticTables $old $both).EarlierCaption -ne 1) {throw 'Existing title behind a placeholder'}
$extra=New-Case extra (New-TableXml ($one.Replace('<w:p/>','<w:p><w:pPr><w:jc w:val="center"/></w:pPr></w:p><w:p/>')))
$plain=New-Case plain (New-TableXml $one)
$diff=Compare-SemanticTables $plain $extra
if ($diff.EmptyAdded -ne 1 -or $diff.EmptyMiddle -ne 1 -or $diff.EmptyFormatted -ne 1) {throw 'Formatted empty paragraph'}
if ((Compare-SemanticTables $extra $plain).EmptyRemoved -ne 1) {throw 'Removed paragraph'}
$direct=Compare-ReviewCandidates $plain (New-Case different (New-TableXml $two)) 1 1
if ($direct -notmatch 'text=different' -or $direct -notmatch 'rows=1/1' -or $direct -match 'first|second') {throw 'Direct comparison'}
if ((Compare-RepeatStructure $plain $extra) -eq 'stable' -or (Compare-RepeatStructure $plain $plain) -ne 'stable') {throw 'Repeat structure'}
$complex=New-Case complex ($sample.Replace('FIELD',$refB))
$joinedCode=New-Case joinedCode ($sample.Replace('FIELD',$refB.Replace('RE</w:instrText></w:r><w:r><w:instrText>F','REF')))
if ((Compare-RepeatStructure $complex $joinedCode) -ne 'stable') {throw 'Run splitting changed field comparison'}
$changedCode=New-Case changedCode ($sample.Replace('FIELD',$refB.Replace('target','newtarget')))
if ((Compare-RepeatStructure $complex $changedCode) -notmatch 'fields') {throw 'Changed target hidden'}
$inner=New-Case inner (New-TableXml (New-RowXml 'first' 0 $nested))
if ((Compare-ReviewCandidates $plain $inner 1 1) -notmatch 'nested=0/1') {throw 'Nested table difference'}
$simpleCode=New-Case simpleCode ($sample.Replace('FIELD',$refA.Replace('>1<','>8<')))
if ((Compare-RepeatStructure $complex $simpleCode) -ne 'stable') {throw 'Equivalent simple and complex field forms'}
if ((Compare-ReviewCandidates $plain $extra 1 1) -notmatch 'wording=same' -or $direct -notmatch 'wording=different') {throw 'Wording independent of blank paragraphs'}
$twice=New-Case twice (New-TableXml ($one.Replace('<w:p/>','<w:p/><w:p/>')))
if ((Compare-SemanticTables $plain $twice).RepeatedBlank -ne 1) {throw 'Ambiguous blank position'}
$multi=New-Case multi (New-TableXml ($one.Replace('<w:p/>','<w:p/><w:p/><w:p/>')))
if ((Compare-SemanticTables $plain $multi).MultipleParagraphs -ne 1) {throw 'Multiple paragraphs'}
$details=Compare-FieldEvidence $complex $changedCode | Out-String
if ($details -notmatch 'REF.*instruction=1' -or $details -match 'target') {throw 'Changed field cause or privacy'}
$spaces=New-Case spacingCode ($sample.Replace('FIELD',$refB.Replace('F target','F  target')))
if ((Compare-FieldEvidence $complex $spaces | Out-String) -notmatch 'spacing=1') {throw 'Field whitespace'}
$codes=Format-LintCodes @{'Error DOCX006'=2} @{'Warning DOCX106'=1} | Out-String
if ($codes -notmatch 'DOCX006\s+2\s+0\s+-2' -or $codes -notmatch 'DOCX106\s+0\s+1\s+\+1') {throw 'Lint code deltas'}
if ($details -notmatch 'argument=1') {throw 'Reference argument change hidden'}
$switch=New-Case switchChange ($sample.Replace('FIELD',$refA.Replace('target','target \h')))
if ((Compare-FieldEvidence $simpleCode $switch | Out-String) -notmatch 'switches=1') {throw 'Reference switches hidden'}
if ((Compare-FieldEvidence $plain $switch | Out-String) -notmatch 'added=1') {throw 'New field missing'}
$splitWords=New-Case splitWords (New-TableXml (New-RowXml 'split</w:t></w:r></w:p><w:p><w:r><w:t>words'))
$wholeWords=New-Case wholeWords (New-TableXml (New-RowXml 'split words'))
if ((Compare-ReviewCandidates $splitWords $wholeWords 1 1) -notmatch 'wording=same') {throw 'Paragraph boundaries changed words'}
