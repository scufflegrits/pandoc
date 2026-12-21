#requires -Version 7.4
<#
.SYNOPSIS
    Update fields on a fresh copy in desktop Word and save a JSON record.
.DESCRIPTION
    For trusted local test documents in a signed-in Windows desktop session.
    The input stays unchanged. Fields are updated in reverse order. The report
    contains document text and must be handled like the input.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$Source,
    [Parameter(Mandatory)][string]$Output,
    [ValidateRange(1,5)][int]$Passes=2,
    [switch]$ReviewHandbook
)
$ErrorActionPreference='Stop'
if (-not $IsWindows) { throw 'Desktop Word on Windows is required.' }
$inputFile=(Resolve-Path -LiteralPath $Source).Path
$target=$ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Output)
$report="$target.json"
if ([IO.Path]::GetExtension($inputFile) -ne '.docx' -or [IO.Path]::GetExtension($target) -ne '.docx') {
    throw 'Use DOCX files for both paths.'
}
if ((Test-Path -LiteralPath $report) -or (Test-Path -LiteralPath $target)) { throw 'Choose a fresh output name.' }
if ($ReviewHandbook -and (Test-Path -LiteralPath "$target.pdf")) { throw 'Choose a fresh PDF path.' }
$result=[ordered]@{
    status='Failed'
    inputHash=(Get-FileHash -LiteralPath $inputFile).Hash
    session=[Diagnostics.Process]::GetCurrentProcess().SessionId
    passes=@()
}
# Word can hold its file handle briefly after Close on large documents.
function Invoke-AfterWordClose([scriptblock]$Operation) {
    for ($attempt=0; ; $attempt++) {
        try { & $Operation; return }
        catch [System.IO.IOException] {
            if (($_.Exception.HResult -band 65535) -ne 32 -or $attempt -ge 40) { throw }
            Start-Sleep -Milliseconds 250
        }
    }
}
$word=$null
$doc=$null
$noSave=0
$work=Join-Path (Split-Path $target) ("word-review-"+[guid]::NewGuid().ToString('N')+".docx")
[IO.File]::Copy($inputFile,$work)
try {
    $word=New-Object -ComObject Word.Application
    $result.version=$word.Version
    $result.build=$word.Build
    $word.Visible=$false
    $word.DisplayAlerts=0
    $word.AutomationSecurity=3
    $priorLinks=$word.Options.UpdateLinksAtOpen
    $word.Options.UpdateLinksAtOpen=$false
    $doc=$word.Documents.Open($work,$false,$false,$false)
    if (!$doc -or $doc.ReadOnly -or $doc.FullName -ne $work) { throw 'Word did not open the writable review copy.' }
    $result.comments=@(foreach ($comment in $doc.Comments) {
        [ordered]@{text=$comment.Range.Text; anchor=$comment.Scope.Text}
    })
    for ($pass=1; $pass -le $Passes; $pass++) {
        $fields=$doc.Fields
        $count=$fields.Count
        for ($i=$count; $i -ge 1; $i--) {
            $field=$fields.Item($i)
            if ($field.Locked) { continue }
            if ($field.Update() -eq $false) { throw "Update failed on pass $pass at field $i" }
        }
        $doc.Repaginate()
        $result.passes+=@([ordered]@{
            number=$pass
            pages=$doc.ComputeStatistics(2)
            contents=$doc.TablesOfContents.Count
            lists=$doc.TablesOfFigures.Count
            fields=@(foreach ($item in $doc.Fields) {
                [ordered]@{code=$item.Code.Text.Trim(); value=$item.Result.Text; locked=$item.Locked}
            })
        })
    }
    if ($ReviewHandbook) {
        $result.footers=@(foreach ($section in $doc.Sections) {
            foreach ($footer in $section.Footers) {
                if (!$footer.Exists) { continue }
                foreach ($item in $footer.Range.Fields) {
                    if (!$item.Locked -and $item.Update() -eq $false) { throw 'Footer refresh failed' }
                    [ordered]@{code=$item.Code.Text.Trim(); value=$item.Result.Text}
                }
            }
        })
        $doc.Repaginate()
        $result.navigation=@(foreach ($name in 'Rt_maintenance','Rt_tbl_parts') {
            if (!$doc.Bookmarks.Exists($name)) { throw "Missing bookmark $name" }
            $range=$doc.Bookmarks.Item($name).Range
            $range.Select()
            [ordered]@{name=$name; target=$word.Selection.Text; page=$word.Selection.Information(3)}
        })
        $doc.ExportAsFixedFormat("$target.pdf",17)
    }
    $doc.Save()
    $doc.Close([ref]$noSave)
    $doc=$null
    if ((Get-FileHash -LiteralPath $inputFile).Hash -ne $result.inputHash) { throw 'Source changed during review.' }
    Invoke-AfterWordClose { [IO.File]::Move($work,$target) }
    $result.status='Updated'
} catch {
    $result.failure=$_.Exception.Message
    throw
} finally {
    try {
        if ($null -ne $doc) { $doc.Close([ref]$noSave) }
    } finally {
        try {
            if ($null -ne $word) {
                try {
                    if ($null -ne $priorLinks) { $word.Options.UpdateLinksAtOpen=$priorLinks }
                } finally { $word.Quit([ref]$noSave) }
            }
        } finally {
            $result | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $report -Encoding utf8
            if (Test-Path -LiteralPath $work) {
                Invoke-AfterWordClose { [IO.File]::Delete($work) }
            }
        }
    }
}
