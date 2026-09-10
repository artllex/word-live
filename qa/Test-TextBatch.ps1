param([switch]$BatchFirst)
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'WordLiveQa.psm1') -Force -DisableNameChecking
Ensure-WordLiveBridge
$word = Get-WordApplication
$documents = New-Object 'System.Collections.Generic.List[object]'
$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$artifacts = Join-Path $PSScriptRoot 'artifacts'
New-Item -ItemType Directory -Path $artifacts -Force | Out-Null
$initial = ((0..11 | ForEach-Object { "marker_$($_.ToString('00')) znajduje sie w akapicie." }) -join "`r") + "`r"
$expected = $initial
foreach ($index in 0..11) { $expected = $expected.Replace("marker_$($index.ToString('00'))", "poprawiony_$($index.ToString('00'))") }
$responses = @{ sequential = @(); batch = @() }
$durations = @{}
function Assert-Text([bool]$Condition, [string]$Message) { if (-not $Condition) { throw $Message } }
function Find-Edit([string]$Document, [int]$Index) {
    $needle = "marker_$($Index.ToString('00'))"
    $found = Invoke-WordLiveCommand 'find_text' @{ document=$Document; find=$needle }
    Assert-Text ($found.count -eq 1 -and -not $found.truncated) 'Unexpected match count.'
    return @{ result=$found; edit=@{ find=$needle; replace="poprawiony_$($Index.ToString('00'))"; expectedStart=[int]$found.matches[0].start; expectedCount=1; occurrence=1 } }
}
try {
    foreach ($mode in @('sequential', 'batch', 'guard')) {
        Write-Host "Preparing fixture: $mode"
        $doc = $word.Documents.Add()
        $documents.Add($doc)
        $doc.Content.Text = $(if ($mode -eq 'guard') { 'BATCH_GUARD_UNCHANGED' } else { $initial })
        $fixturePath = Join-Path $artifacts "TextBatch-$stamp-$mode.docx"
        $doc.SaveAs2([string]$fixturePath, 16)
    }
    $originalText = [string]$documents[1].Content.Text
    $expected = $originalText
    foreach ($index in 0..11) { $expected = $expected.Replace("marker_$($index.ToString('00'))", "poprawiony_$($index.ToString('00'))") }
    $modeOrder = if ($BatchFirst) { @(1, 0) } else { @(0, 1) }
    foreach ($modeIndex in $modeOrder) {
        $mode = @('sequential', 'batch')[$modeIndex]
        $doc = $documents[$modeIndex]
        $name = [string]$doc.Name
        $clock = [Diagnostics.Stopwatch]::StartNew()
        $edits = @()
        foreach ($index in 0..11) {
            Write-Host "$mode correction $index"
            $item = Find-Edit $name $index
            $responses[$mode] += @{ tool='word_find_text'; result=$item.result }
            if ($mode -eq 'sequential') {
                $arguments = @{document=$name; save=$true}
                foreach ($key in $item.edit.Keys) { $arguments[$key] = $item.edit[$key] }
                $result = Invoke-WordLiveCommand 'replace_text' $arguments
                $responses[$mode] += @{tool='word_replace_text'; result=$result}
            } else { $edits += $item.edit }
        }
        if ($mode -eq 'batch') {
            $result = Invoke-WordLiveCommand 'replace_text' @{document=$name; replacements=$edits; save=$true}
            Assert-Text ($result.details.replacements -eq 12 -and $result.details.verified) 'Batch verification failed.'
            $responses[$mode] += @{tool='word_replace_text'; result=$result}
        }
        $durations[$mode] = [math]::Round($clock.Elapsed.TotalMilliseconds, 1)
        Assert-Text (([string]$doc.Content.Text) -eq $expected) "Unexpected $mode result."
    }
    $batchDoc = $documents[1]
    Write-Host 'Checking Undo and no-op'
    Assert-Text ([bool]$batchDoc.Undo(1)) 'Undo failed.'
    Assert-Text (([string]$batchDoc.Content.Text) -eq $originalText) 'Batch is not one Undo record.'
    $noop = Find-Edit ([string]$batchDoc.Name) 0
    $noop.edit.replace = $noop.edit.find
    $unchanged = Invoke-WordLiveCommand 'replace_text' @{document=[string]$batchDoc.Name; replacements=@($noop.edit)}
    Assert-Text ($unchanged.details.replacements -eq 0 -and -not $unchanged.details.atomicUndoRecord) 'No-op created an Undo record.'
    $first = Find-Edit ([string]$batchDoc.Name) 0
    $second = Find-Edit ([string]$batchDoc.Name) 1
    Write-Host 'Checking stale and overlapping ranges'
    $second.edit.expectedStart++
    Test-WordLiveFailure 'replace_text' @{document=[string]$batchDoc.Name; replacements=@($first.edit, $second.edit)} | Out-Null
    Assert-Text (([string]$batchDoc.Content.Text) -eq $originalText) 'Stale batch changed document.'
    Test-WordLiveFailure 'replace_text' @{document=[string]$batchDoc.Name; replacements=@($first.edit, $first.edit)} | Out-Null
    Assert-Text (([string]$batchDoc.Content.Text) -eq $originalText) 'Overlapping batch changed document.'
    $range = $batchDoc.Range([int]$first.edit.expectedStart, [int]$first.edit.expectedStart + 9)
    Write-Host 'Checking protected range'
    try { $link = $batchDoc.Hyperlinks.Add($range, 'https://example.com/'); [Runtime.InteropServices.Marshal]::ReleaseComObject($link) | Out-Null }
    finally { [Runtime.InteropServices.Marshal]::ReleaseComObject($range) | Out-Null }
    Test-WordLiveFailure 'replace_text' @{document=[string]$batchDoc.Name; replacements=@($first.edit)} | Out-Null
    Assert-Text (([string]$batchDoc.Content.Text) -eq $originalText) 'Protected batch changed text.'
    Assert-Text (([string]$documents[2].Content.Text).Trim() -eq 'BATCH_GUARD_UNCHANGED') 'Guard document changed.'
    $report = @{ operations=12; durationsMs=$durations; results=$responses; tests='PASS: equivalent text, one Undo, stale guards, overlap, protected target, separate document' }
    $reportPath = Join-Path $artifacts "text-batch-$stamp.json"
    $report | ConvertTo-Json -Depth 30 | Set-Content -LiteralPath $reportPath -Encoding UTF8
    Write-Output ($report.durationsMs | ConvertTo-Json -Compress)
    Write-Output $report.tests
    Write-Output "Report: $reportPath"
} finally {
    foreach ($doc in $documents) {
        try { $doc.Close(0) } finally { [Runtime.InteropServices.Marshal]::ReleaseComObject($doc) | Out-Null }
    }
    [Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
}
