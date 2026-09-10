$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'WordLiveQa.psm1') -Force -DisableNameChecking
Ensure-WordLiveBridge
$word = Get-WordApplication
$previous = $word.ActiveDocument
$doc = $null
function Assert-Read([bool]$Condition, [string]$Message) { if (-not $Condition) { throw $Message } }
try {
    $doc = $word.Documents.Add()
    $doc.Content.Text = "alpha`rbeta`rgamma`rdelta`repsilon`r"
    $path = Join-Path $PSScriptRoot ("artifacts/PagedReads-" + (Get-Date -Format 'yyyyMMdd-HHmmss') + ".docx")
    $doc.SaveAs2([string]$path, 16)
    foreach ($i in 0..4) {
        $anchor = $doc.Range($i * 2, $i * 2 + 1)
        $null = $doc.Comments.Add($anchor, "comment-$i")
    }
    foreach ($i in 1..3) {
        $position = [int]$doc.Content.End - 1
        $range = $doc.Range($position, $position)
        $range.Text = "x=$i`r"
        $null = $doc.OMaths.Add($doc.Range($position, $position + 3))
    }
    $doc.Save()
    $name = [string]$doc.Name
    $original = [string]$doc.Content.Text
    $full = Invoke-WordLiveCommand 'get_text' @{document=$name}
    $offset = 0
    $joined = ''
    $chunks = 0
    do {
        $part = Invoke-WordLiveCommand 'get_text' @{document=$name; offset=$offset; maxCharacters=3}
        $joined += $part.text
        $chunks++
        Assert-Read ($part.end - $part.start -le 3) 'Text limit exceeded.'
        if ($null -ne $part.nextOffset) { Assert-Read ($part.nextOffset -gt $offset) 'No forward progress.' }
        $offset = $part.nextOffset
    } while ($null -ne $offset)
    Assert-Read ($joined -ceq $original) ("Text chunks mismatch: " + (@{original=$original; joined=$joined} | ConvertTo-Json -Compress))
    Assert-Read ([bool]$doc.Saved) 'Text reads marked document unsaved.'
    $unicodeStart = -1
    foreach ($nativePosition in 0..([int]$doc.Content.End - 1)) {
        $character = [string]$doc.Range($nativePosition, $nativePosition + 1).Text
        if ($character.Length -eq 1 -and [char]::IsHighSurrogate($character[0])) { $unicodeStart = $nativePosition; break }
    }
    Assert-Read ($unicodeStart -ge 0) 'Missing Unicode fixture.'
    $unicode = Invoke-WordLiveCommand 'get_text' @{document=$name; offset=$unicodeStart; maxCharacters=1}
    Assert-Read ($unicode.text -ceq [string]$doc.Range($unicodeStart, $unicodeStart + 2).Text -and $unicode.end - $unicode.start -eq 2) 'Unicode pair split.'
    $unicodeRejected = $false
    try { $null = Invoke-WordLiveCommand 'get_text' @{document=$name; offset=($unicodeStart + 1); maxCharacters=2} } catch { $unicodeRejected = $true }
    Assert-Read $unicodeRejected 'Offset inside Unicode pair accepted.'
    Assert-Read ($null -eq $full.nextOffset) 'Legacy result changed.'
    $empty = Invoke-WordLiveCommand 'get_text' @{document=$name; offset=[int]::MaxValue; maxCharacters=2}
    Assert-Read ($empty.text -eq '' -and -not $empty.truncated -and $null -eq $empty.nextOffset) 'Text EOF failed.'
    $doc.Activate()
    $doc.Range(2, 12).Select()
    $selection = Invoke-WordLiveCommand 'get_text' @{document=$name; scope='selection'; offset=2; maxCharacters=4}
    Assert-Read ($selection.text -ceq [string]$doc.Range(4, 8).Text) 'Selection offset failed.'
    Assert-Read ($word.Selection.Start -eq 2 -and $word.Selection.End -eq 12) 'Read moved selection.'
    foreach ($kind in @('comments', 'equations')) {
        Write-Host "Checking $kind pagination"
        $limitKey = if ($kind -eq 'comments') { 'maxComments' } else { 'maxEquations' }
        $arguments = @{document=$name; offset=0}
        $arguments[$limitKey] = 2
        $items = @()
        do {
            $result = Invoke-WordLiveCommand "list_$kind" $arguments
            $items += @($result.$kind)
            Assert-Read (@($result.$kind).Count -le 2) 'List limit exceeded.'
            Assert-Read ($result.truncated -eq ($null -ne $result.nextOffset)) 'Continuation metadata mismatch.'
            $arguments.offset = $result.nextOffset
        } while ($null -ne $arguments.offset)
        $expectedCount = if ($kind -eq 'comments') { 5 } else { 3 }
        Assert-Read ($items.Count -eq $expectedCount) "Missing $kind."
        $all = Invoke-WordLiveCommand "list_$kind" @{document=$name}
        Assert-Read (($items | ConvertTo-Json -Depth 20 -Compress) -ceq (@($all.$kind) | ConvertTo-Json -Depth 20 -Compress)) 'Native indexes or payloads changed.'
        $arguments.offset = [int]::MaxValue
        $end = Invoke-WordLiveCommand "list_$kind" $arguments
        Assert-Read (@($end.$kind).Count -eq 0 -and -not $end.truncated) 'List EOF failed.'
    }
    $filtered = Invoke-WordLiveCommand 'list_equations' @{document=$name; page=1; offset=1; maxEquations=1}
    Assert-Read ($filtered.count -eq 1 -and $filtered.totalMatches -eq 3 -and $filtered.nextOffset -eq 2) 'Filtered equation paging failed.'
    foreach ($action in @('get_text', 'list_comments', 'list_equations')) {
        $rejected = $false
        try { $null = Invoke-WordLiveCommand $action @{document=$name; offset=-1} } catch { $rejected = $true }
        Assert-Read $rejected 'Negative offset accepted.'
    }
    Assert-Read (([string]$doc.Content.Text) -ceq $original) 'Read modified document text.'
    Write-Host ("Word Saved after layout-aware reads: " + [bool]$doc.Saved)
    Assert-Read ([bool]$doc.Saved) 'Layout-aware reads marked document unsaved.'
    Write-Host "PASS: $chunks lossless text chunks, Unicode, selection unchanged, list continuation/indexes/EOF/filter, invalid offsets and unchanged text."
} finally {
    if ($null -ne $doc) { $doc.Close(0) }
    if ($null -ne $previous) { $previous.Activate() }
}
