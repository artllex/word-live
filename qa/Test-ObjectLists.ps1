param([Parameter(Mandatory)][string]$Document)
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'WordLiveQa.psm1') -Force -DisableNameChecking
Ensure-WordLiveBridge
$lists = [ordered]@{list_tables='tables'; list_footnotes='footnotes'; list_visuals='visuals';
    list_captions='captions'; list_tables_of_figures='tablesOfFigures'; list_tables_of_contents='tablesOfContents'; list_documents='documents'}
foreach ($action in $lists.Keys) {
    Write-Host "Checking $action"
    $field = $lists[$action]
    $args = if ($action -eq 'list_documents') { @{} } else { @{document=$Document} }
    $all = Invoke-WordLiveCommand $action $args
    if ($all.count -lt 1) { throw "Missing fixture for $action" }
    $items = @()
    $args.offset = 0
    $args.maxItems = 1
    do {
        $page = Invoke-WordLiveCommand $action $args
        if ($page.count -ne $all.count -or @($page.$field).Count -gt 1 -or $page.truncated -ne ($null -ne $page.nextOffset)) { throw "Bad metadata: $action" }
        $items += @($page.$field)
        $args.offset = $page.nextOffset
    } while ($null -ne $args.offset)
    if (($items | ConvertTo-Json -Depth 30 -Compress) -cne (@($all.$field) | ConvertTo-Json -Depth 30 -Compress)) { throw "Items/indexes differ: $action" }
    $args.offset = [int]::MaxValue
    $eof = Invoke-WordLiveCommand $action $args
    if (@($eof.$field).Count -ne 0 -or $eof.truncated -or $null -ne $eof.nextOffset) { throw "Bad EOF: $action" }
    $args.offset = -1
    $refused = $false
    try { $null = Invoke-WordLiveCommand $action $args } catch { $refused = $true }
    if (-not $refused) { throw "Negative offset accepted: $action" }
}
Write-Host 'PASS: all seven object lists, native indexes, continuation, totals, EOF and invalid offsets.'
