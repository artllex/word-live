$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'WordLiveQa.psm1') -Force -DisableNameChecking
$word = Get-WordApplication
foreach ($iteration in 1..5) {
    $doc = $word.Documents.Add()
    try {
        $doc.Content.Text = "Cover`rBody`r"
        $doc.Range(6,6).InsertBreak(2)
        $end = [int]$doc.Content.End - 1
        $doc.Range($end,$end).InsertBreak(3)
        try {
            $null = Invoke-WordLiveCommand 'set_page_numbers' @{ document=[string]$doc.Name; startSection=2; startAt=1; clearEarlierSections=$true; save=$false }
            Write-Host "PASS: page numbering iteration $iteration"
        } catch {
            foreach ($section in $doc.Sections) {
                foreach ($kind in 1..3) {
                    $footer = $section.Footers.Item($kind)
                    Write-Host "Section $($section.Index) footer $kind exists=$($footer.Exists) linked=$($footer.LinkToPrevious)"
                }
            }
            throw
        }
    } finally { $doc.Close(0) }
}
