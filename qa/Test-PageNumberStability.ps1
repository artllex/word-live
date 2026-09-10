$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'WordLiveQa.psm1') -Force -DisableNameChecking
$word = Get-WordApplication
foreach ($iteration in 1..20) {
    $doc = $word.Documents.Add()
    $guard = $word.Documents.Add()
    try {
        $doc.Content.Text = "Cover`rChapter one`rBody text`r"
        $doc.Paragraphs.Item(2).Range.Style = -2
        $doc.Range(6,6).InsertBreak(2)
        $end = [int]$doc.Content.End - 1
        $doc.Range($end,$end).InsertBreak(3)
        $end = [int]$doc.Content.End - 1
        $doc.Range($end,$end).Text = "Continuous section body`r"
        $null = Invoke-WordLiveCommand 'insert_table_of_contents' @{
            document=[string]$doc.Name; location='start'; title='Contents'
            upperHeadingLevel=1; lowerHeadingLevel=1; pageBreakAfter=$true; save=$false
        }
        $guard.Content.Text = "Sentinel`r"
        $guard.Activate()
        $doc.Activate()
        try {
            $null = Invoke-WordLiveCommand 'set_page_numbers' @{ document=[string]$doc.Name; startSection=2; startAt=1; clearEarlierSections=$true; save=$false }
            $footer = $doc.Sections.Item(2).Footers.Item(1)
            if ($footer.LinkToPrevious -or $footer.PageNumbers.Count -ne 1) { throw 'Page-number state was not verified.' }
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
    } finally { $guard.Close(0); $doc.Close(0) }
}
