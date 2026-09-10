$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'WordLiveQa.psm1') -Force -DisableNameChecking
Ensure-WordLiveBridge
$word = Get-WordApplication
$previous = $word.ActiveDocument
$doc = $null
try {
    $doc = $word.Documents.Add()
    $doc.Content.Text = "alpha beta gamma`rx=2`r" + [char]12 + "page two`r" + [char]12 + "page three`r"
    $null = $doc.Comments.Add($doc.Range(0,5), 'test')
    $null = $doc.OMaths.Add($doc.Range(17,20))
    $null = $doc.Footnotes.Add($doc.Range(1,1), [Type]::Missing, 'Footnote page test')
    $path = Join-Path $PSScriptRoot ("artifacts/SavedState-" + (Get-Date -Format 'yyyyMMdd-HHmmss') + ".docx")
    $doc.SaveAs2([string]$path, 16)
    $original = [string]$doc.Content.Text
    $doc.Repaginate()
    $informationPages = [int]$doc.Content.Information(4)
    $statisticsPages = [int]$doc.ComputeStatistics(2, $true)
    if ($informationPages -ne $statisticsPages -or $informationPages -lt 3) { throw 'Page count mismatch.' }
    $checks = [ordered]@{
        activate = { $doc.Activate() }
        select = { $doc.Range(0,5).Select() }
        repaginate = { $doc.Repaginate() }
        page_information = { Write-Host ("Pages via range information: " + $doc.Content.Information(4)) }
        get_text = { $null = Invoke-WordLiveCommand 'get_text' @{document=[string]$doc.Name; maxCharacters=5} }
        list_comments = { $null = Invoke-WordLiveCommand 'list_comments' @{document=[string]$doc.Name} }
        list_equations = { $null = Invoke-WordLiveCommand 'list_equations' @{document=[string]$doc.Name} }
    }
    foreach ($key in $checks.Keys) {
        $doc.Save()
        $before = [bool]$doc.Saved
        & $checks[$key]
        Write-Host "$key : Saved $before -> $([bool]$doc.Saved)"
        if (-not [bool]$doc.Saved) { throw "Read changed Saved: $key" }
        if (([string]$doc.Content.Text) -cne $original) { throw "Text changed: $key" }
    }
} finally {
    if ($null -ne $doc) { $doc.Close(0) }
    if ($null -ne $previous) { $previous.Activate() }
}
