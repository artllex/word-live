$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'WordLiveQa.psm1') -Force -DisableNameChecking
Ensure-WordLiveBridge
$word = Get-WordApplication
$previous = $word.ActiveDocument
$doc = $null
$other = $null
function Assert-Batch([bool]$Condition, [string]$Message) { if (-not $Condition) { throw $Message } }
function Expect-Refusal([string]$Action, [hashtable]$Arguments) {
    $refused = $false
    try { $null = Invoke-WordLiveCommand $Action $Arguments } catch { $refused = $true }
    Assert-Batch $refused "Expected refusal: $Action"
}
function Target([int]$Index) {
    $range = $doc.Paragraphs.Item($Index).Range
    return @{expectedStart=[int]$range.Start; expectedEnd=[int]$range.End; expectedText=[string]$range.Text}
}
try {
    $doc = $word.Documents.Add()
    $doc.Content.Text = "First paragraph.`rSecond paragraph.`rThird paragraph.`r"
    $doc.Content.Style = -1
    $doc.Content.ParagraphFormat.Alignment = 0
    $doc.Content.ParagraphFormat.SpaceAfter = 0
    $path = Join-Path $PSScriptRoot ("artifacts/ParagraphBatches-" + (Get-Date -Format 'yyyyMMdd-HHmmss') + ".docx")
    $doc.SaveAs2([string]$path,16)
    $name = [string]$doc.Name
    $original = [string]$doc.Content.Text
    $other = $word.Documents.Add()
    $other.Content.Text = 'Guard document'
    $a = Target 1
    $a.alignment = 'center'
    $a.spaceAfterPt = 8
    $b = Target 2
    $b.alignment = 'justify'
    $b.lineSpacing = '1.5'
    $b.leftIndentCm = 0.7
    $b.keepWithNext = $true
    Write-Host 'Checking guarded paragraph batch'
    $result = Invoke-WordLiveCommand 'format_paragraphs' @{document=$name; operations=@($a,$b); save=$true}
    Assert-Batch ($result.details.verified -and $result.details.formattedParagraphs -eq 2 -and $result.saved) 'Paragraph batch failed.'
    Assert-Batch ($doc.Paragraphs.Item(1).Format.Alignment -eq 1 -and $doc.Paragraphs.Item(1).Format.SpaceAfter -eq 8 -and $doc.Paragraphs.Item(2).Format.Alignment -eq 3) 'Paragraph properties incorrect.'
    Assert-Batch ([string]$word.ActiveDocument.Name -eq [string]$other.Name) 'Active document not restored.'
    $doc.Activate()
    Assert-Batch ([bool]$doc.Undo(1)) 'Undo failed.'
    Assert-Batch ($doc.Paragraphs.Item(1).Format.Alignment -eq 0 -and $doc.Paragraphs.Item(1).Format.SpaceAfter -eq 0 -and $doc.Paragraphs.Item(2).Format.Alignment -eq 0) 'Paragraph batch not one Undo.'
    $bad = Target 2
    $bad.alignment = 'invalid'
    $doc.Save()
    Expect-Refusal 'format_paragraphs' @{document=$name; operations=@($a,$bad); save=$false}
    Assert-Batch ($doc.Paragraphs.Item(1).Format.Alignment -eq 0) 'Preflight changed first paragraph.'
    Assert-Batch ([bool]$doc.Saved) 'Preflight marked the document unsaved.'
    $stale = Target 2
    $stale.expectedText = 'stale'
    $stale.alignment = 'left'
    Expect-Refusal 'format_paragraphs' @{document=$name; operations=@($a,$stale)}
    Expect-Refusal 'format_paragraphs' @{document=$name; operations=@($a,$a)}
    Expect-Refusal 'format_paragraphs' @{document=$name; operations=@(@{expectedStart=0; expectedEnd=5; expectedText='First'; alignment='center'})}
    Write-Host 'Checking guarded style batch'
    $doc.Paragraphs.Item(1).Range.Font.Italic = -1
    $a = Target 1
    $a.style = 'heading1'
    $b = Target 2
    $b.style = 'heading2'
    $style = Invoke-WordLiveCommand 'apply_style' @{document=$name; operations=@($a,$b); save=$false}
    Assert-Batch ($style.details.verified -and $style.details.formattedParagraphs -eq 2) 'Style batch failed.'
    Assert-Batch ($doc.Paragraphs.Item(1).Range.Style.NameLocal -eq $doc.Styles.Item(-2).NameLocal -and $doc.Paragraphs.Item(2).Range.Style.NameLocal -eq $doc.Styles.Item(-3).NameLocal) 'Wrong styles.'
    Assert-Batch ($doc.Paragraphs.Item(1).Range.Font.Italic -eq $doc.Styles.Item(-2).Font.Italic) 'Direct formatting was not cleared.'
    Assert-Batch ([bool]$doc.Undo(1)) 'Style Undo failed.'
    Assert-Batch ($doc.Paragraphs.Item(1).Range.Style.NameLocal -eq $doc.Styles.Item(-1).NameLocal -and $doc.Paragraphs.Item(2).Range.Style.NameLocal -eq $doc.Styles.Item(-1).NameLocal) 'Style batch not one Undo.'
    Assert-Batch ($doc.Paragraphs.Item(1).Range.Font.Italic -eq -1) 'Undo lost prior direct formatting.'
    $b.style = 'nonexistent'
    Expect-Refusal 'apply_style' @{document=$name; operations=@($a,$b)}
    Assert-Batch ($doc.Paragraphs.Item(1).Range.Style.NameLocal -eq $doc.Styles.Item(-1).NameLocal) 'Invalid style partially changed document.'
    Assert-Batch (([string]$doc.Content.Text) -ceq $original -and [string]$other.Content.Text -eq "Guard document`r") 'Prose or guard changed.'
    Write-Host 'PASS: paragraph/style batches, exact targets, one Undo, invalid/stale/overlap/partial refusals, guard preserved.'
} finally {
    if ($null -ne $doc) { $doc.Close(0) }
    if ($null -ne $other) { $other.Close(0) }
    if ($null -ne $previous) { $previous.Activate() }
}
