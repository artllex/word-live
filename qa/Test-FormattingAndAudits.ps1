$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'WordLiveQa.psm1') -Force -DisableNameChecking
Ensure-WordLiveBridge
$word = Get-WordApplication
$previous = $word.ActiveDocument
$doc = $null
$decoy = $null
function Assert-Case([bool]$Condition, [string]$Message) { if (-not $Condition) { throw $Message } }
function Refused([string]$Action, [hashtable]$Arguments) {
    $rejected = $false
    try { $null = Invoke-WordLiveCommand $Action $Arguments } catch { $rejected = $true }
    Assert-Case $rejected "Expected refusal: $Action"
}
try {
    $doc = $word.Documents.Add()
    $doc.Content.Text = "alpha beta gamma`rzzqxword ppqxword ttqxword`ra dom i kot w domu z kotem`r"
    $doc.Content.Font.Size = 12
    $doc.Content.Font.Bold = 0
    $doc.Content.Font.Italic = 0
    $doc.Content.LanguageID = 1033
    $doc.Content.NoProofing = 0
    $path = Join-Path $PSScriptRoot ("artifacts/FormattingAudits-" + (Get-Date -Format 'yyyyMMdd-HHmmss') + ".docx")
    $doc.SaveAs2([string]$path, 16)
    $name = [string]$doc.Name
    $original = [string]$doc.Content.Text
    $decoy = $word.Documents.Add()
    $decoy.Content.Text = 'Do not modify'
    $ops = @(
        @{expectedStart=0; expectedEnd=5; expectedText='alpha'; bold=$true},
        @{expectedStart=6; expectedEnd=10; expectedText='beta'; italic=$true},
        @{expectedStart=11; expectedEnd=16; expectedText='gamma'; fontSize=14.5; underline='double'; fontColor='#123456'}
    )
    Write-Host 'Checking batch formatting and one-step Undo'
    $batch = Invoke-WordLiveCommand 'format_text' @{document=$name; operations=$ops; save=$true}
    Assert-Case ($batch.details.formattedRanges -eq 3 -and $batch.details.verified -and $batch.saved) 'Batch result failed.'
    Assert-Case ([string]$word.ActiveDocument.Name -eq [string]$decoy.Name) 'Active document not restored.'
    Assert-Case ($doc.Range(0,5).Font.Bold -eq -1 -and $doc.Range(6,10).Font.Italic -eq -1 -and $doc.Range(11,16).Font.Size -eq 14.5) 'Batch formatting incorrect.'
    Assert-Case (([string]$doc.Content.Text) -ceq $original -and [string]$decoy.Content.Text -eq "Do not modify`r") 'Text modified.'
    $doc.Activate()
    Assert-Case ([bool]$doc.Undo(1)) 'Undo failed.'
    Assert-Case ($doc.Range(0,5).Font.Bold -eq 0 -and $doc.Range(6,10).Font.Italic -eq 0 -and $doc.Range(11,16).Font.Size -eq 12) 'Not one Undo record.'
    $bad = @{expectedStart=6; expectedEnd=10; expectedText='stale'; italic=$true}
    Refused 'format_text' @{document=$name; operations=@($ops[0], $bad); save=$false}
    Assert-Case ($doc.Range(0,5).Font.Bold -eq 0) 'Preflight partially edited.'
    Refused 'format_text' @{document=$name; operations=@($ops[0], $ops[0]); save=$false}
    Refused 'format_text' @{document=$name; operations=@(@{expectedStart=0; expectedEnd=5; expectedText='alpha'; fontSize=12.25})}
    $noop = Invoke-WordLiveCommand 'format_text' @{document=$name; operations=@(@{expectedStart=0; expectedEnd=5; expectedText='alpha'; bold=$false}); save=$false}
    Assert-Case ($noop.details.formattedRanges -eq 0 -and -not $noop.details.atomicUndoRecord) 'No-op made record.'
    $doc.Range(0,1).Font.Bold = -1
    Refused 'format_text' @{document=$name; operations=@($ops[0]); save=$false}
    $doc.Range(0,5).Font.Bold = 0
    Write-Host 'Checking proofing continuation'
    $full = Invoke-WordLiveCommand 'get_proofing_errors' @{document=$name; maxErrors=2000; maxSuggestions=0}
    Assert-Case ($full.totalErrors -gt 2) 'Insufficient native proofing fixture.'
    $errors = @()
    $offset = 0
    do {
        $part = Invoke-WordLiveCommand 'get_proofing_errors' @{document=$name; offset=$offset; maxErrors=2; maxSuggestions=0}
        Assert-Case ($part.totalErrors -eq $full.totalErrors) 'Proofing changed during test.'
        $errors += @($part.errors)
        $offset = $part.nextOffset
    } while ($null -ne $offset)
    Assert-Case ($errors.Count -eq $full.totalErrors) 'Proofing results lost.'
    $keys = @($errors | ForEach-Object { "$($_.category):$($_.start):$($_.end)" } | Sort-Object)
    $expected = @($full.errors | ForEach-Object { "$($_.category):$($_.start):$($_.end)" } | Sort-Object)
    Assert-Case (($keys -join '|') -ceq ($expected -join '|')) 'Proofing duplicates or omissions.'
    Write-Host 'Checking persistent audit totals and issue continuation'
    $audit = Invoke-WordLiveCommand 'create_language_audit' @{document=$name; commentMode='none'; save=$false; issues=@(
        @{original='alpha'; replacement='Alpha'; category='style'; reason='Test'; severity='review'; source='model'},
        @{original='beta'; replacement='Beta'; category='style'; reason='Test'; severity='review'; source='model'},
        @{original='gamma'; replacement='Gamma'; category='style'; reason='Test'; severity='review'; source='model'}
    )}
    $auditId = $audit.details.auditId
    $a = Invoke-WordLiveCommand 'list_language_audits' @{document=$name; auditId=$auditId; maxIssues=2}
    $b = Invoke-WordLiveCommand 'list_language_audits' @{document=$name; auditId=$auditId; maxIssues=2; issueOffset=$a.audits[0].nextIssueOffset}
    Assert-Case ($a.audits[0].pending -eq 3 -and $b.audits[0].pending -eq 3 -and @($b.audits[0].issues).Count -eq 1 -and $b.audits[0].issues[0].issue -eq 3) 'Audit counts or indexes truncated.'
    $null = Invoke-WordLiveCommand 'clear_language_audit' @{document=$name; auditId=$auditId; save=$false}
    Write-Host 'Checking typography examples and global totals'
    $all = Invoke-WordLiveCommand 'audit_polish_nonbreaking_spaces' @{document=$name; maxExamples=500}
    $examples = @()
    $offset = 0
    do {
        $p = Invoke-WordLiveCommand 'audit_polish_nonbreaking_spaces' @{document=$name; maxExamples=2; exampleOffset=$offset}
        Assert-Case ($p.issues -eq $all.issues) 'Typography totals truncated.'
        $examples += @($p.examples)
        $offset = $p.nextExampleOffset
    } while ($null -ne $offset)
    Assert-Case (($examples | ConvertTo-Json -Depth 8 -Compress) -ceq (@($all.examples) | ConvertTo-Json -Depth 8 -Compress)) 'Typography examples mismatch.'
    $summary = Invoke-WordLiveCommand 'audit_polish_nonbreaking_spaces' @{document=$name; maxExamples=0}
    Assert-Case (@($summary.examples).Count -eq 0 -and $null -eq $summary.nextExampleOffset -and $summary.issues -eq $all.issues) 'Totals-only failed.'
    Assert-Case (([string]$doc.Content.Text) -ceq $original) 'Audit changed prose.'
    Write-Host 'PASS: guarded font batch, Undo/no-op/refusals, proofing and audit pagination, global summaries, unchanged prose.'
} finally {
    if ($null -ne $doc) { $doc.Close(0) }
    if ($null -ne $decoy) { $decoy.Close(0) }
    if ($null -ne $previous) { $previous.Activate() }
}
