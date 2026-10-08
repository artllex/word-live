$ErrorActionPreference = 'Stop'

$script:QaRoot = Split-Path -Parent $PSScriptRoot
$script:ArtifactsDirectory = Join-Path $PSScriptRoot 'artifacts'
$script:SessionPath = Join-Path $script:ArtifactsDirectory 'current-session.json'
. (Join-Path $script:QaRoot 'plugins\word-live\scripts\bridge-endpoint.ps1')
$script:BridgeUri = (Get-WordLiveEndpoint).Url + '/command'
$script:BridgeHealthUri = (Get-WordLiveEndpoint).Url + '/health'

function Assert-Qa {
    param([bool]$Condition, [string]$Message)
    if (-not $Condition) { throw "ASSERT: $Message" }
}

function Ensure-WordLiveBridge {
    try {
        $health = Invoke-RestMethod -Uri $script:BridgeHealthUri -Method Get -TimeoutSec 2
        if ($health.ok -and $health.service -eq 'Word Live Bridge') { return }
    } catch { }

    $installRoot = if ($env:WORD_LIVE_DATA_DIR) {
        [IO.Path]::GetFullPath($env:WORD_LIVE_DATA_DIR)
    } else {
        Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'WordLive'
    }
    $launcher = Join-Path $installRoot 'app\StartWordLiveBridge.vbs'
    if (-not (Test-Path -LiteralPath $launcher -PathType Leaf)) {
        throw "Word Live Bridge nie działa i nie znaleziono programu startowego: $launcher. Uruchom ponownie instalator Word Live."
    }

    $wscript = Join-Path $env:WINDIR 'System32\wscript.exe'
    Write-Host '[INFO] Word Live Bridge nie działa — uruchamiam lokalny most...' -ForegroundColor Yellow
    Start-Process -FilePath $wscript -ArgumentList ('"' + $launcher + '"') -WindowStyle Hidden

    for ($attempt = 1; $attempt -le 20; $attempt++) {
        Start-Sleep -Milliseconds 250
        try {
            $health = Invoke-RestMethod -Uri $script:BridgeHealthUri -Method Get -TimeoutSec 2
            if ($health.ok -and $health.service -eq 'Word Live Bridge') {
                Write-Host '[INFO] Word Live Bridge jest gotowy.' -ForegroundColor Green
                return
            }
        } catch { }
    }

    throw 'Nie udało się uruchomić Word Live Bridge. Uruchom „Word Live Bridge” z menu Start i ponów etap.'
}

function Get-WordLiveToken {
    $dataDirectory = if ($env:WORD_LIVE_DATA_DIR) {
        [IO.Path]::GetFullPath($env:WORD_LIVE_DATA_DIR)
    } else {
        Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'WordLive'
    }
    $tokenPath = Join-Path $dataDirectory 'bridge-token.txt'
    if (-not (Test-Path -LiteralPath $tokenPath -PathType Leaf)) {
        throw "Brak tokenu mostu: $tokenPath. Zainstaluj i uruchom Word Live Bridge."
    }
    return (Get-Content -LiteralPath $tokenPath -Raw).Trim()
}

function Invoke-WordLiveCommand {
    param(
        [Parameter(Mandatory)][string]$Action,
        [hashtable]$Arguments = @{}
    )
    $token = Get-WordLiveToken
    $body = @{ action = $Action; args = $Arguments } | ConvertTo-Json -Depth 30 -Compress
    $headers = @{ Authorization = "Bearer $token" }
    try {
        $response = Invoke-RestMethod -Uri $script:BridgeUri -Method Post -Headers $headers `
            -ContentType 'application/json; charset=utf-8' -Body $body -TimeoutSec 65
    } catch {
        $message = $_.Exception.Message
        if ($_.ErrorDetails.Message) {
            try { $message = ($_.ErrorDetails.Message | ConvertFrom-Json).error } catch { $message = $_.ErrorDetails.Message }
        }
        throw "Word Live [$Action]: $message"
    }
    if (-not $response.ok) { throw "Word Live [$Action]: $($response.error)" }
    if ($response.timings) {
        $performanceDirectory = Join-Path $PSScriptRoot 'artifacts'
        New-Item -ItemType Directory -Path $performanceDirectory -Force | Out-Null
        $performancePath = Join-Path $performanceDirectory ('performance-' + (Get-Date -Format 'yyyyMMdd') + '.jsonl')
        @{ action = $Action; timestamp = [DateTime]::UtcNow.ToString('o'); timings = $response.timings } |
            ConvertTo-Json -Compress | Add-Content -LiteralPath $performancePath -Encoding UTF8
    }
    return $response.result
}

function Test-WordLiveFailure {
    param(
        [Parameter(Mandatory)][string]$Action,
        [hashtable]$Arguments = @{},
        [string]$MessagePattern = '.+'
    )
    try {
        Invoke-WordLiveCommand -Action $Action -Arguments $Arguments | Out-Null
    } catch {
        Assert-Qa ($_.Exception.Message -match $MessagePattern) "Błąd [$Action] nie pasuje do wzorca $MessagePattern. Otrzymano: $($_.Exception.Message)"
        return $_.Exception.Message
    }
    throw "ASSERT: [$Action] miał bezpiecznie odmówić operacji, ale zakończył się powodzeniem."
}

function Get-WordApplication {
    try {
        return [Runtime.InteropServices.Marshal]::GetActiveObject('Word.Application')
    } catch {
        $word = New-Object -ComObject Word.Application
        $word.Visible = $true
        return $word
    }
}

function Get-QaSession {
    if (-not (Test-Path -LiteralPath $script:SessionPath -PathType Leaf)) {
        throw 'Brak sesji QA. Najpierw uruchom etap 0.'
    }
    return Get-Content -LiteralPath $script:SessionPath -Raw | ConvertFrom-Json
}

function Save-QaSession {
    param([Parameter(Mandatory)]$Session)
    New-Item -ItemType Directory -Force -Path $script:ArtifactsDirectory | Out-Null
    $Session | ConvertTo-Json -Depth 20 | Set-Content -LiteralPath $script:SessionPath -Encoding UTF8
}

function Get-OrOpenQaDocument {
    param([Parameter(Mandatory)]$Session)
    $word = Get-WordApplication
    for ($index = 1; $index -le $word.Documents.Count; $index++) {
        $candidate = $word.Documents.Item($index)
        if ([string]::Equals([string]$candidate.FullName, [string]$Session.documentPath, [StringComparison]::OrdinalIgnoreCase)) {
            $candidate.Activate()
            return @{ Word = $word; Document = $candidate }
        }
        [Runtime.InteropServices.Marshal]::ReleaseComObject($candidate) | Out-Null
    }
    $document = $word.Documents.Open([string]$Session.documentPath)
    $document.Activate()
    return @{ Word = $word; Document = $document }
}

function Ensure-QaDocumentsOpen {
    param([Parameter(Mandatory)]$Session)

    $targets = @(
        [pscustomobject]@{ Name = [string]$Session.documentName; Path = [string]$Session.documentPath; Activate = $true },
        [pscustomobject]@{ Name = [string]$Session.guardName; Path = [string]$Session.guardPath; Activate = $false }
    )
    $listed = Invoke-WordLiveCommand 'list_documents'
    $openNames = @($listed.documents | ForEach-Object { [string]$_.document })
    $missing = @($targets | Where-Object { $_.Name -notin $openNames })
    if ($missing.Count -eq 0) { return }

    $word = Get-WordApplication
    try {
        foreach ($target in $missing) {
            if (-not (Test-Path -LiteralPath $target.Path -PathType Leaf)) {
                throw "Brakuje pliku dokumentu QA: $($target.Path). Uruchom ponownie etap 0."
            }

            Write-Host "[INFO] Otwieram brakujący dokument QA: $($target.Name)" -ForegroundColor Yellow
            $document = $null
            try {
                for ($index = 1; $index -le $word.Documents.Count; $index++) {
                    $candidate = $word.Documents.Item($index)
                    try {
                        if ([string]::Equals([string]$candidate.FullName, [string]$target.Path, [StringComparison]::OrdinalIgnoreCase)) {
                            $document = $candidate
                            $candidate = $null
                            break
                        }
                    } finally {
                        if ($candidate) { [Runtime.InteropServices.Marshal]::ReleaseComObject($candidate) | Out-Null }
                    }
                }
                if (-not $document) { $document = $word.Documents.Open([string]$target.Path) }
                if ($target.Activate) { $document.Activate() }
            } finally {
                if ($document) { [Runtime.InteropServices.Marshal]::ReleaseComObject($document) | Out-Null }
            }
        }
    } finally {
        if ($word) { [Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null }
    }

    for ($attempt = 1; $attempt -le 20; $attempt++) {
        Start-Sleep -Milliseconds 100
        $listed = Invoke-WordLiveCommand 'list_documents'
        $openNames = @($listed.documents | ForEach-Object { [string]$_.document })
        if (@($targets | Where-Object { $_.Name -notin $openNames }).Count -eq 0) { return }
    }
    throw 'Word Live Bridge nie zobaczył automatycznie otwartych dokumentów QA.'
}

function New-QaPng {
    param([Parameter(Mandatory)][string]$Path)
    Add-Type -AssemblyName System.Drawing
    $bitmap = New-Object Drawing.Bitmap 900, 500
    $graphics = [Drawing.Graphics]::FromImage($bitmap)
    try {
        $graphics.Clear([Drawing.Color]::White)
        $blue = New-Object Drawing.SolidBrush ([Drawing.Color]::FromArgb(29, 78, 216))
        $orange = New-Object Drawing.SolidBrush ([Drawing.Color]::FromArgb(234, 88, 12))
        $font = New-Object Drawing.Font 'Arial', 38, ([Drawing.FontStyle]::Bold)
        $pen = New-Object Drawing.Pen ([Drawing.Color]::DarkSlateGray), 9
        try {
            $graphics.FillRectangle($blue, 45, 55, 500, 125)
            $graphics.FillEllipse($orange, 620, 60, 190, 190)
            $graphics.DrawString('Word Live QA', $font, [Drawing.Brushes]::White, 75, 87)
            $graphics.DrawLine($pen, 100, 360, 790, 300)
        } finally {
            $pen.Dispose(); $font.Dispose(); $blue.Dispose(); $orange.Dispose()
        }
        $bitmap.Save($Path, [Drawing.Imaging.ImageFormat]::Png)
    } finally {
        $graphics.Dispose(); $bitmap.Dispose()
    }
}

function Get-WordLiveSnapshot {
    param([Parameter(Mandatory)][string]$Document)
    $text = Invoke-WordLiveCommand 'get_text' @{ document = $Document; scope = 'document' }
    $bytes = [Text.Encoding]::UTF8.GetBytes([string]$text.text)
    $sha = [Security.Cryptography.SHA256]::Create()
    try { $textHash = ([BitConverter]::ToString($sha.ComputeHash($bytes))).Replace('-', '').ToLowerInvariant() }
    finally { $sha.Dispose() }
    return [ordered]@{
        capturedAt = [DateTime]::UtcNow.ToString('o')
        textHash = $textHash
        characters = ([string]$text.text).Length
        pages = Invoke-WordLiveCommand 'get_pages' @{ document = $Document; includeText = $false }
        layout = Invoke-WordLiveCommand 'get_page_layout' @{ document = $Document }
        tables = Invoke-WordLiveCommand 'list_tables' @{ document = $Document }
        equations = Invoke-WordLiveCommand 'list_equations' @{ document = $Document }
        visuals = Invoke-WordLiveCommand 'list_visuals' @{ document = $Document }
        captions = Invoke-WordLiveCommand 'list_captions' @{ document = $Document }
        tablesOfFigures = Invoke-WordLiveCommand 'list_tables_of_figures' @{ document = $Document }
        tablesOfContents = Invoke-WordLiveCommand 'list_tables_of_contents' @{ document = $Document }
        comments = Invoke-WordLiveCommand 'list_comments' @{ document = $Document; includeReplies = $true }
        footnotes = Invoke-WordLiveCommand 'list_footnotes' @{ document = $Document }
        languageAudits = Invoke-WordLiveCommand 'list_language_audits' @{ document = $Document }
    }
}

function Save-QaSnapshot {
    param([Parameter(Mandatory)][string]$Name, [Parameter(Mandatory)]$Snapshot)
    New-Item -ItemType Directory -Force -Path $script:ArtifactsDirectory | Out-Null
    $path = Join-Path $script:ArtifactsDirectory "$Name.json"
    $Snapshot | ConvertTo-Json -Depth 40 | Set-Content -LiteralPath $path -Encoding UTF8
    return $path
}

function Get-StructuralInvariant {
    param([Parameter(Mandatory)]$Snapshot)
    return [ordered]@{
        tableCount = [int]$Snapshot.tables.count
        tables = @($Snapshot.tables.tables | ForEach-Object { [ordered]@{ rows = $_.rows; columns = $_.columns; preview = $_.preview } })
        equationCount = [int]$Snapshot.equations.totalEquations
        equations = @($Snapshot.equations.equations | ForEach-Object {
            [ordered]@{
                text = $_.text
                container = $_.container
                tableRows = $_.tableRows
                tableColumns = $_.tableColumns
                automaticNumbering = $_.automaticNumbering
                equationNumber = $_.equationNumber
            }
        })
        visualCount = [int]$Snapshot.visuals.count
        visuals = @($Snapshot.visuals.visuals | ForEach-Object {
            [ordered]@{
                kind = $_.kind
                widthCm = [Math]::Round([double]$_.widthCm, 2)
                heightCm = [Math]::Round([double]$_.heightCm, 2)
                alternativeText = $_.alternativeText
                title = $_.title
                chartType = $_.chartType
                chartTitle = $_.chartTitle
            }
        })
        captionCount = [int]$Snapshot.captions.count
        captions = @($Snapshot.captions.captions | ForEach-Object { [ordered]@{ label = $_.label; number = $_.number; text = $_.text } })
        footnoteCount = [int]$Snapshot.footnotes.count
        tocCount = [int]$Snapshot.tablesOfContents.count
        tableOfFiguresCount = [int]$Snapshot.tablesOfFigures.count
    }
}

function Assert-StructuralInvariant {
    param(
        [Parameter(Mandatory)]$Before,
        [Parameter(Mandatory)]$After,
        [string]$Context = 'operacji'
    )
    $beforeJson = Get-StructuralInvariant $Before | ConvertTo-Json -Depth 20 -Compress
    $afterJson = Get-StructuralInvariant $After | ConvertTo-Json -Depth 20 -Compress
    Assert-Qa ($beforeJson -eq $afterJson) "Struktura tabel, równań, wizualizacji, podpisów lub pól zmieniła się po $Context."
}

Export-ModuleMember -Function Assert-Qa, Ensure-WordLiveBridge, Invoke-WordLiveCommand, Test-WordLiveFailure, Get-WordApplication, `
    Get-QaSession, Save-QaSession, Get-OrOpenQaDocument, Ensure-QaDocumentsOpen, New-QaPng, Get-WordLiveSnapshot, Save-QaSnapshot, `
    Get-StructuralInvariant, Assert-StructuralInvariant
