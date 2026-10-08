param(
    [switch]$SkipBuild,
    [switch]$StrictTooling
)

$ErrorActionPreference = 'Stop'
$qaRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$repositoryRoot = Split-Path -Parent $qaRoot
$pluginRoot = Join-Path $repositoryRoot 'plugins\word-live'
$bridgeDll = Join-Path $pluginRoot 'bridge\publish\WordLiveBridge.dll'
$serverPath = Join-Path $pluginRoot 'mcp\server.mjs'
$contractTest = Join-Path $qaRoot 'Test-McpContract.mjs'
$script:passed = 0
$script:warnings = 0

function Complete-Test([string]$Name, [scriptblock]$Action) {
    Write-Host "[TEST] $Name" -ForegroundColor Cyan
    $global:LASTEXITCODE = 0
    & $Action
    if ($LASTEXITCODE -ne 0) { throw "$Name zakończył się kodem $LASTEXITCODE." }
    $script:passed++
    Write-Host "[PASS] $Name" -ForegroundColor Green
}

function Find-Executable([string]$Name, [string[]]$Candidates) {
    $command = Get-Command $Name -ErrorAction SilentlyContinue
    if ($command) { return $command.Source }
    foreach ($candidate in $Candidates) {
        if ($candidate -and (Test-Path -LiteralPath $candidate -PathType Leaf)) { return $candidate }
    }
    return $null
}

$node = Find-Executable 'node' @(
    $env:CODEX_MCP_NODE_PATH,
    $env:CODEX_BROWSER_USE_NODE_PATH,
    'C:\Program Files\nodejs\node.exe',
    (Join-Path $env:USERPROFILE '.cache\codex-runtimes\codex-primary-runtime\dependencies\node\bin\node.exe')
)
$dotnet = Find-Executable 'dotnet' @('C:\Program Files\dotnet\dotnet.exe')
if (-not $node) { throw 'Nie znaleziono Node.js. Ustaw CODEX_MCP_NODE_PATH albo dodaj node do PATH.' }
if (-not $dotnet) { throw 'Nie znaleziono dotnet. Zainstaluj .NET 6 Desktop Runtime/SDK.' }

Push-Location $repositoryRoot
try {
    if (-not $SkipBuild) {
        Complete-Test 'kompilacja dystrybuowanego mostu' {
            & (Join-Path $pluginRoot 'scripts\build-bridge.ps1') | Out-Host
        }
    }

    Complete-Test 'testy jednostkowe mostu' {
        $raw = & $dotnet $bridgeDll --self-test
        if ($LASTEXITCODE -ne 0) { throw 'Self-test mostu nie uruchomił się.' }
        $result = $raw | ConvertFrom-Json
        if (-not $result.ok) { throw "Self-test mostu zwrócił: $raw" }
        $required = @(
            'safeComExecution', 'editTransactions', 'performanceTimings', 'boundedQueue',
            'documentSelection', 'tableSupport', 'formattingSupport', 'structureSupport',
            'typographySupport', 'equationSupport', 'safeTextReplacement', 'visualSupport',
            'captionSupport', 'commentSupport', 'languageReviewSupport'
        )
        foreach ($property in $required) {
            if (-not $result.$property) { throw "Moduł $property nie przeszedł self-testu." }
        }
        $result | ConvertTo-Json -Depth 5 | Write-Host
    }

    Complete-Test 'składnia serwera MCP' {
        & $node --check $serverPath
    }

    Complete-Test 'konfigurowalny port i odrzucenie obcej usługi' {
        & $node (Join-Path $qaRoot 'Test-BridgeEndpoint.mjs')
    }

    Complete-Test 'instalacja mostu przy pierwszym użyciu' {
        & $node (Join-Path $qaRoot 'Test-BridgeSetup.mjs')
    }

    Complete-Test 'cache diagnostyki i równoczesne odczyty' {
        & $node (Join-Path $qaRoot 'Test-ProbeCache.mjs')
    }

    Complete-Test 'zwięzłe odpowiedzi zachowują wynik i ostrzeżenia' {
        & $node (Join-Path $qaRoot 'Test-ResponseFormat.mjs')
    }

    Complete-Test 'instalator Windows i wspólna lista pakietu' {
        & (Join-Path $qaRoot 'Test-BridgeInstaller.ps1')
    }

    Complete-Test 'kontrakt MCP i kompletność mapowania 69 narzędzi' {
        & $node $contractTest
    }

    Complete-Test 'pokrycie wszystkich narzędzi przez etapy integracyjne' {
        $serverSelfTest = & $node $serverPath --self-test | ConvertFrom-Json
        if (-not $serverSelfTest.usageTelemetry) { throw 'Telemetria tokenów MCP nie przeszła self-testu.' }
        $stageSource = Get-Content -LiteralPath (Join-Path $qaRoot 'Run-LiveStage.ps1') -Raw
        $calledActions = @(
            [regex]::Matches($stageSource, "(?:Invoke-WordLiveCommand|Test-WordLiveFailure)\s+'([^']+)'", 'IgnoreCase') |
                ForEach-Object { $_.Groups[1].Value } |
                Sort-Object -Unique
        )
        $localOnlyTools = @('word_get_usage', 'word_manage_bridge')
        $expectedActions = @($serverSelfTest.tools | Where-Object { $_ -notin $localOnlyTools } | ForEach-Object {
            if ($_ -eq 'word_live_status') { 'status' } else { $_ -replace '^word_', '' }
        })
        $missing = @($expectedActions | Where-Object { $_ -notin $calledActions })
        $extra = @($calledActions | Where-Object { $_ -notin $expectedActions })
        if ($missing.Count -or $extra.Count) {
            throw "Brakujące akcje: $($missing -join ', '); nieznane akcje: $($extra -join ', ')."
        }
        if ($calledActions.Count -ne 67) { throw "Oczekiwano pokrycia 67 akcji mostu, otrzymano $($calledActions.Count)." }
    }

    Complete-Test 'zgodność skryptów z Windows PowerShell 5.1' {
        $legacyParserProbe = Join-Path $qaRoot 'Test-WindowsPowerShellParser.ps1'
        $powershellFiles = @(
            (Join-Path $qaRoot 'Run-StaticTests.ps1'),
            (Join-Path $qaRoot 'Run-LiveStage.ps1'),
            (Join-Path $qaRoot 'WordLiveQa.psm1'),
            $legacyParserProbe
        )
        foreach ($file in $powershellFiles) {
            $bytes = [IO.File]::ReadAllBytes($file)
            if ($bytes.Length -lt 3 -or $bytes[0] -ne 0xEF -or $bytes[1] -ne 0xBB -or $bytes[2] -ne 0xBF) {
                throw "$file musi być zapisany jako UTF-8 z BOM dla Windows PowerShell 5.1."
            }
        }
        $legacyPowerShell = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
        if (Test-Path -LiteralPath $legacyPowerShell -PathType Leaf) {
            & $legacyPowerShell -NoLogo -NoProfile -NonInteractive -File $legacyParserProbe $powershellFiles
            if ($LASTEXITCODE -ne 0) { throw 'Parser Windows PowerShell 5.1 odrzucił co najmniej jeden skrypt.' }
        } elseif ($StrictTooling) {
            throw 'Nie znaleziono Windows PowerShell 5.1 wymaganego przez -StrictTooling.'
        }
    }

    Complete-Test 'manifest i pliki wejściowe wtyczki' {
        $manifestPath = Join-Path $pluginRoot '.codex-plugin\plugin.json'
        $manifest = Get-Content -LiteralPath $manifestPath -Raw | ConvertFrom-Json
        if ($manifest.name -ne 'word-live') { throw 'Nazwa manifestu nie odpowiada katalogowi wtyczki.' }
        if (-not $manifest.version -or -not $manifest.mcpServers -or -not $manifest.skills) {
            throw 'Manifest nie zawiera wersji, mcpServers lub skills.'
        }
        $mcp = Get-Content -LiteralPath (Join-Path $pluginRoot '.mcp.json') -Raw | ConvertFrom-Json
        if (-not $mcp.mcpServers.word_live) { throw 'Brakuje definicji serwera word_live.' }
        $skill = Get-Content -LiteralPath (Join-Path $pluginRoot 'skills\word-live\SKILL.md') -Raw
        if ($skill -notmatch '(?s)^---\s+name:\s*word-live\s+description:.*?---') {
            throw 'SKILL.md nie ma prawidłowego nagłówka word-live.'
        }
    }

    $git = Find-Executable 'git' @(
        (Join-Path $env:USERPROFILE '.cache\codex-runtimes\codex-primary-runtime\dependencies\native\git\cmd\git.exe')
    )
    if ($git) {
        Complete-Test 'kontrola białych znaków Git' {
            & $git diff --check
        }
    } elseif ($StrictTooling) {
        throw 'Nie znaleziono Git wymaganego przez -StrictTooling.'
    } else {
        $script:warnings++
        Write-Warning 'Pominięto git diff --check, ponieważ Git nie jest dostępny.'
    }

    Write-Host "`nWynik: PASS ($script:passed testów, $script:warnings ostrzeżeń)." -ForegroundColor Green
} finally {
    Pop-Location
}
