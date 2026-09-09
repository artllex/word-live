[CmdletBinding()]
param([switch]$SkipCodexRegistration)

$ErrorActionPreference = 'Stop'
$marketplaceRoot = $PSScriptRoot
$pluginRoot = Join-Path $marketplaceRoot 'plugins\word-live'
$bridgeInstaller = Join-Path $pluginRoot 'scripts\install-bridge.ps1'

Write-Host 'Instalowanie Word Live Bridge...' -ForegroundColor Cyan
$bridgeResult = & $bridgeInstaller
$bridgeResult | Format-List

$pluginPageOpened = $false
if (-not $SkipCodexRegistration) {
    $marketplaceJson = Join-Path $marketplaceRoot '.agents\plugins\marketplace.json'
    if (Test-Path -LiteralPath $marketplaceJson -PathType Leaf) {
        $absoluteMarketplaceJson = [IO.Path]::GetFullPath($marketplaceJson)
        $encodedMarketplaceJson = [Uri]::EscapeDataString($absoluteMarketplaceJson)
        $pluginUri = "codex://plugins/word-live?marketplacePath=$encodedMarketplaceJson"

        try {
            Start-Process -FilePath $pluginUri -ErrorAction Stop
            $pluginPageOpened = $true
            Write-Host 'Otworzyłem stronę Word Live w Codex. Wybierz Aktualizuj lub Zainstaluj ponownie.' -ForegroundColor Cyan
        }
        catch {
            Write-Warning 'Nie udało się automatycznie otworzyć strony wtyczki w Codex.'
            Write-Host 'Otwórz ten adres ręcznie:'
            Write-Host $pluginUri
        }
    }
    else {
        Write-Warning 'Nie znaleziono pliku marketplace.json. Most został zainstalowany, ale strony wtyczki nie można otworzyć automatycznie.'
    }
}

Write-Host ''
Write-Host 'Word Live Bridge jest gotowy.' -ForegroundColor Green
if ($bridgeResult.Running) {
    if ($bridgeResult.StartsWithWindows) {
        Write-Host 'Most działa teraz i będzie uruchamiany automatycznie z Windowsem.'
    } else {
        Write-Host 'Most działa teraz. Przy kolejnych sesjach rozszerzenie uruchomi go na żądanie.'
    }
}
if ($pluginPageOpened) {
    Write-Host 'Most jest zaktualizowany. Dokończ aktualizację wtyczki w otwartym oknie Codex.'
}
Write-Host 'Uruchom nową rozmowę w Codex, aby pojawiły się nowe narzędzia.' -ForegroundColor Yellow
