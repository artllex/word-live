$ErrorActionPreference = 'Stop'
$plugin = Join-Path (Split-Path -Parent $PSScriptRoot) 'plugins\word-live'
$testRoot = Join-Path ([IO.Path]::GetTempPath()) ('word-live-installer-test-' + [guid]::NewGuid().ToString())
$files = Get-Content -LiteralPath (Join-Path $plugin 'bridge\package-files.json') -Raw | ConvertFrom-Json
try {
    $first = & (Join-Path $plugin 'scripts\install-bridge.ps1') -InstallRoot $testRoot -NoStart -SkipShortcuts
    if (-not $first.Installed) { throw 'Fresh installation failed.' }
    $second = & (Join-Path $plugin 'scripts\install-bridge.ps1') -InstallRoot $testRoot -NoStart -SkipShortcuts
    if (-not $second.Installed) { throw 'Repeat installation failed.' }
    foreach ($name in $files) {
        $expected = (Get-FileHash -LiteralPath (Join-Path $plugin "bridge\publish\$name")).Hash
        $actual = (Get-FileHash -LiteralPath (Join-Path $testRoot "app\$name")).Hash
        if ($actual -ne $expected) { throw "Copy differs: $name" }
    }
    Write-Host 'PASS: Windows PowerShell fresh/repeat install and shared package hashes.'
} finally {
    # Only known files inside this uniquely created test directory.
    foreach ($name in $files) {
        $target = Join-Path $testRoot "app\$name"
        if (Test-Path -LiteralPath $target) { Remove-Item -LiteralPath $target }
    }
    if (Test-Path -LiteralPath (Join-Path $testRoot 'app')) { [IO.Directory]::Delete((Join-Path $testRoot 'app')) }
    if (Test-Path -LiteralPath $testRoot) { [IO.Directory]::Delete($testRoot) }
}
