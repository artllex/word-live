[CmdletBinding()]
param([switch]$PurgeToken)

$ErrorActionPreference = 'Stop'
$localRoot = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'WordLive'
$destinationDirectory = Join-Path $localRoot 'app'
$launcher = Join-Path $destinationDirectory 'WordLiveBridge.dll'

$resolvedLocalRoot = [IO.Path]::GetFullPath($localRoot).TrimEnd('\') + '\'
$resolvedDestination = [IO.Path]::GetFullPath($destinationDirectory).TrimEnd('\') + '\'
if (-not $resolvedDestination.StartsWith($resolvedLocalRoot, [StringComparison]::OrdinalIgnoreCase)) {
    throw 'Nieprawidłowa ścieżka docelowa deinstalacji.'
}

Get-CimInstance Win32_Process -Filter "Name = 'dotnet.exe'" -ErrorAction SilentlyContinue |
    Where-Object { $_.CommandLine -and $_.CommandLine.IndexOf($launcher, [StringComparison]::OrdinalIgnoreCase) -ge 0 } |
    ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }

$shortcutPaths = @(
    (Join-Path ([Environment]::GetFolderPath('Programs')) 'Word Live Bridge.lnk'),
    (Join-Path ([Environment]::GetFolderPath('Startup')) 'Word Live Bridge.lnk')
)
foreach ($shortcut in $shortcutPaths) {
    if (Test-Path -LiteralPath $shortcut -PathType Leaf) {
        Remove-Item -LiteralPath $shortcut -Force
    }
}

if (Test-Path -LiteralPath $destinationDirectory -PathType Container) {
    Remove-Item -LiteralPath $destinationDirectory -Recurse -Force
}

if ($PurgeToken) {
    $tokenPath = Join-Path $localRoot 'bridge-token.txt'
    if (Test-Path -LiteralPath $tokenPath -PathType Leaf) {
        Remove-Item -LiteralPath $tokenPath -Force
    }
}

[pscustomobject]@{
    Uninstalled = $true
    TokenPreserved = -not $PurgeToken
}
