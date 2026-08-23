[CmdletBinding()]
param(
    [switch]$NoStartup,
    [switch]$NoStart,
    [switch]$SkipShortcuts,
    [string]$InstallRoot
)

$ErrorActionPreference = 'Stop'

$pluginRoot = Split-Path -Parent $PSScriptRoot
$sourceDirectory = Join-Path $pluginRoot 'bridge\publish'
$localRoot = if ($InstallRoot) {
    [IO.Path]::GetFullPath($InstallRoot)
}
else {
    Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'WordLive'
}
$destinationDirectory = Join-Path $localRoot 'app'
$expectedFiles = @(
    'WordLiveBridge.dll',
    'WordLiveBridge.runtimeconfig.json',
    'StartWordLiveBridge.vbs'
)

$resolvedLocalRoot = [IO.Path]::GetFullPath($localRoot).TrimEnd('\') + '\'
$resolvedDestination = [IO.Path]::GetFullPath($destinationDirectory).TrimEnd('\') + '\'
if (-not $resolvedDestination.StartsWith($resolvedLocalRoot, [StringComparison]::OrdinalIgnoreCase)) {
    throw 'Nieprawidłowa ścieżka docelowa instalacji.'
}

foreach ($file in $expectedFiles) {
    $source = Join-Path $sourceDirectory $file
    if (-not (Test-Path -LiteralPath $source -PathType Leaf)) {
        throw "Brakuje pliku pakietu: $source"
    }
}

$installedBridge = Join-Path $destinationDirectory 'WordLiveBridge.dll'
try {
    $runningBridges = @(Get-CimInstance Win32_Process -Filter "Name = 'dotnet.exe'" -ErrorAction Stop |
        Where-Object {
            $_.CommandLine -and
            $_.CommandLine.IndexOf($installedBridge, [StringComparison]::OrdinalIgnoreCase) -ge 0
        })
    foreach ($runningBridge in $runningBridges) {
        Stop-Process -Id $runningBridge.ProcessId -Force -ErrorAction Stop
    }
    if ($runningBridges.Count -gt 0) {
        Start-Sleep -Milliseconds 500
    }
}
catch {
    Write-Warning 'Nie udało się automatycznie zatrzymać poprzedniej wersji mostu. Jeśli aktualizacja pliku się nie powiedzie, zakończ Word Live Bridge z ikony w zasobniku i uruchom instalator ponownie.'
}

New-Item -ItemType Directory -Path $destinationDirectory -Force | Out-Null
foreach ($file in $expectedFiles) {
    Copy-Item -LiteralPath (Join-Path $sourceDirectory $file) -Destination (Join-Path $destinationDirectory $file) -Force
}

$wscript = Join-Path $env:WINDIR 'System32\wscript.exe'
$launcher = Join-Path $destinationDirectory 'StartWordLiveBridge.vbs'
$shell = New-Object -ComObject WScript.Shell

function New-WordLiveShortcut {
    param([Parameter(Mandatory)][string]$Path)

    $shortcut = $shell.CreateShortcut($Path)
    $shortcut.TargetPath = $wscript
    $shortcut.Arguments = '"' + $launcher + '"'
    $shortcut.WorkingDirectory = $destinationDirectory
    $shortcut.Description = 'Word Live Bridge — bezpośrednia edycja otwartego dokumentu Worda'
    $shortcut.WindowStyle = 7
    $shortcut.Save()
}

if (-not $SkipShortcuts) {
    $programsDirectory = [Environment]::GetFolderPath('Programs')
    $programShortcut = Join-Path $programsDirectory 'Word Live Bridge.lnk'
    New-WordLiveShortcut -Path $programShortcut

    if (-not $NoStartup) {
        $startupDirectory = [Environment]::GetFolderPath('Startup')
        $startupShortcut = Join-Path $startupDirectory 'Word Live Bridge.lnk'
        New-WordLiveShortcut -Path $startupShortcut
    }
}

if (-not $NoStart) {
    Start-Process -FilePath $wscript -ArgumentList ('"' + $launcher + '"') -WindowStyle Hidden
    Start-Sleep -Milliseconds 800
}

$health = $false
if (-not $NoStart) {
    try {
        $response = Invoke-RestMethod -Uri 'http://127.0.0.1:8766/health' -Method Get -TimeoutSec 3
        $health = [bool]$response.ok
    }
    catch {
        $health = $false
    }
}

[pscustomobject]@{
    Installed = $true
    Location = $destinationDirectory
    StartsWithWindows = -not $NoStartup -and -not $SkipShortcuts
    Running = $health
}
