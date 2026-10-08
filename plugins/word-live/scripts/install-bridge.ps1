[CmdletBinding()]
param(
    [switch]$NoStartup = $true,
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
. (Join-Path $PSScriptRoot 'bridge-endpoint.ps1')
$endpoint = Get-WordLiveEndpoint -DataDirectory $localRoot
$expectedFiles = Get-Content -LiteralPath (Join-Path $pluginRoot 'bridge\package-files.json') -Raw | ConvertFrom-Json
if (-not $expectedFiles.Count -or @($expectedFiles | Sort-Object -Unique).Count -ne $expectedFiles.Count) {
    throw 'Nieprawidłowa lista plików mostu.'
}
foreach ($file in $expectedFiles) {
    if ($file -isnot [string] -or $file -notmatch '^[A-Za-z0-9][A-Za-z0-9._-]*$') { throw 'Nieprawidłowa nazwa pliku mostu.' }
}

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
    if ($runningBridges.Count -gt 0) {
        $stopSignal = $null
        if (-not [Threading.EventWaitHandle]::TryOpenExisting('Local\WordLiveBridge-5B64FA8D-127F-47B7-9B56-90889EAE37D8-Stop', [ref]$stopSignal)) {
            throw 'Starszą wersję Word Live Bridge zakończ jednorazowo z ikony w zasobniku. Instalator nie przerwie operacji Worda.'
        }
        try { [void]$stopSignal.Set() } finally { $stopSignal.Dispose() }
        foreach ($runningBridge in $runningBridges) {
            $bridgeProcess = Get-Process -Id $runningBridge.ProcessId -ErrorAction SilentlyContinue
            if ($bridgeProcess -and -not $bridgeProcess.WaitForExit(45000)) {
                throw 'Most nadal pracuje po 45 sekundach. Instalacja została przerwana bez wymuszania zamknięcia.'
            }
        }
    }
}
catch {
    throw
}

New-Item -ItemType Directory -Path $destinationDirectory -Force | Out-Null
foreach ($file in $expectedFiles) {
    Copy-Item -LiteralPath (Join-Path $sourceDirectory $file) -Destination (Join-Path $destinationDirectory $file) -Force
    if ((Get-FileHash -LiteralPath (Join-Path $sourceDirectory $file)).Hash -ne
        (Get-FileHash -LiteralPath (Join-Path $destinationDirectory $file)).Hash) {
        throw "Weryfikacja kopii nie powiodła się: $file"
    }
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
    $shortcut.IconLocation = (Join-Path $destinationDirectory 'word-live.ico') + ',0'
    $shortcut.WindowStyle = 7
    $shortcut.Save()
}

if (-not $SkipShortcuts) {
    if ($NoStartup) {
        $oldStartup = Join-Path ([Environment]::GetFolderPath('Startup')) 'Word Live Bridge.lnk'
        if (Test-Path -LiteralPath $oldStartup) {
            Move-Item -LiteralPath $oldStartup -Destination (Join-Path $destinationDirectory ('startup-backup-' + [guid]::NewGuid().ToString() + '.lnk'))
        }
    }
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
        $response = Invoke-RestMethod -Uri ($endpoint.Url + '/health') -Method Get -TimeoutSec 3
        $health = $response.ok -eq $true -and $response.service -eq 'Word Live Bridge'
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
    Endpoint = $endpoint.Url
}
