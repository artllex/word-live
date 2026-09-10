$ErrorActionPreference = 'Stop'
$pluginRoot = Split-Path -Parent $PSScriptRoot
$bridgeDirectory = Join-Path $pluginRoot 'bridge'
$publishDirectory = Join-Path $bridgeDirectory 'publish'

$cscCandidates = @(
    'C:\Program Files (x86)\Microsoft Visual Studio\2022\BuildTools\MSBuild\Current\Bin\Roslyn\csc.exe',
    'C:\Program Files\Microsoft Visual Studio\2022\Community\MSBuild\Current\Bin\Roslyn\csc.exe',
    'C:\Program Files\Microsoft Visual Studio\2022\Professional\MSBuild\Current\Bin\Roslyn\csc.exe'
)
$csc = $cscCandidates | Where-Object { Test-Path -LiteralPath $_ -PathType Leaf } | Select-Object -First 1
if (-not $csc) {
    throw 'Nie znaleziono kompilatora C# z Visual Studio 2022 Build Tools.'
}

$netPackRoot = 'C:\Program Files\dotnet\packs\Microsoft.NETCore.App.Ref'
$desktopPackRoot = 'C:\Program Files\dotnet\packs\Microsoft.WindowsDesktop.App.Ref'
$netVersion = Get-ChildItem -LiteralPath $netPackRoot -Directory | Sort-Object { [version]$_.Name } -Descending | Select-Object -First 1
$desktopVersion = Get-ChildItem -LiteralPath $desktopPackRoot -Directory | Sort-Object { [version]$_.Name } -Descending | Select-Object -First 1
if (-not $netVersion -or -not $desktopVersion) {
    throw 'Nie znaleziono pakietów referencyjnych .NET Desktop.'
}

$netRef = Join-Path $netVersion.FullName 'ref\net6.0'
$desktopRef = Join-Path $desktopVersion.FullName 'ref\net6.0'
$netFiles = @(Get-ChildItem -LiteralPath $netRef -Filter '*.dll')
$netNames = @($netFiles | ForEach-Object Name)
$references = @($netFiles | ForEach-Object { '/reference:' + $_.FullName })
$references += @(Get-ChildItem -LiteralPath $desktopRef -Filter '*.dll' |
    Where-Object Name -NotIn $netNames |
    ForEach-Object { '/reference:' + $_.FullName })
$sources = @(Get-ChildItem -LiteralPath $bridgeDirectory -Filter '*.cs' | ForEach-Object FullName)

New-Item -ItemType Directory -Path $publishDirectory -Force | Out-Null
& $csc /nologo /noconfig /nostdlib+ /langversion:latest /nullable:enable /deterministic+ /target:winexe /platform:x64 `
    ('/out:' + (Join-Path $publishDirectory 'WordLiveBridge.dll')) ('/win32icon:' + (Join-Path $pluginRoot 'assets\word-live.ico')) /main:WordLiveBridge.Program $references $sources
if ($LASTEXITCODE -ne 0) {
    throw "Kompilacja Word Live Bridge nie powiodła się (kod $LASTEXITCODE)."
}

Copy-Item -LiteralPath (Join-Path $pluginRoot 'assets\word-live.ico') -Destination (Join-Path $publishDirectory 'word-live.ico') -Force
Write-Output (Join-Path $publishDirectory 'WordLiveBridge.dll')
