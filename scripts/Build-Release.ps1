param([string]$Ref = 'HEAD')
$ErrorActionPreference = 'Stop'
$repository = Split-Path -Parent $PSScriptRoot
Push-Location $repository
try {
    $commit = (& git rev-parse --verify "$Ref^{commit}").Trim()
    if ($LASTEXITCODE -ne 0) { throw 'Invalid release commit.' }
    $manifest = (& git show "${commit}:plugins/word-live/.codex-plugin/plugin.json") | ConvertFrom-Json
    $version = $manifest.version -replace '[^A-Za-z0-9.+-]', '_'
    $destination = Join-Path $repository "dist\$version-$($commit.Substring(0, 8))"
    if (Test-Path -LiteralPath $destination) { throw "Already exists: $destination" }
    New-Item -ItemType Directory -Path $destination | Out-Null
    $archive = Join-Path $destination "Word-Live-$version-windows-x64.zip"
    & git archive --format=zip "--prefix=Word-Live/" "--output=$archive" $commit
    if ($LASTEXITCODE -ne 0) { throw 'git archive failed.' }
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [IO.Compression.ZipFile]::OpenRead($archive)
    try {
        $bad = @($zip.Entries | Where-Object {
            $_.FullName -match '(?i)(bridge-token\.txt|qa/artifacts/|\.log$|\.docx$|\.pdf$|/\.git/)'
        })
        if ($bad.Count) { throw 'Release archive contains excluded runtime/test data.' }
        foreach ($required in @('LICENSE', 'INSTALL.md', 'Install Word Live.cmd', 'plugins/word-live/bridge/publish/WordLiveBridge.dll')) {
            if (-not $zip.GetEntry("Word-Live/$required")) { throw "Missing: $required" }
        }
    } finally { $zip.Dispose() }
    $hash = (Get-FileHash -LiteralPath $archive -Algorithm SHA256).Hash.ToLowerInvariant()
    "$hash  $([IO.Path]::GetFileName($archive))" | Set-Content -LiteralPath (Join-Path $destination 'SHA256SUMS.txt') -Encoding ascii
    Write-Output "Commit: $commit"
    Write-Output "Archive: $archive"
    Write-Output "SHA256: $hash"
} finally { Pop-Location }
