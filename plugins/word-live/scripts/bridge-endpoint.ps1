function Get-WordLiveEndpoint {
    param([string]$DataDirectory)
    if (-not $DataDirectory) {
        $DataDirectory = if ($env:WORD_LIVE_DATA_DIR) { $env:WORD_LIVE_DATA_DIR }
            else { Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'WordLive' }
    }
    $configFile = Join-Path $DataDirectory 'bridge-config.json'
    $port = 8766
    if (Test-Path -LiteralPath $configFile) {
        $config = Get-Content -LiteralPath $configFile -Raw | ConvertFrom-Json
        if ($null -eq $config.port -or $config.port -isnot [ValueType] -or
            $config.port -is [bool] -or $config.port -lt 1024 -or
            $config.port -gt 65535 -or $config.port -ne [Math]::Truncate([double]$config.port)) {
            throw "Invalid port in $configFile. Expected an integer between 1024 and 65535."
        }
        $port = [int]$config.port
    }
    [pscustomobject]@{ Port = $port; Url = "http://127.0.0.1:$port"; ConfigFile = $configFile }
}
