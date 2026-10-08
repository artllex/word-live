$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'bridge-endpoint.ps1')
$endpoint = Get-WordLiveEndpoint
$tokenPath = Join-Path (Split-Path $endpoint.ConfigFile) 'bridge-token.txt'
$health = Invoke-RestMethod -Uri ($endpoint.Url + '/health') -TimeoutSec 3
if ($health.ok -ne $true -or $health.service -ne 'Word Live Bridge') {
    throw "Port $($endpoint.Port) is occupied by another service, not Word Live Bridge."
}
if (-not (Test-Path -LiteralPath $tokenPath -PathType Leaf)) {
    throw 'Brak tokenu Word Live. Uruchom najpierw Word Live Bridge.'
}

$token = (Get-Content -LiteralPath $tokenPath -Raw).Trim()
$body = @{ action = 'status'; args = @{} } | ConvertTo-Json -Compress
$headers = @{ Authorization = "Bearer $token" }
Invoke-RestMethod -Uri ($endpoint.Url + '/command') -Method Post -Headers $headers -ContentType 'application/json; charset=utf-8' -Body $body -TimeoutSec 10
