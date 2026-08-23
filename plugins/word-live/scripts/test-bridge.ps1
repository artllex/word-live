$ErrorActionPreference = 'Stop'
$tokenPath = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'WordLive\bridge-token.txt'
if (-not (Test-Path -LiteralPath $tokenPath -PathType Leaf)) {
    throw 'Brak tokenu Word Live. Uruchom najpierw Word Live Bridge.'
}

$token = (Get-Content -LiteralPath $tokenPath -Raw).Trim()
$body = @{ action = 'status'; args = @{} } | ConvertTo-Json -Compress
$headers = @{ Authorization = "Bearer $token" }
Invoke-RestMethod -Uri 'http://127.0.0.1:8766/command' -Method Post -Headers $headers -ContentType 'application/json; charset=utf-8' -Body $body -TimeoutSec 10
