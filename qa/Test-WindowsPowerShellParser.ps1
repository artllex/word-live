[CmdletBinding()]
param(
    [Parameter(Mandatory = $true, Position = 0, ValueFromRemainingArguments = $true)]
    [string[]]$Paths
)

$ErrorActionPreference = 'Stop'
$hasErrors = $false

foreach ($path in $Paths) {
    $tokens = $null
    $parseErrors = $null
    [System.Management.Automation.Language.Parser]::ParseFile(
        $path,
        [ref]$tokens,
        [ref]$parseErrors
    ) | Out-Null

    if ($parseErrors.Count -gt 0) {
        $hasErrors = $true
        foreach ($parseError in $parseErrors) {
            Write-Error "$path`: $($parseError.Message)"
        }
    }
}

if ($hasErrors) { exit 1 }
