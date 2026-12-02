[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$Room,
    [Parameter(Mandatory)][string]$Text,
    [Parameter(Mandatory)][int]$ExpectMembers
)
[ordered]@{ success = $false; evidence = 'not_verified' } | ConvertTo-Json -Compress
