[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$Room,
    [Parameter(Mandatory)][string]$Text,
    [Parameter(Mandatory)][int]$ExpectMembers
)
[ordered]@{ success = $false; evidence = 'export_read_only' } | ConvertTo-Json -Compress
