[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$Room,
    [Parameter(Mandatory)][DateTimeOffset]$Since,
    [Parameter(Mandatory)][string]$Out,
    [Parameter(Mandatory)][string]$InputPath
)
. (Join-Path (Split-Path (Split-Path $PSScriptRoot)) 'common.ps1')

$fixture = Read-KakaoJson $InputPath
$rows = foreach ($message in $fixture.messages) {
    if ([string]::Equals($message.room, $Room, [StringComparison]::Ordinal) -and (ConvertTo-KakaoTime $message.time) -ge $Since) {
        ConvertTo-Json -InputObject $message -Depth 5 -Compress
    }
}
$content = ''
if ($null -ne $rows) { $content = ($rows -join "`n") + "`n" }
Write-KakaoAtomic ([IO.Path]::GetFullPath($Out)) $content
