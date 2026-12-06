[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$Room,
    [Parameter(Mandatory)][DateTimeOffset]$Since,
    [Parameter(Mandatory)][string]$Out,
    [ValidateRange(1, 2147483647)][int]$ExpectMembers
)

. (Join-Path (Split-Path (Split-Path $PSScriptRoot)) 'common.ps1')
. (Join-Path $PSScriptRoot 'window.ps1')

. (Join-Path $PSScriptRoot 'versions.ps1')
$versions = @(Get-KakaoUiaVersions)
Write-KakaoAtomic ([IO.Path]::GetFullPath($Out + '.meta.json')) (ConvertTo-Json -InputObject @{ kakao_versions = $versions } -Depth 4 -Compress)
$target = Get-KakaoUiaRoom $Room
Write-KakaoAtomic ([IO.Path]::GetFullPath($Out + '.meta.json')) (ConvertTo-Json -InputObject @{ kakao_versions = $versions; screen_scale = (Get-KakaoField $target 'screen_scale') } -Depth 4 -Compress)
if ($PSBoundParameters.ContainsKey('ExpectMembers') -and $target.members -ne $ExpectMembers) {
    throw '등록한 인원 수와 카카오톡 방의 참여자 수가 다릅니다. 관리자에게 확인해 주세요.'
}
# 정리에서는 내 접힌 긴 글의 앞부분도 잘린 내 글로 남긴다.
$lines = @(Get-KakaoUiaRows $target -IncludeFoldedSelf | Where-Object { (ConvertTo-KakaoTime $_.time) -ge $Since } |
    ForEach-Object { ConvertTo-Json -InputObject $_ -Compress })
$content = ''
if ($lines.Count -gt 0) { $content = ($lines -join "`n") + "`n" }
Write-KakaoAtomic ([IO.Path]::GetFullPath($Out)) $content
