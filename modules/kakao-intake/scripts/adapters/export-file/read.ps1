[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$Room,
    [Parameter(Mandatory)][DateTimeOffset]$Since,
    [Parameter(Mandatory)][string]$Out,
    [Parameter(Mandatory)][string]$InputPath
)
. (Join-Path (Split-Path (Split-Path $PSScriptRoot)) 'common.ps1')

if ((Get-Item -LiteralPath $InputPath).Length -gt 10MB) {
    throw '10MB 이하의 내보낸 대화 파일을 준비해 주세요.'
}
$bytes = [IO.File]::ReadAllBytes($InputPath)
$decoder = $script:KakaoUtf8
$offset = 0
if ($bytes.Length -ge 2 -and $bytes[0] -eq 255 -and $bytes[1] -eq 254) {
    $decoder = New-Object Text.UnicodeEncoding($false, $true, $true)
    $offset = 2
} elseif ($bytes.Length -ge 2 -and $bytes[0] -eq 254 -and $bytes[1] -eq 255) {
    $decoder = New-Object Text.UnicodeEncoding($true, $true, $true)
    $offset = 2
} elseif ($bytes.Length -ge 3 -and $bytes[0] -eq 239 -and $bytes[1] -eq 187 -and $bytes[2] -eq 191) {
    $offset = 3
}
try {
    $decoded = $decoder.GetString($bytes, $offset, $bytes.Length - $offset)
} catch [Text.DecoderFallbackException] {
    if ($offset -gt 0) { throw }
    $decoder = [Text.Encoding]::GetEncoding(949,
        [Text.EncoderFallback]::ExceptionFallback, [Text.DecoderFallback]::ExceptionFallback)
    $decoded = $decoder.GetString($bytes)
}
$lines = $decoded -split '\r\n|\n|\r'
$headers = @("${Room} 님과 카카오톡 대화", "${Room}님과 카카오톡 대화", "${Room} 님과의 카카오톡 대화", "${Room} 카카오톡 대화")
if ($lines.Length -eq 0 -or [Array]::IndexOf($headers, $lines[0].Trim()) -lt 0) {
    throw '내보낸 파일 첫 줄의 방 이름과 방목록이 맞는지 확인해 주세요.'
}

$dayPattern = '^(?:-{3,}\s*)?(?<year>[0-9]{4})년\s*(?<month>[0-9]{1,2})월\s*(?<day>[0-9]{1,2})일(?:\s+[월화수목금토일]요일)?(?:\s*-{3,})?\s*$'
$messagePattern = '^\[(?<sender>[^\r\n]+?)\] \[(?<period>오전 |오후 )?(?<hour>[0-9]{1,2}):(?<minute>[0-9]{2})\](?: |$)(?<body>.*)$'
$date = $null
$current = $null
$lastTime = $null
$rows = New-Object 'System.Collections.Generic.List[object]'
foreach ($line in ($lines | Select-Object -Skip 1)) {
    $day = [regex]::Match($line, $dayPattern)
    $message = [regex]::Match($line, $messagePattern)
    $system = -not $message.Success -and $line -match '^.+님이 (?:들어왔습니다|나갔습니다|퇴장했습니다|.+님을 초대했습니다)\.$|^.+님을 내보냈습니다\.$|^메시지가 삭제되었습니다\.$'
    if ($day.Success) {
        $date = New-Object DateTime ([int]$day.Groups['year'].Value, [int]$day.Groups['month'].Value,
            [int]$day.Groups['day'].Value)
        $current = $null
        $lastTime = New-Object DateTimeOffset ($date, [TimeZoneInfo]::Local.GetUtcOffset($date))
    } elseif ($system) {
        if ($null -eq $date) { throw '날짜 없는 시스템 안내는 읽을 수 없습니다.' }
        if ($lastTime -ge $Since) {
            $rows.Add([pscustomobject]@{ room = $Room; sender = '[시스템]'; time = $lastTime.ToString('o', $script:KakaoCulture); text = $line; raw_id = 'system'; message_type = 'system'; time_source = 'previous_context' })
        }
        $current = $null
    } elseif ($message.Success) {
        if ($null -eq $date) { throw '날짜 줄을 확인할 수 없는 대화 형식입니다.' }
        $hour = [int]$message.Groups['hour'].Value
        $minute = [int]$message.Groups['minute'].Value
        $period = $message.Groups['period'].Value
        if ($minute -gt 59 -or $hour -gt 23 -or ($period -and ($hour -lt 1 -or $hour -gt 12))) {
            throw '내보낸 파일에 읽을 수 없는 시각이 있습니다.'
        }
        if ($period) {
            $hour = $hour % 12
            if ([string]::Equals($period, '오후 ', [StringComparison]::Ordinal)) { $hour += 12 }
        }
        $local = $date.AddHours($hour).AddMinutes($minute)
        $time = New-Object DateTimeOffset ($local, [TimeZoneInfo]::Local.GetUtcOffset($local))
        $lastTime = $time
        $current = [pscustomobject]@{
            room = $Room
            sender = $message.Groups['sender'].Value
            time = $time.ToString('o', $script:KakaoCulture)
            text = New-Object 'System.Collections.Generic.List[string]'
            raw_id = $null
            message_type = 'user'
        }
        $current.text.Add($message.Groups['body'].Value)
        if ($time -ge $Since) { $rows.Add($current) }
    } elseif ($null -ne $current) {
        $current.text.Add($line)
    } elseif ($line -notmatch '^\s*$|^저장한 날짜\s*:|^-{3,}$') {
        throw '내보낸 파일에서 알 수 없는 형식의 줄을 발견했습니다.'
    }
}

$occurrences = New-Object 'System.Collections.Generic.Dictionary[string,int]' ([StringComparer]::Ordinal)
$output = foreach ($row in $rows) {
    $row.text = ($row.text -join "`n").TrimEnd("`n")
    if ([string]::IsNullOrWhiteSpace($row.text)) { continue }
    $base = Get-KakaoHash $row.room $row.sender $row.time $row.text '' $row.message_type
    if (-not $occurrences.ContainsKey($base)) { $occurrences[$base] = 0 }
    $occurrences[$base]++
    $row | Add-Member -NotePropertyName occurrence -NotePropertyValue $occurrences[$base]
    $row.raw_id = Get-KakaoHash $row.room $row.sender $row.time $row.text ("occurrence:$($occurrences[$base])") $row.message_type
    ConvertTo-Json -InputObject $row -Compress
}
$content = ''
if ($null -ne $output) { $content = ($output -join "`n") + "`n" }
Write-KakaoAtomic ([IO.Path]::GetFullPath($Out)) $content
