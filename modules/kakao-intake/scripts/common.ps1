Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
$script:KakaoUtf8 = New-Object System.Text.UTF8Encoding($false, $true)
$script:KakaoCulture = [Globalization.CultureInfo]::InvariantCulture
$script:KakaoJsonDateKind = (Get-Command ConvertFrom-Json).Parameters.ContainsKey('DateKind')

function ConvertFrom-KakaoJson {
    param([string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { throw 'JSON 내용이 비어 있습니다.' }
    if ($script:KakaoJsonDateKind) { return (ConvertFrom-Json -InputObject $Text -DateKind String) }
    return (ConvertFrom-Json -InputObject $Text)
}

function Read-KakaoJson {
    param([string]$Path)
    ConvertFrom-KakaoJson ([IO.File]::ReadAllText($Path, $script:KakaoUtf8))
}

function Read-KakaoJsonLines {
    param([string]$Path)
    if (-not [IO.File]::Exists($Path)) { return }
    foreach ($line in [IO.File]::ReadLines($Path, $script:KakaoUtf8)) {
        if (-not [string]::IsNullOrWhiteSpace($line)) { ConvertFrom-KakaoJson $line }
    }
}

function Get-KakaoField {
    param($Object, [string]$Name, $Default = $null)
    if ($null -ne $Object) {
        $property = $Object.PSObject.Properties[$Name]
        if ($null -ne $property) { return ,$property.Value }
    }
    return ,$Default
}

function Get-KakaoFlag {
    param($Object, [string]$Name, [bool]$Default)
    $value = Get-KakaoField $Object $Name $Default
    if ($value -isnot [bool]) { throw '켜기와 끄기 설정에는 true 또는 false를 써 주세요.' }
    return $value
}

function Test-KakaoInteger {
    param($Value, [int]$Minimum, [int]$Maximum = [int]::MaxValue)
    return (($Value -is [int] -or $Value -is [long]) -and $Value -ge $Minimum -and $Value -le $Maximum)
}

function Write-KakaoAtomic {
    param([string]$Path, [AllowEmptyString()][string]$Text)
    $temp = "$Path.$([Guid]::NewGuid().ToString('N')).tmp"
    try {
        [IO.File]::WriteAllText($temp, $Text, $script:KakaoUtf8)
        if ([IO.File]::Exists($Path)) {
            $previous = "$temp.bak"
            [IO.File]::Replace($temp, $Path, $previous)
            [IO.File]::Delete($previous)
        } else {
            [IO.File]::Move($temp, $Path)
        }
    } finally {
        [IO.File]::Delete($temp)
    }
}

function Add-KakaoJournal {
    param([string]$Path, $Record)
    $line = (ConvertTo-Json -InputObject $Record -Depth 10 -Compress) + "`n"
    $file = [IO.File]::Open($Path, [IO.FileMode]::Append, [IO.FileAccess]::Write, [IO.FileShare]::Read)
    try {
        $bytes = $script:KakaoUtf8.GetBytes($line)
        $file.Write($bytes, 0, $bytes.Length)
        $file.Flush($true)
    } finally {
        $file.Dispose()
    }
}

function Get-KakaoPaths {
    param([string]$WorkDir)
    if ([string]::IsNullOrWhiteSpace($WorkDir)) { throw '업무 폴더를 확인해 주세요.' }
    $root = [IO.Path]::GetFullPath($WorkDir)
    if (-not [IO.Directory]::Exists($root)) { throw '업무 폴더를 확인해 주세요.' }
    $state = Join-Path (Join-Path $root '.상태') 'kakao-intake'
    $null = [IO.Directory]::CreateDirectory($state)
    [pscustomobject]@{
        Root = $root
        State = $state
        Settings = Join-Path (Join-Path (Join-Path $root '기관설정') '카톡') '방목록.json'
        Rules = Join-Path (Join-Path (Join-Path $root '기관설정') '카톡') '자동답장_기준.md'
        Local = Join-Path (Join-Path (Join-Path $root '내설정') '카톡') '실행설정.json'
        Members = Join-Path (Join-Path (Join-Path $root '내설정') '카톡') '인원확인.json'
        NoticeResults = Join-Path (Join-Path $root '결과') '공지'
        Results = Join-Path (Join-Path $root '결과') '카톡'
    }
}

function Enter-KakaoLock {
    param($Paths)
    try {
        [IO.File]::Open((Join-Path $Paths.State 'lock'), [IO.FileMode]::OpenOrCreate,
            [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
    } catch [IO.IOException] {
        throw '카톡 정리 작업의 기록을 열 수 없습니다. 다른 작업이 끝난 뒤 다시 실행해 주세요.'
    }
}

function Test-KakaoCloudReparseTag {
    param([uint32]$Tag)
    # IO_REPARSE_TAG_CLOUD ... CLOUD_F와 이전 OneDrive 태그.
    return (($Tag -band 4294905855) -eq 2415919130 -or $Tag -eq 2147483681)
}

function Get-KakaoReparseTag {
    param([string]$Path)
    if ($null -eq ('StaffKakaoFileTag' -as [type])) {
        Add-Type -TypeDefinition @'
using System;
using System.IO;
using System.Runtime.InteropServices;

public static class StaffKakaoFileTag {
    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    private struct FindData {
        public uint Attributes;
        public System.Runtime.InteropServices.ComTypes.FILETIME CreationTime, AccessTime, WriteTime;
        public uint SizeHigh, SizeLow, ReparseTag, Reserved;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 260)] public string Name;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 14)] public string ShortName;
    }

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, ExactSpelling = true)]
    private static extern IntPtr FindFirstFileW(string path, out FindData data);

    [DllImport("kernel32.dll")]
    private static extern bool FindClose(IntPtr handle);

    public static uint Read(string path) {
        FindData data;
        IntPtr handle = FindFirstFileW(path, out data);
        if (handle == new IntPtr(-1)) throw new IOException("Cannot read reparse tag.");
        try {
            return (data.Attributes & 0x400) != 0 ? data.ReparseTag : 0;
        } finally {
            FindClose(handle);
        }
    }
}
'@
    }
    return [StaffKakaoFileTag]::Read($Path)
}

function Assert-KakaoPathAttributes {
    param([string]$Path, [IO.FileAttributes]$Attributes)
    if (-not ($Attributes -band [IO.FileAttributes]::ReparsePoint)) { return }
    if ($env:OS -eq 'Windows_NT' -and (Test-KakaoCloudReparseTag (Get-KakaoReparseTag $Path))) { return }
    throw '바로가기와 연결된 경로 대신 업무 폴더에 있는 파일을 사용해 주세요.'
}

function Resolve-KakaoFile {
    param([string]$Root, [string]$Relative, [string[]]$AllowedRoots, [switch]$AllowMissing)
    $parts = $Relative -split '[\\/]'
    if ($parts.Count -lt 2 -or [Array]::IndexOf($AllowedRoots, $parts[0]) -lt 0 -or
        @($parts | Where-Object {
            $_ -match '^\s*$|^\.{1,2}$|[:*?"<>|\p{C}]' -or
            -not [string]::Equals($_, $_.Trim(), [StringComparison]::Ordinal) -or
            $_.EndsWith('.', [StringComparison]::Ordinal)
        }).Count -gt 0) {
        throw '업무 폴더 안의 지정된 폴더에서 파일을 선택해 주세요.'
    }
    $path = $Root
    Assert-KakaoPathAttributes $path ([IO.File]::GetAttributes($path))
    foreach ($part in $parts) {
        $path = Join-Path $path $part
        try { $attributes = [IO.File]::GetAttributes($path) }
        catch [IO.FileNotFoundException], [IO.DirectoryNotFoundException] {
            if (-not $AllowMissing) { throw '지정한 파일을 찾을 수 없습니다.' }
            continue
        }
        Assert-KakaoPathAttributes $path $attributes
    }
    if (-not $AllowMissing -and -not [IO.File]::Exists($path)) { throw '지정한 파일을 찾을 수 없습니다.' }
    return $path
}

function ConvertTo-KakaoTime {
    param($Value)
    if ($Value -is [DateTimeOffset]) { return $Value }
    if ($Value -is [DateTime] -and $Value.Kind -ne [DateTimeKind]::Unspecified) {
        return [DateTimeOffset]$Value
    }
    $result = [DateTimeOffset]::MinValue
    if ($Value -isnot [string] -or $Value -cnotmatch '^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(?:\.\d{1,7})?(?:Z|[+-]\d{2}:\d{2})$' -or
        -not [DateTimeOffset]::TryParse($Value, $script:KakaoCulture, [Globalization.DateTimeStyles]::None, [ref]$result)) {
        throw '시각은 날짜, 시, 분, 초와 시간대까지 적어 주세요.'
    }
    return $result
}

function Get-KakaoHash {
    param([string]$Room, [string]$Sender, [string]$Time, [string]$Text, [string]$Identity = '', [string]$MessageType = 'user')
    $framed = foreach ($part in @($Room, $Sender, $Time, $Text, $Identity, $MessageType)) { "$($part.Length):$part" }
    $sha = [Security.Cryptography.SHA256]::Create()
    try {
        $hash = $sha.ComputeHash($script:KakaoUtf8.GetBytes(($framed -join '')))
        return [BitConverter]::ToString($hash).Replace('-', '').ToLowerInvariant()
    } finally {
        $sha.Dispose()
    }
}

function Read-KakaoNoticeSettings {
    param($Settings)
    $maxRooms = Get-KakaoField $Settings 'notice_max_rooms' 8
    $maxChars = Get-KakaoField $Settings 'notice_max_chars' 1500
    $dailyTotal = Get-KakaoField $Settings 'notice_daily_total' 20
    $hours = Get-KakaoField $Settings 'notice_hours' '06:00-22:00'
    if (-not (Test-KakaoInteger $maxRooms 1 8)) { throw '한 번에 공지할 방 수는 1~8개로 적어 주세요.' }
    if (-not (Test-KakaoInteger $maxChars 100 2000)) { throw '공지 한 글의 길이 상한은 100~2000자로 적어 주세요.' }
    if (-not (Test-KakaoInteger $dailyTotal 1 50)) { throw '이 PC가 하루에 보낼 공지 수는 1~50건으로 적어 주세요.' }
    if ($hours -isnot [string] -or $hours -cnotmatch '\A(?:[01][0-9]|2[0-3]):[0-5][0-9]-(?:[01][0-9]|2[0-3]):[0-5][0-9]\z') {
        throw '공지 시간은 06:00-22:00처럼 적어 주세요.'
    }
    $start = [TimeSpan]::Parse($hours.Substring(0, 5), $script:KakaoCulture)
    $end = [TimeSpan]::Parse($hours.Substring(6), $script:KakaoCulture)
    if ($start -ge $end) { throw '공지 시작 시각은 끝 시각보다 빨라야 합니다.' }
    [pscustomobject]@{
        Enabled = Get-KakaoFlag $Settings 'notice_send_enabled' $false
        MaxRooms = $maxRooms; MaxChars = $maxChars; DailyTotal = $dailyTotal
        Start = $start; End = $end
        TestClock = Get-KakaoNoticeTestClock $Settings
    }
}

# 자동 시험 전용 시각(발송 시간 검사에만 씀). 시험이 몇 시에 돌든 결과가 같게 하려는 것입니다.
# 쓰는 조건이 모두 맞아야 하고, 하나라도 아니면 $null(실제 시각)입니다.
#   1. 환경 변수 STAFF_KIT_TEST_NOTICE_CLOCK 이 HH:mm:ss 꼴입니다(설정 파일·명령 인자로는 켤 수 없음).
#   2. 방 목록의 모든 방이 실제로 보낼 수 있는 어댑터가 아닙니다(모의 fake 이거나, 어댑터가 보낼 수 없음).
#      실제 카카오톡 발신 어댑터(uia 등)가 하나라도 등록돼 있으면 쓰지 않습니다.
# 그리고 버튼 직전 재검사(Get-KakaoNoticePreinvokeBlock)는 모의 어댑터가 아니면 이 값과 관계없이 실제 시각만 봅니다.
# 그래서 이 값으로 실제 발신의 공지 시간 관문을 열 수 없습니다. 만료·기록 시각·하루 상한의 날짜는 늘 실제 시각입니다.
function Get-KakaoNoticeTestClock {
    param($Settings)
    $text = [Environment]::GetEnvironmentVariable('STAFF_KIT_TEST_NOTICE_CLOCK')
    if ([string]::IsNullOrEmpty($text) -or $text -cnotmatch '\A(?:[01][0-9]|2[0-3]):[0-5][0-9]:[0-5][0-9]\z') { return $null }
    try {
        $rooms = Get-KakaoField $Settings 'rooms'
        if ($rooms -isnot [array] -or $rooms.Count -lt 1) { return $null }
        foreach ($room in $rooms) {
            $id = Get-KakaoAdapterId $room
            if ($id -ceq 'fake') { continue }
            if ((Get-KakaoAdapter $id).CanSend) { return $null }
        }
    } catch { return $null }
    return [TimeSpan]::ParseExact($text, 'hh\:mm\:ss', $script:KakaoCulture)
}

function Get-KakaoContact {
    param($Paths)
    $file = Join-Path (Join-Path $Paths.Root '기관설정') '기관.json'
    try {
        if ([IO.File]::Exists($file)) {
            $contact = Get-KakaoField (Read-KakaoJson $file) 'contact'
            if ($contact -is [string] -and -not [string]::IsNullOrWhiteSpace($contact) -and
                $contact.Length -le 100 -and $contact -notmatch '[\p{C}]') { return $contact.Trim() }
        }
    } catch { }
    return '키트 담당자'
}

function Read-KakaoSettings {
    param($Paths)
    if (-not [IO.File]::Exists($Paths.Settings)) {
        return [pscustomobject]@{ rooms = @(); auto_reply_enabled = $false }
    }
    $settings = Read-KakaoJson $Paths.Settings
    $rooms = Get-KakaoField $settings 'rooms'
    if ($rooms -isnot [array]) { throw '방목록.json의 rooms에 방 목록을 배열로 적어 주세요.' }
    $unique = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    $null = Read-KakaoNoticeSettings $settings
    $noticeNames = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::Ordinal)
    foreach ($room in $rooms) {
        $name = Get-KakaoField $room 'name'
        $members = Get-KakaoField $room 'members'
        if ($name -isnot [string] -or [string]::IsNullOrWhiteSpace($name) -or -not [string]::Equals($name, $name.Trim(), [StringComparison]::Ordinal) -or
            $name -match '[\p{C}]' -or -not $unique.Add($name)) {
            throw '방 이름은 앞뒤 공백 없이 적고, 같은 이름을 한 번만 등록해 주세요.'
        }
        if (($members -isnot [int] -and $members -isnot [long]) -or $members -lt 1 -or $members -gt [int]::MaxValue) {
            throw '방 인원 수에 사람 수를 정수로 적어 주세요.'
        }
        $null = Get-KakaoFlag $room 'intake' $true
        $canNotify = Get-KakaoFlag $room 'notice' $false
        $noticeName = Get-KakaoField $room 'notice_name'
        if ($null -ne $room.PSObject.Properties['notice_name']) {
            if ($noticeName -isnot [string] -or $noticeName.Length -lt 1 -or $noticeName.Length -gt 30 -or
                -not [string]::Equals($noticeName, $noticeName.Trim(), [StringComparison]::Ordinal) -or $noticeName -match '[\p{Cc}|,→{}]' -or
                -not $noticeNames.Add($noticeName)) { throw '알릴 곳 이름은 앞뒤 공백 없이 1~30자로 적고, 같은 이름을 한 번만 등록해 주세요.' }
        } elseif ($canNotify) {
            throw '공지 보내기를 켠 방에는 알릴 곳 이름을 적어 주세요.'
        }
        if (-not (Test-KakaoInteger (Get-KakaoField $room 'notice_daily_limit' 4) 1 10)) {
            throw '한 방에 하루 보낼 공지 수는 1~10건으로 적어 주세요.'
        }
    }
    return $settings
}

function Get-KakaoAdapterId {
    param($Room)
    $id = Get-KakaoField $Room 'adapter' 'export-file'
    if ($id -isnot [string] -or $id -cnotmatch '^[a-z0-9][a-z0-9-]{0,39}$') {
        throw '어댑터 이름을 확인해 주세요.'
    }
    return $id
}

function Get-KakaoAdapter {
    param([string]$Id)
    $dir = Join-Path (Join-Path $PSScriptRoot 'adapters') $Id
    $manifest = Read-KakaoJson (Join-Path $dir 'adapter.json')
    if (-not [string]::Equals((Get-KakaoField $manifest 'name'), $Id, [StringComparison]::Ordinal)) { throw '어댑터 정보가 일치하지 않습니다.' }
    $status = Get-KakaoField $manifest 'status'
    [pscustomobject]@{
        Dir = $dir
        Status = $status
        Measured = ([string]::Equals($status, '실측됨', [StringComparison]::Ordinal) -or
            ($Id -ceq 'uia' -and [string]::Equals($status, '실측됨(시험 방, 카카오톡 26.10)', [StringComparison]::Ordinal)))
        CanRead = Get-KakaoFlag $manifest 'can_read' $false
        CanPrecheck = Get-KakaoFlag $manifest 'can_precheck' $false
        CanSend = Get-KakaoFlag $manifest 'can_send' $false
        Identity = Get-KakaoField $manifest 'message_identity' 'occurrence'
    }
}

function Get-KakaoInput {
    param($Paths, $Room, [string]$AdapterId)
    if ($AdapterId -cin @('export-file', 'fake')) {
        $file = Get-KakaoField $Room 'input_file'
        $parts = $file -split '[\\/]'
        $extension = '.txt'
        if ($AdapterId -ceq 'fake') { $extension = '.json' }
        if ($file -isnot [string] -or $parts.Count -lt 4 -or -not [string]::Equals($parts[1], '카톡', [StringComparison]::Ordinal) -or
            -not [string]::Equals($parts[2], '내보낸대화', [StringComparison]::Ordinal) -or -not [string]::Equals([IO.Path]::GetExtension($file), $extension, [StringComparison]::OrdinalIgnoreCase)) {
            throw '내설정/카톡/내보낸대화 폴더의 파일을 방목록에 등록해 주세요.'
        }
        return Resolve-KakaoFile $Paths.Root $file @('내설정')
    }
}

function ConvertTo-KakaoMessage {
    param($Row, [string]$Room, [string]$AdapterId)
    $observedName = Get-KakaoField $Row 'room'
    $sender = Get-KakaoField $Row 'sender'
    $text = Get-KakaoField $Row 'text'
    $rawId = Get-KakaoField $Row 'raw_id'
    $kind = Get-KakaoField $Row 'message_type' 'user'
    $occurrence = Get-KakaoField $Row 'occurrence' 1
    if ($kind -cnotin @('user', 'system', 'self', 'attachment', 'unreadable') -or ($occurrence -isnot [int] -and $occurrence -isnot [long]) -or $occurrence -lt 1) {
        throw '글의 유형과 출현 순서를 확인해 주세요.'
    }
    if ($observedName -isnot [string] -or -not [string]::Equals($observedName, $Room, [StringComparison]::Ordinal) -or
        $sender -isnot [string] -or
        [string]::IsNullOrWhiteSpace($sender) -or $sender -match '[\p{C}]' -or
        $text -isnot [string] -or [string]::IsNullOrWhiteSpace($text) -or
        $rawId -isnot [string] -or [string]::IsNullOrWhiteSpace($rawId)) {
        throw '어댑터가 반환한 방 또는 글 형식이 올바르지 않습니다.'
    }
    $received = ConvertTo-KakaoTime (Get-KakaoField $Row 'time')
    $time = $received.UtcDateTime.ToString('o', $script:KakaoCulture)
    $text = $text.Replace("`r`n", "`n").Replace("`r", "`n")
    $identity = "occurrence:$occurrence"
    if ((Get-KakaoAdapter $AdapterId).Identity -ceq 'source-id') { $identity = "source:$rawId" }
    $message = [pscustomobject]@{
        room = $Room
        sender = $sender
        time = $time
        text = $text
        raw_id = $rawId
        message_type = $kind
        time_source = Get-KakaoField $Row 'time_source' 'observed'
        occurrence = $occurrence
        message_hash = Get-KakaoHash $Room $sender $time $text $identity $kind
        adapter = $AdapterId
    }
    if ($AdapterId -ceq 'uia') {
        foreach ($field in @('screen_kind', 'unreadable_reason')) {
            $message | Add-Member -NotePropertyName $field -NotePropertyValue (Get-KakaoField $Row $field)
        }
        # 잘림, 수정, 링크, 답장과 순서 표시는 해당할 때만 남긴다. 답장의 원문은 남기지 않는다.
        foreach ($field in @('truncated', 'edited', 'changed_later', 'link_card', 'reply', 'order_unverified')) {
            if ((Get-KakaoField $Row $field $false) -eq $true) { $message | Add-Member -NotePropertyName $field -NotePropertyValue $true }
        }
        $observedAt = Get-KakaoField $Row 'collected_at'
        if ($null -ne $observedAt) {
            $message | Add-Member -NotePropertyName collected_at -NotePropertyValue $observedAt
        }
    }
    return $message
}

# 삭제 표시, 고쳐진 글, 답장 글과 화면 순서를 확인하지 못한 글은 사람이 확인할 초안까지만 쓴다.
# 답장 글은 저장하지 않는 원문에 기대는 질문일 수 있다.
function Test-KakaoDraftOnly {
    param($Message)
    if ((Get-KakaoField $Message 'screen_kind') -ceq 'deleted') { return $true }
    foreach ($field in @('edited', 'changed_later', 'reply', 'order_unverified')) {
        if ((Get-KakaoField $Message $field $false) -eq $true) { return $true }
    }
    return $false
}

# 파일의 유실과 잘림을 확인하는 표식이다. 공격자의 파일 재작성까지 막는 서명은 아니다.
function Get-KakaoFileHash {
    param([string]$Path)
    $sha = [Security.Cryptography.SHA256]::Create()
    $stream = [IO.File]::OpenRead($Path)
    try { return [BitConverter]::ToString($sha.ComputeHash($stream)).Replace('-', '').ToLowerInvariant() }
    finally { $stream.Dispose(); $sha.Dispose() }
}

function Get-KakaoZoneRulesHash {
    param([TimeZoneInfo]$Zone)
    $properties = [Reflection.BindingFlags]'Instance, Public, NonPublic'
    $baseDelta = [TimeZoneInfo+AdjustmentRule].GetProperty('BaseUtcOffsetDelta', $properties)
    $noTransitions = [TimeZoneInfo+AdjustmentRule].GetProperty('NoDaylightTransitions', $properties)
    $rules = foreach ($rule in $Zone.GetAdjustmentRules()) {
        # Windows PowerShell 5.1의 .NET Framework에서는 기준 오프셋 변화량이 내부 속성이다.
        $delta = $baseDelta.GetValue($rule).Ticks
        $withoutTransitions = $null -ne $noTransitions -and $noTransitions.GetValue($rule)
        $transitions = foreach ($point in @($rule.DaylightTransitionStart, $rule.DaylightTransitionEnd)) {
            [string]::Format($script:KakaoCulture, '{0},{1},{2},{3},{4},{5}', [object[]]@(
                [int]$point.IsFixedDateRule, $point.Month, $point.Day, $point.Week, [int]$point.DayOfWeek, $point.TimeOfDay.Ticks
            ))
        }
        [string]::Format($script:KakaoCulture, '{0},{1},{2},{3},{4},{5},{6},{7},{8}', [object[]]@(
            $rule.DateStart.Ticks, [int]$rule.DateStart.Kind, $rule.DateEnd.Ticks, [int]$rule.DateEnd.Kind,
            $delta, $rule.DaylightDelta.Ticks, [int]$withoutTransitions, $transitions[0], $transitions[1]
        ))
    }
    $base = [string]::Format($script:KakaoCulture, '{0},{1}', $Zone.BaseUtcOffset.Ticks, [int]$Zone.SupportsDaylightSavingTime)
    Get-KakaoHash '' '' '' "$base;$($rules -join ';')"
}

function Get-KakaoClock {
    param([switch]$IncludeLegacyZoneRules)
    $boot = $null
    $ticks = [Diagnostics.Stopwatch]::GetTimestamp()
    $frequency = [Diagnostics.Stopwatch]::Frequency
    $counter = 'stopwatch-v1'
    if ($env:OS -eq 'Windows_NT') {
        # GetTickCount64는 절전 시간도 센다. QPC의 절전 처리에 기대지 않는다.
        if ($null -eq ('StaffKakaoUptime' -as [type])) {
            Add-Type -TypeDefinition @'
using System.Runtime.InteropServices;
public static class StaffKakaoUptime {
    [DllImport("kernel32.dll")]
    public static extern ulong GetTickCount64();
}
'@
        }
        $ticks = [long][StaffKakaoUptime]::GetTickCount64()
        $frequency = 1000
        $counter = 'windows-uptime-v1'
        $boot = (Get-CimInstance -ClassName Win32_OperatingSystem -Property LastBootUpTime).LastBootUpTime.ToUniversalTime().ToString('o')
    } elseif ([IO.File]::Exists('/proc/sys/kernel/random/boot_id')) {
        $boot = [IO.File]::ReadAllText('/proc/sys/kernel/random/boot_id').Trim()
    } else {
        $boot = (& /usr/sbin/sysctl -n kern.boottime | Out-String).Trim()
        if ($LASTEXITCODE -ne 0) { throw '컴퓨터의 시작 시각을 확인할 수 없습니다.' }
    }
    if ([string]::IsNullOrWhiteSpace($boot)) { throw '컴퓨터의 시작 시각을 확인할 수 없습니다.' }
    [TimeZoneInfo]::ClearCachedData()
    $zone = [TimeZoneInfo]::Local
    $clock = [pscustomobject]@{
        time_zone = $zone.Id
        time_zone_rules = Get-KakaoZoneRulesHash $zone
        time_zone_rules_version = 'adjustments-v1'
        utc = [DateTimeOffset]::UtcNow.ToString('o', $script:KakaoCulture)
        ticks = $ticks
        frequency = $frequency
        counter = $counter
        boot = $boot
    }
    if ($IncludeLegacyZoneRules) {
        $clock | Add-Member -NotePropertyName legacy_zone_rules -NotePropertyValue (Get-KakaoHash '' '' '' ($zone.ToSerializedString()))
    }
    return $clock
}

function Test-KakaoClockChange {
    param($Previous, $Current)
    $previousZone = Get-KakaoField $Previous 'time_zone'
    $previousRules = Get-KakaoField $Previous 'time_zone_rules'
    if ($null -ne $previousZone -and -not [string]::Equals($previousZone, (Get-KakaoField $Current 'time_zone'), [StringComparison]::Ordinal)) { return $true }
    if ($null -ne $previousRules) {
        $previousVersion = Get-KakaoField $Previous 'time_zone_rules_version'
        $currentVersion = Get-KakaoField $Current 'time_zone_rules_version'
        # 한 방향으로만 이전한다. 옛 지문이 안 맞으면 규칙 변화와 표시 이름 차이를 구별할 수 없다.
        if ($null -eq $previousVersion -and $currentVersion -ceq 'adjustments-v1') {
            $currentRules = Get-KakaoField $Current 'legacy_zone_rules'
        } elseif ($previousVersion -ceq $currentVersion) {
            $currentRules = Get-KakaoField $Current 'time_zone_rules'
        } else { return $true }
        if ($previousRules -cne $currentRules) { return $true }
    }
    $wall = ((ConvertTo-KakaoTime $Current.utc) - (ConvertTo-KakaoTime $Previous.utc)).TotalSeconds
    if ($wall -lt -120) { return $true }
    # 재부팅이나 이전 버전의 계측 방식 전환만으로 시계 급변이라고 판단하지 않는다.
    # 재부팅 중의 시계 변경은 직접 검증할 수 없어 과거 관측·발신보다 뒤인지 별도로 확인한다.
    if (-not [string]::Equals($Previous.boot, $Current.boot, [StringComparison]::Ordinal) -or
        -not [string]::Equals((Get-KakaoField $Previous 'counter' 'stopwatch-v1'), (Get-KakaoField $Current 'counter' 'stopwatch-v1'), [StringComparison]::Ordinal)) { return $false }
    if ($Previous.frequency -ne $Current.frequency -or $Previous.frequency -le 0 -or
        $Previous.ticks -gt $Current.ticks) { return $true }
    $elapsed = ($Current.ticks - $Previous.ticks) / [double]$Current.frequency
    return ([Math]::Abs($wall - $elapsed) -gt 120)
}

function Initialize-KakaoSendHistory {
    param($Paths)
    $marker = Join-Path $Paths.State 'send-initialized.json'
    $sent = Join-Path $Paths.State 'sent.jsonl'
    if ([IO.File]::Exists($marker)) { return }
    # 수집이나 발신 흔적이 있으면 새 기록으로 자동 초기화하지 않는다.
    $traces = @('sent.jsonl', 'seen.json', 'pending-intake.json', 'current-intake.json', 'send-log.jsonl', 'notice-send-log.jsonl', 'members-confirm.jsonl', 'clock-recovery.jsonl')
    foreach ($name in $traces) {
        if ([IO.File]::Exists((Join-Path $Paths.State $name))) { return }
    }
    foreach ($name in @('notice-checks', 'send-reservations')) {
        if ([IO.Directory]::Exists((Join-Path $Paths.State $name))) { return }
    }
    if ([IO.Directory]::Exists($Paths.Results) -and @(Get-ChildItem -LiteralPath $Paths.Results -Recurse -File).Count -gt 0) { return }
    if ([IO.Directory]::Exists($Paths.NoticeResults) -and
        (Get-ChildItem -LiteralPath $Paths.NoticeResults -Recurse -File -Filter '보낸결과_*.json' | Select-Object -First 1)) { return }
    $emptyHash = 'e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855'
    $state = [ordered]@{
        version = 1; id = [Guid]::NewGuid().ToString('N'); count = 0; sha256 = $emptyHash; clock = Get-KakaoClock; clock_blocked = $false
        notice_log = [ordered]@{ count = 0; sha256 = 'missing' }
    }
    # 표식을 먼저 남긴다. 중간에 멈추면 불일치로 판단해 발신을 막는다.
    Write-KakaoAtomic $marker (ConvertTo-Json -InputObject $state -Depth 6 -Compress)
    Write-KakaoAtomic $sent ''
}

function Read-KakaoSendLedger {
    param($Paths)
    $marker = Join-Path $Paths.State 'send-initialized.json'
    $sent = Join-Path $Paths.State 'sent.jsonl'
    try {
        if (-not [IO.File]::Exists($marker) -or -not [IO.File]::Exists($sent)) { throw '발신 기록이 없습니다.' }
        $state = Read-KakaoJson $marker
        if (($state.version -isnot [int] -and $state.version -isnot [long]) -or $state.version -ne 1 -or $state.id -isnot [string] -or $state.id -cnotmatch '^[a-f0-9]{32}$' -or
            $state.sha256 -isnot [string] -or $state.sha256 -cnotmatch '^[a-f0-9]{64}$' -or
            ($state.count -isnot [int] -and $state.count -isnot [long]) -or $state.count -lt 0 -or
            -not [string]::Equals($state.sha256, (Get-KakaoFileHash $sent), [StringComparison]::Ordinal) -or $state.clock_blocked -isnot [bool]) { throw '표식 불일치' }
        $rows = @(Read-KakaoJsonLines $sent)
        if ($rows.Count -ne $state.count) { throw '발신 기록 개수 불일치' }
        foreach ($row in $rows) {
            if ($row.message_hash -cnotmatch '^[a-f0-9]{64}$' -or $row.result -cnotin @('reserved', 'sent', 'simulated', 'send_unconfirmed', 'not_sent') -or
                $row.room -isnot [string] -or [string]::IsNullOrWhiteSpace($row.room)) { throw '발신 기록 형식 불일치' }
            $kind = Get-KakaoField $row 'kind' 'auto_reply'
            if ($row.result -ceq 'not_sent' -and $kind -cne 'notice') { throw '보내지 않은 공지 기록의 종류 불일치' }
            if ($kind -isnot [string] -or $kind -cnotin @('auto_reply', 'notice')) { throw '발신 종류 불일치' }
            if ($kind -ceq 'notice' -and
                ($row.list_id -isnot [string] -or $row.list_id -cnotmatch '\A[a-f0-9]{32}\z' -or
                -not (Test-KakaoInteger $row.item 1) -or $row.text_sha256 -isnot [string] -or
                $row.text_sha256 -cnotmatch '\A[a-f0-9]{64}\z' -or $row.text -isnot [string])) { throw '공지 기록 형식 불일치' }
            $null = ConvertTo-KakaoTime $row.time
        }
        if ($state.clock.boot -isnot [string] -or [string]::IsNullOrWhiteSpace($state.clock.boot) -or
            ($state.clock.ticks -isnot [long] -and $state.clock.ticks -isnot [int]) -or $state.clock.ticks -lt 0 -or
            ($state.clock.frequency -isnot [long] -and $state.clock.frequency -isnot [int]) -or $state.clock.frequency -le 0) { throw '시각 표식 형식 불일치' }
        $null = ConvertTo-KakaoTime $state.clock.utc
        $zone = Get-KakaoField $state.clock 'time_zone'
        if ($null -ne $zone -and ($zone -isnot [string] -or [string]::IsNullOrWhiteSpace($zone))) { throw '시간대 표식 형식 불일치' }
        $rules = Get-KakaoField $state.clock 'time_zone_rules'
        $rulesVersion = Get-KakaoField $state.clock 'time_zone_rules_version'
        if (($null -ne $rules -and ($rules -isnot [string] -or $rules -cnotmatch '\A[a-f0-9]{64}\z')) -or
            ($null -ne $rulesVersion -and ($rulesVersion -isnot [string] -or $rulesVersion -cne 'adjustments-v1' -or
                $null -eq $zone -or $null -eq $rules))) { throw '시간대 규칙 표식 형식 불일치' }
        $recovery = Get-KakaoField $state 'notice_recovery'
        if ($null -ne $recovery) {
            $null = ConvertTo-KakaoTime $recovery.time
            if ($recovery.id -cnotmatch '\A[a-f0-9]{32}\z' -or $recovery.lists -isnot [array] -or
                @($recovery.lists | Where-Object { $_ -isnot [string] -or $_ -cnotmatch '\A[a-f0-9]{32}\z' }).Count -gt 0) {
                throw '공지 시각 점검 형식 불일치'
            }
        }
        $counter = Get-KakaoField $state.clock 'counter' 'stopwatch-v1'
        if ($counter -cnotin @('stopwatch-v1', 'windows-uptime-v1')) { throw '경과 시계 종류 불일치' }
        return [pscustomobject]@{ reason = 'ok'; state = $state; rows = $rows }
    } catch {
        return [pscustomobject]@{ reason = 'send_history_invalid'; state = $null; rows = @() }
    }
}

function Read-KakaoSendHistory {
    param($Paths)
    $history = Read-KakaoSendLedger $Paths
    if ($history.reason -cne 'ok') { return $history }
    try {
        $previous = $history.state.clock
        $legacy = $null -eq (Get-KakaoField $previous 'time_zone_rules_version') -and
            $null -ne (Get-KakaoField $previous 'time_zone_rules')
        $clock = Get-KakaoClock -IncludeLegacyZoneRules:$legacy
        $future = @($history.rows | Where-Object { (ConvertTo-KakaoTime $_.time) -gt (ConvertTo-KakaoTime $clock.utc).AddSeconds(120) })
        if ($history.state.clock_blocked -or $future.Count -gt 0 -or (Test-KakaoClockChange $history.state.clock $clock)) {
            $history.state.clock_blocked = $true
            Write-KakaoAtomic (Join-Path $Paths.State 'send-initialized.json') (ConvertTo-Json -InputObject $history.state -Depth 6 -Compress)
            return [pscustomobject]@{ reason = 'clock_changed'; state = $history.state; rows = $history.rows }
        }
        # 새 시작 정보와 관측 시각을 보관해 다음 발신도 같은 기준에서 검사한다.
        if ($legacy) { $clock.PSObject.Properties.Remove('legacy_zone_rules') }
        $history.state.clock = $clock
        Write-KakaoAtomic (Join-Path $Paths.State 'send-initialized.json') (ConvertTo-Json -InputObject $history.state -Depth 6 -Compress)
        return [pscustomobject]@{ reason = 'ok'; state = $history.state; rows = $history.rows; clock = $clock }
    } catch {
        return [pscustomobject]@{ reason = 'send_history_invalid'; state = $null; rows = @() }
    }
}

function Add-KakaoSendRecord {
    param($Paths, $Record)
    $history = Read-KakaoSendHistory $Paths
    if ($history.reason -cne 'ok') { throw '발신 기록 또는 컴퓨터 시각을 확인할 수 없어 발신을 중단합니다.' }
    $sent = Join-Path $Paths.State 'sent.jsonl'
    $old = [IO.File]::ReadAllText($sent, $script:KakaoUtf8)
    Write-KakaoAtomic $sent ($old + (ConvertTo-Json -InputObject $Record -Depth 10 -Compress) + "`n")
    $history.state.count++
    $history.state.sha256 = Get-KakaoFileHash $sent
    $history.state.clock = $history.clock
    Write-KakaoAtomic (Join-Path $Paths.State 'send-initialized.json') (ConvertTo-Json -InputObject $history.state -Depth 6 -Compress)
}

function Get-KakaoConfigSnapshot {
    param($Paths, [string]$NoticeFile)
    $files = @($Paths.Settings, $Paths.Local, $Paths.Rules)
    if ($NoticeFile) { $files += Resolve-KakaoFile $Paths.Root $NoticeFile @('기관설정', '지식') }
    $parts = foreach ($file in $files) {
        if ([IO.File]::Exists($file)) { Get-KakaoFileHash $file } else { 'missing' }
    }
    return $parts -join ':'
}

function Get-KakaoInvalidatedRooms {
    param($Names)
    foreach ($name in $Names) {
        if ($name -is [string]) { $name }
        # 이전 수집 회차에 배열이 배열 안에 저장된 경우에도 방 이름을 읽는다.
        elseif ($name -is [array]) { Get-KakaoInvalidatedRooms $name }
        else { throw '발신 후보에서 뺀 방 목록을 확인할 수 없습니다.' }
    }
}

function Test-KakaoCurrentBatch {
    param($Paths, [string]$BatchId, [string]$Day, [string]$MessageHash, [string]$Room)
    try {
        if ([string]::IsNullOrWhiteSpace($BatchId)) { return $false }
        $batch = Read-KakaoJson (Join-Path $Paths.State 'current-intake.json')
        $blocked = @(Get-KakaoInvalidatedRooms (Get-KakaoField $batch 'invalidated_rooms' @()))
        if ($Room -and [Array]::IndexOf($blocked, $Room) -ge 0) { return $false }
        $age = ([DateTimeOffset]::UtcNow - (ConvertTo-KakaoTime $batch.created_at)).TotalMinutes
        return ([string]::Equals($batch.batch_id, $BatchId, [StringComparison]::Ordinal) -and
            [string]::Equals($batch.day, $Day, [StringComparison]::Ordinal) -and $age -ge 0 -and $age -le 30 -and
            $batch.new_hashes -is [array] -and [Array]::IndexOf($batch.new_hashes, $MessageHash) -ge 0)
    } catch { return $false }
}

# 상태 파일을 모두 고칠 수 있는 공격자를 막는 서명은 아니다. 직접 호출과 재사용을 차단한다.
function Get-KakaoUiaSendBlock {
    param($Paths, [string]$Room, [int]$Members, [string]$CollectedAt)
    try {
        $inbox = Read-KakaoJson (Join-Path $Paths.State 'uia-inbox.json')
        if ($inbox.rooms -isnot [array]) { return 'uia_state_unverified' }
        $states = @($inbox.rooms | Where-Object { [string]::Equals($_.room, $Room, [StringComparison]::Ordinal) })
        if ($states.Count -ne 1 -or $states[0].members -ne $Members -or
            $states[0].started -isnot [bool] -or -not $states[0].started -or $states[0].gap -isnot [bool]) { return 'uia_state_unverified' }
        if ($states[0].gap) { return 'uia_gap' }
        $after = Get-KakaoField $states[0] 'reply_after'
        if ($null -ne $after -and (ConvertTo-KakaoTime $CollectedAt) -le (ConvertTo-KakaoTime $after)) { return 'uia_message_needs_review' }
        return 'ok'
    } catch { return 'uia_state_unverified' }
}

function Invalidate-KakaoRoomCandidates {
    param($Paths, [string]$Room)
    $file = Join-Path $Paths.State 'current-intake.json'
    if (-not [IO.File]::Exists($file)) { return }
    $batch = Read-KakaoJson $file
    $blocked = @(Get-KakaoInvalidatedRooms (Get-KakaoField $batch 'invalidated_rooms' @()))
    if ([Array]::IndexOf($blocked, $Room) -ge 0) { return }
    $batch | Add-Member -NotePropertyName invalidated_rooms -NotePropertyValue @($blocked + $Room) -Force
    $source = Join-Path (Join-Path $Paths.Results $batch.day) '새글.jsonl'
    $roomHashes = @(Read-KakaoJsonLines $source | Where-Object { [string]::Equals($_.room, $Room, [StringComparison]::Ordinal) } | ForEach-Object { $_.message_hash })
    $batch.new_hashes = @($batch.new_hashes | Where-Object { [Array]::IndexOf($roomHashes, $_) -lt 0 })
    Write-KakaoAtomic $file (ConvertTo-Json -InputObject $batch -Depth 8 -Compress)
}

function Get-KakaoProcessStart {
    param([int]$ProcessId)
    $process = [Diagnostics.Process]::GetProcessById($ProcessId)
    try {
        if ($process.HasExited) { throw '발신 관문이 끝났습니다.' }
        return $process.StartTime.ToUniversalTime().ToString('o', $script:KakaoCulture)
    } finally { $process.Dispose() }
}

function Test-KakaoPermitProcess {
    param($Permit)
    try {
        return ((Test-KakaoInteger (Get-KakaoField $Permit 'gate_pid') 1) -and
            (ConvertTo-KakaoTime (Get-KakaoProcessStart $Permit.gate_pid)) -eq
            (ConvertTo-KakaoTime (Get-KakaoField $Permit 'gate_started_at')))
    } catch { return $false }
}

function Test-KakaoPermitActive {
    param($Permit)
    if (-not (Test-KakaoPermitProcess $Permit) -or $Permit.gate_pid -ne $PID -or
        [DateTimeOffset]::UtcNow -ge (ConvertTo-KakaoTime $Permit.expires_at)) { return $false }
    # 어댑터는 관문 안에서 동기 실행된다. 콘솔이 살아 있어도 관문 잠금이 풀렸으면 만료다.
    $path = Join-Path $Permit.work_dir '.상태/kakao-intake/lock'
    if (-not [IO.File]::Exists($path)) { return $false }
    try {
        $probe = [IO.File]::Open($path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
        $probe.Dispose()
        return $false
    } catch [IO.IOException] { return $true }
}

function Clear-KakaoUnusedPermits {
    param($Paths)
    # 두 관문은 같은 잠금을 잡은 뒤 실행한다. 사용 흔적은 보관한다.
    $dir = Resolve-KakaoFile $Paths.Root '.상태/kakao-intake/send-reservations' @('.상태') -AllowMissing
    if (-not [IO.Directory]::Exists($dir)) { return }
    foreach ($file in [IO.Directory]::EnumerateFiles($dir, '*.json')) {
        if ([IO.Path]::GetFileName($file) -cmatch '\A[a-f0-9]{32}\.json\z') { [IO.File]::Delete($file) }
    }
}

# 발신 관문이 만든 허가를 기록부와 대조하고 원자적으로 이름을 바꿔 한 번만 소모한다.
function Use-KakaoSendReservation {
    param([string]$WorkDir, [string]$ReservationId, [string]$BatchId, [string]$Adapter,
        [string]$Room, [int]$Members, [string]$Text)
    try {
        if ([string]::IsNullOrWhiteSpace($WorkDir) -or $ReservationId -cnotmatch '\A[a-f0-9]{32}\z') { return $null }
        $paths = Get-KakaoPaths $WorkDir
        $dir = Join-Path $paths.State 'send-reservations'
        $file = Join-Path $dir ($ReservationId + '.json')
        $used = Join-Path $dir ($ReservationId + '.used.json')
        if (-not [IO.File]::Exists($file) -or [IO.File]::Exists($used)) { return $null }
        $permit = Read-KakaoJson $file
        $kind = Get-KakaoField $permit 'kind' 'auto_reply'
        if ($kind -isnot [string] -or $kind -cnotin @('auto_reply', 'notice')) { return $null }
        $now = [DateTimeOffset]::UtcNow
        $created = ConvertTo-KakaoTime $permit.created_at
        $expires = ConvertTo-KakaoTime $permit.expires_at
        if (-not [string]::Equals($permit.id, $ReservationId, [StringComparison]::Ordinal) -or -not [string]::Equals($permit.work_dir, $paths.Root, [StringComparison]::Ordinal) -or
            -not [string]::Equals($permit.adapter, $Adapter, [StringComparison]::Ordinal) -or -not [string]::Equals($permit.room, $Room, [StringComparison]::Ordinal) -or
            -not (Test-KakaoInteger $permit.members 1) -or $permit.members -ne $Members -or
            -not [string]::Equals($permit.text_sha256, (Get-KakaoHash $Room '' '' $Text 'send-reservation'), [StringComparison]::Ordinal) -or
            $now -lt $created -or $now -ge $expires -or $expires -le $created -or $expires -gt $created.AddMinutes(2)) { return $null }

        if (-not (Test-KakaoPermitActive $permit)) { return $null }
        if ($kind -ceq 'auto_reply') {
            if ($BatchId -cnotmatch '\A[a-f0-9]{32}\z' -or -not [string]::Equals($permit.batch_id, $BatchId, [StringComparison]::Ordinal) -or
                -not (Test-KakaoCurrentBatch $paths $BatchId $permit.day $permit.message_hash $Room)) { return $null }
            if ($Adapter -ceq 'uia' -and (Get-KakaoUiaSendBlock $paths $Room $Members $permit.collected_at) -cne 'ok') { return $null }
        } elseif (-not [string]::Equals($BatchId, '', [StringComparison]::Ordinal) -or $permit.list_id -isnot [string] -or $permit.list_id -cnotmatch '\A[a-f0-9]{32}\z' -or
            -not (Test-KakaoInteger $permit.item 1)) { return $null }

        $history = Read-KakaoSendHistory $paths
        if ($history.reason -cne 'ok') { return $null }
        $attempts = @($history.rows | Where-Object { [string]::Equals((Get-KakaoField $_ 'reservation_id'), $ReservationId, [StringComparison]::Ordinal) })
        if ($attempts.Count -ne 1) { return $null }
        $attempt = $attempts[0]
        if ($attempt.result -cne 'reserved' -or -not [string]::Equals((Get-KakaoField $attempt 'kind' 'auto_reply'), $kind, [StringComparison]::Ordinal) -or
            -not [string]::Equals($attempt.room, $Room, [StringComparison]::Ordinal) -or
            -not [string]::Equals($attempt.adapter, $Adapter, [StringComparison]::Ordinal) -or $attempt.members -ne $Members -or
            (Get-KakaoField $attempt 'gate_pid') -ne $permit.gate_pid -or
            (ConvertTo-KakaoTime (Get-KakaoField $attempt 'gate_started_at')) -ne
            (ConvertTo-KakaoTime $permit.gate_started_at)) { return $null }
        if ($kind -ceq 'auto_reply') {
            if (-not [string]::Equals($attempt.batch_id, $BatchId, [StringComparison]::Ordinal) -or -not [string]::Equals($attempt.message_hash, $permit.message_hash, [StringComparison]::Ordinal) -or
                -not [string]::Equals($attempt.reply_text, $Text, [StringComparison]::Ordinal)) { return $null }
        } elseif (-not [string]::Equals($attempt.list_id, $permit.list_id, [StringComparison]::Ordinal) -or $attempt.item -ne $permit.item -or
            -not [string]::Equals($attempt.text, $Text, [StringComparison]::Ordinal)) { return $null }

        if (-not (Test-KakaoPermitActive $permit)) { return $null }
        [IO.File]::Move($file, $used)
        if (-not (Test-KakaoPermitActive $permit)) { return $null }
        $permit | Add-Member -NotePropertyName kind -NotePropertyValue $kind -Force
        return $permit
    } catch { return $null }
}
