# 조 배정 초안 도구 (staff-group-assign)
# 최종명단과 조장 목록을 읽어 정해진 기준으로 조를 짜고, 기준 어긋남을 따로 검사해 새 버전 폴더에 저장합니다.
# 원본 파일은 읽기만 합니다. 생년월일·나이 값은 출력하지 않습니다. 형식과 동작의 정본은 docs/조배정_명세.md 입니다.
#
#   Sample  : 지어낸 연습 명단·조장 목록 만들기         -WorkDir
#   Plan    : 칸 찾기·인원·추천 조 수 (파일 안 씀)       -WorkDir -Round -Roster [-Leaders] [-EventDate]
#   Draft   : 새 초안 버전                               -WorkDir -Round -Roster [-Leaders] -Groups|-GroupSize [-EventDate]
#   Revise  : 수정 요청으로 새 버전                      -WorkDir -Round -Version -Digest -Request
#   Status  : 지금 상태                                  -WorkDir -Round
#   Confirm : 확정 기록과 알림 초안 후보                 -WorkDir -Round -Version -Digest
#   Cancel  : 검토 중인 버전 취소                        -WorkDir -Round -Version -Digest
param(
    [string]$Action,
    [string]$WorkDir,
    [string]$Round,
    [string]$Roster,
    [string]$RosterSheet,
    [string]$Leaders,
    [string]$LeadersSheet,
    [string]$Columns,
    [string]$LeaderColumns,
    [string]$EventDate,
    [string]$Groups,
    [int]$GroupSize = 0,
    [string]$Request,
    [string]$Version,
    [string]$Digest
)

$script:Opt = @{
    Action = $Action; WorkDir = $WorkDir; Round = $Round; Roster = $Roster; RosterSheet = $RosterSheet
    Leaders = $Leaders; LeadersSheet = $LeadersSheet; Columns = $Columns; LeaderColumns = $LeaderColumns
    EventDate = $EventDate; Groups = $Groups; GroupSize = $GroupSize; Request = $Request; Version = $Version; Digest = $Digest
}
$script:GroupAssignDotSourced = ($MyInvocation.InvocationName -eq '.')
$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false) } catch { }

$script:Schema = 'staff-group-assign/1'
$script:Utf8 = New-Object System.Text.UTF8Encoding($false, $true)
$script:Streams = New-Object System.Collections.Generic.List[System.IO.FileStream]
$script:Ord = [StringComparer]::Ordinal

# 같은 모듈의 명단 도구에서 xlsx·csv·tsv 읽기 함수를 가져옵니다. 그 스크립트의 param 이 이 범위의 같은 이름 변수를 덮으므로
# 위에서 $script:Opt 로 먼저 옮겨 두었습니다.
$script:RosterTool = Join-Path (Join-Path (Split-Path -Parent $PSScriptRoot) 'staff-roster-check') 'roster.ps1'
if (-not [IO.File]::Exists($script:RosterTool)) {
    $script:RosterTool = Join-Path $PSScriptRoot '../staff-roster-check/roster.ps1'
}
if (-not [IO.File]::Exists($script:RosterTool)) {
    Write-Output '{"state":"blocked","code":"tool_missing","message":"명단 도우미(staff-roster-check)의 roster.ps1 을 찾지 못했습니다. 업무 도우미를 업데이트해 주세요.","delivery":"not_sent"}'
    exit 2
}
. $script:RosterTool
$ErrorActionPreference = 'Stop'

$script:CodeText = @{
    invalid_arguments = '명령에 필요한 값이 빠졌거나 모양이 맞지 않습니다.'
    unsafe_path = '업무 폴더나 파일 경로를 쓸 수 없습니다(바로가기, 네트워크 경로, 상대 경로 등).'
    missing_path = '파일이나 폴더를 찾지 못했습니다.'
    file_busy_or_unreadable = '파일이 다른 프로그램에서 쓰는 중이거나 열 수 없습니다. 엑셀에서 닫고 다시 해 주세요.'
    file_too_large = '파일이 너무 큽니다(50MB 넘음).'
    unreadable_file = '파일을 읽지 못했습니다. 형식(xlsx, csv, tsv)과 암호 여부를 확인해 주세요.'
    sheet_not_found = '지정한 시트를 찾지 못했거나 읽을 내용이 없습니다.'
    needs_column = '어느 칸이 무엇인지 알아보지 못했습니다. 어느 칸이 이름인지(필요하면 성별·생년월일·과정·센터도) 알려 주세요.'
    config_invalid = '조배정_기준.json 의 모양이 맞지 않습니다.'
    no_participants = '배정할 참가자가 없습니다.'
    groups_required = '조 수나 조당 인원이 필요합니다. 먼저 Plan 의 추천을 보여 주고 직원에게 확인받으세요.'
    invalid_groups = '조 수 지정의 모양이 맞지 않거나 설정에 없는 과정 이름이 있습니다.'
    groups_incomplete = '과정별 조 수에 빠진 과정이 있습니다.'
    too_many_groups = '조 수가 그 과정의 인원보다 많습니다.'
    too_few_groups = '조 수가 과정 수보다 적습니다. 과정마다 조가 하나 이상 있어야 합니다.'
    review_pending = '검토 중인 버전이 있습니다. 확정(Confirm), 수정(Revise) 또는 취소(Cancel)를 먼저 해 주세요.'
    review_not_current = '방금 보여 준 버전이 아니거나 확인값이 다릅니다. Status 로 지금 버전을 다시 확인해 주세요.'
    version_changed = '버전 폴더의 파일이 만들어진 뒤 바뀌었습니다. 새 초안을 만들어 주세요.'
    basis_changed = '초안을 만든 뒤 최종명단, 조장 목록, 설정 또는 따로둘사람 파일이 바뀌었습니다. 새 초안을 만들어 주세요.'
    source_changed_during_run = '실행하는 동안 원본 파일이 바뀌었습니다. 파일을 닫고 다시 해 주세요.'
    request_missing = '수정 요청 파일을 찾지 못했습니다.'
    request_invalid = '수정 요청 파일의 모양이 맞지 않습니다.'
    person_not_found = '수정 요청의 사람을 그 조에서 찾지 못했습니다.'
    ambiguous_person = '같은 이름이 여럿입니다. 명단 행 번호를 함께 알려 주세요.'
    leader_not_found = '조장 목록에서 그 조장을 찾지 못했습니다.'
    group_not_found = '없는 조 번호입니다.'
    history_invalid = '상태 기록이 맞지 않습니다.'
    round_busy = '같은 회차를 다른 곳에서 처리하는 중입니다. 잠시 뒤 다시 해 주세요.'
    nothing_to_confirm = '확정할 검토 중 버전이 없습니다.'
    write_unverified = '저장한 파일을 다시 읽어 확인하지 못했습니다.'
    sample_exists = '연습 파일이 이미 있습니다.'
    unexpected_error = '예상하지 못한 오류가 났습니다.'
}

function Get-Items($Value) {
    # pwsh 7.6 에서 @($목록) 이 사전·객체가 든 List[object] 를 바꾸지 못해 반복문으로 배열을 만듭니다.
    $out = New-Object System.Collections.Generic.List[object]
    if ($null -eq $Value) { return , $out.ToArray() }
    if ($Value -is [string] -or $Value -is [System.Collections.IDictionary] -or $Value -isnot [System.Collections.IEnumerable]) {
        $out.Add($Value)
        return , $out.ToArray()
    }
    foreach ($item in $Value) { $out.Add($item) }
    return , $out.ToArray()
}

function Stop-Group([string]$Code, $Detail) {
    $failure = New-Object System.InvalidOperationException ('group_assign:' + $Code)
    if ($null -ne $Detail) { $failure.Data['detail'] = $Detail }
    throw $failure
}

function Get-GroupCode($Failure) {
    if ($null -ne $Failure -and $Failure.Message -cmatch '\Agroup_assign:([a-z0-9_]+)\z') { return $Matches[1] }
    return 'unexpected_error'
}

# ---------- 고정된 JSON·CSV 쓰기 (PowerShell 버전과 관계없이 같은 바이트) ----------

function Add-JsonString($Builder, [string]$Text) {
    [void]$Builder.Append('"')
    foreach ($ch in $Text.ToCharArray()) {
        $code = [int]$ch
        if ($ch -eq '"') { [void]$Builder.Append('\"') }
        elseif ($ch -eq '\') { [void]$Builder.Append('\\') }
        elseif ($code -eq 10) { [void]$Builder.Append('\n') }
        elseif ($code -eq 13) { [void]$Builder.Append('\r') }
        elseif ($code -eq 9) { [void]$Builder.Append('\t') }
        elseif ($code -lt 32 -or $code -eq 0x2028 -or $code -eq 0x2029) { [void]$Builder.Append(('\u{0:x4}' -f $code)) }
        else { [void]$Builder.Append($ch) }
    }
    [void]$Builder.Append('"')
}

function Add-JsonValue($Builder, $Value, [int]$Level) {
    $pad = '  ' * ($Level + 1)
    $end = '  ' * $Level
    if ($null -eq $Value) { [void]$Builder.Append('null'); return }
    if ($Value -is [bool]) {
        if ($Value) { [void]$Builder.Append('true') } else { [void]$Builder.Append('false') }
        return
    }
    if ($Value -is [int] -or $Value -is [long] -or $Value -is [int16] -or $Value -is [byte]) {
        [void]$Builder.Append(([long]$Value).ToString([Globalization.CultureInfo]::InvariantCulture))
        return
    }
    if ($Value -is [double] -or $Value -is [decimal]) {
        [void]$Builder.Append(([decimal]$Value).ToString([Globalization.CultureInfo]::InvariantCulture))
        return
    }
    if ($Value -is [string] -or $Value -is [char]) { Add-JsonString $Builder ([string]$Value); return }
    if ($Value -is [System.Collections.IDictionary]) {
        $keys = @($Value.Keys)
        if ($Value -is [System.Collections.Hashtable]) {
            $sorted = [string[]]@($keys | ForEach-Object { [string]$_ })
            [Array]::Sort($sorted, [StringComparer]::Ordinal)
            $keys = $sorted
        }
        if ($keys.Count -eq 0) { [void]$Builder.Append('{}'); return }
        [void]$Builder.Append("{`n")
        $first = $true
        foreach ($key in $keys) {
            if (-not $first) { [void]$Builder.Append(",`n") }
            $first = $false
            [void]$Builder.Append($pad)
            Add-JsonString $Builder ([string]$key)
            [void]$Builder.Append(': ')
            Add-JsonValue $Builder $Value[$key] ($Level + 1)
        }
        [void]$Builder.Append("`n" + $end + '}')
        return
    }
    if ($Value -is [System.Management.Automation.PSCustomObject]) {
        $map = [ordered]@{}
        foreach ($property in $Value.PSObject.Properties) { $map[$property.Name] = $property.Value }
        Add-JsonValue $Builder $map $Level
        return
    }
    if ($Value -is [System.Collections.IEnumerable]) {
        $items = (Get-Items $Value)
        if ($items.Count -eq 0) { [void]$Builder.Append('[]'); return }
        [void]$Builder.Append("[`n")
        for ($i = 0; $i -lt $items.Count; $i++) {
            if ($i -gt 0) { [void]$Builder.Append(",`n") }
            [void]$Builder.Append($pad)
            Add-JsonValue $Builder $items[$i] ($Level + 1)
        }
        [void]$Builder.Append("`n" + $end + ']')
        return
    }
    Add-JsonString $Builder ([string]$Value)
}

function ConvertTo-StableJson($Value) {
    $builder = New-Object System.Text.StringBuilder
    Add-JsonValue $builder $Value 0
    return $builder.ToString()
}

function ConvertTo-CsvCell($Value) {
    $text = [string]$Value
    # 엑셀이 수식으로 읽지 않게 합니다.
    if ($text -match '\A[=+\-@]') { $text = "'" + $text }
    if ($text -match '[",\r\n]' -or $text -ne $text.Trim()) { $text = '"' + $text.Replace('"', '""') + '"' }
    return $text
}

function ConvertTo-CsvBytes($Header, $Rows) {
    $builder = New-Object System.Text.StringBuilder
    [void]$builder.Append((@($Header | ForEach-Object { ConvertTo-CsvCell $_ }) -join ',') + "`r`n")
    foreach ($row in $Rows) {
        [void]$builder.Append((@($row | ForEach-Object { ConvertTo-CsvCell $_ }) -join ',') + "`r`n")
    }
    $body = $script:Utf8.GetBytes($builder.ToString())
    $bytes = New-Object byte[] ($body.Length + 3)
    $bytes[0] = 0xEF; $bytes[1] = 0xBB; $bytes[2] = 0xBF
    [Array]::Copy($body, 0, $bytes, 3, $body.Length)
    return , $bytes
}

function ConvertTo-TextBytes([string]$Text) { return , $script:Utf8.GetBytes($Text) }

function ConvertTo-BomText([string]$Text) {
    $body = $script:Utf8.GetBytes($Text)
    $bytes = New-Object byte[] ($body.Length + 3)
    $bytes[0] = 0xEF; $bytes[1] = 0xBB; $bytes[2] = 0xBF
    [Array]::Copy($body, 0, $bytes, 3, $body.Length)
    return , $bytes
}

# ---------- 경로와 파일 ----------

function Get-SafeItem([string]$Path, [bool]$IsFolder, [bool]$Optional = $false) {
    try { $item = Get-Item -LiteralPath $Path -Force -ErrorAction Stop }
    catch [System.Management.Automation.ItemNotFoundException] {
        if ($Optional) { return $null }
        Stop-Group 'missing_path'
    }
    $unsafe = [IO.FileAttributes]::ReparsePoint -bor [IO.FileAttributes]::Offline -bor [IO.FileAttributes]::Device
    if ($item.PSProvider.Name -ne 'FileSystem' -or $item.PSIsContainer -ne $IsFolder -or ($item.Attributes -band $unsafe)) {
        Stop-Group 'unsafe_path'
    }
    return $item
}

function Get-LocalWorkRoot([string]$Path) {
    if (-not $Path -or -not [IO.Path]::IsPathRooted($Path) -or $Path -match '\A[\\/]{2}|(?:^|[/\\])\.{1,2}(?:[/\\]|$)') { Stop-Group 'unsafe_path' }
    $full = [IO.Path]::GetFullPath($Path)
    $root = [IO.Path]::GetPathRoot($full)
    if ($env:OS -eq 'Windows_NT') {
        if ($Path -notmatch '\A[A-Za-z]:[\\/]' -or (New-Object IO.DriveInfo($root)).DriveType -ne 'Fixed') { Stop-Group 'unsafe_path' }
    }
    $parent = $full
    while ($parent) {
        $null = Get-SafeItem $parent $true
        $parent = [IO.Path]::GetDirectoryName($parent)
    }
    if ($full -eq $root) { Stop-Group 'unsafe_path' }
    return $full.TrimEnd([char[]]@('\', '/'))
}

function Get-Folder([string]$Parent, [string]$Name, [bool]$Create = $false) {
    $path = Join-Path $Parent $Name
    if ($Create -and -not (Get-SafeItem $path $true $true)) { $null = [IO.Directory]::CreateDirectory($path) }
    $null = Get-SafeItem $path $true
    return $path
}

function Get-Hash([byte[]]$Bytes) {
    $sha = [Security.Cryptography.SHA256]::Create()
    try { return [BitConverter]::ToString($sha.ComputeHash($Bytes)).Replace('-', '') }
    finally { $sha.Dispose() }
}

function Read-LocalBytes([string]$Path, [string]$Missing = 'missing_path', [long]$Limit = 52428800) {
    if (-not (Get-SafeItem $Path $false $true)) { Stop-Group $Missing }
    try { $stream = [IO.File]::Open($Path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite) }
    catch { Stop-Group 'file_busy_or_unreadable' }
    try {
        if ($stream.Length -gt $Limit) { Stop-Group 'file_too_large' }
        $buffer = New-Object IO.MemoryStream
        $stream.CopyTo($buffer)
        $bytes = $buffer.ToArray()
        $buffer.Dispose()
    }
    finally { $stream.Dispose() }
    return @{ bytes = $bytes; hash = (Get-Hash $bytes); size = [long]$bytes.Length }
}

function Get-FileStamp([string]$Path) {
    $file = Read-LocalBytes $Path
    return [ordered]@{ sha256 = $file.hash; size = $file.size }
}

function Write-NewBytes([string]$Path, [byte[]]$Bytes) {
    $stream = [IO.File]::Open($Path, [IO.FileMode]::CreateNew, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
    try {
        $stream.Write($Bytes, 0, $Bytes.Length)
        $stream.Flush($true)
        $stream.Position = 0
        $sha = [Security.Cryptography.SHA256]::Create()
        try { $saved = [BitConverter]::ToString($sha.ComputeHash($stream)).Replace('-', '') }
        finally { $sha.Dispose() }
        if ($saved -cne (Get-Hash $Bytes)) { Stop-Group 'write_unverified' }
    }
    finally { $stream.Dispose() }
}

function Read-JsonFile([string]$Path, [string]$Code) {
    $file = Read-LocalBytes $Path $Code 1048576
    $bytes = $file.bytes
    $offset = 0
    if ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) { $offset = 3 }
    try {
        $text = $script:Utf8.GetString($bytes, $offset, $bytes.Length - $offset)
        if (-not $text.TrimStart().StartsWith('{')) { Stop-Group $Code }
        $value = $text | ConvertFrom-Json -ErrorAction Stop
    }
    catch { Stop-Group $Code }
    return @{ value = $value; hash = $file.hash; size = $file.size }
}

function Test-RoundName([string]$Name) {
    if (-not $Name -or $Name -cnotmatch '\A[0-9A-Za-z가-힣][0-9A-Za-z가-힣_-]{0,31}\z') { return $false }
    if ($Name -match '\A(?:CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])\z') { return $false }
    return $true
}

# ---------- 기관 설정 ----------

$script:FieldOrder = @('name', 'gender', 'birth', 'birth_year', 'age', 'course', 'center', 'status', 'apart', 'group')
$script:FieldLabel = @{
    name = '이름'; gender = '성별'; birth = '생년월일'; birth_year = '출생연도'; age = '나이'; course = '과정'
    center = '센터'; status = '상태'; apart = '따로 둘 묶음'; group = '조'
}
$script:FieldAlias = @{
    '이름' = 'name'; '성명' = 'name'; '성별' = 'gender'; '생년월일' = 'birth'; '생일' = 'birth'; '출생연도' = 'birth_year'
    '나이' = 'age'; '과정' = 'course'; '센터' = 'center'; '소속' = 'center'; '상태' = 'status'
    '따로둘묶음' = 'apart'; '묶음' = 'apart'; '조' = 'group'
}

function Get-DefaultConfig {
    return [pscustomobject]@{
        columns = [pscustomobject]@{
            name = @('이름', '성명', '성함', '참가자', '참가자명', '참가자이름', '신청자', '신청자명')
            gender = @('성별', '남녀', '성')
            birth = @('생년월일', '생일', '출생일', '생년월일(8자리)', '생년월일8자리')
            birth_year = @('출생연도', '출생년도', '태어난해', '생년')
            age = @('나이', '연령', '만나이', '만 나이')
            course = @('과정', '참가과정', '신청과정', '반', '과정명')
            center = @('센터', '소속', '소속센터', '지역센터', '센터명', '지부')
            status = @('상태', '참가상태', '신청상태', '등록상태')
            apart = @('따로둘묶음', '따로 둘 묶음', '분리묶음', '가족묶음')
            group = @('조', '배정조', '조번호', '담당조')
        }
        courses = @()
        center_groups = [pscustomobject]@{}
        center_suffixes = @('센터')
        gender_values = [pscustomobject]@{
            '남' = @('남', '남자', '남성', 'm', 'male')
            '여' = @('여', '여자', '여성', 'f', 'female')
        }
        exclude_status = @('취소', '대기', '불참', '환불')
        age_split = 'median'
        default_group_size = 8
        routing_work = ''
        routing_change = '조 배정 확정'
    }
}

function Get-StringList($Value, [string]$Code) {
    $list = New-Object System.Collections.Generic.List[string]
    foreach ($item in (Get-Items $Value)) {
        if ($null -eq $item) { continue }
        if ($item -isnot [string] -or -not $item.Trim() -or $item.Length -gt 60) { Stop-Group $Code }
        $list.Add($item.Trim())
    }
    return , $list.ToArray()
}

function Read-GroupConfig([string]$Work) {
    $default = Get-DefaultConfig
    $source = 'default'
    $hash = ''
    $loaded = $null
    foreach ($choice in @(@{ source = 'institution'; folder = '기관설정' }, @{ source = 'personal'; folder = '내설정' })) {
        $dir = Join-Path $Work $choice.folder
        $path = Join-Path $dir '조배정_기준.json'
        if ((Get-SafeItem $dir $true $true) -and (Get-SafeItem $path $false $true)) {
            $file = Read-JsonFile $path 'config_invalid'
            $loaded = $file.value
            $hash = $file.hash
            $source = $choice.source
            break
        }
    }
    $config = [ordered]@{
        source = $source; sha256 = $hash; columns = @{}; courses = (New-Object System.Collections.Generic.List[object])
        center_groups = @{}; center_suffixes = @(); gender = @{}; exclude_status = @(); age_split = 'median'
        age_split_number = 0; default_group_size = 8; routing_work = ''; routing_change = '조 배정 확정'
    }
    foreach ($field in $script:FieldOrder) {
        $list = $default.columns.$field
        if ($loaded -and $loaded.columns -and $null -ne $loaded.columns.$field) { $list = $loaded.columns.$field }
        $config.columns[$field] = Get-StringList $list 'config_invalid'
    }
    if ($loaded -and $null -ne $loaded.courses) {
        $seen = @{}
        foreach ($course in (Get-Items $loaded.courses)) {
            if ($null -eq $course) { continue }
            if ($course.name -isnot [string] -or -not $course.name.Trim() -or $course.name.Trim().Length -gt 20 -or
                $course.name -match '[=,;|]') { Stop-Group 'config_invalid' }
            $name = $course.name.Trim()
            if ($seen.ContainsKey($name)) { Stop-Group 'config_invalid' }
            $seen[$name] = $true
            $matchList = @($name)
            if ($null -ne $course.match) { $matchList = Get-StringList $course.match 'config_invalid' }
            $config.courses.Add([pscustomobject]@{ name = $name; match = @($matchList | ForEach-Object { ConvertTo-HeaderKey $_ }) })
        }
    }
    $suffixes = $default.center_suffixes
    if ($loaded -and $null -ne $loaded.center_suffixes) { $suffixes = $loaded.center_suffixes }
    $config.center_suffixes = @((Get-StringList $suffixes 'config_invalid') | ForEach-Object { ConvertTo-HeaderKey $_ })
    if ($loaded -and $null -ne $loaded.center_groups) {
        if ($loaded.center_groups -isnot [System.Management.Automation.PSCustomObject]) { Stop-Group 'config_invalid' }
        foreach ($property in $loaded.center_groups.PSObject.Properties) {
            $groupKey = ConvertTo-CenterKey $property.Name $config.center_suffixes
            if (-not $groupKey) { Stop-Group 'config_invalid' }
            foreach ($member in (Get-StringList $property.Value 'config_invalid')) {
                $memberKey = ConvertTo-CenterKey $member $config.center_suffixes
                if ($config.center_groups.ContainsKey($memberKey) -and $config.center_groups[$memberKey] -cne $groupKey) { Stop-Group 'config_invalid' }
                $config.center_groups[$memberKey] = $groupKey
            }
            $config.center_groups[$groupKey] = $groupKey
        }
    }
    $genderSource = $default.gender_values
    if ($loaded -and $null -ne $loaded.gender_values) { $genderSource = $loaded.gender_values }
    foreach ($label in @('남', '여')) {
        foreach ($value in (Get-StringList $genderSource.$label 'config_invalid')) {
            $config.gender[(ConvertTo-HeaderKey $value)] = $label
        }
    }
    $exclude = $default.exclude_status
    if ($loaded -and $null -ne $loaded.exclude_status) { $exclude = $loaded.exclude_status }
    $config.exclude_status = @((Get-StringList $exclude 'config_invalid') | ForEach-Object { ConvertTo-HeaderKey $_ })
    if ($loaded -and $null -ne $loaded.age_split) {
        $split = $loaded.age_split
        if ($split -is [string] -and $split -ceq 'median') { $config.age_split = 'median' }
        elseif (($split -is [int] -or $split -is [long]) -and $split -ge 1 -and $split -le 120) {
            $config.age_split = 'number'
            $config.age_split_number = [int]$split
        }
        else { Stop-Group 'config_invalid' }
    }
    if ($loaded -and $null -ne $loaded.default_group_size) {
        $size = $loaded.default_group_size
        if (($size -isnot [int] -and $size -isnot [long]) -or $size -lt 2 -or $size -gt 50) { Stop-Group 'config_invalid' }
        $config.default_group_size = [int]$size
    }
    foreach ($key in @('routing_work', 'routing_change')) {
        if ($loaded -and $null -ne $loaded.$key) {
            $value = $loaded.$key
            if ($value -isnot [string] -or $value.Length -gt 60 -or $value -match '[\r\n|]') { Stop-Group 'config_invalid' }
            $config[$key] = $value.Trim()
        }
    }
    return $config
}

# ---------- 값 다듬기 ----------

function ConvertTo-HeaderKey([string]$Text) {
    if (-not $Text) { return '' }
    return ($Text -replace '[\s 　]', '').ToLowerInvariant()
}

function ConvertTo-CenterKey([string]$Text, $Suffixes) {
    $key = ConvertTo-HeaderKey $Text
    foreach ($suffix in $Suffixes) {
        if ($suffix -and $key.Length -gt $suffix.Length -and $key.EndsWith($suffix, [StringComparison]::Ordinal)) {
            $key = $key.Substring(0, $key.Length - $suffix.Length)
            break
        }
    }
    return $key
}

function Get-CleanText([string]$Text, [int]$Max = 40) {
    if (-not $Text) { return '' }
    $value = ($Text -replace '[\r\n\t]+', ' ').Trim()
    if ($value.Length -gt $Max) { $value = $value.Substring(0, $Max) }
    return $value
}

# 생년월일·출생연도·나이에서 회차 시작일 기준 만 나이를 구합니다. 값 자체는 밖으로 내보내지 않습니다.
function Get-AgeInfo($Record, [datetime]$Event) {
    $text = ''
    $kind = ''
    foreach ($field in @('birth', 'birth_year', 'age')) {
        if ($Record.Contains($field) -and $Record[$field] -and ([string]$Record[$field]).Trim()) {
            $text = ([string]$Record[$field]).Trim()
            $kind = $field
            break
        }
    }
    if (-not $kind) { return @{ age = -1; problem = '빈칸' } }
    $text = $text -replace '\s+\d{1,2}:\d{2}(?::\d{2}(?:\.\d+)?)?\s*\z', ''
    $text = $text.Trim().TrimEnd('.').Trim()
    $year = 0; $month = 0; $day = 0; $age = -1
    if ($kind -eq 'age') {
        if ($text -match '\A(\d{1,3})\s*(?:세|살)?\z') { $age = [int]$Matches[1] }
        else { return @{ age = -1; problem = '해석할 수 없음' } }
    }
    elseif ($kind -eq 'birth_year') {
        if ($text -match '\A(\d{4})\s*년?\z') { $year = [int]$Matches[1] }
        else { return @{ age = -1; problem = '해석할 수 없음' } }
    }
    elseif ($text -match '\A(\d{4})\s*[-./년]\s*(\d{1,2})\s*[-./월]\s*(\d{1,2})\s*일?\z') {
        $year = [int]$Matches[1]; $month = [int]$Matches[2]; $day = [int]$Matches[3]
    }
    elseif ($text -match '\A(\d{2})\s*[-./]\s*(\d{1,2})\s*[-./]\s*(\d{1,2})\z') {
        $year = [int]$Matches[1]; $month = [int]$Matches[2]; $day = [int]$Matches[3]
        if (2000 + $year -le $Event.Year) { $year += 2000 } else { $year += 1900 }
    }
    elseif ($text -match '\A(\d{4})(\d{2})(\d{2})\z') {
        $year = [int]$Matches[1]; $month = [int]$Matches[2]; $day = [int]$Matches[3]
    }
    elseif ($text -match '\A(\d{2})(\d{2})(\d{2})\z') {
        $year = [int]$Matches[1]; $month = [int]$Matches[2]; $day = [int]$Matches[3]
        if (2000 + $year -le $Event.Year) { $year += 2000 } else { $year += 1900 }
    }
    elseif ($text -match '\A(\d{4})\s*년?\z') { $year = [int]$Matches[1] }
    elseif ($text -match '\A(\d{5})(?:\.\d+)?\z') {
        $serial = [int]$Matches[1]
        $date = (New-Object DateTime(1899, 12, 30)).AddDays($serial)
        $year = $date.Year; $month = $date.Month; $day = $date.Day
    }
    elseif ($text -match '\A(\d{1,3})\s*(?:세|살)?\z') { $age = [int]$Matches[1] }
    else { return @{ age = -1; problem = '해석할 수 없음' } }

    if ($age -lt 0) {
        if ($year -lt 1000) { return @{ age = -1; problem = '해석할 수 없음' } }
        if ($month -gt 0) {
            if ($month -gt 12 -or $day -lt 1 -or $day -gt [DateTime]::DaysInMonth($year, $month)) {
                return @{ age = -1; problem = '해석할 수 없음' }
            }
            $birth = New-Object DateTime($year, $month, $day)
            if ($birth -gt $Event.Date) { return @{ age = -1; problem = '회차 시작일보다 뒤의 날짜' } }
            $age = $Event.Year - $year
            if ($Event.Month -lt $month -or ($Event.Month -eq $month -and $Event.Day -lt $day)) { $age-- }
        }
        else {
            if ($year -gt $Event.Year) { return @{ age = -1; problem = '회차 시작일보다 뒤의 날짜' } }
            $age = $Event.Year - $year
        }
    }
    if ($age -gt 120) { return @{ age = -1; problem = '120세를 넘음' } }
    return @{ age = $age; problem = '' }
}

# ---------- 표 읽기 (지정한 칸만 꺼냄) ----------

function ConvertFrom-ColumnSpec([string]$Spec) {
    $map = [ordered]@{}
    if (-not $Spec) { return $map }
    foreach ($part in ($Spec -split '[;|]')) {
        if (-not $part.Trim()) { continue }
        $pair = $part -split '=', 2
        if ($pair.Count -ne 2 -or -not $pair[1].Trim()) { Stop-Group 'invalid_arguments' }
        $label = ConvertTo-HeaderKey $pair[0]
        $field = $null
        if ($script:FieldAlias.ContainsKey($label)) { $field = $script:FieldAlias[$label] }
        elseif ($script:FieldOrder -ccontains $label) { $field = $label }
        if (-not $field) { Stop-Group 'invalid_arguments' }
        $map[$field] = $pair[1].Trim()
    }
    return $map
}

function Test-SensitiveHeader([string]$Key) {
    return ($Key -match '연락처|전화|휴대|핸드폰|주소|메일|상담|메모|비고|설문|주민|계좌|사진|직업|건강|질환|병|약')
}

function Get-HeaderList($Row) {
    $list = New-Object System.Collections.Generic.List[object]
    foreach ($col in @($Row.Cells.Keys | Sort-Object)) {
        $list.Add([ordered]@{ column = (Get-ColumnLetter $col); title = (Get-CleanText ([string]$Row.Cells[$col]) 40) })
    }
    return , $list.ToArray()
}

function Read-SourceTable([string]$File, [string]$Sheet, [string]$Spec, [string]$Role, $Config, [string[]]$Fields) {
    $before = Get-FileStamp $File
    $overrides = ConvertFrom-ColumnSpec $Spec
    try { $blocks = Read-Blocks $File $Sheet }
    catch { Stop-Group 'unreadable_file' @{ role = $Role } }
    try { $block = Select-Block $blocks $Sheet $Role }
    catch { Stop-Group 'sheet_not_found' @{ role = $Role } }
    $candidates = @{}
    foreach ($field in $Fields) {
        $candidates[$field] = @($Config.columns[$field] | ForEach-Object { ConvertTo-HeaderKey $_ })
    }
    $overrideTitles = @{}
    foreach ($field in $overrides.Keys) {
        if ($overrides[$field] -notmatch '\A[A-Za-z]{1,3}\z') { $overrideTitles[(ConvertTo-HeaderKey $overrides[$field])] = $field }
    }
    $namePattern = '^(이름|성명|성함|참가자|참가자명|참가자이름|신청자|신청자명|조장|조장명|조장이름)(\(.*\))?$'
    $headerAt = -1
    $limit = [Math]::Min(15, $block.Rows.Count)
    for ($i = 0; $i -lt $limit -and $headerAt -lt 0; $i++) {
        foreach ($value in $block.Rows[$i].Cells.Values) {
            $key = ConvertTo-HeaderKey ([string]$value)
            if (($overrideTitles.ContainsKey($key) -and $overrideTitles[$key] -eq 'name') -or
                (-not $overrides.Contains('name') -and ($candidates['name'] -ccontains $key -or $key -match $namePattern))) {
                $headerAt = $i
                break
            }
        }
    }
    if ($headerAt -lt 0 -and $overrides.Contains('name')) {
        for ($i = 0; $i -lt $limit -and $headerAt -lt 0; $i++) {
            foreach ($value in $block.Rows[$i].Cells.Values) {
                $key = ConvertTo-HeaderKey ([string]$value)
                if ($overrideTitles.ContainsKey($key)) { $headerAt = $i; break }
                foreach ($field in $Fields) { if ($candidates[$field] -ccontains $key) { $headerAt = $i; break } }
                if ($headerAt -ge 0) { break }
            }
        }
        if ($headerAt -lt 0) { $headerAt = 0 }
    }
    if ($headerAt -lt 0) {
        $first = $null
        if ($block.Rows.Count -gt 0) { $first = Get-HeaderList $block.Rows[0] }
        Stop-Group 'needs_column' @{ role = $Role; field = '이름'; first_row = $first }
    }
    $header = $block.Rows[$headerAt]
    $map = [ordered]@{}
    $used = @{}
    $headerCols = @($header.Cells.Keys | Sort-Object)
    foreach ($field in $overrides.Keys) {
        if ($Fields -cnotcontains $field) { Stop-Group 'invalid_arguments' }
        $wanted = $overrides[$field]
        $wantedKey = ConvertTo-HeaderKey $wanted
        $col = -1
        foreach ($k in $headerCols) { if ((ConvertTo-HeaderKey ([string]$header.Cells[$k])) -ceq $wantedKey) { $col = $k; break } }
        if ($col -lt 0) {
            foreach ($k in $headerCols) {
                $title = ConvertTo-HeaderKey ([string]$header.Cells[$k])
                if ($title.Length -le 30 -and $title.Contains($wantedKey)) { $col = $k; break }
            }
        }
        if ($col -lt 0 -and $wanted -match '\A[A-Za-z]{1,3}\z') { $col = Get-ColumnIndex $wanted }
        if ($col -lt 0) {
            Stop-Group 'needs_column' @{ role = $Role; field = $script:FieldLabel[$field]; headers = (Get-HeaderList $header); header_row = $header.Number }
        }
        $map[$field] = $col
        $used[$col] = $true
    }
    foreach ($pass in @('exact', 'contains')) {
        foreach ($field in $Fields) {
            if ($map.Contains($field)) { continue }
            foreach ($k in $headerCols) {
                if ($used.ContainsKey($k)) { continue }
                $title = ConvertTo-HeaderKey ([string]$header.Cells[$k])
                if (-not $title) { continue }
                $hit = $false
                if ($pass -eq 'exact') {
                    $hit = $candidates[$field] -ccontains $title
                    if (-not $hit -and $field -eq 'name' -and $title -match $namePattern) { $hit = $true }
                }
                elseif (-not (Test-SensitiveHeader $title) -and $title.Length -le 20) {
                    foreach ($candidate in $candidates[$field]) {
                        if ($candidate.Length -ge 2 -and $title.Contains($candidate)) { $hit = $true; break }
                    }
                }
                if ($hit) { $map[$field] = $k; $used[$k] = $true; break }
            }
        }
    }
    if (-not $map.Contains('name')) {
        Stop-Group 'needs_column' @{ role = $Role; field = '이름'; headers = (Get-HeaderList $header); header_row = $header.Number }
    }
    $records = New-Object System.Collections.Generic.List[object]
    for ($r = $headerAt + 1; $r -lt $block.Rows.Count; $r++) {
        $row = $block.Rows[$r]
        $record = [ordered]@{ row = $row.Number }
        foreach ($field in $map.Keys) { $record[$field] = [string]$row.Cells[$map[$field]] }
        $records.Add($record)
    }
    $unread = 0
    foreach ($k in $headerCols) { if (-not $used.ContainsKey($k)) { $unread++ } }
    $columnsUsed = [ordered]@{}
    foreach ($field in $map.Keys) {
        $columnsUsed[$script:FieldLabel[$field]] = [ordered]@{
            column = (Get-ColumnLetter $map[$field]); title = (Get-CleanText ([string]$header.Cells[$map[$field]]) 40)
        }
    }
    $sheetLabel = ''
    if ($block.Label -ne 'CSV') { $sheetLabel = Get-CleanText $block.Label 60 }
    # 읽은 표 전체는 여기서 버립니다. 아래로는 지정한 칸의 값만 갑니다.
    $blocks = $null
    $block = $null
    $header = $null
    return @{
        records = $records; header_row = $headerAt + 1; header_row_number = $records.Count; columns = $columnsUsed
        mapped = @($map.Keys); unread_columns = $unread; stamp = $before; sheet = $sheetLabel; file = $File
    }
}

# ---------- 사람 만들기 ----------

function Get-CourseIndex([string]$Value, $Config, $CourseNames) {
    $key = ConvertTo-HeaderKey $Value
    if (-not $key) { return @{ index = -1; problem = '과정 빈칸' } }
    if ($Config.courses.Count -eq 0) {
        $at = [Array]::IndexOf($CourseNames, (Get-CleanText $Value 20))
        return @{ index = $at; problem = '' }
    }
    $hits = New-Object System.Collections.Generic.List[int]
    for ($i = 0; $i -lt $Config.courses.Count; $i++) {
        foreach ($token in $Config.courses[$i].match) {
            if ($token -and $key.Contains($token)) { $hits.Add($i); break }
        }
    }
    if ($hits.Count -eq 1) { return @{ index = $hits[0]; problem = '' } }
    if ($hits.Count -eq 0) { return @{ index = -1; problem = ('과정 값 「{0}」이 설정의 과정에 없음' -f (Get-CleanText $Value 20)) } }
    return @{ index = -1; problem = ('과정 값 「{0}」이 둘 이상의 과정에 맞음' -f (Get-CleanText $Value 20)) }
}

function Get-KeyId($Model, [string]$Key, [string]$Label, [string]$Kind) {
    if (-not $Model.KeyIds.ContainsKey($Key)) {
        $Model.KeyIds[$Key] = $Model.KeyInfo.Count
        $Model.KeyInfo.Add(@{ key = $Key; label = $Label; kind = $Kind })
    }
    return $Model.KeyIds[$Key]
}

function New-Model($Config, $RosterTable, $LeaderTable, [datetime]$Event, $ApartLines) {
    $model = @{
        Config = $Config; Courses = (New-Object System.Collections.Generic.List[string]); People = (New-Object System.Collections.Generic.List[object])
        Leaders = (New-Object System.Collections.Generic.List[object]); Unassigned = (New-Object System.Collections.Generic.List[object])
        NeedsCheck = (New-Object System.Collections.Generic.List[object]); Excluded = [ordered]@{}; ExcludedCount = 0
        KeyIds = @{}; KeyInfo = (New-Object System.Collections.Generic.List[object]); Groups = (New-Object System.Collections.Generic.List[object])
        Assign = $null; LeaderGroup = $null; AgeRule = ''; TouchedGroups = @{}; Edits = (New-Object System.Collections.Generic.List[object])
    }
    $records = (Get-Items $RosterTable.records)
    $active = New-Object System.Collections.Generic.List[object]
    foreach ($record in $records) {
        $name = Get-CleanText $record['name'] 40
        $nameKey = ConvertTo-NameKey $name
        if (-not $nameKey -or $nameKey -match '\A(?:이름|성명|합계|총원|계|소계|총계)\z' -or $nameKey -match '\A\d+\z') { continue }
        if ($record.Contains('status')) {
            $status = ConvertTo-HeaderKey $record['status']
            $hit = $null
            foreach ($word in $Config.exclude_status) { if ($word -and $status.Contains($word)) { $hit = $word; break } }
            if ($hit) {
                $model.ExcludedCount++
                if (-not $model.Excluded.Contains($hit)) { $model.Excluded[$hit] = 0 }
                $model.Excluded[$hit]++
                continue
            }
        }
        $active.Add(@{ record = $record; name = $name; key = $nameKey })
    }
    # 과정 목록
    if ($Config.courses.Count -gt 0) { foreach ($course in $Config.courses) { $model.Courses.Add($course.name) } }
    elseif ($RosterTable.mapped -ccontains 'course') {
        $values = New-Object System.Collections.Generic.List[string]
        foreach ($item in $active) {
            $value = Get-CleanText $item.record['course'] 20
            if ($value -and -not $values.Contains($value)) { $values.Add($value) }
        }
        $sorted = $values.ToArray()
        [Array]::Sort($sorted, [StringComparer]::Ordinal)
        foreach ($value in $sorted) { $model.Courses.Add($value) }
    }
    else { $model.Courses.Add('전체') }
    $courseNames = $model.Courses.ToArray()
    $nameCount = @{}
    foreach ($item in $active) {
        if (-not $nameCount.ContainsKey($item.key)) { $nameCount[$item.key] = 0 }
        $nameCount[$item.key]++
    }
    foreach ($item in $active) {
        $record = $item.record
        $row = [int]$record['row']
        $display = $item.name
        if ($nameCount[$item.key] -gt 1) { $display = '{0}({1}행)' -f $item.name, $row }
        $person = @{
            Name = $item.name; Key = $item.key; Display = $display; Row = $row; Course = -1; Gender = 2; GenderText = '모름'
            AgeGroup = 2; Age = -1; Center = -1; CenterText = ''; CenterKey = ''; Apart = @(); Canon = ''
        }
        # 과정
        if ($Config.courses.Count -gt 0 -or $RosterTable.mapped -ccontains 'course') {
            $courseValue = ''
            if ($record.Contains('course')) { $courseValue = $record['course'] }
            $course = Get-CourseIndex $courseValue $Config $courseNames
            if ($course.index -lt 0) {
                $model.Unassigned.Add([ordered]@{ name = $item.name; row = $row; reason = $course.problem })
                continue
            }
            $person.Course = $course.index
        }
        else { $person.Course = 0 }
        # 성별
        $genderKey = ''
        if ($record.Contains('gender')) { $genderKey = ConvertTo-HeaderKey $record['gender'] }
        if ($genderKey -and $Config.gender.ContainsKey($genderKey)) {
            if ($Config.gender[$genderKey] -ceq '남') { $person.Gender = 0; $person.GenderText = '남' }
            else { $person.Gender = 1; $person.GenderText = '여' }
        }
        else {
            $why = '성별 빈칸'
            if (-not ($RosterTable.mapped -ccontains 'gender')) { $why = '성별 칸 없음' }
            elseif ($genderKey) { $why = '성별 값을 알아보지 못함' }
            $model.NeedsCheck.Add([ordered]@{ name = $display; row = $row; what = '성별 확인 필요'; reason = $why })
        }
        # 나이
        $ageInfo = Get-AgeInfo $record $Event
        $person.Age = $ageInfo.age
        if ($ageInfo.age -lt 0) {
            $why = $ageInfo.problem
            if (-not (($RosterTable.mapped -ccontains 'birth') -or ($RosterTable.mapped -ccontains 'birth_year') -or ($RosterTable.mapped -ccontains 'age'))) {
                $why = '생년월일·나이 칸 없음'
            }
            $model.NeedsCheck.Add([ordered]@{ name = $display; row = $row; what = '연령 확인 필요'; reason = $why })
        }
        # 센터
        $centerValue = ''
        if ($record.Contains('center')) { $centerValue = Get-CleanText $record['center'] 30 }
        if ($centerValue) {
            $centerKey = ConvertTo-CenterKey $centerValue $Config.center_suffixes
            $groupKey = $centerKey
            if ($Config.center_groups.ContainsKey($centerKey)) { $groupKey = $Config.center_groups[$centerKey] }
            $person.CenterText = $centerValue
            $person.CenterKey = $groupKey
            $person.Center = Get-KeyId $model ('c:' + $groupKey) $groupKey 'center'
        }
        else {
            $why = '센터 빈칸'
            if (-not ($RosterTable.mapped -ccontains 'center')) { $why = '센터 칸 없음' }
            $model.NeedsCheck.Add([ordered]@{ name = $display; row = $row; what = '센터 확인 필요'; reason = $why })
        }
        $apart = New-Object System.Collections.Generic.List[int]
        if ($record.Contains('apart')) {
            $apartValue = Get-CleanText $record['apart'] 30
            if ($apartValue) { $apart.Add((Get-KeyId $model ('a:' + (ConvertTo-HeaderKey $apartValue)) $apartValue 'apart')) }
        }
        $person.Apart = $apart
        $model.People.Add($person)
    }
    foreach ($key in @($nameCount.Keys | Sort-Object)) {
        if ($nameCount[$key] -gt 1) {
            $rows = @($model.People | Where-Object { $_.Key -ceq $key } | ForEach-Object { $_.Row })
            if ($rows.Count -gt 1) {
                $model.NeedsCheck.Add([ordered]@{ name = ($model.People | Where-Object { $_.Key -ceq $key } | Select-Object -First 1).Name
                    row = 0; what = '동명이인'; reason = ('명단 {0}행. 수정할 때 행 번호로 구별' -f (($rows | ForEach-Object { [string]$_ }) -join ', ')) })
            }
        }
    }
    # 따로둘사람.csv
    if ($ApartLines) {
        $lineNo = 0
        foreach ($line in $ApartLines) {
            $lineNo++
            $text = $line.Trim()
            if (-not $text -or $text.StartsWith('#')) { continue }
            $members = New-Object System.Collections.Generic.List[object]
            foreach ($part in ($text -split '[,\t]')) {
                $raw = $part.Trim().Trim('"').Trim()
                if (-not $raw) { continue }
                $wantRow = 0
                if ($raw -match '\A(.+?)\s*\(\s*(\d+)\s*행?\s*\)\z') { $raw = $Matches[1]; $wantRow = [int]$Matches[2] }
                $key = ConvertTo-NameKey $raw
                if ($key -match '\A(?:이름|성명)\z') { continue }
                $found = @($model.People | Where-Object { $_.Key -ceq $key -and ($wantRow -eq 0 -or $_.Row -eq $wantRow) })
                if ($found.Count -eq 1) { $members.Add($found[0]) }
                elseif ($found.Count -eq 0) {
                    $model.NeedsCheck.Add([ordered]@{ name = (Get-CleanText $raw 20); row = 0; what = '따로 둘 사람 못 찾음'; reason = ('따로둘사람.csv {0}번째 줄' -f $lineNo) })
                }
                else {
                    $model.NeedsCheck.Add([ordered]@{ name = (Get-CleanText $raw 20); row = 0; what = '따로 둘 사람 동명이인'; reason = ('따로둘사람.csv {0}번째 줄에 「이름(12행)」처럼 행 번호를 적어 주세요' -f $lineNo) })
                }
            }
            if ($members.Count -ge 2) {
                $id = Get-KeyId $model ('f:' + $lineNo) ('따로둘사람.csv {0}번째 줄' -f $lineNo) 'apart'
                foreach ($member in $members) { if (-not $member.Apart.Contains($id)) { $member.Apart.Add($id) } }
            }
        }
    }
    # 연령 그룹
    $explain = ''
    if ($Config.age_split -eq 'number') {
        $limit = $Config.age_split_number
        foreach ($person in $model.People) {
            if ($person.Age -lt 0) { continue }
            if ($person.Age -lt $limit) { $person.AgeGroup = 0 } else { $person.AgeGroup = 1 }
        }
        $explain = '연령1 = 기준 나이 {0}세 미만, 연령2 = {0}세 이상(회차 시작일 기준 만 나이)' -f $limit
    }
    else {
        for ($c = 0; $c -lt $model.Courses.Count; $c++) {
            $ages = @($model.People | Where-Object { $_.Course -eq $c -and $_.Age -ge 0 } | ForEach-Object { [int]$_.Age })
            if ($ages.Count -eq 0) { continue }
            $sorted = [int[]]$ages
            [Array]::Sort($sorted)
            $distinct = @($sorted | Select-Object -Unique)
            $threshold = -1
            $bestGap = [int]::MaxValue
            foreach ($candidate in $distinct) {
                if ($candidate -eq $sorted[0]) { continue }
                $below = 0
                foreach ($a in $sorted) { if ($a -lt $candidate) { $below++ } }
                $gap = [Math]::Abs(2 * $below - $sorted.Count)
                if ($gap -lt $bestGap) { $bestGap = $gap; $threshold = $candidate }
            }
            foreach ($person in $model.People) {
                if ($person.Course -ne $c -or $person.Age -lt 0) { continue }
                if ($threshold -lt 0 -or $person.Age -lt $threshold) { $person.AgeGroup = 0 } else { $person.AgeGroup = 1 }
            }
        }
        $explain = '과정마다 나이 중간쯤에서 반씩 나눔: 연령1 = 젊은 쪽, 연령2 = 나이 많은 쪽(회차 시작일 기준 만 나이. 기준 나이는 보여 주지 않음)'
    }
    $model.AgeRule = $explain
    foreach ($person in $model.People) {
        $person.Age = -1
        $apartKeys = (@($person.Apart | ForEach-Object { $model.KeyInfo[$_].key }) | Sort-Object) -join '/'
        $person.Canon = '{0}|{1:D3}|{2}|{3}|{4}|{5}|{6:D7}' -f $person.Key, $person.Course, $person.Gender, $person.AgeGroup, $person.CenterKey, $apartKeys, $person.Row
    }
    # 조장
    if ($LeaderTable) {
        foreach ($record in $LeaderTable.records) {
            $name = Get-CleanText $record['name'] 40
            $nameKey = ConvertTo-NameKey $name
            if (-not $nameKey -or $nameKey -match '\A(?:이름|성명|조장|합계|계)\z' -or $nameKey -match '\A\d+\z') { continue }
            if ($record.Contains('status')) {
                $status = ConvertTo-HeaderKey $record['status']
                $skip = $false
                foreach ($word in $Config.exclude_status) { if ($word -and $status.Contains($word)) { $skip = $true } }
                if ($skip) { continue }
            }
            $leader = @{
                Name = $name; Key = $nameKey; Display = $name; Row = [int]$record['row']; Course = -1; Center = -1; CenterText = ''
                CenterKey = ''; Fixed = 0; GenderText = ''; Canon = ''
            }
            if ($record.Contains('course') -and (ConvertTo-HeaderKey $record['course'])) {
                $course = Get-CourseIndex $record['course'] $Config $courseNames
                if ($course.index -ge 0) { $leader.Course = $course.index }
                else { $model.NeedsCheck.Add([ordered]@{ name = $name; row = $leader.Row; what = '조장 과정 확인 필요'; reason = $course.problem }) }
            }
            $centerValue = ''
            if ($record.Contains('center')) { $centerValue = Get-CleanText $record['center'] 30 }
            if ($centerValue) {
                $centerKey = ConvertTo-CenterKey $centerValue $Config.center_suffixes
                if ($Config.center_groups.ContainsKey($centerKey)) { $centerKey = $Config.center_groups[$centerKey] }
                $leader.CenterText = $centerValue
                $leader.CenterKey = $centerKey
                $leader.Center = Get-KeyId $model ('c:' + $centerKey) $centerKey 'center'
            }
            else { $model.NeedsCheck.Add([ordered]@{ name = $name; row = $leader.Row; what = '조장 센터 확인 필요'; reason = '센터 빈칸' }) }
            if ($record.Contains('gender')) {
                $genderKey = ConvertTo-HeaderKey $record['gender']
                if ($Config.gender.ContainsKey($genderKey)) { $leader.GenderText = $Config.gender[$genderKey] }
            }
            if ($record.Contains('group') -and $record['group'] -match '\A\s*(\d{1,2})\s*조?\s*\z') { $leader.Fixed = [int]$Matches[1] }
            $leader.Canon = '{0}|{1:D3}|{2}|{3:D2}|{4:D7}' -f $nameKey, ($leader.Course + 1), $leader.CenterKey, $leader.Fixed, $leader.Row
            $model.Leaders.Add($leader)
        }
        $leaderNames = @{}
        foreach ($leader in $model.Leaders) {
            if (-not $leaderNames.ContainsKey($leader.Key)) { $leaderNames[$leader.Key] = 0 }
            $leaderNames[$leader.Key]++
        }
        foreach ($leader in $model.Leaders) { if ($leaderNames[$leader.Key] -gt 1) { $leader.Display = '{0}(조장 {1}행)' -f $leader.Name, $leader.Row } }
    }
    # 정렬: 입력 행 순서가 아니라 사람의 값으로 정합니다(행 번호는 마지막 기준).
    $model.People = Get-SortedList $model.People 'Canon'
    $model.Leaders = Get-SortedList $model.Leaders 'Canon'
    return $model
}

function Get-SortedList($Items, [string]$Field) {
    $array = (Get-Items $Items)
    $keys = New-Object string[] $array.Count
    $index = New-Object int[] $array.Count
    for ($i = 0; $i -lt $array.Count; $i++) { $keys[$i] = [string]$array[$i][$Field]; $index[$i] = $i }
    [Array]::Sort([Array]$keys, [Array]$index, [Collections.IComparer][StringComparer]::Ordinal)
    $list = New-Object System.Collections.Generic.List[object]
    foreach ($i in $index) { $list.Add($array[$i]) }
    return , $list
}

# ---------- 조 수 ----------

function Get-CourseCounts($Model) {
    $counts = New-Object int[] $Model.Courses.Count
    foreach ($person in $Model.People) { $counts[$person.Course]++ }
    return , $counts
}

function Split-Proportional([int[]]$Counts, [int]$Total) {
    $result = New-Object int[] $Counts.Count
    $people = 0
    $active = 0
    for ($i = 0; $i -lt $Counts.Count; $i++) { $people += $Counts[$i]; if ($Counts[$i] -gt 0) { $active++ } }
    if ($Total -lt $active) { Stop-Group 'too_few_groups' }
    $sum = 0
    for ($i = 0; $i -lt $Counts.Count; $i++) {
        if ($Counts[$i] -eq 0) { continue }
        $result[$i] = [Math]::Max(1, [int][Math]::Floor([double]$Counts[$i] * $Total / $people))
        $sum += $result[$i]
    }
    while ($sum -lt $Total) {
        $best = -1
        for ($i = 0; $i -lt $Counts.Count; $i++) {
            if ($Counts[$i] -eq 0 -or $result[$i] -ge $Counts[$i]) { continue }
            # 몫에서 가장 많이 모자란 과정(정수로 비교)
            if ($best -lt 0 -or ([long]$Counts[$i] * $Total - [long]$result[$i] * $people) -gt ([long]$Counts[$best] * $Total - [long]$result[$best] * $people)) { $best = $i }
        }
        if ($best -lt 0) { Stop-Group 'too_many_groups' }
        $result[$best]++
        $sum++
    }
    while ($sum -gt $Total) {
        $best = -1
        for ($i = $Counts.Count - 1; $i -ge 0; $i--) {
            if ($result[$i] -le 1) { continue }
            if ($best -lt 0 -or ([long]$Counts[$i] * $Total - [long]$result[$i] * $people) -lt ([long]$Counts[$best] * $Total - [long]$result[$best] * $people)) { $best = $i }
        }
        $result[$best]--
        $sum--
    }
    return , $result
}

function Get-Recommendation($Model) {
    $counts = Get-CourseCounts $Model
    $size = $Model.Config.default_group_size
    $result = New-Object int[] $counts.Count
    $basis = ''
    $leaders = $Model.Leaders.Count
    $withCourse = @($Model.Leaders | Where-Object { $_.Course -ge 0 }).Count
    $activeCourses = @($counts | Where-Object { $_ -gt 0 }).Count
    if ($leaders -gt 0 -and $withCourse -eq $leaders) {
        for ($c = 0; $c -lt $counts.Count; $c++) {
            if ($counts[$c] -eq 0) { continue }
            $own = @($Model.Leaders | Where-Object { $_.Course -eq $c }).Count
            if ($own -gt 0) { $result[$c] = [Math]::Min($own, $counts[$c]) }
            else { $result[$c] = [int][Math]::Ceiling([double]$counts[$c] / $size) }
        }
        $basis = '과정별 조장 수(조장이 없는 과정은 조당 {0}명 기준)' -f $size
    }
    elseif ($leaders -ge $activeCourses -and $leaders -gt 0) {
        $result = Split-Proportional $counts ([Math]::Min($leaders, ($counts | Measure-Object -Sum).Sum))
        $basis = '조장 {0}명을 과정별 인원 비율로 나눔' -f $leaders
    }
    else {
        for ($c = 0; $c -lt $counts.Count; $c++) {
            if ($counts[$c] -gt 0) { $result[$c] = [int][Math]::Ceiling([double]$counts[$c] / $size) }
        }
        $basis = '조당 {0}명 기준(기관 설정 default_group_size)' -f $size
    }
    return @{ groups = $result; basis = $basis }
}

function Get-GroupDecision($Model, [string]$Spec, [int]$Size) {
    $counts = Get-CourseCounts $Model
    if ($Spec -and $Size -gt 0) { Stop-Group 'invalid_groups' }
    $result = $null
    $basis = ''
    if ($Spec -match '\A\s*(\d{1,3})\s*\z') {
        $total = [int]$Matches[1]
        if ($total -lt 1 -or $total -gt 99) { Stop-Group 'invalid_groups' }
        $result = Split-Proportional $counts $total
        $basis = '전체 {0}개 조를 과정별 인원 비율로 나눔(직원 지정)' -f $total
    }
    elseif ($Spec) {
        $result = New-Object int[] $counts.Count
        $given = @{}
        foreach ($part in ($Spec -split '[,;]')) {
            if (-not $part.Trim()) { continue }
            $pair = $part -split '=', 2
            if ($pair.Count -ne 2 -or $pair[1].Trim() -notmatch '\A\d{1,2}\z') { Stop-Group 'invalid_groups' }
            $name = Get-CleanText $pair[0] 20
            $at = -1
            for ($c = 0; $c -lt $Model.Courses.Count; $c++) {
                if ((ConvertTo-HeaderKey $Model.Courses[$c]) -ceq (ConvertTo-HeaderKey $name)) { $at = $c }
            }
            if ($at -lt 0 -or $given.ContainsKey($at)) { Stop-Group 'invalid_groups' @{ course = $name } }
            $given[$at] = $true
            $result[$at] = [int]$pair[1].Trim()
        }
        for ($c = 0; $c -lt $counts.Count; $c++) {
            if ($counts[$c] -gt 0 -and $result[$c] -lt 1) { Stop-Group 'groups_incomplete' @{ course = $Model.Courses[$c] } }
            if ($counts[$c] -eq 0) { $result[$c] = 0 }
        }
        $basis = '과정별 조 수(직원 지정)'
    }
    elseif ($Size -gt 0) {
        if ($Size -lt 2 -or $Size -gt 50) { Stop-Group 'invalid_groups' }
        $result = New-Object int[] $counts.Count
        for ($c = 0; $c -lt $counts.Count; $c++) {
            if ($counts[$c] -gt 0) { $result[$c] = [int][Math]::Ceiling([double]$counts[$c] / $Size) }
        }
        $basis = '조당 {0}명 안쪽(직원 지정)' -f $Size
    }
    else { Stop-Group 'groups_required' }
    $total = 0
    for ($c = 0; $c -lt $counts.Count; $c++) {
        if ($result[$c] -gt $counts[$c]) { Stop-Group 'too_many_groups' @{ course = $Model.Courses[$c] } }
        $total += $result[$c]
    }
    if ($total -gt 99) { Stop-Group 'invalid_groups' }
    return @{ groups = $result; basis = $basis }
}

function Set-GroupLayout($Model, [int[]]$PerCourse) {
    $counts = Get-CourseCounts $Model
    $Model.Groups = New-Object System.Collections.Generic.List[object]
    $no = 0
    for ($c = 0; $c -lt $Model.Courses.Count; $c++) {
        $g = $PerCourse[$c]
        if ($g -le 0) { continue }
        $base = [int][Math]::Floor([double]$counts[$c] / $g)
        $extra = $counts[$c] % $g
        for ($i = 0; $i -lt $g; $i++) {
            $no++
            $cap = $base
            if ($i -lt $extra) { $cap++ }
            $Model.Groups.Add(@{ No = $no; Course = $c; Cap = $cap })
        }
    }
}

function Get-GroupIndexByNo($Model, [int]$No) {
    for ($i = 0; $i -lt $Model.Groups.Count; $i++) { if ($Model.Groups[$i].No -eq $No) { return $i } }
    return -1
}

# ---------- 배정 (결정적: 같은 입력이면 같은 결과) ----------

function Set-LeaderPlacement($Model) {
    $placement = New-Object int[] $Model.Leaders.Count
    $hasLeader = @{}
    for ($l = 0; $l -lt $Model.Leaders.Count; $l++) {
        $leader = $Model.Leaders[$l]
        if ($leader.Fixed -gt 0) {
            $at = Get-GroupIndexByNo $Model $leader.Fixed
            if ($at -ge 0) {
                $placement[$l] = $leader.Fixed
                $hasLeader[$leader.Fixed] = $true
            }
            else {
                $Model.NeedsCheck.Add([ordered]@{ name = $leader.Display; row = $leader.Row; what = '조장 조 번호 확인 필요'; reason = ('{0}조가 이번 배정에 없음' -f $leader.Fixed) })
                $leader.Fixed = 0
            }
        }
    }
    foreach ($scope in @('course', 'any')) {
        foreach ($group in $Model.Groups) {
            if ($hasLeader.ContainsKey($group.No)) { continue }
            for ($l = 0; $l -lt $Model.Leaders.Count; $l++) {
                if ($placement[$l] -ne 0) { continue }
                $leader = $Model.Leaders[$l]
                if ($scope -eq 'course' -and $leader.Course -ne $group.Course) { continue }
                if ($scope -eq 'any' -and $leader.Course -ge 0) { continue }
                $placement[$l] = $group.No
                $hasLeader[$group.No] = $true
                break
            }
        }
    }
    $Model.LeaderGroup = $placement
}

function Invoke-CourseAssignment($Model, [int]$CourseIdx) {
    $groupIdx = @()
    for ($i = 0; $i -lt $Model.Groups.Count; $i++) { if ($Model.Groups[$i].Course -eq $CourseIdx) { $groupIdx += $i } }
    $groupCount = $groupIdx.Count
    if ($groupCount -eq 0) { return }
    $members = @()
    for ($p = 0; $p -lt $Model.People.Count; $p++) { if ($Model.People[$p].Course -eq $CourseIdx) { $members += $p } }
    $n = $members.Count
    if ($n -eq 0) { return }
    $keyCount = [Math]::Max(1, $Model.KeyInfo.Count)
    $cnt = New-Object 'int[][]' $groupCount
    $lead = New-Object 'int[][]' $groupCount
    for ($g = 0; $g -lt $groupCount; $g++) { $cnt[$g] = New-Object int[] $keyCount; $lead[$g] = New-Object int[] $keyCount }
    $size = New-Object int[] $groupCount
    $cap = New-Object int[] $groupCount
    $menIn = New-Object long[] $groupCount; $knownGIn = New-Object long[] $groupCount; $youngIn = New-Object long[] $groupCount; $knownAIn = New-Object long[] $groupCount
    $localOf = @{}
    for ($g = 0; $g -lt $groupCount; $g++) { $cap[$g] = $Model.Groups[$groupIdx[$g]].Cap; $localOf[$Model.Groups[$groupIdx[$g]].No] = $g }
    $leaderLocal = New-Object int[] $Model.Leaders.Count
    for ($leaderAt = 0; $leaderAt -lt $Model.Leaders.Count; $leaderAt++) {
        $leaderLocal[$leaderAt] = -1
        $no = $Model.LeaderGroup[$leaderAt]
        if ($no -gt 0 -and $localOf.ContainsKey($no)) {
            $leaderLocal[$leaderAt] = $localOf[$no]
            if ($Model.Leaders[$leaderAt].Center -ge 0) { $lead[$localOf[$no]][$Model.Leaders[$leaderAt].Center]++ }
        }
    }
    $pgen = New-Object int[] $n; $page = New-Object int[] $n; $pcen = New-Object int[] $n; $pg = New-Object int[] $n
    $pkeys = New-Object 'object[]' $n
    [long]$menTotal = 0; [long]$womenTotal = 0; [long]$youngTotal = 0; [long]$oldTotal = 0
    $cluster = @{}
    for ($i = 0; $i -lt $n; $i++) {
        $person = $Model.People[$members[$i]]
        $pgen[$i] = $person.Gender; $page[$i] = $person.AgeGroup; $pcen[$i] = $person.Center
        $keys = New-Object System.Collections.Generic.List[int]
        if ($person.Center -ge 0) { $keys.Add($person.Center) }
        foreach ($k in $person.Apart) { if (-not $keys.Contains($k)) { $keys.Add($k) } }
        $pkeys[$i] = [int[]]$keys.ToArray()
        foreach ($k in $pkeys[$i]) { if (-not $cluster.ContainsKey($k)) { $cluster[$k] = 0 }; $cluster[$k]++ }
        if ($person.Gender -eq 0) { $menTotal++ } elseif ($person.Gender -eq 1) { $womenTotal++ }
        if ($person.AgeGroup -eq 0) { $youngTotal++ } elseif ($person.AgeGroup -eq 1) { $oldTotal++ }
        $pg[$i] = -1
    }
    [long]$genderKnownTotal = $menTotal + $womenTotal; [long]$ageKnownTotal = $youngTotal + $oldTotal
    $useG = ($menTotal -gt 0 -and $womenTotal -gt 0); $useA = ($youngTotal -gt 0 -and $oldTotal -gt 0)
    # 처음 놓기: 큰 센터 묶음부터, 같은 크기면 사람의 값 순서
    $orderKeys = New-Object string[] $n
    $order = New-Object int[] $n
    for ($i = 0; $i -lt $n; $i++) {
        $biggest = 0
        foreach ($k in $pkeys[$i]) { if ($cluster[$k] -gt $biggest) { $biggest = $cluster[$k] } }
        $orderKeys[$i] = '{0:D5}|{1:D6}' -f (99999 - $biggest), $i
        $order[$i] = $i
    }
    [Array]::Sort([Array]$orderKeys, [Array]$order, [Collections.IComparer][StringComparer]::Ordinal)
    foreach ($i in $order) {
        $best = -1; $b1 = 0; $b2 = 0; $b3 = 0; $b4 = 0
        for ($g = 0; $g -lt $groupCount; $g++) {
            if ($size[$g] -ge $cap[$g]) { continue }
            $t1 = 0
            foreach ($k in $pkeys[$i]) { $t1 += $cnt[$g][$k] }
            if ($pcen[$i] -ge 0) { $t1 += $lead[$g][$pcen[$i]] }
            $t2 = 0
            if ($pgen[$i] -eq 0) { $t2 = [Math]::Floor(1000.0 * $menIn[$g] / $cap[$g]) }
            elseif ($pgen[$i] -eq 1) { $t2 = [Math]::Floor(1000.0 * ($knownGIn[$g] - $menIn[$g]) / $cap[$g]) }
            $t3 = 0
            if ($page[$i] -eq 0) { $t3 = [Math]::Floor(1000.0 * $youngIn[$g] / $cap[$g]) }
            elseif ($page[$i] -eq 1) { $t3 = [Math]::Floor(1000.0 * ($knownAIn[$g] - $youngIn[$g]) / $cap[$g]) }
            $t4 = [Math]::Floor(1000.0 * $size[$g] / $cap[$g])
            if ($best -lt 0 -or $t1 -lt $b1 -or ($t1 -eq $b1 -and ($t2 -lt $b2 -or ($t2 -eq $b2 -and ($t3 -lt $b3 -or ($t3 -eq $b3 -and $t4 -lt $b4)))))) {
                $best = $g; $b1 = $t1; $b2 = $t2; $b3 = $t3; $b4 = $t4
            }
        }
        $pg[$i] = $best
        $size[$best]++
        foreach ($k in $pkeys[$i]) { $cnt[$best][$k]++ }
        if ($pgen[$i] -lt 2) { $knownGIn[$best]++; if ($pgen[$i] -eq 0) { $menIn[$best]++ } }
        if ($page[$i] -lt 2) { $knownAIn[$best]++; if ($page[$i] -eq 0) { $youngIn[$best]++ } }
    }
    # 세 조 돌리기에서 쓰는 도우미: 한 조의 (겹침, 남녀 치우침, 연령 치우침) 값과 한 사람 옮기기
    function Get-CycleCost([int]$g) {
        [long]$c1 = 0
        $row = $cnt[$g]
        for ($k = 0; $k -lt $keyCount; $k++) {
            $v = $row[$k]
            if ($v -gt 1) { $c1 += [long]$v * ($v - 1) / 2 }
            if ($v -gt 0) { $c1 += [long]$v * $lead[$g][$k] }
        }
        [long]$c2 = 0; [long]$c3 = 0
        if ($useG) { $x = $menIn[$g] * $genderKnownTotal - $menTotal * $knownGIn[$g]; $c2 = $x * $x }
        if ($useA) { $x = $youngIn[$g] * $ageKnownTotal - $youngTotal * $knownAIn[$g]; $c3 = $x * $x }
        return , ([long[]]@($c1, $c2, $c3))
    }
    function Get-CycleTotal([int[]]$Groups) {
        $sum = [long[]]@(0, 0, 0)
        foreach ($g in $Groups) { $one = Get-CycleCost $g; $sum[0] += $one[0]; $sum[1] += $one[1]; $sum[2] += $one[2] }
        return , $sum
    }
    function Move-CyclePerson([int]$i, [int]$to) {
        $from = $pg[$i]
        foreach ($k in $pkeys[$i]) { $cnt[$from][$k]--; $cnt[$to][$k]++ }
        $size[$from]--; $size[$to]++
        if ($pgen[$i] -lt 2) { $knownGIn[$from]--; $knownGIn[$to]++; if ($pgen[$i] -eq 0) { $menIn[$from]--; $menIn[$to]++ } }
        if ($page[$i] -lt 2) { $knownAIn[$from]--; $knownAIn[$to]++; if ($page[$i] -eq 0) { $youngIn[$from]--; $youngIn[$to]++ } }
        $pg[$i] = $to
    }
    # 맞바꾸기로 다듬기: (센터·조장 겹침, 남녀, 연령) 순서로 앞의 것이 줄거나, 같으면 뒤의 것이 줄 때만 바꿉니다.
    $improved = $true
    $pass = 0
    while ($improved -and $pass -lt 60) {
        $improved = $false
        $pass++
        for ($i = 0; $i -lt $n; $i++) {
            $ki = $pkeys[$i]; $ci = $pcen[$i]; $gi = $pgen[$i]; $ai = $page[$i]
            for ($j = $i + 1; $j -lt $n; $j++) {
                $groupA = $pg[$i]; $groupB = $pg[$j]
                if ($groupA -eq $groupB) { continue }
                $kj = $pkeys[$j]; $cj = $pcen[$j]; $gj = $pgen[$j]; $aj = $page[$j]
                $d1 = 0
                if ($ci -ne $cj -or $ki.Count -gt 1 -or $kj.Count -gt 1) {
                    $countA = $cnt[$groupA]; $countB = $cnt[$groupB]
                    foreach ($k in $ki) { if ($kj -notcontains $k) { $d1 += $countB[$k] - $countA[$k] + 1 } }
                    foreach ($k in $kj) { if ($ki -notcontains $k) { $d1 += $countA[$k] - $countB[$k] + 1 } }
                    if ($ci -ne $cj) {
                        if ($ci -ge 0) { $d1 += $lead[$groupB][$ci] - $lead[$groupA][$ci] }
                        if ($cj -ge 0) { $d1 += $lead[$groupA][$cj] - $lead[$groupB][$cj] }
                    }
                }
                if ($d1 -gt 0) { continue }
                [long]$d2 = 0
                if ($useG -and $gi -ne $gj) {
                    $menA = $menIn[$groupA]; $knownA = $knownGIn[$groupA]; $menB = $menIn[$groupB]; $knownB = $knownGIn[$groupB]
                    $x = $menA * $genderKnownTotal - $menTotal * $knownA; $y = $menB * $genderKnownTotal - $menTotal * $knownB
                    $old = $x * $x + $y * $y
                    if ($gi -eq 0) { $menA--; $menB++ }
                    if ($gj -eq 0) { $menA++; $menB-- }
                    if ($gi -lt 2) { $knownA--; $knownB++ }
                    if ($gj -lt 2) { $knownA++; $knownB-- }
                    $x = $menA * $genderKnownTotal - $menTotal * $knownA; $y = $menB * $genderKnownTotal - $menTotal * $knownB
                    $d2 = $x * $x + $y * $y - $old
                }
                if ($d1 -eq 0 -and $d2 -gt 0) { continue }
                [long]$d3 = 0
                if ($useA -and $ai -ne $aj) {
                    $youngA = $youngIn[$groupA]; $ageKnownA = $knownAIn[$groupA]; $youngB = $youngIn[$groupB]; $ageKnownB = $knownAIn[$groupB]
                    $x = $youngA * $ageKnownTotal - $youngTotal * $ageKnownA; $y = $youngB * $ageKnownTotal - $youngTotal * $ageKnownB
                    $old = $x * $x + $y * $y
                    if ($ai -eq 0) { $youngA--; $youngB++ }
                    if ($aj -eq 0) { $youngA++; $youngB-- }
                    if ($ai -lt 2) { $ageKnownA--; $ageKnownB++ }
                    if ($aj -lt 2) { $ageKnownA++; $ageKnownB-- }
                    $x = $youngA * $ageKnownTotal - $youngTotal * $ageKnownA; $y = $youngB * $ageKnownTotal - $youngTotal * $ageKnownB
                    $d3 = $x * $x + $y * $y - $old
                }
                if ($d1 -lt 0 -or ($d1 -eq 0 -and ($d2 -lt 0 -or ($d2 -eq 0 -and $d3 -lt 0)))) {
                    foreach ($k in $ki) { $cnt[$groupA][$k]--; $cnt[$groupB][$k]++ }
                    foreach ($k in $kj) { $cnt[$groupB][$k]--; $cnt[$groupA][$k]++ }
                    if ($gi -lt 2) { $knownGIn[$groupA]--; $knownGIn[$groupB]++; if ($gi -eq 0) { $menIn[$groupA]--; $menIn[$groupB]++ } }
                    if ($gj -lt 2) { $knownGIn[$groupB]--; $knownGIn[$groupA]++; if ($gj -eq 0) { $menIn[$groupB]--; $menIn[$groupA]++ } }
                    if ($ai -lt 2) { $knownAIn[$groupA]--; $knownAIn[$groupB]++; if ($ai -eq 0) { $youngIn[$groupA]--; $youngIn[$groupB]++ } }
                    if ($aj -lt 2) { $knownAIn[$groupB]--; $knownAIn[$groupA]++; if ($aj -eq 0) { $youngIn[$groupB]--; $youngIn[$groupA]++ } }
                    $pg[$i] = $groupB; $pg[$j] = $groupA
                    $improved = $true
                }
            }
        }
        # 조장 맞바꾸기(같은 과정 안, 조가 정해지지 않은 조장끼리)
        for ($leaderAt = 0; $leaderAt -lt $Model.Leaders.Count; $leaderAt++) {
            $groupA = $leaderLocal[$leaderAt]
            if ($groupA -lt 0 -or $Model.Leaders[$leaderAt].Fixed -gt 0) { continue }
            for ($other = $leaderAt + 1; $other -lt $Model.Leaders.Count; $other++) {
                $groupB = $leaderLocal[$other]
                if ($groupB -lt 0 -or $groupB -eq $groupA -or $Model.Leaders[$other].Fixed -gt 0) { continue }
                $centerL = $Model.Leaders[$leaderAt].Center; $centerM = $Model.Leaders[$other].Center
                if ($centerL -eq $centerM) { continue }
                $delta = 0
                if ($centerL -ge 0) { $delta += $cnt[$groupB][$centerL] - $cnt[$groupA][$centerL] }
                if ($centerM -ge 0) { $delta += $cnt[$groupA][$centerM] - $cnt[$groupB][$centerM] }
                if ($delta -lt 0) {
                    if ($centerL -ge 0) { $lead[$groupA][$centerL]--; $lead[$groupB][$centerL]++ }
                    if ($centerM -ge 0) { $lead[$groupB][$centerM]--; $lead[$groupA][$centerM]++ }
                    $leaderLocal[$leaderAt] = $groupB; $leaderLocal[$other] = $groupA
                    $Model.LeaderGroup[$leaderAt] = $Model.Groups[$groupIdx[$groupB]].No
                    $Model.LeaderGroup[$other] = $Model.Groups[$groupIdx[$groupA]].No
                    $groupA = $groupB
                    $improved = $true
                }
            }
        }
        if (-not $improved -and $groupCount -ge 3) {
            # 둘씩 맞바꿔서는 더 나아지지 않을 때: 세 조를 도는 이동(가→나, 나→다, 다→가)을 봅니다.
            # 어긋난 조(센터 겹침이 있거나, 남녀·연령이 과정 비율에서 한 명 이상 벗어난 조)끼리만 찾습니다.
            $bad = New-Object System.Collections.Generic.List[int]
            for ($g = 0; $g -lt $groupCount; $g++) {
                if ((Get-CycleCost $g)[0] -gt 0) { $bad.Add($g); continue }
                if ($useG -and [Math]::Abs($menIn[$g] * $genderKnownTotal - $menTotal * $knownGIn[$g]) -ge $genderKnownTotal) { $bad.Add($g); continue }
                if ($useA -and [Math]::Abs($youngIn[$g] * $ageKnownTotal - $youngTotal * $knownAIn[$g]) -ge $ageKnownTotal) { $bad.Add($g) }
            }
            $byGroup = New-Object 'object[]' $groupCount
            for ($g = 0; $g -lt $groupCount; $g++) { $byGroup[$g] = New-Object System.Collections.Generic.List[int] }
            for ($i = 0; $i -lt $n; $i++) { $byGroup[$pg[$i]].Add($i) }
            foreach ($groupA in $bad) {
                if ($improved) { break }
                foreach ($groupB in $bad) {
                    if ($improved) { break }
                    if ($groupB -eq $groupA) { continue }
                    foreach ($i in $byGroup[$groupA].ToArray()) {
                        if ($improved) { break }
                        foreach ($j in $byGroup[$groupB].ToArray()) {
                            if ($improved) { break }
                            for ($k = 0; $k -lt $n; $k++) {
                                $groupC = $pg[$k]
                                if ($groupC -eq $groupA -or $groupC -eq $groupB) { continue }
                                $before = Get-CycleTotal @($groupA, $groupB, $groupC)
                                Move-CyclePerson $i $groupB; Move-CyclePerson $j $groupC; Move-CyclePerson $k $groupA
                                $after = Get-CycleTotal @($groupA, $groupB, $groupC)
                                if ($after[0] -lt $before[0] -or ($after[0] -eq $before[0] -and ($after[1] -lt $before[1] -or ($after[1] -eq $before[1] -and $after[2] -lt $before[2])))) {
                                    $improved = $true
                                    break
                                }
                                Move-CyclePerson $k $groupC; Move-CyclePerson $j $groupB; Move-CyclePerson $i $groupA
                            }
                        }
                    }
                }
            }
        }
    }
    for ($i = 0; $i -lt $n; $i++) { $Model.Assign[$members[$i]] = $Model.Groups[$groupIdx[$pg[$i]]].No }
}

function Invoke-Assignment($Model) {
    $Model.Assign = New-Object int[] $Model.People.Count
    Set-LeaderPlacement $Model
    for ($c = 0; $c -lt $Model.Courses.Count; $c++) { Invoke-CourseAssignment $Model $c }
}

# ---------- 기준 검사 (배정 함수와 따로, 처음부터 다시 셉니다) ----------

function Get-GroupLabel($Model, [int]$No) { return ('{0}조' -f $No) }

function Get-CourseRange($Model, [int]$Course) {
    $nos = @($Model.Groups | Where-Object { $_.Course -eq $Course } | ForEach-Object { $_.No })
    if ($nos.Count -eq 0) { return '' }
    if ($nos.Count -eq 1) { return ('{0}조' -f $nos[0]) }
    return ('{0}~{1}조' -f $nos[0], $nos[-1])
}

function New-Violation($Model, [int]$No, [int]$Course, [string]$Criterion, [string]$What, [string]$Why, [string]$Kind, [string]$Signature, [int]$Excess = 0) {
    $edit = ''
    if ($Kind -eq 'avoidable') {
        $Kind = 'not_found'
        if ($No -gt 0 -and $Model.TouchedGroups.ContainsKey($No)) {
            $Kind = 'staff_edit'
            $edit = ($Model.TouchedGroups[$No] | Select-Object -Unique) -join ', '
        }
    }
    $kindText = @{ unavoidable = '피할 수 없음'; missing_data = '자료 부족'; staff_edit = '직원 수정 때문'; not_found = '프로그램이 못 찾음' }[$Kind]
    if ($Kind -eq 'staff_edit') { $Why = '직원이 고친 결과입니다(' + $edit + '). ' + $Why }
    elseif ($Kind -eq 'not_found') { $Why = '피할 수 있었는데 프로그램이 더 나은 배정을 찾지 못했습니다. ' + $Why }
    $groupText = '-'
    if ($No -gt 0) { $groupText = '{0}조' -f $No }
    elseif ($No -lt 0) { $groupText = Get-CourseRange $Model $Course }
    $courseText = ''
    if ($Course -ge 0) { $courseText = $Model.Courses[$Course] }
    return [ordered]@{
        group = $groupText; group_no = $No; course = $courseText; criterion = $Criterion; what = $What; why = $Why.Trim()
        kind = $Kind; kind_text = $kindText; edit = $edit; excess = $Excess; signature = $Signature
    }
}

function Test-ShareBound([long]$Part, [long]$Known, [long]$CourseA, [long]$CourseTotal) {
    # 비율대로 나눈 몫의 내림·올림 사이이면 대등으로 봅니다. 가능한 가장 대등한 차이도 함께 돌려줍니다.
    $numerator = $CourseA * $Known
    $lo = [long][Math]::Floor([double]$numerator / $CourseTotal)
    $hi = [long][Math]::Ceiling([double]$numerator / $CourseTotal)
    $best = [long]::MaxValue
    for ($x = $lo; $x -le $hi; $x++) { $best = [Math]::Min($best, [Math]::Abs(2 * $x - $Known)) }
    $inShare = ($Part -ge $lo -and $Part -le $hi)
    return @{ inside = $inShare; best = $best; lo = $lo; hi = $hi }
}

function Test-GroupCriteria($Model) {
    $rows = New-Object System.Collections.Generic.List[object]
    $groupsByNo = @{}
    foreach ($group in $Model.Groups) {
        $groupsByNo[$group.No] = @{ No = $group.No; Course = $group.Course; Members = (New-Object System.Collections.Generic.List[object]); Leaders = (New-Object System.Collections.Generic.List[object]) }
    }
    for ($p = 0; $p -lt $Model.People.Count; $p++) {
        $no = $Model.Assign[$p]
        if ($groupsByNo.ContainsKey($no)) { $groupsByNo[$no].Members.Add($Model.People[$p]) }
    }
    $spare = New-Object System.Collections.Generic.List[object]
    for ($l = 0; $l -lt $Model.Leaders.Count; $l++) {
        $no = $Model.LeaderGroup[$l]
        if ($no -gt 0 -and $groupsByNo.ContainsKey($no)) { $groupsByNo[$no].Leaders.Add($Model.Leaders[$l]) }
        else { $spare.Add($Model.Leaders[$l]) }
    }
    $stats = [ordered]@{ center_excess_total = 0; center_excess_minimum = 0 }
    for ($c = 0; $c -lt $Model.Courses.Count; $c++) {
        $groups = @($Model.Groups | Where-Object { $_.Course -eq $c } | ForEach-Object { $groupsByNo[$_.No] })
        if ($groups.Count -eq 0) { continue }
        $groupTotal = $groups.Count
        $courseName = $Model.Courses[$c]
        # 기준 1: 과정 분리
        foreach ($group in $groups) {
            foreach ($person in $group.Members) {
                if ($person.Course -ne $c) {
                    $rows.Add((New-Violation $Model $group.No $c '1' ('{0} 과정의 {1}이(가) {2} 조에 있음' -f $Model.Courses[$person.Course], $person.Display, $courseName) '과정이 다른 사람은 섞지 않습니다.' 'avoidable' ('1|{0}|{1}|{2}' -f $group.No, $person.Key, $person.Row)))
                }
            }
            foreach ($leader in $group.Leaders) {
                if ($leader.Course -ge 0 -and $leader.Course -ne $c) {
                    $rows.Add((New-Violation $Model $group.No $c '1' ('{0} 과정 조장 {1}이(가) {2} 조에 있음' -f $Model.Courses[$leader.Course], $leader.Display, $courseName) '조장 목록의 과정과 조의 과정이 다릅니다.' 'avoidable' ('1L|{0}|{1}|{2}' -f $group.No, $leader.Key, $leader.Row)))
                }
            }
        }
        # 인원 균형
        $sizes = @($groups | ForEach-Object { $_.Members.Count })
        $minSize = ($sizes | Measure-Object -Minimum).Minimum
        $maxSize = ($sizes | Measure-Object -Maximum).Maximum
        if ($maxSize - $minSize -gt 1) {
            foreach ($group in $groups) {
                if ($group.Members.Count -eq $maxSize -or $group.Members.Count -eq $minSize) {
                    $rows.Add((New-Violation $Model $group.No $c '인원' ('{0}명(같은 과정 조는 {1}~{2}명)' -f $group.Members.Count, $minSize, $maxSize) '한 과정 안에서 조 인원 차이는 1명까지입니다.' 'avoidable' ('size|{0}' -f $group.No)))
                }
            }
        }
        $all = @($groups | ForEach-Object { $_.Members } | ForEach-Object { $_ })
        # 기준 3: 남녀
        [long]$courseMen = @($all | Where-Object { $_.Gender -eq 0 }).Count
        [long]$courseWomen = @($all | Where-Object { $_.Gender -eq 1 }).Count
        if ($courseMen + $courseWomen -gt 0 -and ($courseMen -eq 0 -or $courseWomen -eq 0)) {
            $only = '여자'
            if ($courseWomen -eq 0) { $only = '남자' }
            if (@($groups | Where-Object { @($_.Members | Where-Object { $_.Gender -lt 2 }).Count -ge 2 }).Count -gt 0) {
                $rows.Add((New-Violation $Model -1 $c '3' ('이 과정은 성별을 아는 사람이 모두 {0}' -f $only) '과정을 섞지 않으므로 남녀를 맞출 수 없습니다.' 'unavoidable' ('3|course|{0}' -f $c)))
            }
        }
        foreach ($group in $groups) {
            $men = [long]@($group.Members | Where-Object { $_.Gender -eq 0 }).Count
            $women = [long]@($group.Members | Where-Object { $_.Gender -eq 1 }).Count
            $unknownCount = @($group.Members | Where-Object { $_.Gender -eq 2 }).Count
            if ($unknownCount -gt 0) {
                $rows.Add((New-Violation $Model $group.No $c '3' ('성별 모름 {0}명' -f $unknownCount) '성별 칸이 비었거나 알아볼 수 없어 남녀 계산에서 따로 셌습니다.' 'missing_data' ('3|unknown|{0}' -f $group.No)))
            }
            if ($courseMen -gt 0 -and $courseWomen -gt 0 -and ($men + $women) -ge 1) {
                $bound = Test-ShareBound $men ($men + $women) $courseMen ($courseMen + $courseWomen)
                $balanced = [Math]::Abs($men - $women) -le (($men + $women) % 2)
                if (-not $bound.inside -and -not $balanced) {
                    $rows.Add((New-Violation $Model $group.No $c '3' ('남 {0}·여 {1}' -f $men, $women) ('과정 전체가 남 {0}·여 {1}이라 이 조는 남 {2}~{3}명이면 대등합니다.' -f $courseMen, $courseWomen, $bound.lo, $bound.hi) 'avoidable' ('3|{0}' -f $group.No)))
                }
                elseif ($bound.best -ge 2 -and -not $balanced) {
                    $rows.Add((New-Violation $Model $group.No $c '3' ('남 {0}·여 {1}' -f $men, $women) ('과정 전체가 남 {0}·여 {1}이라 이 조에서 이보다 대등하게 할 수 없습니다.' -f $courseMen, $courseWomen) 'unavoidable' ('3|share|{0}' -f $group.No)))
                }
            }
        }
        # 기준 2: 연령
        [long]$courseYoung = @($all | Where-Object { $_.AgeGroup -eq 0 }).Count
        [long]$courseOld = @($all | Where-Object { $_.AgeGroup -eq 1 }).Count
        if ($courseYoung + $courseOld -gt 0 -and ($courseYoung -eq 0 -or $courseOld -eq 0)) {
            if (@($groups | Where-Object { @($_.Members | Where-Object { $_.AgeGroup -lt 2 }).Count -ge 2 }).Count -gt 0) {
                $rows.Add((New-Violation $Model -1 $c '2' '이 과정은 나이를 아는 사람이 모두 한 연령 그룹' '나이가 모두 같거나 기준 나이의 한쪽에만 있어 섞을 수 없습니다.' 'unavoidable' ('2|course|{0}' -f $c)))
            }
        }
        foreach ($group in $groups) {
            $young = [long]@($group.Members | Where-Object { $_.AgeGroup -eq 0 }).Count
            $old = [long]@($group.Members | Where-Object { $_.AgeGroup -eq 1 }).Count
            $unknownCount = @($group.Members | Where-Object { $_.AgeGroup -eq 2 }).Count
            if ($unknownCount -gt 0) {
                $rows.Add((New-Violation $Model $group.No $c '2' ('연령 모름 {0}명' -f $unknownCount) '생년월일·나이가 비었거나 알아볼 수 없어 연령 계산에서 따로 셌습니다.' 'missing_data' ('2|unknown|{0}' -f $group.No)))
            }
            if ($courseYoung -gt 0 -and $courseOld -gt 0 -and ($young + $old) -ge 2) {
                $bound = Test-ShareBound $young ($young + $old) $courseYoung ($courseYoung + $courseOld)
                $balanced = [Math]::Abs($young - $old) -le (($young + $old) % 2)
                if (-not $bound.inside -and -not $balanced) {
                    $rows.Add((New-Violation $Model $group.No $c '2' ('연령1 {0}·연령2 {1}' -f $young, $old) ('과정 전체가 연령1 {0}·연령2 {1}이라 이 조는 연령1 {2}~{3}명이면 섞인 것으로 봅니다.' -f $courseYoung, $courseOld, $bound.lo, $bound.hi) 'avoidable' ('2|{0}' -f $group.No)))
                }
                elseif ($bound.best -ge 2 -and -not $balanced) {
                    $rows.Add((New-Violation $Model $group.No $c '2' ('연령1 {0}·연령2 {1}' -f $young, $old) ('과정 전체가 연령1 {0}·연령2 {1}이라 이 조에서 이보다 고르게 할 수 없습니다.' -f $courseYoung, $courseOld) 'unavoidable' ('2|share|{0}' -f $group.No)))
                }
            }
        }
        # 기준 4: 같은 센터·따로 둘 묶음
        $keyTotals = @{}
        foreach ($person in $all) {
            $keys = New-Object System.Collections.Generic.List[int]
            if ($person.Center -ge 0) { $keys.Add($person.Center) }
            foreach ($k in $person.Apart) { if (-not $keys.Contains($k)) { $keys.Add($k) } }
            foreach ($k in $keys) { if (-not $keyTotals.ContainsKey($k)) { $keyTotals[$k] = 0 }; $keyTotals[$k]++ }
        }
        $perKeyRows = @{}
        $perKeyExcess = @{}
        $perKeyMax = @{}
        foreach ($group in $groups) {
            $unknown = @($group.Members | Where-Object { $_.Center -lt 0 })
            if ($unknown.Count -gt 0) {
                $rows.Add((New-Violation $Model $group.No $c '4' ('센터 모름 {0}명: {1}' -f $unknown.Count, (($unknown | ForEach-Object { $_.Display }) -join ', ')) '센터 칸이 비어 같은 센터인지 검사하지 못했습니다(기준 5도 마찬가지).' 'missing_data' ('4|unknown|{0}' -f $group.No)))
            }
            $byKey = @{}
            foreach ($person in $group.Members) {
                $keys = New-Object System.Collections.Generic.List[int]
                if ($person.Center -ge 0) { $keys.Add($person.Center) }
                foreach ($k in $person.Apart) { if (-not $keys.Contains($k)) { $keys.Add($k) } }
                foreach ($k in $keys) {
                    if (-not $byKey.ContainsKey($k)) { $byKey[$k] = New-Object System.Collections.Generic.List[object] }
                    $byKey[$k].Add($person)
                }
            }
            foreach ($k in @($byKey.Keys | Sort-Object)) {
                $list = $byKey[$k]
                if (-not $perKeyMax.ContainsKey($k) -or $perKeyMax[$k] -lt $list.Count) { $perKeyMax[$k] = $list.Count }
                if ($list.Count -lt 2) { continue }
                if (-not $perKeyRows.ContainsKey($k)) { $perKeyRows[$k] = New-Object System.Collections.Generic.List[object]; $perKeyExcess[$k] = 0 }
                $perKeyExcess[$k] += $list.Count - 1
                $perKeyRows[$k].Add(@{ group = $group; list = $list })
            }
        }
        foreach ($k in @($keyTotals.Keys | Sort-Object)) {
            $total = $keyTotals[$k]
            $minimum = [Math]::Max(0, $total - $groupTotal)
            $stats.center_excess_minimum += $minimum
            if (-not $perKeyRows.ContainsKey($k)) { continue }
            $stats.center_excess_total += $perKeyExcess[$k]
            $fair = ($perKeyExcess[$k] -le $minimum -and $perKeyMax[$k] -le [Math]::Ceiling([double]$total / $groupTotal))
            $info = $Model.KeyInfo[$k]
            foreach ($entry in $perKeyRows[$k]) {
                $names = ($entry.list | ForEach-Object { $_.Display }) -join ', '
                if ($info.kind -eq 'center') { $what = '같은 센터 묶음 「{0}」 {1}명: {2}' -f $info.label, $entry.list.Count, $names }
                else { $what = '따로 둘 묶음 「{0}」 {1}명: {2}' -f $info.label, $entry.list.Count, $names }
                if ($fair) {
                    $why = '이 과정에 이 묶음이 {0}명이고 조가 {1}개라 조마다 {2}명까지 겹칠 수밖에 없습니다.' -f $total, $groupTotal, [Math]::Ceiling([double]$total / $groupTotal)
                    $rows.Add((New-Violation $Model $entry.group.No $c '4' $what $why 'unavoidable' ('4|{0}|{1}' -f $entry.group.No, $info.key) ($entry.list.Count - 1)))
                }
                else {
                    $why = '이 과정에 이 묶음이 {0}명이고 조가 {1}개라 겹치지 않게(또는 덜 겹치게) 나눌 수 있습니다.' -f $total, $groupTotal
                    $rows.Add((New-Violation $Model $entry.group.No $c '4' $what $why 'avoidable' ('4|{0}|{1}' -f $entry.group.No, $info.key) ($entry.list.Count - 1)))
                }
            }
        }
        # 기준 5: 조장과 같은 센터
        $leaderKeyGroups = @{}
        foreach ($group in $groups) {
            foreach ($leader in $group.Leaders) {
                if ($leader.Center -ge 0) {
                    if (-not $leaderKeyGroups.ContainsKey($leader.Center)) { $leaderKeyGroups[$leader.Center] = @{} }
                    $leaderKeyGroups[$leader.Center][$group.No] = $true
                }
            }
        }
        $centerTotals = @{}
        foreach ($person in $all) { if ($person.Center -ge 0) { if (-not $centerTotals.ContainsKey($person.Center)) { $centerTotals[$person.Center] = 0 }; $centerTotals[$person.Center]++ } }
        $conflicts = @{}
        $conflictRows = @{}
        foreach ($group in $groups) {
            if ($group.Leaders.Count -eq 0) {
                $available = (Get-Items $Model.Leaders).Count
                $kind = 'avoidable'
                $why = '조장 목록에 남는 조장이 있는데 이 조에 조장이 없습니다.'
                if ($spare.Count -eq 0) { $kind = 'unavoidable'; $why = '조장 수가 조 수보다 적습니다.' }
                if ($available -eq 0) { $why = '조장 목록이 없습니다.' }
                $rows.Add((New-Violation $Model $group.No $c '5' '조장 없음' $why $kind ('5|none|{0}' -f $group.No)))
                continue
            }
            foreach ($leader in $group.Leaders) {
                if ($leader.Center -lt 0) {
                    $rows.Add((New-Violation $Model $group.No $c '5' ('조장 {0} 센터 모름' -f $leader.Display) '조장 목록의 센터가 비어 검사하지 못했습니다.' 'missing_data' ('5|unknown|{0}|{1}' -f $group.No, $leader.Row)))
                    continue
                }
                $same = @($group.Members | Where-Object { $_.Center -eq $leader.Center })
                if ($same.Count -eq 0) { continue }
                if (-not $conflicts.ContainsKey($leader.Center)) { $conflicts[$leader.Center] = 0; $conflictRows[$leader.Center] = New-Object System.Collections.Generic.List[object] }
                $conflicts[$leader.Center] += $same.Count
                $conflictRows[$leader.Center].Add(@{ group = $group; leader = $leader; same = $same })
            }
        }
        foreach ($k in @($conflictRows.Keys | Sort-Object)) {
            $total = 0
            if ($centerTotals.ContainsKey($k)) { $total = $centerTotals[$k] }
            $leaderGroups = $leaderKeyGroups[$k].Count
            $floor = [int][Math]::Floor([double]$total / $groupTotal)
            $remainder = $total % $groupTotal
            $lowerBound = $leaderGroups * $floor + [Math]::Max(0, $remainder - ($groupTotal - $leaderGroups))
            $fair = ($conflicts[$k] -le $lowerBound)
            foreach ($entry in $conflictRows[$k]) {
                $what = '조장 {0}(「{1}」)과 같은 센터 참가자 {2}명: {3}' -f $entry.leader.Display, $Model.KeyInfo[$k].label, $entry.same.Count, (($entry.same | ForEach-Object { $_.Display }) -join ', ')
                if ($fair) {
                    $why = '이 과정에 「{0}」 참가자가 {1}명, 조가 {2}개이고 그 센터 조장이 {3}개 조에 있어 기준 4를 지키면 피할 수 없습니다.' -f $Model.KeyInfo[$k].label, $total, $groupTotal, $leaderGroups
                    $rows.Add((New-Violation $Model $entry.group.No $c '5' $what $why 'unavoidable' ('5|{0}|{1}' -f $entry.group.No, $entry.leader.Row)))
                }
                else {
                    $why = '이 센터 참가자를 조장이 다른 조로 옮기거나 조장을 바꾸면 피할 수 있습니다.'
                    $rows.Add((New-Violation $Model $entry.group.No $c '5' $what $why 'avoidable' ('5|{0}|{1}' -f $entry.group.No, $entry.leader.Row)))
                }
            }
        }
    }
    foreach ($leader in $spare) {
        $why = '조장이 조 수보다 많습니다.'
        $kind = 'unavoidable'
        $rows.Add((New-Violation $Model 0 $leader.Course '5' ('남는 조장 {0}' -f $leader.Display) $why $kind ('5|spare|{0}' -f $leader.Row)))
    }
    # 조 번호 → 기준 순서로 보여 줍니다(같은 자리는 검사한 순서 그대로).
    $order = @{ '1' = 1; '인원' = 2; '2' = 4; '3' = 3; '4' = 5; '5' = 6 }
    $keys = New-Object string[] $rows.Count
    $items = $rows.ToArray()
    for ($i = 0; $i -lt $items.Count; $i++) {
        $no = $items[$i].group_no
        if ($no -lt 0) {
            $first = @($Model.Groups | Where-Object { $_.Course -eq ([Array]::IndexOf($Model.Courses.ToArray(), $items[$i].course)) } | Select-Object -First 1)
            $no = 0
            if ($first.Count -gt 0) { $no = $first[0].No }
        }
        elseif ($no -eq 0) { $no = 999 }
        $keys[$i] = '{0:D3}|{1}|{2:D5}' -f $no, $order[[string]$items[$i].criterion], $i
    }
    [Array]::Sort([Array]$keys, [Array]$items, [Collections.IComparer][StringComparer]::Ordinal)
    $sortedRows = New-Object System.Collections.Generic.List[object]
    foreach ($item in $items) { $sortedRows.Add($item) }
    return @{ rows = $sortedRows; stats = $stats }
}

# ---------- 결과 만들기 ----------

function Get-GroupRows($Model) {
    $list = New-Object System.Collections.Generic.List[object]
    foreach ($group in $Model.Groups) {
        for ($l = 0; $l -lt $Model.Leaders.Count; $l++) {
            if ($Model.LeaderGroup[$l] -ne $group.No) { continue }
            $leader = $Model.Leaders[$l]
            $courseText = ''
            if ($leader.Course -ge 0) { $courseText = $Model.Courses[$leader.Course] }
            $genderText = $leader.GenderText
            if (-not $genderText) { $genderText = '' }
            $list.Add(@([string]$group.No, '조장', $leader.Name, $courseText, $genderText, '', $leader.CenterText, ('조장 {0}' -f $leader.Row)))
        }
        for ($p = 0; $p -lt $Model.People.Count; $p++) {
            if ($Model.Assign[$p] -ne $group.No) { continue }
            $person = $Model.People[$p]
            $ageText = @('연령1', '연령2', '모름')[$person.AgeGroup]
            $list.Add(@([string]$group.No, '참가자', $person.Name, $Model.Courses[$person.Course], $person.GenderText, $ageText, $person.CenterText, [string]$person.Row))
        }
    }
    for ($l = 0; $l -lt $Model.Leaders.Count; $l++) {
        if ($Model.LeaderGroup[$l] -gt 0) { continue }
        $leader = $Model.Leaders[$l]
        $courseText = ''
        if ($leader.Course -ge 0) { $courseText = $Model.Courses[$leader.Course] }
        $list.Add(@('남는 조장', '조장', $leader.Name, $courseText, $leader.GenderText, '', $leader.CenterText, ('조장 {0}' -f $leader.Row)))
    }
    foreach ($item in $Model.Unassigned) {
        $list.Add(@('배정 못 함', '참가자', $item.name, '', '', '', '', [string]$item.row))
    }
    return , $list
}

function Get-Summary($Model, $Check) {
    $list = New-Object System.Collections.Generic.List[object]
    foreach ($group in $Model.Groups) {
        $members = @()
        for ($p = 0; $p -lt $Model.People.Count; $p++) { if ($Model.Assign[$p] -eq $group.No) { $members += $Model.People[$p] } }
        $leaders = @()
        for ($l = 0; $l -lt $Model.Leaders.Count; $l++) { if ($Model.LeaderGroup[$l] -eq $group.No) { $leaders += $Model.Leaders[$l] } }
        $centers = @{}
        foreach ($person in $members) { if ($person.Center -ge 0) { $centers[$person.Center] = $true } }
        $issues = @($Check.rows | Where-Object { $_.group_no -eq $group.No -and $_.kind -ne 'missing_data' }).Count
        $list.Add([ordered]@{
            group = $group.No; course = $Model.Courses[$group.Course]; size = $members.Count
            male = @($members | Where-Object { $_.Gender -eq 0 }).Count; female = @($members | Where-Object { $_.Gender -eq 1 }).Count
            gender_unknown = @($members | Where-Object { $_.Gender -eq 2 }).Count
            age1 = @($members | Where-Object { $_.AgeGroup -eq 0 }).Count; age2 = @($members | Where-Object { $_.AgeGroup -eq 1 }).Count
            age_unknown = @($members | Where-Object { $_.AgeGroup -eq 2 }).Count; centers = $centers.Count
            leader = (($leaders | ForEach-Object { $_.Display }) -join ', '); issues = $issues
            members = @($members | ForEach-Object { '{0}({1}·{2}·{3})' -f $_.Display, $_.GenderText, @('연령1', '연령2', '연령 모름')[$_.AgeGroup], $(if ($_.CenterText) { $_.CenterText } else { '센터 모름' }) })
        })
    }
    return , $list
}

function Get-KindCounts($Rows) {
    $counts = [ordered]@{ unavoidable = 0; missing_data = 0; staff_edit = 0; not_found = 0 }
    foreach ($row in $Rows) { $counts[$row.kind]++ }
    return $counts
}

function Get-DraftMarkdown($Model, $Summary, $Check, [string]$RoundName, [string]$VersionName, $Info, $Changes) {
    $lines = New-Object System.Collections.Generic.List[string]
    $rows = (Get-Items $Check.rows)
    $kinds = Get-KindCounts $rows
    $real = $kinds.unavoidable + $kinds.staff_edit + $kinds.not_found
    $lines.Add(('# {0} 조 배정 초안 {1}' -f $RoundName, $VersionName))
    $lines.Add('')
    $lines.Add(('**결론**: 참가자 {0}명을 {1}개 조로 나눴습니다. 기준 어긋남 {2}건(피할 수 없음 {3}, 직원 수정 때문 {4}, 프로그램이 못 찾음 {5}), 자료 부족 {6}건, 배정 못 한 사람 {7}명.' -f
        $Model.People.Count, $Model.Groups.Count, $real, $kinds.unavoidable, $kinds.staff_edit, $kinds.not_found, $kinds.missing_data, $Model.Unassigned.Count))
    $lines.Add('')
    $lines.Add(('- 회차 시작일: {0}{1}' -f $Info.event_date, $(if ($Info.event_date_source -eq 'today') { ' (말해 주지 않아 오늘로 계산)' } else { '' })))
    $lines.Add(('- 조 수: {0}' -f $Info.basis))
    $lines.Add(('- 연령 그룹: {0}' -f $Model.AgeRule))
    $lines.Add(('- 명단에서 뺀 사람: {0}명(상태 칸 기준)' -f $Model.ExcludedCount))
    $lines.Add('')
    $lines.Add('## 조별 요약')
    $lines.Add('')
    $lines.Add('| 조 | 과정 | 인원 | 남 | 여 | 성별 모름 | 연령1 | 연령2 | 연령 모름 | 센터 수 | 조장 | 어긋남 |')
    $lines.Add('|---|---|---|---|---|---|---|---|---|---|---|---|')
    foreach ($item in $Summary) {
        $lines.Add(('| {0}조 | {1} | {2} | {3} | {4} | {5} | {6} | {7} | {8} | {9} | {10} | {11} |' -f $item.group, $item.course, $item.size, $item.male, $item.female,
            $item.gender_unknown, $item.age1, $item.age2, $item.age_unknown, $item.centers, $(if ($item.leader) { $item.leader } else { '없음' }), $item.issues))
    }
    $lines.Add('')
    $lines.Add(('## 기준 어긋남 ({0}건)' -f $rows.Count))
    $lines.Add('')
    if ($rows.Count -eq 0) { $lines.Add('없음') }
    else {
        $lines.Add('| 조 | 기준 | 무엇이 | 왜 | 분류 |')
        $lines.Add('|---|---|---|---|---|')
        foreach ($row in $rows) { $lines.Add(('| {0} | {1} | {2} | {3} | {4} |' -f $row.group, $row.criterion, $row.what.Replace('|', '/'), $row.why.Replace('|', '/'), $row.kind_text)) }
    }
    if ($Changes) {
        $lines.Add('')
        $lines.Add('## 이번 수정')
        $lines.Add('')
        foreach ($edit in $Changes.edits) { $lines.Add('- ' + $edit) }
        foreach ($moved in $Changes.moved) { $lines.Add(('- 옮긴 사람: {0} {1}조 → {2}' -f $moved.name, $moved.from, $moved.to)) }
        $lines.Add(('- 이번 수정으로 생긴 어긋남 {0}건, 없어진 어긋남 {1}건' -f @($Changes.new_violations).Count, @($Changes.resolved_violations).Count))
        foreach ($item in $Changes.new_violations) { $lines.Add('  - 생김: ' + $item) }
        foreach ($item in $Changes.resolved_violations) { $lines.Add('  - 없어짐: ' + $item) }
    }
    $lines.Add('')
    $lines.Add(('## 배정 못 한 사람 ({0}명)' -f $Model.Unassigned.Count))
    $lines.Add('')
    if ($Model.Unassigned.Count -eq 0) { $lines.Add('없음') }
    foreach ($item in $Model.Unassigned) { $lines.Add(('- {0} (명단 {1}행): {2}' -f $item.name, $item.row, $item.reason)) }
    $lines.Add('')
    $lines.Add(('## 확인 필요 ({0}건)' -f $Model.NeedsCheck.Count))
    $lines.Add('')
    if ($Model.NeedsCheck.Count -eq 0) { $lines.Add('없음') }
    foreach ($item in $Model.NeedsCheck) {
        $where = ''
        if ($item.row -gt 0) { $where = ' (명단 {0}행)' -f $item.row }
        $lines.Add(('- {0}{1}: {2} — {3}' -f $item.name, $where, $item.what, $item.reason))
    }
    $lines.Add('')
    $lines.Add('## 조별 명단')
    $lines.Add('')
    foreach ($item in $Summary) {
        $lines.Add(('- {0}조({1}) 조장 {2}: {3}' -f $item.group, $item.course, $(if ($item.leader) { $item.leader } else { '없음' }), ($item.members -join ', ')))
    }
    $lines.Add('')
    $lines.Add('생년월일과 나이는 이 파일과 AI에게 보낸 내용에 들어 있지 않습니다. 연령은 「연령1·연령2」로만 표시합니다.')
    return (($lines.ToArray()) -join "`r`n") + "`r`n"
}

function Write-VersionFolder([string]$RoundDir, [string]$VersionName, $Files) {
    $target = Join-Path $RoundDir $VersionName
    if (Get-SafeItem $target $true $true) { Stop-Group 'round_busy' }
    $stage = Join-Path $RoundDir ('.building-' + [Guid]::NewGuid().ToString('N'))
    $null = [IO.Directory]::CreateDirectory($stage)
    try {
        foreach ($name in $Files.Keys) { Write-NewBytes (Join-Path $stage $name) $Files[$name] }
        [IO.Directory]::Move($stage, $target)
    }
    catch {
        if ([IO.Directory]::Exists($stage)) { [IO.Directory]::Delete($stage, $true) }
        throw
    }
    return $target
}

# ---------- 상태 기록 ----------

function Open-RoundState([string]$Work, [string]$RoundName, [bool]$Create) {
    $dir = $Work
    foreach ($part in @('.상태', 'roster-check', 'group-assign', $RoundName)) {
        $next = Join-Path $dir $part
        if (-not (Get-SafeItem $next $true $true)) {
            if (-not $Create) { return $null }
            $null = [IO.Directory]::CreateDirectory($next)
        }
        $null = Get-SafeItem $next $true
        $dir = $next
    }
    $lockPath = Join-Path $dir 'write.lock'
    $null = Get-SafeItem $lockPath $false $true
    try { $script:Streams.Add([IO.File]::Open($lockPath, [IO.FileMode]::OpenOrCreate, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)) }
    catch [IO.IOException] { Stop-Group 'round_busy' }
    $events = @(Get-ChildItem -LiteralPath $dir -Force | Where-Object { $_.Name -cmatch '\A[0-9]{8}\.json\z' } | Sort-Object Name)
    $state = $null
    if ($events.Count -gt 0) {
        $latest = $events[-1]
        if ($latest.Name -cne ('{0:D8}.json' -f $events.Count)) { Stop-Group 'history_invalid' }
        $state = (Read-JsonFile $latest.FullName 'history_invalid').value
        if ($state.phase -cnotin @('pending', 'confirmed', 'cancelled', 'invalidated')) { Stop-Group 'history_invalid' }
    }
    return @{ dir = $dir; count = $events.Count; state = $state }
}

function Write-RoundEvent($State, [string]$Phase, $Record) {
    $event = [ordered]@{ phase = $Phase }
    foreach ($key in $Record.Keys) { if ($key -ne 'phase') { $event[$key] = $Record[$key] } }
    $event['utc'] = [DateTime]::UtcNow.ToString('o')
    $temp = Join-Path $State.dir ([Guid]::NewGuid().ToString('N') + '.tmp')
    Write-NewBytes $temp (ConvertTo-TextBytes ((ConvertTo-StableJson $event) + "`n"))
    [IO.File]::Move($temp, (Join-Path $State.dir ('{0:D8}.json' -f ($State.count + 1))))
    $State.count++
    return $event
}

function Get-StateRecord($State) {
    $record = [ordered]@{}
    foreach ($property in $State.PSObject.Properties) { $record[$property.Name] = $property.Value }
    return $record
}

# ---------- 입력 모으기 ----------

function Get-EventDate([string]$Text) {
    if ($Text) {
        $parsed = [datetime]::MinValue
        if (-not [datetime]::TryParseExact($Text.Trim(), 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::None, [ref]$parsed)) {
            Stop-Group 'invalid_arguments'
        }
        return @{ date = $parsed; source = 'given' }
    }
    return @{ date = [datetime]::Today; source = 'today' }
}

function Read-ApartFile([string]$Work, [string]$RoundName) {
    $path = Join-Path (Join-Path (Join-Path (Join-Path $Work '지식') '조배정') $RoundName) '따로둘사람.csv'
    if (-not (Get-SafeItem $path $false $true)) { return @{ lines = $null; stamp = $null } }
    $file = Read-LocalBytes $path 'missing_path' 1048576
    $text = Read-TextFile $path
    return @{ lines = ($text -split "\r\n|\n|\r"); stamp = [ordered]@{ sha256 = $file.hash; size = $file.size } }
}

function Get-Inputs([string]$Work, [string]$RoundName, $Paths, [string]$EventText) {
    $config = Read-GroupConfig $Work
    $event = Get-EventDate $EventText
    if (-not $Paths.roster) { Stop-Group 'invalid_arguments' }
    $rosterPath = [IO.Path]::GetFullPath($Paths.roster)
    $null = Get-SafeItem $rosterPath $false
    $rosterTable = Read-SourceTable $rosterPath $Paths.roster_sheet $Paths.columns '명단' $config @('name', 'gender', 'birth', 'birth_year', 'age', 'course', 'center', 'status', 'apart')
    $leaderTable = $null
    $leaderPath = ''
    if ($Paths.leaders) {
        $leaderPath = [IO.Path]::GetFullPath($Paths.leaders)
        $null = Get-SafeItem $leaderPath $false
        $leaderTable = Read-SourceTable $leaderPath $Paths.leaders_sheet $Paths.leader_columns '조장 목록' $config @('name', 'center', 'gender', 'course', 'group', 'status')
    }
    $apart = Read-ApartFile $Work $RoundName
    $model = New-Model $config $rosterTable $leaderTable $event.date $apart.lines
    return @{
        config = $config; event = $event; roster = $rosterTable; leaders = $leaderTable; apart = $apart; model = $model
        roster_path = $rosterPath; leader_path = $leaderPath
    }
}

function Assert-SourcesUnchanged($Inputs) {
    $after = Get-FileStamp $Inputs.roster_path
    if ($after.sha256 -cne $Inputs.roster.stamp.sha256) { Stop-Group 'source_changed_during_run' }
    $result = [ordered]@{ roster = $after; leaders = $null }
    if ($Inputs.leaders) {
        $leaderAfter = Get-FileStamp $Inputs.leader_path
        if ($leaderAfter.sha256 -cne $Inputs.leaders.stamp.sha256) { Stop-Group 'source_changed_during_run' }
        $result.leaders = $leaderAfter
    }
    return $result
}

function Get-InputRecord($Inputs) {
    $leaders = $null
    if ($Inputs.leaders) {
        $leaders = [ordered]@{
            sha256 = $Inputs.leaders.stamp.sha256; size = $Inputs.leaders.stamp.size; sheet = $Inputs.leaders.sheet
            header_row = $Inputs.leaders.header_row; columns = $Inputs.leaders.columns; unread_columns = $Inputs.leaders.unread_columns
        }
    }
    return [ordered]@{
        roster = [ordered]@{
            sha256 = $Inputs.roster.stamp.sha256; size = $Inputs.roster.stamp.size; sheet = $Inputs.roster.sheet
            header_row = $Inputs.roster.header_row; columns = $Inputs.roster.columns; unread_columns = $Inputs.roster.unread_columns
        }
        leaders = $leaders
        config = [ordered]@{ source = $Inputs.config.source; sha256 = $Inputs.config.sha256 }
        apart_file = $Inputs.apart.stamp
    }
}

function Get-CourseOverview($Model) {
    $list = New-Object System.Collections.Generic.List[object]
    for ($c = 0; $c -lt $Model.Courses.Count; $c++) {
        $people = @($Model.People | Where-Object { $_.Course -eq $c })
        $centers = @{}
        foreach ($person in $people) {
            if ($person.Center -lt 0) { continue }
            if (-not $centers.ContainsKey($person.Center)) { $centers[$person.Center] = 0 }
            $centers[$person.Center]++
        }
        $max = 0
        $maxLabel = ''
        foreach ($k in @($centers.Keys | Sort-Object)) { if ($centers[$k] -gt $max) { $max = $centers[$k]; $maxLabel = $Model.KeyInfo[$k].label } }
        $list.Add([ordered]@{
            course = $Model.Courses[$c]; people = $people.Count
            male = @($people | Where-Object { $_.Gender -eq 0 }).Count; female = @($people | Where-Object { $_.Gender -eq 1 }).Count
            gender_unknown = @($people | Where-Object { $_.Gender -eq 2 }).Count
            age1 = @($people | Where-Object { $_.AgeGroup -eq 0 }).Count; age2 = @($people | Where-Object { $_.AgeGroup -eq 1 }).Count
            age_unknown = @($people | Where-Object { $_.AgeGroup -eq 2 }).Count
            centers = $centers.Count; largest_center = $maxLabel; largest_center_people = $max
            leaders = @($Model.Leaders | Where-Object { $_.Course -eq $c }).Count
        })
    }
    return , $list
}

function Get-PigeonWarnings($Model, [int[]]$PerCourse) {
    $warnings = New-Object System.Collections.Generic.List[string]
    $overview = Get-CourseOverview $Model
    for ($c = 0; $c -lt $Model.Courses.Count; $c++) {
        $item = $overview[$c]
        if ($PerCourse[$c] -gt 0 -and $item.largest_center_people -gt $PerCourse[$c]) {
            $warnings.Add(('{0}: 「{1}」 센터 묶음이 {2}명인데 조가 {3}개라 같은 센터가 겹치는 조가 생깁니다(기준 4를 다 지킬 수 없음).' -f $item.course, $item.largest_center, $item.largest_center_people, $PerCourse[$c]))
        }
    }
    return , $warnings.ToArray()
}

function Get-DecisionRecord($Model, $Decision) {
    $byCourse = New-Object System.Collections.Generic.List[object]
    $counts = Get-CourseCounts $Model
    for ($c = 0; $c -lt $Model.Courses.Count; $c++) {
        $caps = @($Model.Groups | Where-Object { $_.Course -eq $c } | ForEach-Object { $_.Cap })
        $sizes = ''
        if ($caps.Count -gt 0) {
            $min = ($caps | Measure-Object -Minimum).Minimum; $max = ($caps | Measure-Object -Maximum).Maximum
            if ($min -eq $max) { $sizes = '{0}명' -f $min } else { $sizes = '{0}~{1}명' -f $min, $max }
        }
        $byCourse.Add([ordered]@{ course = $Model.Courses[$c]; people = $counts[$c]; groups = $caps.Count; group_range = (Get-CourseRange $Model $c); sizes = $sizes })
    }
    return [ordered]@{ total_groups = $Model.Groups.Count; basis = $Decision.basis; by_course = $byCourse }
}

# ---------- 동작 ----------

function Get-ResultRoundDir([string]$Work, [string]$RoundName, [bool]$Create) {
    $result = Get-Folder $Work '결과' $Create
    $groupDir = Get-Folder $result '조배정' $Create
    return (Get-Folder $groupDir $RoundName $Create)
}

function Get-NextVersionName([string]$RoundDir) {
    $max = 0
    foreach ($item in @(Get-ChildItem -LiteralPath $RoundDir -Force -Directory)) {
        if ($item.Name -cmatch '\Av([0-9]{3})\z') { $max = [Math]::Max($max, [int]$Matches[1]) }
    }
    if ($max -ge 999) { Stop-Group 'history_invalid' }
    return ('v{0:D3}' -f ($max + 1))
}

function Read-VersionAssignment($Model, $Review) {
    $Model.Assign = New-Object int[] $Model.People.Count
    $Model.LeaderGroup = New-Object int[] $Model.Leaders.Count
    $byRow = @{}
    foreach ($pair in (Get-Items $Review.assignment.participants)) { $byRow[[int]$pair[0]] = [int]$pair[1] }
    for ($p = 0; $p -lt $Model.People.Count; $p++) {
        $row = $Model.People[$p].Row
        if (-not $byRow.ContainsKey($row)) { Stop-Group 'basis_changed' }
        $Model.Assign[$p] = $byRow[$row]
    }
    $leaderRow = @{}
    foreach ($pair in (Get-Items $Review.assignment.leaders)) { $leaderRow[[int]$pair[0]] = [int]$pair[1] }
    for ($l = 0; $l -lt $Model.Leaders.Count; $l++) {
        $row = $Model.Leaders[$l].Row
        if ($leaderRow.ContainsKey($row)) { $Model.LeaderGroup[$l] = $leaderRow[$row] }
    }
}

function Get-AssignmentRecord($Model) {
    $participants = New-Object System.Collections.Generic.List[object]
    $rows = New-Object int[] $Model.People.Count
    $index = New-Object int[] $Model.People.Count
    for ($p = 0; $p -lt $Model.People.Count; $p++) { $rows[$p] = $Model.People[$p].Row; $index[$p] = $p }
    [Array]::Sort([Array]$rows, [Array]$index)
    foreach ($p in $index) { $participants.Add(@([int]$Model.People[$p].Row, [int]$Model.Assign[$p])) }
    $leaders = New-Object System.Collections.Generic.List[object]
    for ($l = 0; $l -lt $Model.Leaders.Count; $l++) { $leaders.Add(@([int]$Model.Leaders[$l].Row, [int]$Model.LeaderGroup[$l])) }
    $groups = New-Object System.Collections.Generic.List[object]
    foreach ($group in $Model.Groups) { $groups.Add(@([int]$group.No, [int]$group.Course, [int]$group.Cap)) }
    return [ordered]@{ groups = $groups; participants = $participants; leaders = $leaders }
}

function Restore-Layout($Model, $Review) {
    $Model.Groups = New-Object System.Collections.Generic.List[object]
    foreach ($item in (Get-Items $Review.assignment.groups)) {
        $Model.Groups.Add(@{ No = [int]$item[0]; Course = [int]$item[1]; Cap = [int]$item[2] })
    }
}

function Build-Version($Work, [string]$RoundName, $Inputs, $Model, $Decision, $Previous, $Changes, $EditHistory, [string]$BaseVersion) {
    $roundDir = Get-ResultRoundDir $Work $RoundName $true
    $versionName = Get-NextVersionName $roundDir
    if (-not $BaseVersion) { $BaseVersion = $versionName }
    $check = Test-GroupCriteria $Model
    $summary = Get-Summary $Model $check
    $info = @{ event_date = $Inputs.event.date.ToString('yyyy-MM-dd'); event_date_source = $Inputs.event.source; basis = $Decision.basis }
    $changeRecord = $null
    if ($Previous) {
        $oldSignatures = @{}
        foreach ($row in (Get-Items $Previous.review.violations)) { $oldSignatures[$row.signature] = $row.what }
        $newSignatures = @{}
        foreach ($row in $check.rows) { $newSignatures[$row.signature] = $row.what }
        $created = @($check.rows | Where-Object { -not $oldSignatures.ContainsKey($_.signature) } | ForEach-Object { '{0} 기준 {1}: {2}' -f $_.group, $_.criterion, $_.what })
        $resolved = @($Previous.review.violations | Where-Object { -not $newSignatures.ContainsKey($_.signature) } | ForEach-Object { '{0} 기준 {1}: {2}' -f $_.group, $_.criterion, $_.what })
        $oldAssign = @{}
        foreach ($pair in (Get-Items $Previous.review.assignment.participants)) { $oldAssign[[int]$pair[0]] = [int]$pair[1] }
        $moved = New-Object System.Collections.Generic.List[object]
        for ($p = 0; $p -lt $Model.People.Count; $p++) {
            $row = $Model.People[$p].Row
            if ($oldAssign.ContainsKey($row) -and $oldAssign[$row] -ne $Model.Assign[$p]) {
                $moved.Add([ordered]@{ name = $Model.People[$p].Display; row = $row; from = $oldAssign[$row]; to = ('{0}조' -f $Model.Assign[$p]) })
            }
        }
        $oldLeaders = @{}
        foreach ($pair in (Get-Items $Previous.review.assignment.leaders)) { $oldLeaders[[int]$pair[0]] = [int]$pair[1] }
        for ($l = 0; $l -lt $Model.Leaders.Count; $l++) {
            $row = $Model.Leaders[$l].Row
            if ($oldLeaders.ContainsKey($row) -and $oldLeaders[$row] -ne $Model.LeaderGroup[$l]) {
                $to = '남는 조장'
                if ($Model.LeaderGroup[$l] -gt 0) { $to = '{0}조 조장' -f $Model.LeaderGroup[$l] }
                $moved.Add([ordered]@{ name = ('조장 ' + $Model.Leaders[$l].Display); row = $row; from = $oldLeaders[$row]; to = $to })
            }
        }
        $edits = @()
        if ($Changes) { $edits = (Get-Items $Changes) }
        $changeRecord = [ordered]@{
            previous_version = $Previous.version; edits = $edits; moved = $moved
            new_violations = $created; resolved_violations = $resolved
        }
    }
    $markdown = Get-DraftMarkdown $Model $summary $check $RoundName $versionName $info $changeRecord
    $files = [ordered]@{}
    $files['조편성표.csv'] = ConvertTo-CsvBytes @('조', '역할', '이름', '과정', '성별', '연령그룹', '센터', '명단 행') (Get-GroupRows $Model)
    $violationRows = @($check.rows | ForEach-Object { , @($_.group, $_.course, $_.criterion, $_.what, $_.why, $_.kind_text, $_.edit) })
    $files['기준어긋남.csv'] = ConvertTo-CsvBytes @('조', '과정', '기준', '무엇이', '왜', '분류', '관련 수정') $violationRows
    $summaryRows = @($summary | ForEach-Object { , @([string]$_.group, $_.course, [string]$_.size, [string]$_.male, [string]$_.female, [string]$_.gender_unknown,
        [string]$_.age1, [string]$_.age2, [string]$_.age_unknown, [string]$_.centers, $_.leader, [string]$_.issues) })
    $files['조별요약.csv'] = ConvertTo-CsvBytes @('조', '과정', '인원', '남', '여', '성별 모름', '연령1', '연령2', '연령 모름', '센터 수', '조장', '어긋남 수') $summaryRows
    $files['초안.md'] = ConvertTo-TextBytes $markdown
    $after = Assert-SourcesUnchanged $Inputs
    $fileList = New-Object System.Collections.Generic.List[object]
    foreach ($name in @($files.Keys)) { $fileList.Add([ordered]@{ name = $name; sha256 = (Get-Hash $files[$name]); size = $files[$name].Length }) }
    $inputRecord = Get-InputRecord $Inputs
    $inputRecord.roster['sha256_after'] = $after.roster.sha256
    if ($after.leaders) { $inputRecord.leaders['sha256_after'] = $after.leaders.sha256 }
    $previousName = $null
    if ($Previous) { $previousName = $Previous.version }
    $review = [ordered]@{
        schema = $script:Schema; round = $RoundName; version = $versionName; previous_version = $previousName; base_version = $BaseVersion
        state = 'pending'; inputs = $inputRecord
        settings = [ordered]@{
            event_date = $info.event_date; event_date_source = $Inputs.event.source; age_rule = $Model.AgeRule
            groups = $Inputs.groups_spec; group_size = $Inputs.group_size
        }
        decision = (Get-DecisionRecord $Model $Decision)
        counts = [ordered]@{
            participants = $Model.People.Count; leaders = $Model.Leaders.Count; excluded = $Model.ExcludedCount; excluded_by_status = $Model.Excluded
            unassigned = $Model.Unassigned.Count; needs_check = $Model.NeedsCheck.Count
        }
        violations_summary = (Get-KindCounts $check.rows)
        center_excess = $check.stats
        violations = (Get-Items $check.rows)
        changes = $changeRecord
        edit_history = (Get-Items $EditHistory)
        files = $fileList
        assignment = (Get-AssignmentRecord $Model)
    }
    $reviewBytes = ConvertTo-TextBytes ((ConvertTo-StableJson $review) + "`n")
    $files['review.json'] = $reviewBytes
    $null = Write-VersionFolder $roundDir $versionName $files
    return @{ version = $versionName; digest = (Get-Hash $reviewBytes); review = $review; summary = $summary; check = $check; changes = $changeRecord }
}

function Get-ReviewOutput($Built, [string]$RoundName, $Model) {
    $rows = @($Built.check.rows | ForEach-Object {
        [ordered]@{ group = $_.group; course = $_.course; criterion = $_.criterion; what = $_.what; why = $_.why; kind = $_.kind; kind_text = $_.kind_text }
    })
    return [ordered]@{
        state = 'pending'; round = $RoundName; version = $Built.version; digest = $Built.digest
        folder = ('결과/조배정/{0}/{1}' -f $RoundName, $Built.version)
        decision = $Built.review.decision; settings = $Built.review.settings; counts = $Built.review.counts
        violations_summary = $Built.review.violations_summary; groups = $Built.summary; violations = $rows
        unassigned = (Get-Items $Model.Unassigned); needs_check = (Get-Items $Model.NeedsCheck); changes = $Built.changes
        choices = @('1. 이대로 확정한다 (Confirm)', '2. 수정하고 다시 확인한다 (Update)', '취소')
        delivery = 'not_sent'
    }
}

function Invoke-Plan([string]$Work, [string]$RoundName) {
    $paths = @{ roster = $script:Opt.Roster; roster_sheet = $script:Opt.RosterSheet; leaders = $script:Opt.Leaders; leaders_sheet = $script:Opt.LeadersSheet
        columns = $script:Opt.Columns; leader_columns = $script:Opt.LeaderColumns }
    $inputs = Get-Inputs $Work $RoundName $paths $script:Opt.EventDate
    $model = $inputs.model
    $recommend = Get-Recommendation $model
    $null = Assert-SourcesUnchanged $inputs
    $byCourse = [ordered]@{}
    for ($c = 0; $c -lt $model.Courses.Count; $c++) { if ($recommend.groups[$c] -gt 0) { $byCourse[$model.Courses[$c]] = $recommend.groups[$c] } }
    $spec = (@($byCourse.Keys | ForEach-Object { '{0}={1}' -f $_, $byCourse[$_] }) -join ',')
    $leaderInfo = $null
    if ($inputs.leaders) {
        $leaderInfo = [ordered]@{
            count = $model.Leaders.Count; header_row = $inputs.leaders.header_row; columns = $inputs.leaders.columns
            unread_columns = $inputs.leaders.unread_columns; sheet = $inputs.leaders.sheet
            fixed_group = @($model.Leaders | Where-Object { $_.Fixed -gt 0 }).Count
            center_unknown = @($model.Leaders | Where-Object { $_.Center -lt 0 }).Count
        }
    }
    return [ordered]@{
        state = 'plan'; round = $RoundName
        roster = [ordered]@{
            sheet = $inputs.roster.sheet; header_row = $inputs.roster.header_row; columns = $inputs.roster.columns
            unread_columns = $inputs.roster.unread_columns; excluded = $model.ExcludedCount; excluded_by_status = $model.Excluded
            participants = $model.People.Count; unassigned = (Get-Items $model.Unassigned)
        }
        leaders = $leaderInfo
        courses = (Get-CourseOverview $model)
        event_date = [ordered]@{ value = $inputs.event.date.ToString('yyyy-MM-dd'); source = $inputs.event.source }
        age_rule = $model.AgeRule
        config = [ordered]@{ source = $inputs.config.source; default_group_size = $inputs.config.default_group_size }
        recommendation = [ordered]@{ groups = $spec; total = (($recommend.groups | Measure-Object -Sum).Sum); basis = $recommend.basis
            warnings = (Get-PigeonWarnings $model $recommend.groups); ask = '이 조 수로 만들까요?' }
        needs_check = (Get-Items $model.NeedsCheck)
        files_written = 0; delivery = 'not_sent'
    }
}

function Invoke-Draft([string]$Work, [string]$RoundName) {
    $state = Open-RoundState $Work $RoundName $true
    if ($state.state -and $state.state.phase -ceq 'pending') { Stop-Group 'review_pending' @{ version = $state.state.version } }
    $paths = @{ roster = $script:Opt.Roster; roster_sheet = $script:Opt.RosterSheet; leaders = $script:Opt.Leaders; leaders_sheet = $script:Opt.LeadersSheet
        columns = $script:Opt.Columns; leader_columns = $script:Opt.LeaderColumns }
    $inputs = Get-Inputs $Work $RoundName $paths $script:Opt.EventDate
    $model = $inputs.model
    if ($model.People.Count -eq 0) { Stop-Group 'no_participants' }
    $decision = Get-GroupDecision $model $script:Opt.Groups $script:Opt.GroupSize
    Set-GroupLayout $model $decision.groups
    Invoke-Assignment $model
    $previous = $null
    if ($state.state -and $state.state.version) {
        try { $previous = Read-Version $Work $RoundName $state.state.version $state.state.digest }
        catch { $previous = $null }
    }
    $inputs.groups_spec = [string]$script:Opt.Groups
    $inputs.group_size = [int]$script:Opt.GroupSize
    $built = Build-Version $Work $RoundName $inputs $model $decision $previous $null @() ''
    $record = [ordered]@{
        version = $built.version; digest = $built.digest; base_version = $built.version
        paths = [ordered]@{ roster = $inputs.roster_path; roster_sheet = $script:Opt.RosterSheet; leaders = $inputs.leader_path; leaders_sheet = $script:Opt.LeadersSheet
            columns = $script:Opt.Columns; leader_columns = $script:Opt.LeaderColumns; event_date = $inputs.event.date.ToString('yyyy-MM-dd')
            groups = $script:Opt.Groups; group_size = $script:Opt.GroupSize }
        confirmed = $null
    }
    if ($state.state -and $state.state.confirmed) { $record.confirmed = $state.state.confirmed }
    $null = Write-RoundEvent $state 'pending' $record
    return Get-ReviewOutput $built $RoundName $model
}

function Read-Version([string]$Work, [string]$RoundName, [string]$VersionName, [string]$ExpectedDigest) {
    if ($VersionName -cnotmatch '\Av[0-9]{3}\z') { Stop-Group 'review_not_current' }
    $roundDir = Get-ResultRoundDir $Work $RoundName $false
    $dir = Join-Path $roundDir $VersionName
    if (-not (Get-SafeItem $dir $true $true)) { Stop-Group 'version_changed' }
    $file = Read-JsonFile (Join-Path $dir 'review.json') 'version_changed'
    if ($ExpectedDigest -and $file.hash -cne $ExpectedDigest) { Stop-Group 'version_changed' }
    $review = $file.value
    $expected = @('review.json')
    foreach ($entry in (Get-Items $review.files)) {
        $expected += $entry.name
        $local = Read-LocalBytes (Join-Path $dir $entry.name) 'version_changed'
        if ($local.hash -cne $entry.sha256) { Stop-Group 'version_changed' }
    }
    $actual = @(Get-ChildItem -LiteralPath $dir -Force | ForEach-Object { $_.Name })
    if (Compare-Object $expected $actual -CaseSensitive) { Stop-Group 'version_changed' }
    return @{ version = $VersionName; digest = $file.hash; review = $review; dir = $dir }
}

function Test-Basis($Work, [string]$RoundName, $Record, $Review) {
    # 초안을 만든 때의 원본·설정과 지금이 같은지 봅니다.
    $paths = $Record.paths
    try {
        $roster = Get-FileStamp $paths.roster
        if ($roster.sha256 -cne $Review.inputs.roster.sha256) { return $false }
        if ($paths.leaders) {
            $leaders = Get-FileStamp $paths.leaders
            if (-not $Review.inputs.leaders -or $leaders.sha256 -cne $Review.inputs.leaders.sha256) { return $false }
        }
        $config = Read-GroupConfig $Work
        if ($config.source -cne $Review.inputs.config.source -or $config.sha256 -cne $Review.inputs.config.sha256) { return $false }
        $apart = Read-ApartFile $Work $RoundName
        $old = $Review.inputs.apart_file
        if (($null -eq $apart.stamp) -ne ($null -eq $old)) { return $false }
        if ($apart.stamp -and $apart.stamp.sha256 -cne $old.sha256) { return $false }
    }
    catch { return $false }
    return $true
}

function Resolve-Person($Model, $Ref, [string]$Label) {
    if ($null -eq $Ref -or $Ref.name -isnot [string] -or -not $Ref.name.Trim()) { Stop-Group 'request_invalid' }
    $key = ConvertTo-NameKey ($Ref.name -replace '\(\s*\d+\s*행\s*\)\s*\z', '')
    $row = 0
    if ($null -ne $Ref.row) { $row = [int]$Ref.row }
    elseif ($Ref.name -match '\(\s*(\d+)\s*행\s*\)\s*\z') { $row = [int]$Matches[1] }
    $no = 0
    if ($null -ne $Ref.group) { $no = [int]$Ref.group }
    $found = @()
    for ($p = 0; $p -lt $Model.People.Count; $p++) {
        $person = $Model.People[$p]
        if ($person.Key -cne $key) { continue }
        if ($row -gt 0 -and $person.Row -ne $row) { continue }
        if ($no -gt 0 -and $Model.Assign[$p] -ne $no) { continue }
        $found += $p
    }
    if ($found.Count -eq 0) { Stop-Group 'person_not_found' @{ name = (Get-CleanText $Ref.name 40); group = $no } }
    if ($found.Count -gt 1) {
        Stop-Group 'ambiguous_person' @{ name = (Get-CleanText $Ref.name 40); rows = @($found | ForEach-Object { $Model.People[$_].Row }); groups = @($found | ForEach-Object { $Model.Assign[$_] }) }
    }
    return $found[0]
}

function Invoke-Revise([string]$Work, [string]$RoundName) {
    if ($script:Opt.Request -cnotmatch '\A[A-Za-z0-9][A-Za-z0-9-]{0,39}\z') { Stop-Group 'invalid_arguments' }
    $state = Open-RoundState $Work $RoundName $false
    if (-not $state -or -not $state.state -or $state.state.phase -cnotin @('pending', 'confirmed') -or
        $state.state.version -cne $script:Opt.Version -or $state.state.digest -cne $script:Opt.Digest) { Stop-Group 'review_not_current' }
    $record = Get-StateRecord $state.state
    $current = Read-Version $Work $RoundName $script:Opt.Version $script:Opt.Digest
    if (-not (Test-Basis $Work $RoundName $record $current.review)) {
        if ($state.state.phase -ceq 'pending') { $null = Write-RoundEvent $state 'invalidated' $record }
        Stop-Group 'basis_changed'
    }
    $requestPath = Join-Path (Join-Path (Get-ResultRoundDir $Work $RoundName $false) '요청') ($script:Opt.Request + '.json')
    $request = (Read-JsonFile $requestPath 'request_missing').value
    if ($null -eq $request.changes -or (Get-Items $request.changes).Count -lt 1 -or (Get-Items $request.changes).Count -gt 30) { Stop-Group 'request_invalid' }
    $paths = @{ roster = $record.paths.roster; roster_sheet = $record.paths.roster_sheet; leaders = $record.paths.leaders; leaders_sheet = $record.paths.leaders_sheet
        columns = $record.paths.columns; leader_columns = $record.paths.leader_columns }
    $inputs = Get-Inputs $Work $RoundName $paths $record.paths.event_date
    $model = $inputs.model
    $inputs.groups_spec = [string]$record.paths.groups
    $inputs.group_size = [int]$record.paths.group_size
    Restore-Layout $model $current.review
    Read-VersionAssignment $model $current.review
    $history = New-Object System.Collections.Generic.List[object]
    foreach ($item in @($current.review.edit_history)) {
        $history.Add($item)
        foreach ($no in (Get-Items $item.groups)) {
            if (-not $model.TouchedGroups.ContainsKey([int]$no)) { $model.TouchedGroups[[int]$no] = New-Object System.Collections.Generic.List[string] }
            $model.TouchedGroups[[int]$no].Add([string]$item.label)
        }
    }
    $nextVersion = Get-NextVersionName (Get-ResultRoundDir $Work $RoundName $false)
    $texts = New-Object System.Collections.Generic.List[string]
    $index = 0
    foreach ($change in (Get-Items $request.changes)) {
        $index++
        $label = '{0} 수정 {1}' -f $nextVersion, $index
        $touched = @()
        switch ($change.op) {
            'swap' {
                $a = Resolve-Person $model $change.a '첫 사람'
                $b = Resolve-Person $model $change.b '둘째 사람'
                if ($a -eq $b) { Stop-Group 'request_invalid' }
                $ga = $model.Assign[$a]; $gb = $model.Assign[$b]
                $model.Assign[$a] = $gb; $model.Assign[$b] = $ga
                $touched = @($ga, $gb)
                $texts.Add(('{0}: {1}조 {2} ↔ {3}조 {4} 맞바꿈' -f $label, $ga, $model.People[$a].Display, $gb, $model.People[$b].Display))
            }
            'move' {
                $a = Resolve-Person $model $change.person '사람'
                $to = 0
                if ($null -ne $change.to) { $to = [int]$change.to }
                if ((Get-GroupIndexByNo $model $to) -lt 0) { Stop-Group 'group_not_found' @{ group = $to } }
                $from = $model.Assign[$a]
                if ($from -eq $to) { Stop-Group 'request_invalid' }
                $model.Assign[$a] = $to
                $touched = @($from, $to)
                $texts.Add(('{0}: {1} {2}조 → {3}조 옮김' -f $label, $model.People[$a].Display, $from, $to))
            }
            'leader' {
                $to = 0
                if ($null -ne $change.group) { $to = [int]$change.group }
                if ((Get-GroupIndexByNo $model $to) -lt 0) { Stop-Group 'group_not_found' @{ group = $to } }
                if ($change.name -isnot [string]) { Stop-Group 'request_invalid' }
                $key = ConvertTo-NameKey ($change.name -replace '\(.*\)\s*\z', '')
                $wantRow = 0
                if ($null -ne $change.row) { $wantRow = [int]$change.row }
                $hits = @()
                for ($l = 0; $l -lt $model.Leaders.Count; $l++) {
                    if ($model.Leaders[$l].Key -ceq $key -and ($wantRow -eq 0 -or $model.Leaders[$l].Row -eq $wantRow)) { $hits += $l }
                }
                if ($hits.Count -eq 0) { Stop-Group 'leader_not_found' @{ name = (Get-CleanText $change.name 40) } }
                if ($hits.Count -gt 1) { Stop-Group 'ambiguous_person' @{ name = (Get-CleanText $change.name 40); rows = @($hits | ForEach-Object { $model.Leaders[$_].Row }) } }
                $l = $hits[0]
                $from = $model.LeaderGroup[$l]
                if ($from -eq $to) { Stop-Group 'request_invalid' }
                for ($o = 0; $o -lt $model.Leaders.Count; $o++) {
                    if ($o -ne $l -and $model.LeaderGroup[$o] -eq $to) { $model.LeaderGroup[$o] = $from }
                }
                $model.LeaderGroup[$l] = $to
                $touched = @($to)
                if ($from -gt 0) { $touched += $from }
                $fromText = '남는 조장'
                if ($from -gt 0) { $fromText = '{0}조' -f $from }
                $texts.Add(('{0}: 조장 {1}을(를) {2}에서 {3}조로(그 조의 조장은 {2}로)' -f $label, $model.Leaders[$l].Display, $fromText, $to))
            }
            default { Stop-Group 'request_invalid' }
        }
        foreach ($no in $touched) {
            if (-not $model.TouchedGroups.ContainsKey([int]$no)) { $model.TouchedGroups[[int]$no] = New-Object System.Collections.Generic.List[string] }
            $model.TouchedGroups[[int]$no].Add($label)
        }
        $history.Add([ordered]@{ label = $label; text = $texts[$texts.Count - 1]; groups = @($touched) })
    }
    $decision = @{ groups = @(); basis = $current.review.decision.basis }
    $built = Build-Version $Work $RoundName $inputs $model $decision $current $texts.ToArray() $history.ToArray() ([string]$record.base_version)
    $record.version = $built.version
    $record.digest = $built.digest
    if ($state.state.phase -ceq 'confirmed') { $record.confirmed = [ordered]@{ version = $current.version; digest = $current.digest } }
    $null = Write-RoundEvent $state 'pending' $record
    return Get-ReviewOutput $built $RoundName $model
}

function Invoke-Status([string]$Work, [string]$RoundName) {
    $state = Open-RoundState $Work $RoundName $false
    if (-not $state -or -not $state.state) { return [ordered]@{ state = 'empty'; round = $RoundName; delivery = 'not_sent' } }
    $record = Get-StateRecord $state.state
    $result = [ordered]@{ state = $state.state.phase; round = $RoundName; version = $state.state.version; digest = $state.state.digest; basis = 'same' }
    try {
        $current = Read-Version $Work $RoundName $state.state.version $state.state.digest
        if (-not (Test-Basis $Work $RoundName $record $current.review)) { $result.basis = 'changed'; $result.code = 'basis_changed' }
        $result.folder = '결과/조배정/{0}/{1}' -f $RoundName, $state.state.version
        $result.decision = $current.review.decision
        $result.violations_summary = $current.review.violations_summary
        $result.counts = $current.review.counts
    }
    catch {
        $result.basis = 'unknown'
        $result.code = Get-GroupCode $_.Exception
    }
    $result.confirmed = $state.state.confirmed
    if ($state.state.phase -ceq 'confirmed') { $result.confirmed = [ordered]@{ version = $state.state.version; digest = $state.state.digest } }
    $result.delivery = 'not_sent'
    return $result
}

function Invoke-Cancel([string]$Work, [string]$RoundName) {
    $state = Open-RoundState $Work $RoundName $false
    if (-not $state -or -not $state.state -or $state.state.phase -cne 'pending' -or
        $state.state.version -cne $script:Opt.Version -or $state.state.digest -cne $script:Opt.Digest) { Stop-Group 'review_not_current' }
    $null = Write-RoundEvent $state 'cancelled' (Get-StateRecord $state.state)
    return [ordered]@{ state = 'cancelled'; round = $RoundName; version = $script:Opt.Version; kept = '버전 폴더는 지우지 않고 그대로 둡니다.'; delivery = 'not_sent' }
}

# ---------- 확정과 알림 초안 ----------

function Read-RoutingTable([string[]]$Lines, [string]$Title) {
    $heading = '\A#{2,3} ' + [regex]::Escape($Title) + '\z'
    $index = -1
    for ($i = 0; $i -lt $Lines.Count; $i++) {
        if ($Lines[$i] -cnotmatch $heading) { continue }
        if ($index -ge 0) { return $null }
        $index = $i + 1
    }
    if ($index -lt 0) { return $null }
    while ($index -lt $Lines.Count -and $Lines[$index] -match '^\s*(?:>|$)') { $index++ }
    $rows = New-Object System.Collections.Generic.List[object]
    while ($index -lt $Lines.Count -and $Lines[$index] -match '^ {0,3}\|') {
        $line = $Lines[$index].Trim()
        if ($line.Contains('\|')) { return $null }
        $line = $line.Substring(1)
        if ($line.EndsWith('|')) { $line = $line.Substring(0, $line.Length - 1) }
        $rows.Add(@($line.Split('|') | ForEach-Object { $_.Trim() }))
        $index++
    }
    if ($rows.Count -lt 2 -or @($rows[1] | Where-Object { $_ -cnotmatch '\A:?-{3,}:?\z' }).Count) { return $null }
    $columns = @{}
    for ($i = 0; $i -lt $rows[0].Count; $i++) { $columns[$rows[0][$i]] = $i }
    $entries = New-Object System.Collections.Generic.List[object]
    for ($i = 2; $i -lt $rows.Count; $i++) { if ($rows[$i].Count -eq $rows[0].Count) { $entries.Add($rows[$i]) } }
    return @{ columns = $columns; entries = $entries }
}

function Get-Routing([string]$Work, $Config) {
    $result = @{ source = 'none'; work = ''; targets = @(); steps = @(); problem = '연쇄순서를 찾지 못함' }
    $path = $null
    foreach ($choice in @(@{ source = 'institution'; path = (Join-Path (Join-Path $Work '기관설정') '연쇄순서.md') },
            @{ source = 'personal'; path = (Join-Path (Join-Path $Work '내설정') '연쇄순서.md') },
            @{ source = 'example'; path = (Join-Path (Join-Path (Join-Path $Work '지식') '양식') '연쇄순서_예시.md') })) {
        try { if (Get-SafeItem $choice.path $false $true) { $path = $choice.path; $result.source = $choice.source; break } } catch { }
    }
    if (-not $path) { return $result }
    $helper = Join-Path (Split-Path -Parent $PSScriptRoot) 'staff-knowledge/route-markdown.ps1'
    if (-not [IO.File]::Exists($helper)) { $helper = Join-Path $PSScriptRoot '../../../work-folder/skills/staff-knowledge/route-markdown.ps1' }
    $text = Read-TextFile $path
    if ([IO.File]::Exists($helper)) {
        . $helper
        $text = (Get-StaffRoutingMarkdownBody $text) -join "`n"
    }
    $blocks = [regex]::Matches($text, '(?m)^## 업무:[ \t]*(?<name>[^\r\n]*)\r?\n?(?<body>[\s\S]*?)(?=^## 업무:|\z)')
    $chosen = @($blocks | Where-Object { $Config.routing_work -and $_.Groups['name'].Value.Trim() -ceq $Config.routing_work })
    if ($chosen.Count -eq 0 -and -not $Config.routing_work -and $blocks.Count -eq 1) { $chosen = @($blocks[0]) }
    if ($chosen.Count -ne 1) { $result.problem = '연쇄순서에서 업무를 하나로 고르지 못함(기관 설정 routing_work 확인)'; return $result }
    $result.work = $chosen[0].Groups['name'].Value.Trim()
    # 업무 덩어리 안의 표만 봅니다. 표 제목(##)이 업무 제목과 같은 단계라 덩어리 끝을 다음 「## 업무:」로 잡습니다.
    $start = $chosen[0].Index
    $nextWork = [regex]::Match($text.Substring($start + 1), '(?m)^## 업무:')
    $end = $text.Length
    if ($nextWork.Success) { $end = $start + 1 + $nextWork.Index }
    $lines = $text.Substring($start, $end - $start) -split "\r?\n"
    $roles = Read-RoutingTable $lines '알릴 곳'
    $changes = Read-RoutingTable $lines '변경 종류별 알릴 곳'
    $views = Read-RoutingTable $lines '변경 종류별로 보는 곳'
    $order = Read-RoutingTable $lines '고치는 순서'
    if (-not $roles -or -not $changes) { $result.problem = '「알릴 곳」 또는 「변경 종류별 알릴 곳」 표가 없음'; return $result }
    $roleKey = '알릴 곳'
    if (-not $roles.columns.ContainsKey($roleKey)) { $roleKey = '받는 곳' }
    $orderKey = '알릴 곳(차례대로)'
    if (-not $changes.columns.ContainsKey($orderKey)) { $orderKey = '알릴 곳' }
    if (-not $roles.columns.ContainsKey($roleKey) -or -not $changes.columns.ContainsKey('변경') -or -not $changes.columns.ContainsKey($orderKey)) {
        $result.problem = '알릴 곳 표의 칸 이름이 다름'; return $result
    }
    $wanted = $Config.routing_change
    $row = @($changes.entries | Where-Object { $_[$changes.columns['변경']] -ceq $wanted })
    if ($row.Count -ne 1) {
        $row = @($changes.entries | Where-Object { ($_[$changes.columns['변경']] -replace '\s', '') -match '조배정' })
    }
    if ($row.Count -ne 1) { $result.problem = ('「변경 종류별 알릴 곳」에 「{0}」 줄이 없음' -f $wanted); return $result }
    $changeName = $row[0][$changes.columns['변경']]
    $targets = New-Object System.Collections.Generic.List[object]
    foreach ($name in ($row[0][$changes.columns[$orderKey]] -split '[,→]')) {
        $name = $name.Trim()
        if (-not $name) { continue }
        $info = @($roles.entries | Where-Object { $_[$roles.columns[$roleKey]] -ceq $name })
        $target = [ordered]@{ name = $name; kind = '확인 필요'; include = ''; exclude = '' }
        if ($info.Count -eq 1) {
            if ($roles.columns.ContainsKey('종류')) { $target.kind = $info[0][$roles.columns['종류']] }
            if ($roles.columns.ContainsKey('넣을 내용')) { $target.include = $info[0][$roles.columns['넣을 내용']] }
            if ($roles.columns.ContainsKey('넣지 않을 것')) { $target.exclude = $info[0][$roles.columns['넣지 않을 것']] }
        }
        $targets.Add($target)
    }
    $result.targets = $targets.ToArray()
    $steps = New-Object System.Collections.Generic.List[string]
    if ($views -and $views.columns.ContainsKey('변경') -and $views.columns.ContainsKey('보는 순서')) {
        $view = @($views.entries | Where-Object { $_[$views.columns['변경']] -ceq $changeName })
        if ($view.Count -eq 1) {
            $text2 = $view[0][$views.columns['보는 순서']]
            $names = @{}
            if ($order -and $order.columns.ContainsKey('순서') -and $order.columns.ContainsKey('파일·대상')) {
                foreach ($entry in $order.entries) { $names[$entry[$order.columns['순서']]] = $entry[$order.columns['파일·대상']] }
            }
            foreach ($m in [regex]::Matches($text2, '\d+')) {
                if ($names.ContainsKey($m.Value)) { $steps.Add(('{0}. {1}' -f $m.Value, $names[$m.Value])) }
            }
            if ($steps.Count -eq 0) { $steps.Add($text2) }
        }
    }
    $result.steps = $steps.ToArray()
    $result.problem = ''
    return $result
}

function Invoke-Confirm([string]$Work, [string]$RoundName) {
    $state = Open-RoundState $Work $RoundName $false
    if (-not $state -or -not $state.state -or $state.state.phase -cne 'pending' -or
        $state.state.version -cne $script:Opt.Version -or $state.state.digest -cne $script:Opt.Digest) { Stop-Group 'review_not_current' }
    $record = Get-StateRecord $state.state
    $current = Read-Version $Work $RoundName $script:Opt.Version $script:Opt.Digest
    if (-not (Test-Basis $Work $RoundName $record $current.review)) {
        $null = Write-RoundEvent $state 'invalidated' $record
        Stop-Group 'basis_changed'
    }
    $config = Read-GroupConfig $Work
    $routing = Get-Routing $Work $config
    $decision = $current.review.decision
    $sizes = @($decision.by_course | Where-Object { $_.groups -gt 0 } | ForEach-Object { '{0} {1}({2}, 조당 {3})' -f $_.course, $_.group_range, ('{0}명' -f $_.people), $_.sizes })
    $allCaps = @($current.review.assignment.groups | ForEach-Object { [int]$_[2] })
    $capText = '{0}명' -f ($allCaps | Measure-Object -Minimum).Minimum
    if (($allCaps | Measure-Object -Minimum).Minimum -ne ($allCaps | Measure-Object -Maximum).Maximum) {
        $capText = '{0}~{1}명' -f ($allCaps | Measure-Object -Minimum).Minimum, ($allCaps | Measure-Object -Maximum).Maximum
    }
    $folder = '결과/조배정/{0}/{1}' -f $RoundName, $current.version
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add(('# {0} 조 배정 확정 — 알림 초안 후보' -f $RoundName))
    $lines.Add('')
    $lines.Add('> 보내지 않았습니다. 받는 곳마다 글을 확인하고, 단톡방 공지는 공지 도우미로 따로 검토해 보냅니다.')
    $lines.Add('')
    $lines.Add(('- 확정 버전: {0}' -f $current.version))
    $lines.Add(('- 조 수: 모두 {0}개 조, 조당 {1}' -f $decision.total_groups, $capText))
    $lines.Add(('- 과정별: {0}' -f ($sizes -join ' / ')))
    $lines.Add(('- 파일: 업무 폴더 `{0}/조편성표.csv`' -f $folder))
    $lines.Add(('- 연쇄순서: {0}{1}' -f @{ institution = '기관 설정'; personal = '내 설정'; example = '설치 예시(우리 팀 순서인지 확인 필요)'; none = '없음' }[$routing.source], $(if ($routing.work) { ' · 업무 「' + $routing.work + '」' } else { '' })))
    $lines.Add('')
    $message = '{0} 조 배정을 확정했습니다. 모두 {1}개 조, 조당 {2}입니다({3}). 확정 버전은 {4}입니다. 이름 목록은 첨부 파일로 확인해 주세요.' -f
        $RoundName, $decision.total_groups, $capText, (@($decision.by_course | Where-Object { $_.groups -gt 0 } | ForEach-Object { '{0} {1}' -f $_.course, $_.group_range }) -join ', '), $current.version
    if ($routing.problem) {
        $lines.Add('## 알릴 곳 확인 필요')
        $lines.Add('')
        $lines.Add(('연쇄순서에서 알릴 곳을 읽지 못했습니다: {0}. 누구에게 알릴지 담당자에게 확인해 주세요.' -f $routing.problem))
        $lines.Add('')
        $lines.Add('공통 초안:')
        $lines.Add('')
        $lines.Add('> ' + $message)
    }
    else {
        $n = 0
        foreach ($target in $routing.targets) {
            $n++
            $lines.Add(('## {0}. {1} ({2})' -f $n, $target.name, $target.kind))
            $lines.Add('')
            if ($target.include) { $lines.Add(('- 넣을 내용(연쇄순서): {0}' -f $target.include)) }
            if ($target.exclude) { $lines.Add(('- 넣지 않을 것: {0}' -f $target.exclude)) }
            $lines.Add('')
            $lines.Add('> ' + $message)
            $lines.Add('')
        }
    }
    if ($routing.steps.Count -gt 0) {
        $lines.Add('## 이어서 고칠 것(연쇄순서)')
        $lines.Add('')
        foreach ($step in $routing.steps) { $lines.Add('- ' + $step) }
        $lines.Add('')
    }
    $noticeSkill = Join-Path (Split-Path -Parent $PSScriptRoot) 'staff-notice-send'
    $hasNotice = [IO.Directory]::Exists($noticeSkill)
    if ($hasNotice) { $lines.Add('공지 도우미가 설치돼 있습니다. 단톡방에 알릴 글은 공지 도우미로 이어서 검토하고, 보낼지 따로 정합니다.') }
    $text = (($lines.ToArray()) -join "`r`n") + "`r`n"
    $roundDir = Get-ResultRoundDir $Work $RoundName $false
    $confirmRoot = Get-Folder $roundDir '확정' $true
    $target = Join-Path $confirmRoot $current.version
    if (Get-SafeItem $target $true $true) { Stop-Group 'round_busy' }
    $stage = Join-Path $confirmRoot ('.building-' + [Guid]::NewGuid().ToString('N'))
    $null = [IO.Directory]::CreateDirectory($stage)
    try {
        Write-NewBytes (Join-Path $stage '알림초안_후보.md') (ConvertTo-TextBytes $text)
        [IO.Directory]::Move($stage, $target)
    }
    catch {
        if ([IO.Directory]::Exists($stage)) { [IO.Directory]::Delete($stage, $true) }
        throw
    }
    $record.confirmed = [ordered]@{ version = $current.version; digest = $current.digest }
    $null = Write-RoundEvent $state 'confirmed' $record
    return [ordered]@{
        state = 'confirmed'; round = $RoundName; version = $current.version; digest = $current.digest; folder = $folder
        notice_draft = ('결과/조배정/{0}/확정/{1}/알림초안_후보.md' -f $RoundName, $current.version)
        routing = [ordered]@{ source = $routing.source; work = $routing.work; targets = (Get-Items $routing.targets); steps = (Get-Items $routing.steps); problem = $routing.problem }
        notice_module = $hasNotice; delivery = 'not_sent'
    }
}

# ---------- 연습 자료 ----------

function Invoke-Sample([string]$Work) {
    $dir = Get-Folder (Get-Folder (Get-Folder $Work '지식' $true) '조배정연습' $true) '연습' $true
    $rosterPath = Join-Path $dir '최종명단_연습.csv'
    $leaderPath = Join-Path $dir '조장목록_연습.csv'
    if ((Get-SafeItem $rosterPath $false $true) -or (Get-SafeItem $leaderPath $false $true)) {
        return [ordered]@{ state = 'sample_exists'; roster = $rosterPath; leaders = $leaderPath; event_date = '2027-03-06'; delivery = 'not_sent'
            note = '이미 만든 연습 파일을 그대로 씁니다.' }
    }
    $family = @('김', '이', '박', '최', '정', '강', '조', '윤', '장', '임', '한', '오', '서', '신', '권', '황')
    $given = @('하늘', '바다', '나무', '솔', '별', '봄', '여름', '가을', '겨울', '달', '빛', '들', '샘', '숲', '이슬', '구름', '보라', '다솜', '한결', '누리')
    $centers = @('가람센터', '나래센터', '다온센터', '라온센터', '마루센터', '바른센터', '사랑센터', '아라센터', '자람센터')
    $courses = @(@{ name = '과정생'; count = 24 }, @{ name = '희망반'; count = 10 }, @{ name = '행복반'; count = 8 })
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add('이름,성별,생년월일,연락처,과정,센터,상태,메모')
    [long]$seed = 7
    $n = 0
    foreach ($course in $courses) {
        for ($i = 0; $i -lt $course.count; $i++) {
            $n++
            $seed = ([long]$seed * 1103515245 + 12345) % 2147483648
            $r = [int]($seed % 1000000)
            $name = $family[$r % $family.Count] + $given[[int]([Math]::Floor($r / 17)) % $given.Count]
            $gender = @('남', '여')[$n % 2]
            $year = 1950 + ([int]([Math]::Floor($r / 13)) % 45)
            $birth = '{0}-{1:D2}-{2:D2}' -f $year, [int](1 + $r % 12), [int](1 + $r % 28)
            $phone = '0' + '10-' + '0000-' + ('{0:D4}' -f $n)
            $center = $centers[[int]([Math]::Floor($r / 31)) % $centers.Count]
            $status = '참가'
            if ($n % 17 -eq 0) { $status = '취소' }
            $lines.Add(('{0},{1},{2},{3},{4},{5},{6},연습 메모' -f $name, $gender, $birth, $phone, $course.name, $center, $status))
        }
    }
    $leaderLines = New-Object System.Collections.Generic.List[string]
    $leaderLines.Add('이름,센터,과정')
    $l = 0
    foreach ($course in @(@{ name = '과정생'; count = 3 }, @{ name = '희망반'; count = 2 }, @{ name = '행복반'; count = 2 })) {
        for ($i = 0; $i -lt $course.count; $i++) {
            $l++
            $leaderLines.Add(('{0}{1}{2},{3},{4}' -f $family[$l], $given[$l + 3], $given[$l], $centers[($l * 2) % $centers.Count], $course.name))
        }
    }
    Write-NewBytes $rosterPath (ConvertTo-BomText (($lines.ToArray() -join "`r`n") + "`r`n"))
    Write-NewBytes $leaderPath (ConvertTo-BomText (($leaderLines.ToArray() -join "`r`n") + "`r`n"))
    return [ordered]@{
        state = 'sample_created'; roster = $rosterPath; leaders = $leaderPath; participants = $n; leader_count = $l
        event_date = '2027-03-06'; delivery = 'not_sent'
        note = '지어낸 연습 자료입니다. 연락처·메모 칸은 프로그램이 읽지 않는 칸을 보여 주려고 넣었습니다. 이 파일도 Read 도구로 열지 말고 Plan 부터 하세요.'
    }
}

# 시험에서 함수만 불러 쓸 때는 여기서 멈춥니다.
if ($script:GroupAssignDotSourced) { return }

try {
    $actionName = $script:Opt.Action
    if ($actionName -cnotin @('Sample', 'Plan', 'Draft', 'Revise', 'Status', 'Confirm', 'Cancel')) { Stop-Group 'invalid_arguments' }
    $work = Get-LocalWorkRoot $script:Opt.WorkDir
    if ($actionName -ceq 'Sample') { $result = Invoke-Sample $work }
    else {
        if (-not (Test-RoundName $script:Opt.Round)) { Stop-Group 'invalid_arguments' }
        if ($actionName -cin @('Revise', 'Confirm', 'Cancel') -and ($script:Opt.Version -cnotmatch '\Av[0-9]{3}\z' -or $script:Opt.Digest -cnotmatch '\A[A-F0-9]{64}\z')) {
            Stop-Group 'review_not_current'
        }
        switch ($actionName) {
            'Plan' { $result = Invoke-Plan $work $script:Opt.Round }
            'Draft' { $result = Invoke-Draft $work $script:Opt.Round }
            'Revise' { $result = Invoke-Revise $work $script:Opt.Round }
            'Status' { $result = Invoke-Status $work $script:Opt.Round }
            'Confirm' { $result = Invoke-Confirm $work $script:Opt.Round }
            'Cancel' { $result = Invoke-Cancel $work $script:Opt.Round }
        }
    }
    Write-Output (ConvertTo-StableJson $result)
    $exitCode = 0
}
catch {
    $code = Get-GroupCode $_.Exception
    $result = [ordered]@{ state = 'blocked'; code = $code; message = $script:CodeText[$code] }
    if ($_.Exception.Data.Contains('detail')) { $result.detail = $_.Exception.Data['detail'] }
    if ($code -eq 'unexpected_error') {
        $result.where = ('{0}줄' -f $_.InvocationInfo.ScriptLineNumber)
        # 개발 시험에서만 켭니다. 오류 글에 표의 값이 섞일 수 있어 평소에는 내보내지 않습니다.
        if ($env:STAFF_GROUP_ASSIGN_DEBUG -eq '1') { $result.debug = [string]$_.Exception.Message }
    }
    $result.delivery = 'not_sent'
    Write-Output (ConvertTo-StableJson $result)
    $exitCode = 2
}
finally {
    foreach ($stream in $script:Streams) { $stream.Dispose() }
}
exit $exitCode
