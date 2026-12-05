# 조 배정 초안 도구 (staff-group-assign)
# 최종명단과 조장 목록을 읽어 정해진 기준으로 조를 짜고, 기준 어긋남을 따로 검사해 새 버전 폴더에 저장합니다.
# 원본 파일은 읽기만 합니다. 생년월일·나이 값은 출력하지 않습니다. 형식과 동작의 정본은 docs/조배정_명세.md 입니다.
#
#   Sample  : 지어낸 연습 명단·조장 목록 만들기         -WorkDir
#   Plan    : 칸 찾기·인원·추천 조 수 (파일 안 씀)       -WorkDir -Round -Roster [-Leaders] [-EventDate]
#   Draft   : 새 초안 버전 (첫 초안에는 조 수 필요)     -WorkDir -Round -Roster [-Leaders] [-Groups|-GroupSize] [-EventDate]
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
    unsafe_path = '업무 폴더나 파일 경로를 쓸 수 없습니다(바로가기·링크, 네트워크 경로(\\로 시작), 상대 경로 등). C:\처럼 드라이브 문자로 시작하는 전체 경로를 써 주세요(연결된 네트워크 드라이브 Z:\ 같은 경로는 됩니다).'
    file_not_local = '파일이 이 PC에 내려받아져 있지 않습니다(OneDrive 「필요할 때 다운로드」 등). OneDrive 에서 파일을 열어 내려받은 뒤(또는 「항상 이 디바이스에 유지」를 고른 뒤) 다시 해 주세요.'
    sensitive_column = '지정한 칸이 연락처·주소·메일·상담·메모 같은 칸이거나, 값이 전화번호·날짜·메일 주소처럼 보여 읽지 않았습니다. 이름·성별·과정·센터 칸을 다시 알려 주세요.'
    missing_path = '파일이나 폴더를 찾지 못했습니다.'
    file_busy_or_unreadable = '파일이 다른 프로그램에서 쓰는 중이거나 열 수 없습니다. 엑셀에서 닫고 다시 해 주세요.'
    file_too_large = '파일이 너무 큽니다(50MB 넘음).'
    unreadable_file = '파일을 읽지 못했습니다. 형식(xlsx, csv, tsv)과 암호 여부를 확인해 주세요.'
    sheet_not_found = '지정한 시트를 찾지 못했거나 읽을 내용이 없습니다.'
    header_unclear = '첫 줄이 제목(머리글) 줄인지 사람인지 알 수 없습니다. 직원에게 「첫 줄이 제목인가요?」를 물어, 제목이면 칸 지정에 머리글=1, 사람이면 머리글=0 을 더해 다시 해 주세요.'
    needs_column = '어느 칸이 무엇인지 알아보지 못했습니다. 어느 칸이 이름인지(필요하면 성별·생년월일·과정·센터·분반도) 알려 주세요.'
    division_blank = '분반이 비어 있는 명단 행을 확인해 주세요. 원본 명단을 고친 뒤 다시 해 주세요.'
    ambiguous_roster_change = '같은 사람인지 확인할 수 없습니다. 앞 확정과 현재 목록의 행을 확인해 주세요.'
    roster_change_unassigned = '과정이 확인되지 않은 명단 행이 있습니다. 원본 명단을 고친 뒤 다시 해 주세요.'
    leader_change_conflict = '조장 목록의 조와 과정 칸이 서로 맞지 않습니다. 조장 목록의 표시된 행을 확인해 주세요.'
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
    if ($item.PSProvider.Name -ne 'FileSystem' -or $item.PSIsContainer -ne $IsFolder) { Stop-Group 'unsafe_path' }
    # 심볼릭 링크·정션은 다른 곳을 가리킬 수 있어 파일·폴더 모두 막습니다. OneDrive 같은 클라우드 파일은 ReparsePoint 속성이
    # 있어도 이 PC에 내려받아져 있으면 씁니다. 내려받아지지 않은 파일(Offline, RecallOnOpen 0x40000, RecallOnDataAccess 0x400000)은
    # 열 때 내려받기가 일어나므로 읽지 않고 따로 알립니다. 이 속성 검사는 파일에만 합니다. OneDrive 폴더에는 RecallOnOpen 이
    # 붙어 있을 수 있는데, 그 아래 내려받아진 파일까지 막으면 안 되기 때문입니다(업무 폴더 검사도 같은 함수라 같은 규칙).
    $link = [string]$item.LinkType
    if ($link -ceq 'SymbolicLink' -or $link -ceq 'Junction') { Stop-Group 'unsafe_path' }
    $flags = [long]$item.Attributes
    if ($flags -band [long][IO.FileAttributes]::Device) { Stop-Group 'unsafe_path' }
    if (($flags -band [long][IO.FileAttributes]::ReparsePoint) -and -not $link -and $env:OS -ne 'Windows_NT') { Stop-Group 'unsafe_path' }
    if (-not $IsFolder -and ($flags -band ([long][IO.FileAttributes]::Offline -bor 0x40000L -bor 0x400000L))) { Stop-Group 'file_not_local' }
    return $item
}

# 명단·조장 목록 경로: 상대 경로, 네트워크 경로(\\ 나 // 로 시작), . 과 .. 이 든 경로는 막습니다.
# Windows 에서는 드라이브 문자로 시작해야 합니다(연결된 네트워크 드라이브 문자도 허용, 해시 전후 비교는 그대로).
function Assert-InputPath([string]$Path) {
    if (-not $Path -or -not [IO.Path]::IsPathRooted($Path) -or $Path -match '\A[\\/]{2}|(?:^|[/\\])\.{1,2}(?:[/\\]|$)') { Stop-Group 'unsafe_path' }
    if ($env:OS -eq 'Windows_NT' -and $Path -notmatch '\A[A-Za-z]:[\\/]') { Stop-Group 'unsafe_path' }
    $full = [IO.Path]::GetFullPath($Path)
    $null = Get-SafeItem $full $false
    $parent = [IO.Path]::GetDirectoryName($full)
    while ($parent) {
        $null = Get-SafeItem $parent $true
        $parent = [IO.Path]::GetDirectoryName($parent)
    }
    return $full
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

$script:FieldOrder = @('name', 'gender', 'birth', 'birth_year', 'age', 'course', 'center', 'status', 'apart', 'group', 'division')
$script:FieldLabel = @{
    name = '이름'; gender = '성별'; birth = '생년월일'; birth_year = '출생연도'; age = '나이'; course = '과정'
    center = '센터'; status = '상태'; apart = '따로 둘 묶음'; group = '조'; division = '분반'
}
$script:FieldAlias = @{
    '이름' = 'name'; '성명' = 'name'; '성별' = 'gender'; '생년월일' = 'birth'; '생일' = 'birth'; '출생연도' = 'birth_year'
    '나이' = 'age'; '과정' = 'course'; '센터' = 'center'; '소속' = 'center'; '상태' = 'status'
    '따로둘묶음' = 'apart'; '묶음' = 'apart'; '조' = 'group'; '분반' = 'division'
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
            division = @('참가자1: 과정 선택', '과정 선택', '분반')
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
    # 기존 작업의 설정에는 분반 의무가 없습니다. 기관이 켠 의무는 명령행이나 내 설정으로 끌 수 없습니다.
    $config.require_division = $false
    if ($loaded -and $loaded.PSObject.Properties['require_division']) {
        if ($loaded.require_division -isnot [bool]) { Stop-Group 'config_invalid' }
        $config.require_division = $loaded.require_division
    }
    $config.roster_course_header = ''
    if ($source -ceq 'institution' -and $loaded -and $loaded.PSObject.Properties['roster_course_header']) {
        $value = $loaded.roster_course_header
        if ($value -isnot [string] -or $value.Length -gt 60) { Stop-Group 'config_invalid' }
        $key = ConvertTo-HeaderKey $value
        if (-not $key -or (Test-HighestOrDivisionHeader $key) -or (Test-SensitiveHeader $key) -or (Test-BirthHeader $key)) {
            Stop-Group 'config_invalid'
        }
        $config.roster_course_header = $key
    }
    if ($loaded -and $loaded.columns -and $loaded.columns.PSObject.Properties['division']) {
        Stop-Group 'config_invalid'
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
    # 「1960년3월5일생」, 「60년생」처럼 끝에 붙은 「생」은 떼고 읽습니다.
    $text = ($text -replace '\s*생\z', '').Trim()
    $year = 0; $month = 0; $day = 0; $age = -1; $twoDigit = $false
    if ($kind -eq 'age') {
        if ($text -match '\A(\d{1,3})\s*(?:세|살)?\z') { $age = [int]$Matches[1] }
        else { return @{ age = -1; problem = '해석할 수 없음' } }
    }
    elseif ($text -match '\A(\d{4})\s*[-./년]\s*(\d{1,2})\s*[-./월]\s*(\d{1,2})\s*일?\z') {
        $year = [int]$Matches[1]; $month = [int]$Matches[2]; $day = [int]$Matches[3]
    }
    elseif ($text -match '\A(\d{2})\s*[-./년]\s*(\d{1,2})\s*[-./월]\s*(\d{1,2})\s*일?\z') {
        $year = [int]$Matches[1]; $month = [int]$Matches[2]; $day = [int]$Matches[3]; $twoDigit = $true
    }
    elseif ($text -match '\A(\d{1,2})\s*[-./]\s*(\d{1,2})\s*[-./]\s*(\d{4})\z') {
        # 「3/5/1960」: 월/일인지 일/월인지 알 수 없으므로 연도만 씁니다(두 수가 날짜로 맞는지만 봄).
        $first = [int]$Matches[1]; $second = [int]$Matches[2]; $year = [int]$Matches[3]
        if ($first -lt 1 -or $second -lt 1 -or $first -gt 31 -or $second -gt 31 -or ($first -gt 12 -and $second -gt 12)) { return @{ age = -1; problem = '해석할 수 없음' } }
    }
    elseif ($text -match '\A(\d{4})(\d{2})(\d{2})\z') {
        $year = [int]$Matches[1]; $month = [int]$Matches[2]; $day = [int]$Matches[3]
    }
    elseif ($text -match '\A(\d{2})(\d{2})(\d{2})\z') {
        $year = [int]$Matches[1]; $month = [int]$Matches[2]; $day = [int]$Matches[3]; $twoDigit = $true
    }
    elseif ($text -match '\A(\d{4})\s*[-./년]\s*(\d{1,2})\s*월?\z') {
        # 「1960년 3월」, 「1960.3」: 그 달 1일에 태어난 것으로 봅니다.
        $year = [int]$Matches[1]; $month = [int]$Matches[2]; $day = 1
    }
    elseif ($text -match '\A(\d{2})\s*년\s*(\d{1,2})\s*월\z') {
        $year = [int]$Matches[1]; $month = [int]$Matches[2]; $day = 1; $twoDigit = $true
    }
    elseif ($text -match '\A(\d{4})\s*년?\z') { $year = [int]$Matches[1] }
    elseif ($text -match '\A(\d{2})\s*년\z') { $year = [int]$Matches[1]; $twoDigit = $true }
    elseif ($text -match '\A(\d{5})(?:\.\d+)?\z') {
        $serial = [int]$Matches[1]
        $date = (New-Object DateTime(1899, 12, 30)).AddDays($serial)
        $year = $date.Year; $month = $date.Month; $day = $date.Day
    }
    elseif ($kind -ne 'birth_year' -and $text -match '\A(\d{1,3})\s*(?:세|살)?\z') { $age = [int]$Matches[1] }
    else {
        # 출생연도 칸의 「60」 같은 두 자리 숫자는 나이와 헷갈리므로 읽지 않습니다(「60년」, 「60년생」은 읽음).
        return @{ age = -1; problem = '해석할 수 없음' }
    }
    if ($twoDigit) { if (2000 + $year -le $Event.Year) { $year += 2000 } else { $year += 1900 } }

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

function ConvertFrom-ColumnSpec([string]$Spec, [bool]$StrictCourse = $false) {
    $map = [ordered]@{}
    if (-not $Spec) { return $map }
    foreach ($part in ($Spec -split '[;|]')) {
        if (-not $part.Trim()) { continue }
        $pair = $part -split '=', 2
        if ($pair.Count -ne 2 -or -not $pair[1].Trim()) { Stop-Group 'invalid_arguments' }
        $label = ConvertTo-HeaderKey $pair[0]
        # 머리글=N: 명단의 N번째 줄이 머리글(제목 줄). 머리글=0: 머리글 없이 첫 줄부터 사람.
        if (@('머리글', '머리글줄', '제목줄', 'header') -ccontains $label) {
            if ($pair[1].Trim() -cnotmatch '\A\d{1,2}\z') { Stop-Group 'invalid_arguments' }
            $map['@header'] = [int]$pair[1].Trim()
            continue
        }
        $field = $null
        if ($script:FieldAlias.ContainsKey($label)) { $field = $script:FieldAlias[$label] }
        elseif ($script:FieldOrder -ccontains $label) { $field = $label }
        if (-not $field) { Stop-Group 'invalid_arguments' }
        if (($field -eq 'division' -or ($StrictCourse -and $field -eq 'course')) -and $map.Contains($field)) {
            Stop-Group 'invalid_arguments'
        }
        $map[$field] = $pair[1].Trim()
    }
    return $map
}

function Test-SensitiveHeader([string]$Key) {
    # $Key 는 ConvertTo-HeaderKey 로 다듬은 값(공백 없음, 소문자)입니다.
    return ($Key -match '연락처|전화|휴대|핸드폰|폰번호|주소|메일|상담|메모|비고|설문|주민|계좌|사진|직업|건강|질환|병|약|특이|사항|phone|tel|mobile|cell|addr|mail|memo|note|comment|remark|survey|account|bank|ssn')
}

function Test-BirthHeader([string]$Key) {
    return ($Key -match '생년|생일|출생|나이|연령|태어난|birth|dob|born|^age')
}

function Test-HighestOrDivisionHeader([string]$Key) {
    return ($Key -cmatch '최고.*과정|과정.*최고|분반|과정선택')
}

# 셀 값처럼 보이는 글자(전화번호, 메일, 날짜, 긴 숫자, 주소)인지 봅니다. 머리글로 잘못 잡힌 데이터 줄을 가릴 때 씁니다.
function Test-ValueLike([string]$Text, [bool]$NoAddress = $false) {
    if (-not $Text) { return $false }
    $t = $Text.Trim()
    if ($t -match '@.*\.') { return $true }
    if ($t -match '\A\d{2,4}\s*[-./년]\s*\d{1,2}\s*[-./월]\s*\d{1,2}') { return $true }
    if ($t -match '\A\d{5,}(?:\.\d+)?\z') { return $true }
    if (($t -replace '\D', '').Length -ge 8) { return $true }
    if (-not $NoAddress -and $t -match '\d' -and $t -match '(?:로|길|동|번지|읍|면|리)\s*\d') { return $true }
    if ($t.Length -gt 30) { return $true }
    return $false
}

function Get-SafeTitle([string]$Text) {
    $title = Get-CleanText $Text 40
    if (Test-ValueLike $title) { return '(값처럼 보여 가림)' }
    # 「60년생」, 「1960년 3월」, 「3/5/1960」처럼 생년월일 값일 수 있는 글자도 가립니다.
    if ($title -match '(?:19|20)\d{2}|\d\s*년|\d\s*[/.]\s*\d') { return '(값처럼 보여 가림)' }
    return $title
}

function Get-HeaderList($Row) {
    $list = New-Object System.Collections.Generic.List[object]
    $cols = [int[]]@($Row.Cells.Keys)
    [Array]::Sort($cols)
    foreach ($col in $cols) {
        $list.Add([ordered]@{ column = (Get-ColumnLetter $col); title = (Get-SafeTitle ([string]$Row.Cells[$col])) })
    }
    return , $list.ToArray()
}

# 머리글 줄을 못 찾았을 때: 셀 값은 하나도 내보내지 않고 열 문자와 칸 수만 돌려줍니다.
function Get-ColumnOutline($Block) {
    $max = -1
    $limit = [Math]::Min(15, $Block.Rows.Count)
    for ($i = 0; $i -lt $limit; $i++) {
        foreach ($col in $Block.Rows[$i].Cells.Keys) { if ([int]$col -gt $max) { $max = [int]$col } }
    }
    $letters = New-Object System.Collections.Generic.List[string]
    for ($c = 0; $c -le [Math]::Min($max, 51); $c++) { $letters.Add((Get-ColumnLetter $c)) }
    return [ordered]@{ header_found = $false; column_count = ($max + 1); columns = $letters.ToArray()
        note = '머리글로 보이는 줄을 찾지 못했습니다. 셀 값은 보여 주지 않습니다. 어느 열이 이름인지(필요하면 성별·생년월일·과정·센터도) 열 문자로 알려 주세요.' }
}

function Read-SourceTable([string]$File, [string]$Sheet, [string]$Spec, [string]$Role, $Config, [string[]]$Fields) {
    $before = Get-FileStamp $File
    $strictCourse = $Role -ceq '명단' -and [bool]$Config.roster_course_header
    $overrides = ConvertFrom-ColumnSpec $Spec $strictCourse
    try { $blocks = Read-Blocks $File $Sheet }
    catch { Stop-Group 'unreadable_file' @{ role = $Role } }
    try { $block = Select-Block $blocks $Sheet $Role }
    catch { Stop-Group 'sheet_not_found' @{ role = $Role } }
    $candidates = @{}
    foreach ($field in $Fields) {
        $candidates[$field] = @($Config.columns[$field] | ForEach-Object { ConvertTo-HeaderKey $_ })
    }
    if ($strictCourse) { $candidates['course'] += $Config.roster_course_header }
    # 직원이 지정한 칸: A, B, AB 처럼 열 문자 모양이면 열 문자로 먼저 봅니다. 아니면 머리글 이름이 똑같은 칸만 찾습니다.
    $letterOf = [ordered]@{}
    $titleOf = [ordered]@{}
    $headerChoice = -1
    if ($overrides.Contains('@header')) { $headerChoice = [int]$overrides['@header']; $overrides.Remove('@header') }
    foreach ($field in $overrides.Keys) {
        if ($Fields -cnotcontains $field) { Stop-Group 'invalid_arguments' }
        $wanted = $overrides[$field]
        if ($wanted -cmatch '\A[A-Za-z]{1,3}\z') { $letterOf[$field] = Get-ColumnIndex $wanted }
        else { $titleOf[$field] = ConvertTo-HeaderKey $wanted }
    }
    $namePattern = '^(이름|성명|성함|참가자|참가자명|참가자이름|신청자|신청자명|조장|조장명|조장이름)(\(.*\))?$'
    $limit = [Math]::Min(15, $block.Rows.Count)
    $headerAt = -1
    $headerless = $false
    $headerGuessed = $false
    if ($headerChoice -eq 0) { $headerless = $true }
    elseif ($headerChoice -gt 0) {
        # 직원이 머리글 줄 번호를 알려 줌(파일의 줄 번호)
        if ($headerChoice -le $limit) { $headerAt = $headerChoice - 1 }
        if ($headerAt -lt 0) { Stop-Group 'invalid_arguments' @{ role = $Role; field = '머리글' } }
    }
    # 1) 이름 칸이 있는 줄
    for ($i = 0; $i -lt $limit -and $headerAt -lt 0 -and -not $headerless -and $headerChoice -lt 0; $i++) {
        foreach ($value in $block.Rows[$i].Cells.Values) {
            $key = ConvertTo-HeaderKey ([string]$value)
            if (-not $key) { continue }
            if ($titleOf.Contains('name')) { if ($key -ceq $titleOf['name']) { $headerAt = $i; break } }
            elseif (-not $letterOf.Contains('name') -and ($candidates['name'] -ccontains $key -or $key -match $namePattern)) { $headerAt = $i; break }
        }
    }
    # 2) 이름 칸을 직원이 열 문자로 정했으면: 지정한 머리글 이름이나 아는 칸 이름이 하나라도 있는 줄
    #    이름 칸을 지정하지 않았으면: 아는 칸 이름이 둘 이상 있는 줄(데이터 줄을 머리글로 잡지 않게)
    if ($headerAt -lt 0 -and -not $headerless) {
        $need = 2
        if ($letterOf.Contains('name')) { $need = 1 }
        for ($i = 0; $i -lt $limit -and $headerAt -lt 0; $i++) {
            $hits = 0
            foreach ($value in $block.Rows[$i].Cells.Values) {
                $key = ConvertTo-HeaderKey ([string]$value)
                if (-not $key) { continue }
                $known = $false
                foreach ($field in $titleOf.Keys) { if ($titleOf[$field] -ceq $key) { $known = $true } }
                foreach ($field in $Fields) { if ($candidates[$field] -ccontains $key) { $known = $true } }
                if ($known) { $hits++ }
            }
            if ($hits -ge $need) { $headerAt = $i }
        }
        if ($headerAt -lt 0) {
            if ($letterOf.Contains('name') -and $titleOf.Count -eq 0) {
                # 머리글을 못 알아봤는데 칸을 열 문자로만 정한 경우: 첫 줄이 제목인지 사람인지 정합니다.
                # 지정한 성별·생년월일(출생연도·나이) 칸 값이 하나라도 해석되면 사람.
                # 값이 있는데 하나도 해석되지 않고 그 값들에 숫자가 하나도 없으면(「성별」, 「생년월일」 같은 글자) 제목 줄로 짐작.
                # 숫자가 있으면(「60년생」처럼 사람의 값일 수 있음) 짐작하지 않습니다. 그런 칸이 없거나 모두 비었어도
                # 알 수 없어 멈추고 직원에게 묻습니다(머리글=1 또는 머리글=0).
                $first = $block.Rows[0]
                $seen = 0
                $parsed = 0
                $digits = $false
                foreach ($field in @('gender', 'birth', 'birth_year', 'age')) {
                    if (-not $letterOf.Contains($field)) { continue }
                    $value = ([string]$first.Cells[$letterOf[$field]]).Trim()
                    if (-not $value) { continue }
                    $seen++
                    if ($value -match '\d') { $digits = $true }
                    if ($field -eq 'gender') { if ($Config.gender.ContainsKey((ConvertTo-HeaderKey $value))) { $parsed++ } }
                    else {
                        $probe = @{}; $probe[$field] = $value
                        $info = Get-AgeInfo $probe (New-Object DateTime(2100, 1, 1))
                        if ($info.problem -cne '해석할 수 없음' -and $info.problem -cne '빈칸') { $parsed++ }
                    }
                }
                if ($seen -gt 0 -and $parsed -gt 0) { $headerless = $true }
                elseif ($seen -gt 0 -and -not $digits) { $headerAt = 0; $headerGuessed = $true }
                else {
                    $outline = Get-ColumnOutline $block
                    $outline['role'] = $Role
                    $outline['ask'] = '첫 줄이 제목(머리글) 줄인가요? 제목이면 머리글=1, 첫 줄부터 사람이면 머리글=0 을 칸 지정에 더해 주세요.'
                    Stop-Group 'header_unclear' $outline
                }
            }
            else {
                $outline = Get-ColumnOutline $block
                $outline['role'] = $Role
                $outline['field'] = '이름'
                Stop-Group 'needs_column' $outline
            }
        }
    }
    $header = $null
    $headerCols = @()
    $dataStart = 0
    # 머리글 이름으로 실제로 찾은 줄만 믿습니다. 짐작한 줄이나 직원이 번호로 준 줄(머리글=N)은 사람의 값일 수 있으므로
    # 그 줄의 셀 값을 칸 제목·오류 자세히 어디에도 내보내지 않습니다(열 문자만).
    $headerTrusted = (-not $headerless -and -not $headerGuessed -and $headerChoice -lt 0)
    if (-not $headerless) {
        $header = $block.Rows[$headerAt]
        $cols = [int[]]@($header.Cells.Keys)
        [Array]::Sort($cols)
        $headerCols = $cols
        $dataStart = $headerAt + 1
    }
    $divisionCandidates = @()
    if ($Fields -ccontains 'division') { $divisionCandidates = $candidates['division'] }
    $map = [ordered]@{}
    $used = @{}
    # 기관 참가자 명단의 과정은 일반 포함 일치 전에 정확한 머리글 또는 직원이 확인한 열로 확정합니다.
    $firstFields = @($overrides.Keys)
    if ($strictCourse -and -not $overrides.Contains('course')) { $firstFields += 'course' }
    foreach ($field in $firstFields) {
        $isStrictCourse = $strictCourse -and $field -eq 'course'
        $col = -1
        if ($letterOf.Contains($field)) { $col = $letterOf[$field] }
        else {
            $wantedTitle = $titleOf[$field]
            if ($isStrictCourse -and -not $overrides.Contains('course')) { $wantedTitle = $Config.roster_course_header }
            $hits = @($headerCols | Where-Object { (ConvertTo-HeaderKey ([string]$header.Cells[$_])) -ceq $wantedTitle })
            if (($field -eq 'division' -or $isStrictCourse) -and $hits.Count -gt 1) {
                Stop-Group 'needs_column' @{ role = $Role; field = $script:FieldLabel[$field]; columns = @($hits | ForEach-Object { Get-ColumnLetter $_ }) }
            }
            if ($hits.Count -gt 0) { $col = $hits[0] }
        }
        if ($isStrictCourse) {
            $hasHeader = $null -ne $header -and -not $headerGuessed
            if (-not $hasHeader -or $col -lt 0 -or -not (ConvertTo-HeaderKey ([string]$header.Cells[$col]))) {
                $choices = $headerCols
                if (-not $hasHeader) { $choices = (Get-ColumnOutline $block).columns }
                else { $choices = @($headerCols | ForEach-Object { Get-ColumnLetter $_ }) }
                Stop-Group 'needs_column' @{ role = $Role; field = '과정'; header_found = $hasHeader; columns = $choices }
            }
        }
        if ($col -lt 0) {
            if (-not $headerTrusted) { $outline = Get-ColumnOutline $block; $outline['role'] = $Role; $outline['field'] = $script:FieldLabel[$field]; Stop-Group 'needs_column' $outline }
            Stop-Group 'needs_column' @{ role = $Role; field = $script:FieldLabel[$field]; header_found = $true; headers = (Get-HeaderList $header); header_row = $header.Number }
        }
        if ($used.ContainsKey($col)) { Stop-Group 'invalid_arguments' }
        if ($field -eq 'division' -and (-not $header -or $headerGuessed -or -not ([string]$header.Cells[$col]).Trim())) {
            Stop-Group 'needs_column' @{ role = $Role; field = '분반'; column = (Get-ColumnLetter $col) }
        }
        # 지정한 칸이라도 연락처·주소·메일·상담·메모 같은 칸이면 값을 읽지 않고 멈춥니다.
        # 생년월일·나이 칸은 생년월일·출생연도·나이로 지정할 때만 씁니다.
        if ($header) {
            $title = ConvertTo-HeaderKey ([string]$header.Cells[$col])
            $isBirthField = @('birth', 'birth_year', 'age') -ccontains $field
            if ((Test-SensitiveHeader $title) -and -not ($isBirthField -and (Test-BirthHeader $title))) {
                Stop-Group 'sensitive_column' @{ role = $Role; field = $script:FieldLabel[$field]; column = (Get-ColumnLetter $col) }
            }
            if (-not $isBirthField -and (Test-BirthHeader $title)) {
                Stop-Group 'sensitive_column' @{ role = $Role; field = $script:FieldLabel[$field]; column = (Get-ColumnLetter $col) }
            }
            if ($isStrictCourse) {
                if ((Test-HighestOrDivisionHeader $title) -or $title -match $namePattern) {
                    Stop-Group 'invalid_arguments' @{ role = $Role; field = '과정'; column = (Get-ColumnLetter $col) }
                }
                foreach ($other in $Fields) {
                    if ($other -ne 'course' -and $candidates[$other] -ccontains $title) {
                        Stop-Group 'invalid_arguments' @{ role = $Role; field = '과정'; column = (Get-ColumnLetter $col) }
                    }
                }
            }
            if ($field -ne 'division' -and -not $overrides.Contains('division') -and $divisionCandidates -ccontains $title) {
                Stop-Group 'invalid_arguments' @{ role = $Role; field = '분반'; column = (Get-ColumnLetter $col) }
            }
            if ($field -eq 'division' -and $title) {
                foreach ($other in $candidates.Keys) {
                    if ($other -ne 'division' -and $candidates[$other] -ccontains $title) {
                        Stop-Group 'invalid_arguments' @{ role = $Role; field = '분반'; column = (Get-ColumnLetter $col) }
                    }
                }
            }
        }
        $map[$field] = $col
        $used[$col] = $true
    }
    if ($Fields -ccontains 'division' -and -not $map.Contains('division')) {
        $hits = @($headerCols | Where-Object {
            $divisionCandidates -ccontains (ConvertTo-HeaderKey ([string]$header.Cells[$_]))
        })
        if ($hits.Count -gt 1 -or ($hits.Count -eq 0 -and $Config.require_division)) {
            $choices = $hits
            if ($choices.Count -eq 0) { $choices = $headerCols }
            Stop-Group 'needs_column' @{ role = $Role; field = '분반'; header_found = (-not $headerless)
                columns = @($choices | ForEach-Object { Get-ColumnLetter $_ }) }
        }
        if ($hits.Count -eq 1) {
            $col = $hits[0]
            $title = ConvertTo-HeaderKey ([string]$header.Cells[$col])
            foreach ($field in $Fields) {
                if ($field -ne 'division' -and $candidates[$field] -ccontains $title) {
                    Stop-Group 'invalid_arguments' @{ role = $Role; field = '분반'; column = (Get-ColumnLetter $col) }
                }
            }
            $map['division'] = $col
            $used[$col] = $true
        }
    }
    foreach ($pass in @('exact', 'contains')) {
        foreach ($field in $Fields) {
            if ($field -eq 'division' -or $map.Contains($field)) { continue }
            foreach ($k in $headerCols) {
                if ($used.ContainsKey($k)) { continue }
                $title = ConvertTo-HeaderKey ([string]$header.Cells[$k])
                if (-not $title -or $divisionCandidates -ccontains $title) { continue }
                $hit = $false
                if ($pass -eq 'exact') {
                    $hit = $candidates[$field] -ccontains $title
                    if (-not $hit -and $field -eq 'name' -and $title -match $namePattern) { $hit = $true }
                }
                elseif (-not (Test-SensitiveHeader $title) -and $title.Length -le 20 -and
                    (@('birth', 'birth_year', 'age') -ccontains $field -or -not (Test-BirthHeader $title))) {
                    foreach ($candidate in $candidates[$field]) {
                        if ($candidate.Length -ge 2 -and $title.Contains($candidate)) { $hit = $true; break }
                    }
                }
                if ($hit) { $map[$field] = $k; $used[$k] = $true; break }
            }
        }
    }
    if (-not $map.Contains('name')) {
        if (-not $headerTrusted) { $outline = Get-ColumnOutline $block; $outline['role'] = $Role; $outline['field'] = '이름'; Stop-Group 'needs_column' $outline }
        Stop-Group 'needs_column' @{ role = $Role; field = '이름'; header_found = $true; headers = (Get-HeaderList $header); header_row = $header.Number }
    }
    $records = New-Object System.Collections.Generic.List[object]
    for ($r = $dataStart; $r -lt $block.Rows.Count; $r++) {
        $row = $block.Rows[$r]
        $record = [ordered]@{ row = $row.Number }
        foreach ($field in $map.Keys) { $record[$field] = [string]$row.Cells[$map[$field]] }
        $records.Add($record)
    }
    # 이름·성별·과정·센터·따로 둘 묶음은 결과와 AI 출력에 나갑니다. 값이 전화번호·메일·날짜·주소처럼 보이면 칸을 잘못 고른 것으로 보고 멈춥니다.
    # 센터 칸은 「강동1센터」「역삼동 1센터」처럼 동·로·리 + 숫자 꼴 이름이 있어, 머리글이 센터 후보와 똑같이 맞았거나
    # 값이 센터·지부·모임 같은 말로 끝나면 주소 모양 검사에서 뺍니다(전화·메일·날짜·긴 값 검사는 그대로).
    $centerByTitle = $false
    if ($header -and $map.Contains('center')) { $centerByTitle = $candidates['center'] -ccontains (ConvertTo-HeaderKey ([string]$header.Cells[$map['center']])) }
    foreach ($field in @('name', 'gender', 'course', 'center', 'apart')) {
        if (-not $map.Contains($field)) { continue }
        $filled = 0
        $odd = 0
        foreach ($record in $records) {
            $value = [string]$record[$field]
            if (-not $value.Trim()) { continue }
            $filled++
            $noAddress = $field -eq 'center' -and ($centerByTitle -or $value.Trim() -match '(?:센터|지부|모임|지회|본부|지소|지국|분원|분회|지역|교회|성당|회관)\z')
            if (Test-ValueLike $value $noAddress) { $odd++ }
        }
        if (($strictCourse -and $field -eq 'course' -and $odd -gt 0) -or ($odd -ge 2 -and $odd * 10 -ge $filled * 3)) {
            Stop-Group 'sensitive_column' @{ role = $Role; field = $script:FieldLabel[$field]; column = (Get-ColumnLetter $map[$field]) }
        }
    }
    $unread = 0
    foreach ($k in $headerCols) { if (-not $used.ContainsKey($k)) { $unread++ } }
    if ($headerless) { $unread = [Math]::Max(0, (Get-ColumnOutline $block).column_count - $used.Count) }
    $columnsUsed = [ordered]@{}
    foreach ($field in $map.Keys) {
        $title = ''
        if ($headerTrusted) {
            # 믿는 머리글 줄이라도 칸 제목으로 아는 말(설정의 칸 이름, 이름 칸 모양, 직원이 준 제목)일 때만 보여 줍니다.
            $cellKey = ConvertTo-HeaderKey ([string]$header.Cells[$map[$field]])
            $knownTitle = ($cellKey -match $namePattern)
            foreach ($f in $Fields) {
                foreach ($candidate in $candidates[$f]) { if ($candidate -and ($cellKey -ceq $candidate -or ($candidate.Length -ge 2 -and $cellKey.Contains($candidate)))) { $knownTitle = $true } }
            }
            foreach ($f in $titleOf.Keys) { if ($cellKey -ceq $titleOf[$f]) { $knownTitle = $true } }
            if ($knownTitle) { $title = Get-SafeTitle ([string]$header.Cells[$map[$field]]) }
        }
        $columnsUsed[$script:FieldLabel[$field]] = [ordered]@{ column = (Get-ColumnLetter $map[$field]); title = $title }
    }
    $sheetLabel = ''
    if ($block.Label -ne 'CSV') { $sheetLabel = Get-CleanText $block.Label 60 }
    # 읽은 표 전체는 여기서 버립니다. 아래로는 지정한 칸의 값만 갑니다.
    $blocks = $null
    $block = $null
    $header = $null
    $headerRow = $headerAt + 1
    if ($headerless) { $headerRow = 0 }
    # 머리글 없이 읽었거나 첫 줄을 제목으로 짐작했으면, 결과를 보이기 전에 직원에게 칸이 맞는지 한 번 확인받습니다(값은 보여 주지 않음).
    $confirm = ''
    if ($headerless -or $headerGuessed) {
        $pairs = @($columnsUsed.Keys | ForEach-Object { '{0}열이 {1}' -f $columnsUsed[$_].column, $_ })
        if ($headerless) { $confirm = '머리글(제목 줄) 없이 첫 줄부터 사람으로 읽었습니다. ' }
        else { $confirm = '첫 줄을 제목 줄로 보고 건너뛰었습니다. ' }
        $confirm += ($pairs -join ', ') + ' 맞나요?'
    }
    return @{
        records = $records; header_row = $headerRow; columns = $columnsUsed; header_guessed = $headerGuessed; confirm_columns = $confirm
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

function Get-OrdinalSorted($Items) {
    $list = New-Object System.Collections.Generic.List[string]
    foreach ($item in (Get-Items $Items)) { $list.Add([string]$item) }
    $array = $list.ToArray()
    [Array]::Sort($array, [StringComparer]::Ordinal)
    return , $array
}

function New-Model($Config, $RosterTable, $LeaderTable, [datetime]$Event, $ApartLines) {
    $model = @{
        Config = $Config; Courses = (New-Object System.Collections.Generic.List[string]); People = (New-Object System.Collections.Generic.List[object])
        Leaders = (New-Object System.Collections.Generic.List[object]); Unassigned = (New-Object System.Collections.Generic.List[object]); UnassignedDivision = @{}
        NeedsCheck = (New-Object System.Collections.Generic.List[object]); Excluded = [ordered]@{}; ExcludedCount = 0
        KeyIds = @{}; KeyInfo = (New-Object System.Collections.Generic.List[object]); Groups = (New-Object System.Collections.Generic.List[object])
        Assign = $null; LeaderGroup = $null; AgeRule = ''; HasLeaderList = ($null -ne $LeaderTable)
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
    if ($RosterTable.mapped -ccontains 'division') {
        $blankRows = New-Object System.Collections.Generic.List[int]
        $sensitiveRows = New-Object System.Collections.Generic.List[int]
        $column = $RosterTable.columns['분반'].column
        foreach ($item in $active) {
            $value = ([string]$item.record['division']).Trim()
            if (-not $value) { $blankRows.Add([int]$item.record['row']); continue }
            if ((Test-ValueLike $value) -or $value -match '\A[=+@-]|[\x00-\x1F]|(?:19|20)\d{2}|\d\s*년생|\A\d{1,2}[/.]\d{1,2}[/.]\d{2,4}\z') {
                $sensitiveRows.Add([int]$item.record['row'])
            }
        }
        if ($sensitiveRows.Count -gt 0) {
            Stop-Group 'sensitive_column' @{ role = '명단'; field = '분반'; column = $column; rows = $sensitiveRows.ToArray(); count = $sensitiveRows.Count }
        }
        if ($blankRows.Count -gt 0) {
            Stop-Group 'division_blank' @{ field = '분반'; column = $column; rows = $blankRows.ToArray(); count = $blankRows.Count }
        }
    }
    # 과정 목록
    if ($Config.courses.Count -gt 0) { foreach ($course in $Config.courses) { $model.Courses.Add($course.name) } }
    elseif ($RosterTable.mapped -ccontains 'course') {
        $values = New-Object System.Collections.Generic.List[string]
        foreach ($item in $active) {
            $value = Get-CleanText $item.record['course'] 20
            if ($value -and -not $values.Contains($value)) { $values.Add($value) }
        }
        foreach ($value in (Get-OrdinalSorted $values)) { $model.Courses.Add($value) }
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
            Division = ([string]$record['division']).Trim(); AgeGroup = 2; Age = -1; Center = -1; CenterText = ''; CenterKey = ''; Apart = (New-Object System.Collections.Generic.List[int]); Canon = ''
        }
        # 과정
        if ($Config.courses.Count -gt 0 -or $RosterTable.mapped -ccontains 'course') {
            $courseValue = ''
            if ($record.Contains('course')) { $courseValue = $record['course'] }
            $course = Get-CourseIndex $courseValue $Config $courseNames
            if ($course.index -lt 0) {
                $model.Unassigned.Add([ordered]@{ name = $item.name; row = $row; reason = $course.problem })
                $model.UnassignedDivision[$row] = $person.Division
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
        if ($record.Contains('apart')) {
            $apartValue = Get-CleanText $record['apart'] 30
            if ($apartValue) { $person.Apart.Add((Get-KeyId $model ('a:' + (ConvertTo-HeaderKey $apartValue)) $apartValue 'apart')) }
        }
        $model.People.Add($person)
    }
    foreach ($key in (Get-OrdinalSorted $nameCount.Keys)) {
        if ($nameCount[$key] -gt 1) {
            $rows = @($model.People | Where-Object { $_.Key -ceq $key } | ForEach-Object { $_.Row })
            if ($rows.Count -gt 1) {
                $model.NeedsCheck.Add([ordered]@{ name = ($model.People | Where-Object { $_.Key -ceq $key } | Select-Object -First 1).Name
                    row = 0; what = '동명이인'; reason = ('명단 {0}행. 수정할 때 행 번호로 구별' -f (($rows | ForEach-Object { [string]$_ }) -join ', ')) })
            }
        }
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
                CenterKey = ''; Fixed = 0; GenderText = ''; Canon = ''; Apart = (New-Object System.Collections.Generic.List[int])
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
            if ($record.Contains('apart')) {
                $apartValue = Get-CleanText $record['apart'] 30
                if ($apartValue) { $leader.Apart.Add((Get-KeyId $model ('a:' + (ConvertTo-HeaderKey $apartValue)) $apartValue 'apart')) }
            }
            if ($record.Contains('group') -and $record['group'] -match '\A\s*(\d{1,2})\s*조?\s*\z') { $leader.Fixed = [int]$Matches[1] }
            $model.Leaders.Add($leader)
        }
        $leaderNames = @{}
        foreach ($leader in $model.Leaders) {
            if (-not $leaderNames.ContainsKey($leader.Key)) { $leaderNames[$leader.Key] = 0 }
            $leaderNames[$leader.Key]++
        }
        foreach ($leader in $model.Leaders) { if ($leaderNames[$leader.Key] -gt 1) { $leader.Display = '{0}(조장 {1}행)' -f $leader.Name, $leader.Row } }
    }
    # 따로둘사람.csv: 참가자와 조장 이름을 모두 찾습니다. 「조장:이름」은 조장만, 「이름(12행)」은 명단 행, 「조장:이름(3행)」은 조장 목록 행.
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
                $leaderOnly = $false
                if ($raw -match '\A조장\s*[:：]\s*(.+)\z') { $raw = $Matches[1].Trim(); $leaderOnly = $true }
                $wantRow = 0
                if ($raw -match '\A(.+?)\s*\(\s*(\d+)\s*행?\s*\)\z') { $raw = $Matches[1]; $wantRow = [int]$Matches[2] }
                $key = ConvertTo-NameKey $raw
                if ($key -match '\A(?:이름|성명)\z') { continue }
                $found = New-Object System.Collections.Generic.List[object]
                if (-not $leaderOnly) { foreach ($p in $model.People) { if ($p.Key -ceq $key -and ($wantRow -eq 0 -or $p.Row -eq $wantRow)) { $found.Add($p) } } }
                if ($leaderOnly -or $wantRow -eq 0) { foreach ($l in $model.Leaders) { if ($l.Key -ceq $key -and ($wantRow -eq 0 -or $l.Row -eq $wantRow)) { $found.Add($l) } } }
                if ($found.Count -eq 1) { $members.Add($found[0]) }
                elseif ($found.Count -eq 0) {
                    $model.NeedsCheck.Add([ordered]@{ name = (Get-CleanText $raw 20); row = 0; what = '따로 둘 사람 못 찾음'; reason = ('따로둘사람.csv {0}번째 줄' -f $lineNo) })
                }
                else {
                    $model.NeedsCheck.Add([ordered]@{ name = (Get-CleanText $raw 20); row = 0; what = '따로 둘 사람 동명이인'; reason = ('따로둘사람.csv {0}번째 줄에 「이름(12행)」이나 조장이면 「조장:이름」처럼 적어 주세요' -f $lineNo) })
                }
            }
            if ($members.Count -ge 2) {
                $id = Get-KeyId $model ('f:{0:D5}' -f $lineNo) ('따로둘사람.csv {0}번째 줄' -f $lineNo) 'apart'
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
    # 묶음 번호를 만난 차례가 아니라 묶음 이름의 서수 순서로 다시 붙입니다(행 순서를 섞어도 같은 결과).
    $oldInfo = $model.KeyInfo.ToArray()
    $keyNames = New-Object string[] $oldInfo.Count
    $keyOrder = New-Object int[] $oldInfo.Count
    for ($i = 0; $i -lt $oldInfo.Count; $i++) { $keyNames[$i] = [string]$oldInfo[$i].key; $keyOrder[$i] = $i }
    [Array]::Sort([Array]$keyNames, [Array]$keyOrder, [Collections.IComparer][StringComparer]::Ordinal)
    $remap = New-Object int[] $oldInfo.Count
    $model.KeyInfo = New-Object System.Collections.Generic.List[object]
    $model.KeyIds = @{}
    for ($i = 0; $i -lt $keyOrder.Count; $i++) {
        $remap[$keyOrder[$i]] = $i
        $model.KeyInfo.Add($oldInfo[$keyOrder[$i]])
        $model.KeyIds[[string]$oldInfo[$keyOrder[$i]].key] = $i
    }
    foreach ($holder in ((Get-Items $model.People) + (Get-Items $model.Leaders))) {
        if ($holder.Center -ge 0) { $holder.Center = $remap[$holder.Center] }
        $newApart = New-Object System.Collections.Generic.List[int]
        foreach ($k in $holder.Apart) { $newApart.Add($remap[$k]) }
        $newApart.Sort()
        $holder.Apart = $newApart
    }
    foreach ($person in $model.People) {
        $person.Age = -1
        $apartKeys = (Get-OrdinalSorted @($person.Apart | ForEach-Object { $model.KeyInfo[$_].key })) -join '/'
        $person.Canon = '{0}|{1:D3}|{2}|{3}|{4}|{5}|{6:D7}' -f $person.Key, $person.Course, $person.Gender, $person.AgeGroup, $person.CenterKey, $apartKeys, $person.Row
    }
    foreach ($leader in $model.Leaders) {
        $apartKeys = (Get-OrdinalSorted @($leader.Apart | ForEach-Object { $model.KeyInfo[$_].key })) -join '/'
        $leader.Canon = '{0}|{1:D3}|{2}|{3:D2}|{4}|{5:D7}' -f $leader.Key, ($leader.Course + 1), $leader.CenterKey, $leader.Fixed, $apartKeys, $leader.Row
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

# ---------- 겹침과 비율 계산 (배정과 검사가 같은 정의를 씁니다) ----------
#
# 기준 4·5: 묶음(센터 묶음 또는 따로 둘 묶음) k 하나를 놓고, 조 g 에 그 묶음 참가자가 x 명, 그 묶음 조장이 l 명 있으면
#   겹침 C(x, l) = l > 0 이면 x, 아니면 max(0, x - 1)   (조장을 그 조의 첫 사람으로 셉니다)
#   몰림 Q(x, l) = x*x + 2*x*l                          (조장까지 센 사람 수의 제곱에서 조장끼리 몫을 뺀 값)
# 묶음마다 겹침 합이 먼저, 몰림 합이 다음입니다. 기준 4(넘친 수)와 기준 5(조장과 같은 센터)를 한 양으로 셉니다.
# 하한: 겹침 합의 최소는 조장 없는 조에 한 명씩 먼저 두고 나머지 한 명마다 1 이므로 max(0, 인원 - (조 수 - 조장 있는 조 수))
# 입니다. 조 인원 한도까지 따지는 정확한 최소는 Get-OverlapMinimum 이 계산합니다.

function Get-OverlapMinimum([int]$Members, [int[]]$Leads, [int]$CourseSize) {
    # 한 사람씩, 더해지는 (겹침, 몰림)이 가장 작은 조에 넣습니다. 조마다 더해지는 값이 줄지 않으므로 이 방법이 정확한 최소입니다.
    # 조 인원은 과정 인원을 조 수로 나눈 몫이고, 나머지 수만큼의 조만 한 명 더 받을 수 있습니다(어느 조든).
    $g = $Leads.Count
    $result = [long[]]@(0, 0)
    if ($g -eq 0 -or $Members -le 0) { return , $result }
    $floor = [int][Math]::Floor([double]$CourseSize / $g)
    $extra = $CourseSize - $floor * $g
    $x = New-Object int[] $g
    $tops = 0
    for ($t = 0; $t -lt $Members; $t++) {
        $best = -1; $bc = 0; $bq = 0; $btop = 0
        for ($i = 0; $i -lt $g; $i++) {
            $xi = $x[$i]
            $top = 0
            if ($xi -lt $floor) { $top = 0 }
            elseif ($xi -eq $floor -and $tops -lt $extra) { $top = 1 }
            else { continue }
            $dc = 0
            if ($Leads[$i] -gt 0 -or $xi -ge 1) { $dc = 1 }
            $dq = 2 * $xi + 1 + 2 * $Leads[$i]
            if ($best -lt 0 -or $dc -lt $bc -or ($dc -eq $bc -and ($dq -lt $bq -or ($dq -eq $bq -and $top -lt $btop)))) {
                $best = $i; $bc = $dc; $bq = $dq; $btop = $top
            }
        }
        if ($best -lt 0) { break }
        $x[$best]++
        $result[0] += $bc
        $result[1] += $bq
        if ($btop) { $tops++ }
    }
    return , $result
}

# 남녀(연령) 비율 표: 조에 알려진 사람이 kn 명이고 그중 남자(연령1)가 m 명일 때
#   state 0 = 대등(또는 따질 수 없음), 1 = 과정 비율 몫의 내림~올림 밖, 2 = 비율 몫 안이지만 과정 비율이 기울어 대등할 수 없음
#   dev   = (m × 과정의 알려진 수 − 과정의 남자 수 × kn)²
function Get-ShareTable([long]$Part, [long]$Total, [int]$MaxKnown, [int]$MinKnown) {
    $state = New-Object 'int[][]' ($MaxKnown + 1)
    $dev = New-Object 'long[][]' ($MaxKnown + 1)
    for ($kn = 0; $kn -le $MaxKnown; $kn++) {
        $state[$kn] = New-Object int[] ($kn + 1)
        $dev[$kn] = New-Object long[] ($kn + 1)
        for ($m = 0; $m -le $kn; $m++) {
            $d = [long]$m * $Total - $Part * $kn
            $dev[$kn][$m] = $d * $d
            if ($Part -le 0 -or $Part -ge $Total -or $kn -lt $MinKnown) { continue }
            if ([Math]::Abs(2 * $m - $kn) -le ($kn % 2)) { continue }
            $lo = [long][Math]::Floor([double]($Part * $kn) / $Total)
            $hi = [long][Math]::Ceiling([double]($Part * $kn) / $Total)
            if ($m -lt $lo -or $m -gt $hi) { $state[$kn][$m] = 1; continue }
            $bestGap = [long]::MaxValue
            for ($v = $lo; $v -le $hi; $v++) { $bestGap = [Math]::Min($bestGap, [Math]::Abs(2 * $v - $kn)) }
            if ($bestGap -ge 2) { $state[$kn][$m] = 2 }
        }
    }
    return @{ state = $state; dev = $dev }
}

function Get-PersonKeys($Holder) {
    $keys = New-Object System.Collections.Generic.List[int]
    if ($Holder.Center -ge 0) { $keys.Add($Holder.Center) }
    foreach ($k in $Holder.Apart) { if (-not $keys.Contains($k)) { $keys.Add($k) } }
    return , $keys.ToArray()
}

# 한 과정의 계산 상태. $Placed[i] 는 i 번째 참가자의 조(과정 안 번호), 아직 없으면 -1.
function New-CourseState($Model, [int]$CourseIdx, [int[]]$MemberList, [int[]]$Placed) {
    $groupIdx = New-Object System.Collections.Generic.List[int]
    for ($i = 0; $i -lt $Model.Groups.Count; $i++) { if ($Model.Groups[$i].Course -eq $CourseIdx) { $groupIdx.Add($i) } }
    $groupCount = $groupIdx.Count
    $localOf = @{}
    for ($g = 0; $g -lt $groupCount; $g++) { $localOf[[int]$Model.Groups[$groupIdx[$g]].No] = $g }
    $n = $MemberList.Count
    $keyLocal = @{}
    $keyGlobal = New-Object System.Collections.Generic.List[int]
    $pk = New-Object 'object[]' $n
    for ($i = 0; $i -lt $n; $i++) {
        $local = New-Object System.Collections.Generic.List[int]
        foreach ($k in (Get-PersonKeys $Model.People[$MemberList[$i]])) {
            if (-not $keyLocal.ContainsKey($k)) { $keyLocal[$k] = $keyGlobal.Count; $keyGlobal.Add($k) }
            $local.Add($keyLocal[$k])
        }
        $pk[$i] = [int[]]$local.ToArray()
    }
    $leaderAt = New-Object System.Collections.Generic.List[int]
    $leaderLocal = New-Object System.Collections.Generic.List[int]
    $leaderKeys = New-Object System.Collections.Generic.List[object]
    for ($l = 0; $l -lt $Model.Leaders.Count; $l++) {
        $no = 0
        if ($Model.LeaderGroup) { $no = $Model.LeaderGroup[$l] }
        if ($no -le 0 -or -not $localOf.ContainsKey($no)) { continue }
        $local = New-Object System.Collections.Generic.List[int]
        foreach ($k in (Get-PersonKeys $Model.Leaders[$l])) {
            if (-not $keyLocal.ContainsKey($k)) { $keyLocal[$k] = $keyGlobal.Count; $keyGlobal.Add($k) }
            $local.Add($keyLocal[$k])
        }
        $leaderAt.Add($l); $leaderLocal.Add($localOf[$no]); $leaderKeys.Add([int[]]$local.ToArray())
    }
    $keyCount = [Math]::Max(1, $keyGlobal.Count)
    $cnt = New-Object 'int[][]' $groupCount
    $lead = New-Object 'int[][]' $groupCount
    for ($g = 0; $g -lt $groupCount; $g++) { $cnt[$g] = New-Object int[] $keyCount; $lead[$g] = New-Object int[] $keyCount }
    for ($t = 0; $t -lt $leaderAt.Count; $t++) { foreach ($k in $leaderKeys[$t]) { $lead[$leaderLocal[$t]][$k]++ } }
    $size = New-Object int[] $groupCount
    $men = New-Object int[] $groupCount; $knG = New-Object int[] $groupCount; $young = New-Object int[] $groupCount; $knA = New-Object int[] $groupCount
    $pgen = New-Object int[] $n; $page = New-Object int[] $n; $pg = New-Object int[] $n
    $MT = 0; $WT = 0; $YT = 0; $OT = 0
    for ($i = 0; $i -lt $n; $i++) {
        $person = $Model.People[$MemberList[$i]]
        $pgen[$i] = $person.Gender; $page[$i] = $person.AgeGroup
        if ($person.Gender -eq 0) { $MT++ } elseif ($person.Gender -eq 1) { $WT++ }
        if ($person.AgeGroup -eq 0) { $YT++ } elseif ($person.AgeGroup -eq 1) { $OT++ }
        $pg[$i] = -1
        $g = $Placed[$i]
        if ($g -ge 0) {
            $pg[$i] = $g
            $size[$g]++
            foreach ($k in $pk[$i]) { $cnt[$g][$k]++ }
            if ($person.Gender -lt 2) { $knG[$g]++; if ($person.Gender -eq 0) { $men[$g]++ } }
            if ($person.AgeGroup -lt 2) { $knA[$g]++; if ($person.AgeGroup -eq 0) { $young[$g]++ } }
        }
    }
    $gender = Get-ShareTable $MT ($MT + $WT) $n 1
    $age = Get-ShareTable $YT ($YT + $OT) $n 2
    return @{
        G = $groupCount; n = $n; K = $keyCount; groupIdx = $groupIdx.ToArray(); localOf = $localOf; members = $MemberList; pk = $pk; pg = $pg
        pgen = $pgen; page = $page; cnt = $cnt; lead = $lead; size = $size; men = $men; knG = $knG; young = $young; knA = $knA
        keyGlobal = $keyGlobal.ToArray(); leaderAt = $leaderAt.ToArray(); leaderLocal = $leaderLocal.ToArray(); leaderKeys = $leaderKeys.ToArray()
        stG = $gender.state; dvG = $gender.dev; stA = $age.state; dvA = $age.dev
        MT = $MT; KT = ($MT + $WT); YT = $YT; AT = ($YT + $OT)
    }
}

# 묶음마다 (겹침, 몰림)과 그 최소, 남녀·연령 비율 상태. 검사와 시험이 씁니다.
function Get-CourseMeasure($S) {
    $keyC = New-Object long[] $S.K
    $keyQ = New-Object long[] $S.K
    $members = New-Object int[] $S.K
    $total = 0
    for ($g = 0; $g -lt $S.G; $g++) {
        $total += $S.size[$g]
        for ($k = 0; $k -lt $S.K; $k++) {
            $x = $S.cnt[$g][$k]; $l = $S.lead[$g][$k]
            $members[$k] += $x
            if ($l -gt 0) { $keyC[$k] += $x } elseif ($x -gt 1) { $keyC[$k] += $x - 1 }
            $keyQ[$k] += [long]$x * $x + 2L * $x * $l
        }
    }
    $minC = New-Object long[] $S.K
    $minQ = New-Object long[] $S.K
    $leadCounts = New-Object int[] $S.G
    for ($k = 0; $k -lt $S.K; $k++) {
        for ($g = 0; $g -lt $S.G; $g++) { $leadCounts[$g] = $S.lead[$g][$k] }
        $min = Get-OverlapMinimum $members[$k] $leadCounts $total
        $minC[$k] = $min[0]; $minQ[$k] = $min[1]
    }
    $g1 = 0; $a1 = 0
    $gs = New-Object int[] $S.G; $as = New-Object int[] $S.G
    for ($g = 0; $g -lt $S.G; $g++) {
        $gs[$g] = $S.stG[$S.knG[$g]][$S.men[$g]]
        $as[$g] = $S.stA[$S.knA[$g]][$S.young[$g]]
        if ($gs[$g] -eq 1) { $g1++ }
        if ($as[$g] -eq 1) { $a1++ }
    }
    return @{ keyC = $keyC; keyQ = $keyQ; minC = $minC; minQ = $minQ; members = $members; total = $total; genderState = $gs; ageState = $as; g1 = $g1; a1 = $a1 }
}

function Move-StatePerson($S, [int]$i, [int]$to) {
    $from = $S.pg[$i]
    foreach ($k in $S.pk[$i]) { $S.cnt[$from][$k]--; $S.cnt[$to][$k]++ }
    $S.size[$from]--; $S.size[$to]++
    if ($S.pgen[$i] -lt 2) { $S.knG[$from]--; $S.knG[$to]++; if ($S.pgen[$i] -eq 0) { $S.men[$from]--; $S.men[$to]++ } }
    if ($S.page[$i] -lt 2) { $S.knA[$from]--; $S.knA[$to]++; if ($S.page[$i] -eq 0) { $S.young[$from]--; $S.young[$to]++ } }
    $S.pg[$i] = $to
}

# 몇 조·몇 묶음에 대한 (겹침, 몰림, 남녀 어긋난 조 수, 남녀 치우침, 연령 어긋난 조 수, 연령 치우침)
function Get-PartVector($S, [int[]]$Groups, [int[]]$Keys) {
    $v = New-Object long[] 6
    foreach ($g in $Groups) {
        foreach ($k in $Keys) {
            $x = $S.cnt[$g][$k]; $l = $S.lead[$g][$k]
            if ($l -gt 0) { $v[0] += $x } elseif ($x -gt 1) { $v[0] += $x - 1 }
            $v[1] += [long]$x * $x + 2L * $x * $l
        }
        if ($S.stG[$S.knG[$g]][$S.men[$g]] -eq 1) { $v[2]++ }
        $v[3] += $S.dvG[$S.knG[$g]][$S.men[$g]]
        if ($S.stA[$S.knA[$g]][$S.young[$g]] -eq 1) { $v[4]++ }
        $v[5] += $S.dvA[$S.knA[$g]][$S.young[$g]]
    }
    return , $v
}

function Compare-Vector([long[]]$A, [long[]]$B) {
    for ($i = 0; $i -lt $A.Count; $i++) {
        if ($A[$i] -lt $B[$i]) { return -1 }
        if ($A[$i] -gt $B[$i]) { return 1 }
    }
    return 0
}

# 검사용 증거 찾기. 「프로그램이 못 찾음」은 프로그램이 더 나은 배정을 실제로 손에 쥐었을 때만 씁니다.
# 맞바꾸기(두 사람) 또는 옮기기(한 명 많은 조 → 한 명 적은 조) 하나로, 과정 전체의 목표
# (겹침, 몰림, 남녀 어긋난 조 수, 남녀 치우침, 연령 어긋난 조 수, 연령 치우침)가 앞에서부터 줄고, 그 줄이 가리키는 것
# (이 조의 남녀·연령 치우침, 또는 이 묶음의 (겹침, 몰림))도 줄어드는 이동을 찾습니다. 두 조와 관련 묶음만 바뀌므로
# 두 조·관련 묶음의 부분 값 비교가 곧 과정 전체 값의 비교입니다. 찾으면 이동(@{ a; b; to })을, 못 찾으면 $null 을 돌려줍니다.
function Test-MoveBetter($S, [int]$a, [int]$b, [int]$to) {
    $from = $S.pg[$a]
    $keys = New-Object System.Collections.Generic.List[int]
    foreach ($k in $S.pk[$a]) { if (-not $keys.Contains($k)) { $keys.Add($k) } }
    if ($b -ge 0) { foreach ($k in $S.pk[$b]) { if (-not $keys.Contains($k)) { $keys.Add($k) } } }
    $groups = [int[]]@($from, $to)
    $before = Get-PartVector $S $groups $keys.ToArray()
    Move-StatePerson $S $a $to
    if ($b -ge 0) { Move-StatePerson $S $b $from }
    $after = Get-PartVector $S $groups $keys.ToArray()
    if ($b -ge 0) { Move-StatePerson $S $b $to }
    Move-StatePerson $S $a $from
    return ((Compare-Vector $after $before) -lt 0)
}

function Test-ShareMoveBetter($S, [int]$Group, [string]$Kind, [int]$a, [int]$b, [int]$to) {
    if ($Kind -ceq 'gender') { $values = $S.pgen; $known = $S.knG; $part = $S.men; $dev = $S.dvG }
    else { $values = $S.page; $known = $S.knA; $part = $S.young; $dev = $S.dvA }
    $out = 2; $in = 2
    if ($S.pg[$a] -eq $Group) {
        $out = $values[$a]
        if ($b -ge 0) { $in = $values[$b] }
    }
    elseif ($to -eq $Group) { $in = $values[$a] }
    if ($out -eq $in) { return $false }
    $kn = $known[$Group]; $m = $part[$Group]
    $newKnown = $kn + [int]($in -lt 2) - [int]($out -lt 2)
    $newPart = $m + [int]($in -eq 0) - [int]($out -eq 0)
    return ($dev[$newKnown][$newPart] -lt $dev[$kn][$m] -and (Test-MoveBetter $S $a $b $to))
}

function Find-ShareWitness($S, [int]$Group, [string]$Kind) {
    $values = $S.page
    if ($Kind -ceq 'gender') { $values = $S.pgen }
    for ($a = 0; $a -lt $S.n; $a++) {
        if ($S.pg[$a] -ne $Group) { continue }
        for ($h = 0; $h -lt $S.G; $h++) {
            if ($S.size[$Group] -eq $S.size[$h] + 1 -and (Test-ShareMoveBetter $S $Group $Kind $a -1 $h)) {
                return @{ a = $a; b = -1; to = $h }
            }
        }
        for ($b = 0; $b -lt $S.n; $b++) {
            $to = $S.pg[$b]
            if ($to -eq $Group -or $values[$a] -eq $values[$b]) { continue }
            if (Test-ShareMoveBetter $S $Group $Kind $a $b $to) { return @{ a = $a; b = $b; to = $to } }
        }
    }
    # 이 조가 한 명 적으면 다른 조에서 한 명 들어오는 수도 그 조의 치우침을 줄입니다.
    for ($a = 0; $a -lt $S.n; $a++) {
        if ($S.size[$S.pg[$a]] -eq $S.size[$Group] + 1 -and (Test-ShareMoveBetter $S $Group $Kind $a -1 $Group)) {
            return @{ a = $a; b = -1; to = $Group }
        }
    }
    return $null
}

# 묶음의 겹침과 몰림부터 확인해, 그 묶음이 줄어드는 수에만 과정 전체 값을 셉니다.
function Test-KeyMoveBetter($S, [int]$Key, [int]$a, [int]$b, [int]$to) {
    if ($S.pk[$a] -notcontains $Key -or ($b -ge 0 -and $S.pk[$b] -contains $Key)) { return $false }
    $from = $S.pg[$a]
    $x = $S.cnt[$from][$Key]; $l = $S.lead[$from][$Key]
    $dC = -[int]($l -gt 0 -or $x -ge 2)
    $dQ = -(2 * $x - 1 + 2 * $l)
    $x = $S.cnt[$to][$Key]; $l = $S.lead[$to][$Key]
    $dC += [int]($l -gt 0 -or $x -ge 1)
    $dQ += 2 * $x + 1 + 2 * $l
    return (($dC -lt 0 -or ($dC -eq 0 -and $dQ -lt 0)) -and (Test-MoveBetter $S $a $b $to))
}

function Find-KeyWitness($S, [int]$Key) {
    for ($a = 0; $a -lt $S.n; $a++) {
        if ($S.pk[$a] -notcontains $Key) { continue }
        $from = $S.pg[$a]
        for ($h = 0; $h -lt $S.G; $h++) {
            if ($S.size[$from] -eq $S.size[$h] + 1 -and (Test-KeyMoveBetter $S $Key $a -1 $h)) {
                return @{ a = $a; b = -1; to = $h }
            }
        }
        for ($b = 0; $b -lt $S.n; $b++) {
            $to = $S.pg[$b]
            if ($to -eq $from -or $S.pk[$b] -contains $Key) { continue }
            if (Test-KeyMoveBetter $S $Key $a $b $to) { return @{ a = $a; b = $b; to = $to } }
        }
    }
    return $null
}

# 표시 문구와 별도로 같은 수를 다시 검증할 수 있게 모델 안 번호를 보관합니다.
function Get-ParticipantWitness($Model, $S, $Move, [int]$Course) {
    $b = -1
    if ($Move.b -ge 0) { $b = $S.members[$Move.b] }
    return @{
        kind = 'participant'; course = $Course; a = $S.members[$Move.a]; b = $b
        from = $Model.Groups[$S.groupIdx[$S.pg[$Move.a]]].No; to = $Model.Groups[$S.groupIdx[$Move.to]].No
    }
}

function Get-WitnessText($Model, $S, $Move) {
    $nameA = $Model.People[$S.members[$Move.a]].Display
    $fromNo = $Model.Groups[$S.groupIdx[$S.pg[$Move.a]]].No
    $toNo = $Model.Groups[$S.groupIdx[$Move.to]].No
    if ($Move.b -ge 0) {
        $nameB = $Model.People[$S.members[$Move.b]].Display
        return ('예: {0}조 {1}{2} {3}조 {4}{5} 맞바꾸면 더 낫습니다.' -f $fromNo, $nameA, (Get-Josa $nameA '과' '와'), $toNo, $nameB, (Get-Josa $nameB '을' '를'))
    }
    return ('예: {0}조 {1}{2} {3}조로 옮기면 더 낫습니다.' -f $fromNo, $nameA, (Get-Josa $nameA '을' '를'), $toNo)
}

# ---------- 작은 과정의 전수 탐색 ----------
#
# 과정 인원 n, 조 수 G 일 때 조 인원은 내림(n/G) 또는 올림이고 올림인 조는 (n mod G)개입니다. 그런 배정의 수가
# $script:ExhaustLimit 이하이면 모두 따져 봅니다. 사람 순서와 조 순서가 정해져 있어 같은 입력이면 같은 결과입니다.

$script:ExhaustLimit = 6000

function Get-Binomial([int]$Total, [int]$Pick) {
    $r = 1.0
    for ($i = 1; $i -le $Pick; $i++) { $r = $r * ($Total - $Pick + $i) / $i }
    return $r
}

function Get-AssignmentCount([int]$People, [int]$GroupCount) {
    if ($GroupCount -le 0 -or $People -lt $GroupCount) { return [double]::MaxValue }
    $floor = [int][Math]::Floor([double]$People / $GroupCount)
    $extra = $People - $floor * $GroupCount
    $count = Get-Binomial $GroupCount $extra
    $rest = $People
    for ($slot = 0; $slot -lt $GroupCount; $slot++) {
        $size = $floor
        if ($slot -lt $extra) { $size++ }
        $count = $count * (Get-Binomial $rest $size)
        $rest -= $size
    }
    return $count
}

# 지금 조장 자리에서 참가자 배정을 모두 따져 $Bound 보다 (앞에서부터) 작은 값을 찾습니다.
# $FirstOnly 이면 하나 찾는 즉시 멈춥니다. 돌려주는 값: @{ found; vector; pg }. $S 는 바꾸지 않습니다.
function Find-BestPlacement($S, [long[]]$Bound, [bool]$FirstOnly) {
    $n = $S.n; $GN = $S.G; $keyCount = $S.K
    $result = @{ found = $false; vector = $Bound; pg = $null }
    if ($n -eq 0 -or $GN -eq 0) { return $result }
    $floor = [int][Math]::Floor([double]$n / $GN)
    $extra = $n - $floor * $GN
    $lead = $S.lead; $pk = $S.pk; $pgen = $S.pgen; $page = $S.page; $stG = $S.stG; $dvG = $S.dvG; $stA = $S.stA; $dvA = $S.dvA
    $cnt = New-Object 'int[][]' $GN
    for ($g = 0; $g -lt $GN; $g++) { $cnt[$g] = New-Object int[] $keyCount }
    $size = New-Object int[] $GN; $men = New-Object int[] $GN; $knG = New-Object int[] $GN; $young = New-Object int[] $GN; $knA = New-Object int[] $GN
    # 큰 묶음의 사람부터 놓아 일찍 잘라 냅니다(같은 크기면 사람 순서).
    $cluster = New-Object int[] $keyCount
    for ($i = 0; $i -lt $n; $i++) { foreach ($k in $pk[$i]) { $cluster[$k]++ } }
    $orderKeys = New-Object string[] $n
    $order = New-Object int[] $n
    for ($i = 0; $i -lt $n; $i++) {
        $biggest = 0
        foreach ($k in $pk[$i]) { if ($cluster[$k] -gt $biggest) { $biggest = $cluster[$k] } }
        $orderKeys[$i] = '{0:D5}|{1:D6}' -f (99999 - $biggest), $i
        $order[$i] = $i
    }
    [Array]::Sort([Array]$orderKeys, [Array]$order, [Collections.IComparer][StringComparer]::Ordinal)
    # 남은 사람이 더할 몰림의 하한(사람마다 묶음 하나에 1 이상)
    $remQ = New-Object long[] ($n + 1)
    for ($t = $n - 1; $t -ge 0; $t--) { $remQ[$t] = $remQ[$t + 1] + $pk[$order[$t]].Count }
    $ch = New-Object int[] $n
    for ($t = 0; $t -lt $n; $t++) { $ch[$t] = -1 }
    $dCs = New-Object long[] $n; $dQs = New-Object long[] $n
    [long]$C = 0; [long]$Q = 0; $tops = 0
    $best = $Bound
    $t = 0
    while ($t -ge 0) {
        $i = $order[$t]
        $g = $ch[$t]
        if ($g -ge 0) {
            if ($size[$g] -eq $floor + 1) { $tops-- }
            $size[$g]--
            foreach ($k in $pk[$i]) { $cnt[$g][$k]-- }
            if ($pgen[$i] -lt 2) { $knG[$g]--; if ($pgen[$i] -eq 0) { $men[$g]-- } }
            if ($page[$i] -lt 2) { $knA[$g]--; if ($page[$i] -eq 0) { $young[$g]-- } }
            $C -= $dCs[$t]; $Q -= $dQs[$t]
        }
        $g++
        while ($g -lt $GN) {
            $sz = $size[$g]
            if ($sz -lt $floor -or ($sz -eq $floor -and $tops -lt $extra)) { break }
            $g++
        }
        if ($g -ge $GN) { $ch[$t] = -1; $t--; continue }
        $ch[$t] = $g
        $dc = 0; $dq = 0
        foreach ($k in $pk[$i]) {
            $x = $cnt[$g][$k]; $l = $lead[$g][$k]
            if ($l -gt 0 -or $x -ge 1) { $dc++ }
            $dq += 2 * $x + 1 + 2 * $l
            $cnt[$g][$k] = $x + 1
        }
        $size[$g]++
        if ($size[$g] -eq $floor + 1) { $tops++ }
        if ($pgen[$i] -lt 2) { $knG[$g]++; if ($pgen[$i] -eq 0) { $men[$g]++ } }
        if ($page[$i] -lt 2) { $knA[$g]++; if ($page[$i] -eq 0) { $young[$g]++ } }
        $C += $dc; $Q += $dq; $dCs[$t] = $dc; $dQs[$t] = $dq
        if ($null -ne $best -and ($C -gt $best[0] -or ($C -eq $best[0] -and $Q + $remQ[$t + 1] -gt $best[1]))) { continue }
        if ($t -lt $n - 1) { $t++; continue }
        $v = New-Object long[] 6
        $v[0] = $C; $v[1] = $Q
        for ($h = 0; $h -lt $GN; $h++) {
            if ($stG[$knG[$h]][$men[$h]] -eq 1) { $v[2]++ }
            $v[3] += $dvG[$knG[$h]][$men[$h]]
            if ($stA[$knA[$h]][$young[$h]] -eq 1) { $v[4]++ }
            $v[5] += $dvA[$knA[$h]][$young[$h]]
        }
        if ($null -eq $best -or (Compare-Vector $v $best) -lt 0) {
            $best = $v
            $pgBest = New-Object int[] $n
            for ($u = 0; $u -lt $n; $u++) { $pgBest[$order[$u]] = $ch[$u] }
            $result.found = $true; $result.vector = $v; $result.pg = $pgBest
            if ($FirstOnly) { break }
        }
    }
    return $result
}

function Set-StateLeader($Model, $S, [int]$t, [int]$To) {
    $from = $S.leaderLocal[$t]
    if ($from -eq $To) { return }
    foreach ($k in $S.leaderKeys[$t]) { $S.lead[$from][$k]--; $S.lead[$To][$k]++ }
    $S.leaderLocal[$t] = $To
    $Model.LeaderGroup[$S.leaderAt[$t]] = $Model.Groups[$S.groupIdx[$To]].No
}

# 작은 과정: 조가 정해지지 않은 조장을 어느 조(조가 정해진 조장이 없는 조, 한 조에 한 명)에 둘지까지 포함해 모든 배정을
# 따져, 지금보다 나은 것이 있으면 그것으로 바꿉니다. 같은 값이면 지금 것을 그대로 둡니다.
function Invoke-ExhaustiveSearch($Model, $S) {
    $count = Get-AssignmentCount $S.n $S.G
    if ($count -gt $script:ExhaustLimit) { return $false }
    $free = New-Object System.Collections.Generic.List[int]
    $taken = New-Object bool[] $S.G
    for ($t = 0; $t -lt $S.leaderAt.Count; $t++) {
        if ($Model.Leaders[$S.leaderAt[$t]].Fixed -le 0) { $free.Add($t) } else { $taken[$S.leaderLocal[$t]] = $true }
    }
    $slots = New-Object System.Collections.Generic.List[int]
    for ($g = 0; $g -lt $S.G; $g++) { if (-not $taken[$g]) { $slots.Add($g) } }
    $u = $free.Count; $m = $slots.Count
    $mapCount = 1.0
    for ($i = 0; $i -lt $u; $i++) { $mapCount *= [Math]::Max(0, $m - $i) }
    $usePlaces = ($u -gt 0 -and $mapCount -ge 1 -and $count * $mapCount -le $script:ExhaustLimit)
    $start = New-Object int[] $u
    for ($i = 0; $i -lt $u; $i++) { $start[$i] = $S.leaderLocal[$free[$i]] }
    $all = [int[]](0..($S.G - 1))
    $keys = [int[]](0..($S.K - 1))
    $best = Get-PartVector $S $all $keys
    $bestPlace = $null; $bestPg = $null
    $digits = New-Object int[] $u
    while ($true) {
        $ok = $true
        if ($usePlaces) {
            # 서로 다른 자리만(한 조에 조장 한 명)
            for ($i = 0; $i -lt $u -and $ok; $i++) { for ($j = 0; $j -lt $i; $j++) { if ($digits[$i] -eq $digits[$j]) { $ok = $false; break } } }
            if ($ok) { for ($i = 0; $i -lt $u; $i++) { Set-StateLeader $Model $S $free[$i] $slots[$digits[$i]] } }
        }
        if ($ok) {
            $found = Find-BestPlacement $S $best $false
            if ($found.found) {
                $best = $found.vector; $bestPg = $found.pg
                $bestPlace = New-Object int[] $u
                for ($i = 0; $i -lt $u; $i++) { $bestPlace[$i] = $S.leaderLocal[$free[$i]] }
            }
        }
        if (-not $usePlaces) { break }
        $i = $u - 1
        while ($i -ge 0) { $digits[$i]++; if ($digits[$i] -lt $m) { break }; $digits[$i] = 0; $i-- }
        if ($i -lt 0) { break }
    }
    if ($null -eq $bestPlace) { $bestPlace = $start }
    # 가장 나은 조장 자리(없으면 처음 자리)로 돌리고 참가자를 옮깁니다(lead 셈은 더하고 빼기라 옮기는 순서와 무관).
    for ($i = 0; $i -lt $u; $i++) { Set-StateLeader $Model $S $free[$i] $bestPlace[$i] }
    if ($null -ne $bestPg) {
        for ($i = 0; $i -lt $S.n; $i++) { if ($S.pg[$i] -ne $bestPg[$i]) { Move-StatePerson $S $i $bestPg[$i] } }
    }
    return $true
}

# ---------- 배정 (결정적: 같은 입력이면 같은 결과) ----------

$script:CycleBudget = 4000

# 과정 c 의 참가자 중 묶음(센터·따로 둘) k 에 든 사람 수. 조장 배치의 첫 규칙과 하한 계산이 씁니다.
function Get-CourseKeyCounts($Model) {
    $counts = New-Object 'object[]' $Model.Courses.Count
    for ($c = 0; $c -lt $Model.Courses.Count; $c++) { $counts[$c] = @{} }
    foreach ($person in $Model.People) {
        if ($person.Course -lt 0) { continue }
        foreach ($k in (Get-PersonKeys $person)) {
            $table = $counts[$person.Course]
            if (-not $table.ContainsKey($k)) { $table[$k] = 0 }
            $table[$k]++
        }
    }
    return , $counts
}

# 조장 l 을 과정 c 에 하나 더 둘 때 그 조장 묶음의 겹침 하한이 늘어나는 양과, 같은 묶음 참가자 수.
#   묶음 k 의 겹침 하한 = max(0, 참가자 수 − (조 수 − 그 묶음 조장이 있는 조 수))
function Get-LeaderFitScore($Model, $Leader, [int]$Course, $KeyCounts, $KeyGroups, [int]$GroupCount) {
    $rise = 0; $overlap = 0
    foreach ($k in (Get-PersonKeys $Leader)) {
        $n = 0
        if ($KeyCounts[$Course].ContainsKey($k)) { $n = [int]$KeyCounts[$Course][$k] }
        if ($n -eq 0) { continue }
        $have = 0
        if ($KeyGroups[$Course].ContainsKey($k)) { $have = [int]$KeyGroups[$Course][$k] }
        $rise += [Math]::Max(0, $n - ($GroupCount - $have - 1)) - [Math]::Max(0, $n - ($GroupCount - $have))
        $overlap += $n
    }
    return , ([long[]]@($rise, $overlap))
}

# 조장 첫 배치: 조가 정해진 조장 → 그 과정 조장 → 과정 칸 없는 조장. 조마다 후보 중에서 그 과정 참가자와 묶음이
# 덜 겹치는 조장(겹침 하한이 덜 늘고, 같은 묶음 참가자가 적은 조장)을 먼저 둡니다. 같으면 조장 순서(이름 값의 서수 순서).
# 남는 조장은 이렇게 고르고 남은 사람입니다. 그 뒤 과정 사이·남는 조장과의 맞바꾸기는 Invoke-LeaderRefinement 가 다듬습니다.
function Set-LeaderPlacement($Model, $Preferred = $null) {
    $placement = New-Object int[] $Model.Leaders.Count
    $hasLeader = @{}
    $keyCounts = Get-CourseKeyCounts $Model
    $keyGroups = New-Object 'object[]' $Model.Courses.Count
    $groupCount = New-Object int[] $Model.Courses.Count
    for ($c = 0; $c -lt $Model.Courses.Count; $c++) { $keyGroups[$c] = @{} }
    foreach ($group in $Model.Groups) { $groupCount[$group.Course]++ }
    for ($l = 0; $l -lt $Model.Leaders.Count; $l++) {
        $leader = $Model.Leaders[$l]
        if ($leader.Fixed -gt 0) {
            $at = Get-GroupIndexByNo $Model $leader.Fixed
            if ($at -ge 0) {
                $placement[$l] = $leader.Fixed
                $fixedCourse = $Model.Groups[$at].Course
                if ($leader.Course -ge 0 -and $leader.Course -ne $fixedCourse) {
                    if ($null -ne $Preferred) { Stop-Group 'leader_change_conflict' @{ rows = @($leader.Row); group = $leader.Fixed } }
                    # 조장 목록의 조 칸과 과정 칸이 서로 맞지 않음(입력 모순). 조 칸대로 두고 직원에게 어느 쪽이 맞는지 묻습니다.
                    $Model.NeedsCheck.Add([ordered]@{ name = $leader.Display; row = $leader.Row; what = '조장 조·과정 확인 필요'
                        reason = ('조장 목록의 조 칸은 {0}조({1} 과정), 과정 칸은 {2}. 조 칸대로 두었음' -f $leader.Fixed, $Model.Courses[$fixedCourse], $Model.Courses[$leader.Course]) })
                }
                if (-not $hasLeader.ContainsKey($leader.Fixed)) {
                    $course = $Model.Groups[$at].Course
                    foreach ($k in (Get-PersonKeys $leader)) { if (-not $keyGroups[$course].ContainsKey($k)) { $keyGroups[$course][$k] = 0 }; $keyGroups[$course][$k]++ }
                }
                $hasLeader[$leader.Fixed] = $true
            }
            else {
                $Model.NeedsCheck.Add([ordered]@{ name = $leader.Display; row = $leader.Row; what = '조장 조 번호 확인 필요'; reason = ('{0}조가 이번 배정에 없음' -f $leader.Fixed) })
                $leader.Fixed = 0
            }
        }
    }
    if ($Preferred) {
        for ($l = 0; $l -lt $Model.Leaders.Count; $l++) {
            if ($placement[$l] -ne 0 -or -not $Preferred.ContainsKey($l)) { continue }
            $no = $Preferred[$l]
            if ($no -le 0 -or $hasLeader.ContainsKey($no)) { continue }
            $at = Get-GroupIndexByNo $Model $no
            if ($at -lt 0 -or -not (Test-LeaderFitsGroup $Model.Leaders[$l] $Model.Groups[$at])) { continue }
            $course = $Model.Groups[$at].Course
            $placement[$l] = $no
            $hasLeader[$no] = $true
            foreach ($k in (Get-PersonKeys $Model.Leaders[$l])) {
                if (-not $keyGroups[$course].ContainsKey($k)) { $keyGroups[$course][$k] = 0 }
                $keyGroups[$course][$k]++
            }
        }
    }
    foreach ($scope in @('course', 'any')) {
        if ($scope -eq 'any') {
            # 과정 칸 없는 조장이 빈 조보다 적으면 조 번호 순서로 채우지 않고, (조장, 빈 조) 짝 가운데 그 조장 묶음의 겹침 하한이
            # 덜 늘고 같은 묶음 참가자가 적은 과정의 짝부터 둡니다(같으면 앞 조, 앞 조장). 그래야 뒤 과정 조가 빈다는 이유로
            # 같은 센터 참가자가 많은 과정에 조장이 놓이지 않습니다.
            $emptyGroups = @($Model.Groups | Where-Object { -not $hasLeader.ContainsKey($_.No) })
            $freeLeft = New-Object System.Collections.Generic.List[int]
            for ($l = 0; $l -lt $Model.Leaders.Count; $l++) { if ($placement[$l] -eq 0 -and $Model.Leaders[$l].Course -lt 0) { $freeLeft.Add($l) } }
            if ($freeLeft.Count -gt 0 -and $freeLeft.Count -lt $emptyGroups.Count) {
                while ($freeLeft.Count -gt 0) {
                    $bestGroup = $null; $bestLeader = -1; $bestScore = $null
                    foreach ($group in $Model.Groups) {
                        if ($hasLeader.ContainsKey($group.No)) { continue }
                        foreach ($l in $freeLeft) {
                            $score = Get-LeaderFitScore $Model $Model.Leaders[$l] $group.Course $keyCounts $keyGroups $groupCount[$group.Course]
                            if ($bestLeader -lt 0 -or (Compare-Vector $score $bestScore) -lt 0) { $bestGroup = $group; $bestLeader = $l; $bestScore = $score }
                        }
                    }
                    if ($bestLeader -lt 0) { break }
                    $placement[$bestLeader] = $bestGroup.No
                    $hasLeader[$bestGroup.No] = $true
                    $null = $freeLeft.Remove($bestLeader)
                    foreach ($k in (Get-PersonKeys $Model.Leaders[$bestLeader])) {
                        if (-not $keyGroups[$bestGroup.Course].ContainsKey($k)) { $keyGroups[$bestGroup.Course][$k] = 0 }
                        $keyGroups[$bestGroup.Course][$k]++
                    }
                }
                continue
            }
        }
        foreach ($group in $Model.Groups) {
            if ($hasLeader.ContainsKey($group.No)) { continue }
            $best = -1; $bestScore = $null
            for ($l = 0; $l -lt $Model.Leaders.Count; $l++) {
                if ($placement[$l] -ne 0) { continue }
                $leader = $Model.Leaders[$l]
                if ($scope -eq 'course' -and $leader.Course -ne $group.Course) { continue }
                if ($scope -eq 'any' -and $leader.Course -ge 0) { continue }
                $score = Get-LeaderFitScore $Model $leader $group.Course $keyCounts $keyGroups $groupCount[$group.Course]
                if ($best -lt 0 -or (Compare-Vector $score $bestScore) -lt 0) { $best = $l; $bestScore = $score }
            }
            if ($best -lt 0) { continue }
            $placement[$best] = $group.No
            $hasLeader[$group.No] = $true
            foreach ($k in (Get-PersonKeys $Model.Leaders[$best])) {
                if (-not $keyGroups[$group.Course].ContainsKey($k)) { $keyGroups[$group.Course][$k] = 0 }
                $keyGroups[$group.Course][$k]++
            }
        }
    }
    $Model.LeaderGroup = $placement
}

# $FromCurrent 이면 처음 놓기를 건너뛰고 지금 배정($Model.Assign)에서 다듬기만 합니다(조장 맞바꾸기를 따져 볼 때).
# $Budget 은 세 사람 돌리기 시도 횟수 상한입니다(-1 이면 기본값).
function Invoke-CourseAssignment($Model, [int]$CourseIdx, [bool]$FromCurrent = $false, [int]$Budget = -1) {
    $memberList = New-Object System.Collections.Generic.List[int]
    for ($p = 0; $p -lt $Model.People.Count; $p++) { if ($Model.People[$p].Course -eq $CourseIdx) { $memberList.Add($p) } }
    $n = $memberList.Count
    $placed = New-Object int[] $n
    for ($i = 0; $i -lt $n; $i++) { $placed[$i] = -1 }
    if ($FromCurrent) {
        $localOf = @{}
        $at = 0
        foreach ($group in $Model.Groups) { if ($group.Course -eq $CourseIdx) { $localOf[[int]$group.No] = $at; $at++ } }
        for ($i = 0; $i -lt $n; $i++) {
            $no = $Model.Assign[$memberList[$i]]
            if (-not $localOf.ContainsKey($no)) { return }
            $placed[$i] = $localOf[$no]
        }
    }
    $S = New-CourseState $Model $CourseIdx $memberList.ToArray() $placed
    $GN = $S.G
    if ($GN -eq 0 -or $n -eq 0) { return }
    $cnt = $S.cnt; $lead = $S.lead; $size = $S.size; $men = $S.men; $knG = $S.knG; $young = $S.young; $knA = $S.knA
    $pk = $S.pk; $pg = $S.pg; $pgen = $S.pgen; $page = $S.page; $stG = $S.stG; $dvG = $S.dvG; $stA = $S.stA; $dvA = $S.dvA
    $cap = New-Object int[] $GN
    for ($g = 0; $g -lt $GN; $g++) { $cap[$g] = $Model.Groups[$S.groupIdx[$g]].Cap }
    $sig = New-Object string[] $n
    for ($i = 0; $i -lt $n; $i++) { $sig[$i] = '{0}|{1}|{2}' -f $pgen[$i], $page[$i], (($pk[$i] | ForEach-Object { [string]$_ }) -join ',') }
    # 처음 놓기: 큰 묶음의 사람부터, 같은 크기면 사람의 값 순서
    $cluster = @{}
    for ($i = 0; $i -lt $n; $i++) { foreach ($k in $pk[$i]) { if (-not $cluster.ContainsKey($k)) { $cluster[$k] = 0 }; $cluster[$k]++ } }
    $orderKeys = New-Object string[] $n
    $order = New-Object int[] $n
    for ($i = 0; $i -lt $n; $i++) {
        $biggest = 0
        foreach ($k in $pk[$i]) { if ($cluster[$k] -gt $biggest) { $biggest = $cluster[$k] } }
        $orderKeys[$i] = '{0:D5}|{1:D6}' -f (99999 - $biggest), $i
        $order[$i] = $i
    }
    [Array]::Sort([Array]$orderKeys, [Array]$order, [Collections.IComparer][StringComparer]::Ordinal)
    if ($FromCurrent) { $order = @() }
    foreach ($i in $order) {
        $best = -1; $b1 = 0; $b2 = 0; $b3 = 0; $b4 = 0; $b5 = 0
        for ($g = 0; $g -lt $GN; $g++) {
            if ($size[$g] -ge $cap[$g]) { continue }
            $t1 = 0; $t2 = 0
            foreach ($k in $pk[$i]) {
                $x = $cnt[$g][$k]; $l = $lead[$g][$k]
                if ($l -gt 0 -or $x -ge 1) { $t1++ }
                $t2 += 2 * $x + 1 + 2 * $l
            }
            $t3 = 0
            if ($pgen[$i] -eq 0) { $t3 = [Math]::Floor(1000.0 * $men[$g] / $cap[$g]) }
            elseif ($pgen[$i] -eq 1) { $t3 = [Math]::Floor(1000.0 * ($knG[$g] - $men[$g]) / $cap[$g]) }
            $t4 = 0
            if ($page[$i] -eq 0) { $t4 = [Math]::Floor(1000.0 * $young[$g] / $cap[$g]) }
            elseif ($page[$i] -eq 1) { $t4 = [Math]::Floor(1000.0 * ($knA[$g] - $young[$g]) / $cap[$g]) }
            $t5 = [Math]::Floor(1000.0 * $size[$g] / $cap[$g])
            if ($best -lt 0 -or $t1 -lt $b1 -or ($t1 -eq $b1 -and ($t2 -lt $b2 -or ($t2 -eq $b2 -and ($t3 -lt $b3 -or ($t3 -eq $b3 -and ($t4 -lt $b4 -or ($t4 -eq $b4 -and $t5 -lt $b5)))))))) {
                $best = $g; $b1 = $t1; $b2 = $t2; $b3 = $t3; $b4 = $t4; $b5 = $t5
            }
        }
        $pg[$i] = $best
        $size[$best]++
        foreach ($k in $pk[$i]) { $cnt[$best][$k]++ }
        if ($pgen[$i] -lt 2) { $knG[$best]++; if ($pgen[$i] -eq 0) { $men[$best]++ } }
        if ($page[$i] -lt 2) { $knA[$best]++; if ($page[$i] -eq 0) { $young[$best]++ } }
    }
    # 다듬기: (겹침, 몰림, 남녀 어긋난 조 수, 남녀 치우침, 연령 어긋난 조 수, 연령 치우침)을 앞에서부터 줄이는 맞바꾸기·옮기기만 합니다.
    # 검사 함수(Test-GroupCriteria)와 같은 양입니다. 횟수에 상한이 있어 기계와 관계없이 같은 결과가 나옵니다.
    $cycleLeft = $script:CycleBudget
    if ($Budget -ge 0) { $cycleLeft = $Budget }
    $improved = $true
    $pass = 0
    while ($improved -and $pass -lt 60) {
        $improved = $false
        $pass++
        for ($i = 0; $i -lt $n; $i++) {
            for ($j = $i + 1; $j -lt $n; $j++) {
                $A = $pg[$i]; $B = $pg[$j]
                if ($A -eq $B -or $sig[$i] -ceq $sig[$j]) { continue }
                $ki = $pk[$i]; $kj = $pk[$j]
                $dC = 0; $dQ = 0
                foreach ($k in $ki) {
                    if ($kj -contains $k) { continue }
                    $x = $cnt[$A][$k]; $l = $lead[$A][$k]
                    if ($l -gt 0 -or $x -ge 2) { $dC-- }
                    $dQ -= 2 * $x - 1 + 2 * $l
                    $x = $cnt[$B][$k]; $l = $lead[$B][$k]
                    if ($l -gt 0 -or $x -ge 1) { $dC++ }
                    $dQ += 2 * $x + 1 + 2 * $l
                }
                foreach ($k in $kj) {
                    if ($ki -contains $k) { continue }
                    $x = $cnt[$B][$k]; $l = $lead[$B][$k]
                    if ($l -gt 0 -or $x -ge 2) { $dC-- }
                    $dQ -= 2 * $x - 1 + 2 * $l
                    $x = $cnt[$A][$k]; $l = $lead[$A][$k]
                    if ($l -gt 0 -or $x -ge 1) { $dC++ }
                    $dQ += 2 * $x + 1 + 2 * $l
                }
                if ($dC -gt 0 -or ($dC -eq 0 -and $dQ -gt 0)) { continue }
                [long]$dG1 = 0; [long]$dGd = 0; [long]$dA1 = 0; [long]$dAd = 0
                if ($pgen[$i] -ne $pgen[$j]) {
                    $mA = $men[$A]; $nA = $knG[$A]; $mB = $men[$B]; $nB = $knG[$B]
                    $before1 = [int]($stG[$nA][$mA] -eq 1) + [int]($stG[$nB][$mB] -eq 1); $beforeD = $dvG[$nA][$mA] + $dvG[$nB][$mB]
                    if ($pgen[$i] -lt 2) { $nA--; $nB++; if ($pgen[$i] -eq 0) { $mA--; $mB++ } }
                    if ($pgen[$j] -lt 2) { $nB--; $nA++; if ($pgen[$j] -eq 0) { $mB--; $mA++ } }
                    $dG1 = [int]($stG[$nA][$mA] -eq 1) + [int]($stG[$nB][$mB] -eq 1) - $before1
                    $dGd = $dvG[$nA][$mA] + $dvG[$nB][$mB] - $beforeD
                }
                if ($dC -eq 0 -and $dQ -eq 0 -and ($dG1 -gt 0 -or ($dG1 -eq 0 -and $dGd -gt 0))) { continue }
                if ($page[$i] -ne $page[$j]) {
                    $yA = $young[$A]; $nA = $knA[$A]; $yB = $young[$B]; $nB = $knA[$B]
                    $before1 = [int]($stA[$nA][$yA] -eq 1) + [int]($stA[$nB][$yB] -eq 1); $beforeD = $dvA[$nA][$yA] + $dvA[$nB][$yB]
                    if ($page[$i] -lt 2) { $nA--; $nB++; if ($page[$i] -eq 0) { $yA--; $yB++ } }
                    if ($page[$j] -lt 2) { $nB--; $nA++; if ($page[$j] -eq 0) { $yB--; $yA++ } }
                    $dA1 = [int]($stA[$nA][$yA] -eq 1) + [int]($stA[$nB][$yB] -eq 1) - $before1
                    $dAd = $dvA[$nA][$yA] + $dvA[$nB][$yB] - $beforeD
                }
                $better = ($dC -lt 0 -or ($dC -eq 0 -and ($dQ -lt 0 -or ($dQ -eq 0 -and ($dG1 -lt 0 -or ($dG1 -eq 0 -and ($dGd -lt 0 -or ($dGd -eq 0 -and ($dA1 -lt 0 -or ($dA1 -eq 0 -and $dAd -lt 0))))))))))
                if ($better) {
                    Move-StatePerson $S $i $B
                    Move-StatePerson $S $j $A
                    $improved = $true
                }
            }
        }
        # 옮기기: 한 명 많은 조에서 한 명 적은 조로(과정 안 조 인원 차는 그대로 1 이하)
        for ($i = 0; $i -lt $n; $i++) {
            $A = $pg[$i]
            for ($B = 0; $B -lt $GN; $B++) {
                if ($B -eq $A -or $size[$A] -ne $size[$B] + 1) { continue }
                $before = Get-PartVector $S ([int[]]@($A, $B)) $pk[$i]
                Move-StatePerson $S $i $B
                $after = Get-PartVector $S ([int[]]@($A, $B)) $pk[$i]
                if ((Compare-Vector $after $before) -lt 0) { $improved = $true; $A = $B; continue }
                Move-StatePerson $S $i $A
            }
        }
        # 조장 맞바꾸기(같은 과정 안, 조가 정해지지 않은 조장끼리)
        for ($t = 0; $t -lt $S.leaderAt.Count; $t++) {
            $leaderA = $S.leaderAt[$t]
            if ($Model.Leaders[$leaderA].Fixed -gt 0) { continue }
            for ($u = $t + 1; $u -lt $S.leaderAt.Count; $u++) {
                $leaderB = $S.leaderAt[$u]
                $A = $S.leaderLocal[$t]; $B = $S.leaderLocal[$u]
                if ($A -eq $B -or $Model.Leaders[$leaderB].Fixed -gt 0) { continue }
                $keys = New-Object System.Collections.Generic.List[int]
                foreach ($k in $S.leaderKeys[$t]) { if (-not $keys.Contains($k)) { $keys.Add($k) } }
                foreach ($k in $S.leaderKeys[$u]) { if (-not $keys.Contains($k)) { $keys.Add($k) } }
                if ($keys.Count -eq 0) { continue }
                $before = Get-PartVector $S ([int[]]@($A, $B)) $keys.ToArray()
                foreach ($k in $S.leaderKeys[$t]) { $lead[$A][$k]--; $lead[$B][$k]++ }
                foreach ($k in $S.leaderKeys[$u]) { $lead[$B][$k]--; $lead[$A][$k]++ }
                $after = Get-PartVector $S ([int[]]@($A, $B)) $keys.ToArray()
                if ((Compare-Vector $after $before) -lt 0) {
                    $S.leaderLocal[$t] = $B; $S.leaderLocal[$u] = $A
                    $Model.LeaderGroup[$leaderA] = $Model.Groups[$S.groupIdx[$B]].No
                    $Model.LeaderGroup[$leaderB] = $Model.Groups[$S.groupIdx[$A]].No
                    $improved = $true
                }
                else {
                    foreach ($k in $S.leaderKeys[$u]) { $lead[$A][$k]--; $lead[$B][$k]++ }
                    foreach ($k in $S.leaderKeys[$t]) { $lead[$B][$k]--; $lead[$A][$k]++ }
                }
            }
        }
        if (-not $improved -and $GN -ge 3 -and $cycleLeft -gt 0) {
            # 둘씩 바꿔서는 더 나아지지 않을 때: 세 조를 도는 이동(가→나, 나→다, 다→가)을 봅니다.
            # 아직 최소가 아닌 묶음이 있거나 남녀·연령이 비율 밖인 조끼리만 찾고, 전체 시도 횟수에 상한을 둡니다.
            $measure = Get-CourseMeasure $S
            $unsettled = New-Object bool[] $S.K
            for ($k = 0; $k -lt $S.K; $k++) { $unsettled[$k] = ($measure.keyC[$k] -gt $measure.minC[$k] -or ($measure.keyC[$k] -eq $measure.minC[$k] -and $measure.keyQ[$k] -gt $measure.minQ[$k])) }
            $bad = New-Object System.Collections.Generic.List[int]
            for ($g = 0; $g -lt $GN; $g++) {
                $isBad = ($measure.genderState[$g] -eq 1 -or $measure.ageState[$g] -eq 1)
                if (-not $isBad) {
                    for ($k = 0; $k -lt $S.K; $k++) { if ($unsettled[$k] -and ($cnt[$g][$k] + $lead[$g][$k]) -ge 2) { $isBad = $true; break } }
                }
                if ($isBad) { $bad.Add($g) }
            }
            $byGroup = New-Object 'object[]' $GN
            for ($g = 0; $g -lt $GN; $g++) { $byGroup[$g] = New-Object System.Collections.Generic.List[int] }
            for ($i = 0; $i -lt $n; $i++) { $byGroup[$pg[$i]].Add($i) }
            foreach ($groupA in $bad) {
                if ($improved -or $cycleLeft -le 0) { break }
                foreach ($groupB in $bad) {
                    if ($improved -or $cycleLeft -le 0) { break }
                    if ($groupB -eq $groupA) { continue }
                    foreach ($i in $byGroup[$groupA].ToArray()) {
                        if ($improved -or $cycleLeft -le 0) { break }
                        foreach ($j in $byGroup[$groupB].ToArray()) {
                            if ($improved -or $cycleLeft -le 0) { break }
                            if ($sig[$i] -ceq $sig[$j]) { continue }
                            for ($k = 0; $k -lt $n; $k++) {
                                $groupC = $pg[$k]
                                if ($groupC -eq $groupA -or $groupC -eq $groupB) { continue }
                                $cycleLeft--
                                if ($cycleLeft -lt 0) { break }
                                $keys = New-Object System.Collections.Generic.List[int]
                                foreach ($one in @($pk[$i], $pk[$j], $pk[$k])) { foreach ($key in $one) { if (-not $keys.Contains($key)) { $keys.Add($key) } } }
                                $groups3 = [int[]]@($groupA, $groupB, $groupC)
                                $before = Get-PartVector $S $groups3 $keys.ToArray()
                                Move-StatePerson $S $i $groupB; Move-StatePerson $S $j $groupC; Move-StatePerson $S $k $groupA
                                $after = Get-PartVector $S $groups3 $keys.ToArray()
                                if ((Compare-Vector $after $before) -lt 0) { $improved = $true; break }
                                Move-StatePerson $S $k $groupC; Move-StatePerson $S $j $groupB; Move-StatePerson $S $i $groupA
                            }
                        }
                    }
                }
            }
        }
    }
    # 작은 과정(가능한 배정 수가 $script:ExhaustLimit 이하)은 모두 따져 가장 나은 배정으로 바꿉니다(같은 값이면 지금 것 그대로).
    $null = Invoke-ExhaustiveSearch $Model $S
    for ($i = 0; $i -lt $n; $i++) { $Model.Assign[$memberList[$i]] = $Model.Groups[$S.groupIdx[$pg[$i]]].No }
    # 옮기기로 한 명 많은 조가 바뀌었을 수 있어 정원을 실제 인원으로 맞춥니다(과정 안 인원 차는 1 이하 그대로).
    for ($g = 0; $g -lt $GN; $g++) { $Model.Groups[$S.groupIdx[$g]].Cap = $size[$g] }
}

function Invoke-Assignment($Model) {
    $Model.Assign = New-Object int[] $Model.People.Count
    Set-LeaderPlacement $Model
    for ($c = 0; $c -lt $Model.Courses.Count; $c++) { Invoke-CourseAssignment $Model $c }
    Invoke-LeaderRefinement $Model
}

# ---------- 조장 맞바꾸기: 과정 사이와 남는 조장 ----------
#
# 조장 목록에 과정 칸이 없는 조장(어느 과정에나 둘 수 있음)과 남는 조장(조보다 많은 조장)이 있으면 어느 조장을 어느 과정에
# 둘지도 목표에 영향을 줍니다. 두 가지 맞바꾸기를 봅니다.
#   swap : 과정이 다른 두 조장(둘 다 조가 정해지지 않았고 상대 과정에 둘 수 있음)을 맞바꿈
#   spare: 놓인 조장(조가 정해지지 않음)을 그 과정에 둘 수 있는 남는 조장과 맞바꿈
#   shift: 놓인 조장(조가 정해지지 않음)을 다른 과정의 조장 없는 조로 옮김(조장이 조보다 적을 때)
# 맞바꾼 뒤 영향받는 과정의 참가자를 다시 다듬고(작은 과정은 전수, 큰 과정은 지역 탐색) 그 과정들의 목표 합이 앞에서부터
# 줄 때만 받아들입니다. 다시 다듬기는 비싸므로 값싼 어림(묶음 하한의 변화, 지금 자리에서의 변화)이 줄어드는 후보를 먼저,
# 어림이 나빠지지 않는 후보(남녀·연령만 나아질 수 있음)를 그다음에 정해진 순서로 따져 보고, 따져 보는 수에 상한을 둡니다
# (같은 입력이면 같은 결과).

$script:LeaderEvalLimit = 40
# 어림이 나빠지지 않을 뿐인 후보(남녀·연령만 나아질 수 있음)를 다듬기에서 따져 보는 수의 상한
$script:LeaderLooseLimit = 8
$script:LeaderWitnessLimit = 12
$script:LeaderCycleBudget = 300
# 세 조장 돌리기: 실제 평가, 어림 짝, 세 자리 조합의 상한(다듬기 한 번 전체에서)
$script:LeaderCycleEvalLimit = 12
$script:LeaderCycleHintLimit = 1500
$script:LeaderCycleTripleLimit = 6000

function Get-CourseOfNo($Model) {
    $map = @{}
    foreach ($group in $Model.Groups) { $map[[int]$group.No] = [int]$group.Course }
    return $map
}

# 조장 맞바꾸기를 따질 수 있는 상태인지: 모든 참가자가 자기 과정의 조에 있어야 합니다(직원이 과정을 섞었으면 따지지 않음).
function Test-LeaderMovesUsable($Model) {
    $courseOf = Get-CourseOfNo $Model
    for ($p = 0; $p -lt $Model.People.Count; $p++) {
        $no = $Model.Assign[$p]
        if (-not $courseOf.ContainsKey($no) -or $courseOf[$no] -ne $Model.People[$p].Course) { return $false }
    }
    return $true
}

function Get-ModelCourseState($Model, [int]$Course) {
    $local = @{}
    $at = 0
    foreach ($group in $Model.Groups) { if ($group.Course -eq $Course) { $local[[int]$group.No] = $at; $at++ } }
    $members = New-Object System.Collections.Generic.List[int]
    $placed = New-Object System.Collections.Generic.List[int]
    for ($p = 0; $p -lt $Model.People.Count; $p++) {
        $no = $Model.Assign[$p]
        if ($local.ContainsKey($no)) { $members.Add($p); $placed.Add($local[$no]) }
    }
    return (New-CourseState $Model $Course $members.ToArray() $placed.ToArray())
}

function Get-StateVector($S) {
    if ($S.G -eq 0) { return , (New-Object long[] 6) }
    return (Get-PartVector $S ([int[]](0..($S.G - 1))) ([int[]](0..($S.K - 1))))
}

# 묶음(전체 번호) → (겹침, 몰림)
function Get-KeyTable($S) {
    $table = @{}
    $measure = Get-CourseMeasure $S
    for ($k = 0; $k -lt $S.keyGlobal.Count; $k++) { $table[[int]$S.keyGlobal[$k]] = [long[]]@($measure.keyC[$k], $measure.keyQ[$k]) }
    return $table
}

function Get-KeyText($Holder) {
    $keys = [int[]](Get-PersonKeys $Holder)
    [Array]::Sort($keys)
    return (($keys | ForEach-Object { [string]$_ }) -join ',')
}

# 가능한 맞바꾸기 목록(정해진 순서). $Course 가 0 이상이면 그 과정이 닿는 것만.
function Get-LeaderMoves($Model, [int]$Course = -1) {
    $moves = New-Object System.Collections.Generic.List[object]
    $courseOf = Get-CourseOfNo $Model
    $count = $Model.Leaders.Count
    $keyTexts = New-Object string[] $count
    for ($l = 0; $l -lt $count; $l++) { $keyTexts[$l] = Get-KeyText $Model.Leaders[$l] }
    $hasLeader = @{}
    for ($l = 0; $l -lt $count; $l++) { if ($Model.LeaderGroup[$l] -gt 0) { $hasLeader[[int]$Model.LeaderGroup[$l]] = $true } }
    for ($a = 0; $a -lt $count; $a++) {
        $la = $Model.Leaders[$a]
        $noA = $Model.LeaderGroup[$a]
        if ($la.Fixed -gt 0 -or $noA -le 0 -or -not $courseOf.ContainsKey($noA)) { continue }
        $ca = $courseOf[$noA]
        $keysA = $keyTexts[$a]
        for ($b = 0; $b -lt $count; $b++) {
            if ($b -eq $a) { continue }
            $lb = $Model.Leaders[$b]
            if ($lb.Fixed -gt 0) { continue }
            $noB = $Model.LeaderGroup[$b]
            if ($keyTexts[$b] -ceq $keysA) { continue }
            if ($noB -gt 0) {
                if ($b -lt $a -or -not $courseOf.ContainsKey($noB)) { continue }
                $cb = $courseOf[$noB]
                if ($cb -eq $ca) { continue }
                if (($la.Course -ge 0 -and $la.Course -ne $cb) -or ($lb.Course -ge 0 -and $lb.Course -ne $ca)) { continue }
                if ($Course -ge 0 -and $ca -ne $Course -and $cb -ne $Course) { continue }
                $moves.Add(@{ kind = 'swap'; a = $a; b = $b; groupA = $noA; groupB = $noB; courses = [int[]]@([Math]::Min($ca, $cb), [Math]::Max($ca, $cb)) })
            }
            else {
                if ($lb.Course -ge 0 -and $lb.Course -ne $ca) { continue }
                if ($Course -ge 0 -and $ca -ne $Course) { continue }
                $moves.Add(@{ kind = 'spare'; a = $a; b = $b; groupA = $noA; groupB = 0; courses = [int[]]@($ca) })
            }
        }
        # shift: 놓인 조장을 다른 과정의 조장 없는 조로 옮김(조장이 조보다 적을 때 어느 과정 조를 비울지)
        foreach ($group in $Model.Groups) {
            $no = [int]$group.No
            if ($hasLeader.ContainsKey($no)) { continue }
            $cb = [int]$group.Course
            if ($cb -eq $ca -or ($la.Course -ge 0 -and $la.Course -ne $cb)) { continue }
            if ($Course -ge 0 -and $ca -ne $Course -and $cb -ne $Course) { continue }
            $moves.Add(@{ kind = 'shift'; a = $a; b = -1; groupA = $noA; groupB = $no; courses = [int[]]@([Math]::Min($ca, $cb), [Math]::Max($ca, $cb)) })
        }
    }
    return , $moves
}

# 맞바꾸기를 하면 과정 하나에서 (묶음 하한 합, 지금 자리에서의 값)이 어떻게 바뀌는지 어림합니다. $S 의 lead 는 돌려놓습니다.
# 다섯째 값은 이 과정 참가자가 있는 묶음을 건드리는지(1)입니다(건드리지 않으면 맞바꿔도 목표가 그대로).
function Get-LeaderHintPart($S, [int]$GroupNo, [int[]]$OutKeys, [int[]]$InKeys, $Cache) {
    $result = New-Object long[] 5
    if (-not $S.localOf.ContainsKey($GroupNo)) { return , $result }
    $g = $S.localOf[$GroupNo]
    if (-not $S.ContainsKey('keyIndex')) {
        $index = @{}
        for ($k = 0; $k -lt $S.keyGlobal.Count; $k++) { $index[[int]$S.keyGlobal[$k]] = $k }
        $members = New-Object int[] $S.K
        $total = 0
        for ($h = 0; $h -lt $S.G; $h++) { $total += $S.size[$h]; for ($k = 0; $k -lt $S.K; $k++) { $members[$k] += $S.cnt[$h][$k] } }
        $S['keyIndex'] = $index; $S['keyMembers'] = $members; $S['sizeTotal'] = $total; $S['hintDeltas'] = @{}
    }
    $index = $S.keyIndex
    foreach ($pass in @(-1, 1)) {
        $keys = $OutKeys; $other = $InKeys
        if ($pass -gt 0) { $keys = $InKeys; $other = $OutKeys }
        foreach ($key in $keys) {
            if (-not $index.ContainsKey($key)) { continue }
            $k = [int]$index[$key]
            $members = $S.keyMembers[$k]
            if ($members -eq 0) { continue }
            $result[4] = 1
            # 들어오는 조장과 나가는 조장에 공통인 묶음은 값이 그대로입니다.
            if ($other -contains $key) { continue }
            $l = $S.lead[$g][$k]
            $x = $S.cnt[$g][$k]
            if ($x -gt 0 -and ($l -gt 0) -ne ($l + $pass -gt 0)) { $result[2] += $pass }
            $result[3] += 2L * $x * $pass
            # 정렬한 조장 수의 모음에만 하한이 달려 있으므로 같은 묶음에서 조장 수가 같은 조끼리는 변화량을 공유합니다.
            $deltaKey = '{0}|{1}|{2}' -f $k, $l, $pass
            if (-not $S.hintDeltas.ContainsKey($deltaKey)) {
                $delta = [long[]]@(0, 0)
                foreach ($change in @(0, $pass)) {
                    $sorted = New-Object int[] $S.G
                    for ($h = 0; $h -lt $S.G; $h++) { $sorted[$h] = $S.lead[$h][$k] }
                    $sorted[$g] += $change
                    [Array]::Sort($sorted)
                    $cacheKey = '{0}|{1}|{2}' -f $members, $S.sizeTotal, ([string]::Join(',', $sorted))
                    if (-not $Cache.ContainsKey($cacheKey)) { $Cache[$cacheKey] = Get-OverlapMinimum $members $sorted $S.sizeTotal }
                    $min = $Cache[$cacheKey]
                    if ($change -eq 0) { $delta[0] -= $min[0]; $delta[1] -= $min[1] }
                    else { $delta[0] += $min[0]; $delta[1] += $min[1] }
                }
                $S.hintDeltas[$deltaKey] = $delta
            }
            $delta = $S.hintDeltas[$deltaKey]
            $result[0] += $delta[0]; $result[1] += $delta[1]
        }
    }
    return , $result
}

# 어림이 줄어드는(하한 합 또는 지금 자리 값이 앞에서부터 작아지는) 후보를 어림이 좋은 차례로, 그다음 어림이 나빠지지 않고
# 참가자가 있는 묶음을 건드리는 후보(조장이 바뀌면 참가자를 다시 나눌 수 있어 남녀·연령만 나아질 수 있음)를 돌려줍니다.
function Get-ScreenedLeaderMoves($Model, [int]$Course = -1) {
    $list = New-Object System.Collections.Generic.List[object]
    if ($Model.Leaders.Count -lt 1 -or -not (Test-LeaderMovesUsable $Model)) { return , $list }
    $moves = Get-LeaderMoves $Model $Course
    if ($moves.Count -eq 0) { return , $list }
    $states = @{}
    $keys = New-Object System.Collections.Generic.List[string]
    $items = New-Object System.Collections.Generic.List[object]
    $order = 0
    $courseOf = Get-CourseOfNo $Model
    $minCache = @{}
    $unbalanced = @{}
    $leaderKeys = New-Object 'object[]' $Model.Leaders.Count
    for ($l = 0; $l -lt $Model.Leaders.Count; $l++) { $leaderKeys[$l] = [int[]](Get-PersonKeys $Model.Leaders[$l]) }
    $partsByGroup = @{}
    $none = New-Object int[] 0
    foreach ($move in $moves) {
        $hint = [long[]]@(0, 0, 0, 0, 0)
        # 한 조에 들어갈 조장이 같으면 나가는 조장도 같아 어림을 다시 셀 필요가 없습니다.
        $incoming = $move.b
        if ($move.kind -eq 'shift') { $incoming = -1 }
        $fromKeys = $leaderKeys[$move.a]
        $toKeys = $none
        if ($incoming -ge 0) { $toKeys = $leaderKeys[$incoming] }
        $legs = @(, @($move.groupA, $incoming, $fromKeys, $toKeys))
        if ($move.kind -ne 'spare') { $legs += , @($move.groupB, $move.a, $toKeys, $fromKeys) }
        foreach ($leg in $legs) {
            $no = [int]$leg[0]
            $who = [int]$leg[1]
            if (-not $partsByGroup.ContainsKey($no)) { $partsByGroup[$no] = @{} }
            $parts = $partsByGroup[$no]
            if (-not $parts.ContainsKey($who)) {
                $c = $courseOf[$no]
                if (-not $states.ContainsKey($c)) { $states[$c] = Get-ModelCourseState $Model $c }
                $parts[$who] = Get-LeaderHintPart $states[$c] $no $leg[2] $leg[3] $minCache
            }
            $part = $parts[$who]
            for ($i = 0; $i -lt 5; $i++) { $hint[$i] += $part[$i] }
        }
        $boundBetter = ($hint[0] -lt 0 -or ($hint[0] -eq 0 -and $hint[1] -lt 0))
        $directBetter = ($hint[2] -lt 0 -or ($hint[2] -eq 0 -and $hint[3] -lt 0))
        $boundSame = ($hint[0] -lt 0 -or ($hint[0] -eq 0 -and $hint[1] -le 0))
        $directSame = ($hint[2] -lt 0 -or ($hint[2] -eq 0 -and $hint[3] -le 0))
        $tier = 1
        if ($boundBetter -or $directBetter) { $tier = 0 }
        elseif (-not ($boundSame -and $directSame -and $hint[4] -gt 0)) { $order++; continue }
        else {
            # 남녀·연령이 과정 비율 몫 밖인 조가 있는 과정에 닿을 때만(그래야 조장을 바꾼 뒤 참가자를 다시 나눠 나아질 여지가 있음)
            $loose = $false
            foreach ($c in $move.courses) {
                if (-not $unbalanced.ContainsKey($c)) {
                    if (-not $states.ContainsKey($c)) { $states[$c] = Get-ModelCourseState $Model $c }
                    $measure = Get-CourseMeasure $states[$c]
                    $unbalanced[$c] = (($measure.g1 + $measure.a1) -gt 0)
                }
                if ($unbalanced[$c]) { $loose = $true }
            }
            if (-not $loose) { $order++; continue }
        }
        $move['tier'] = $tier
        $keys.Add(('{5}|{0:D9}|{1:D12}|{2:D9}|{3:D12}|{4:D6}' -f (500000000 + $hint[0]), (500000000000 + $hint[1]), (500000000 + $hint[2]), (500000000000 + $hint[3]), $order, $tier))
        $items.Add($move)
        $order++
    }
    $keyArray = $keys.ToArray()
    $itemArray = $items.ToArray()
    [Array]::Sort([Array]$keyArray, [Array]$itemArray, [Collections.IComparer][StringComparer]::Ordinal)
    foreach ($item in $itemArray) { $list.Add($item) }
    return , $list
}

# 맞바꾸기 하나를 실제로 해 보고 영향받는 과정의 참가자를 다시 다듬어 목표 합을 비교합니다.
# $Keep 이고 나아졌으면 그대로 두고, 아니면 배정·조장 자리·조 정원을 모두 돌려놓습니다.
function Invoke-LeaderMove($Model, $Move, [bool]$Keep, [int]$WatchCourse = -1) {
    $before = New-Object long[] 6
    $keyBefore = $null
    foreach ($c in $Move.courses) {
        $S = Get-ModelCourseState $Model $c
        $v = Get-StateVector $S
        for ($i = 0; $i -lt 6; $i++) { $before[$i] += $v[$i] }
        if ($c -eq $WatchCourse) { $keyBefore = Get-KeyTable $S }
    }
    $savedAssign = [int[]]$Model.Assign.Clone()
    $savedLeaders = [int[]]$Model.LeaderGroup.Clone()
    $savedCaps = @($Model.Groups | ForEach-Object { [int]$_.Cap })
    if ($Move.kind -eq 'swap') {
        $Model.LeaderGroup[$Move.a] = $savedLeaders[$Move.b]
        $Model.LeaderGroup[$Move.b] = $savedLeaders[$Move.a]
    }
    elseif ($Move.kind -eq 'shift') {
        $Model.LeaderGroup[$Move.a] = $Move.groupB
    }
    elseif ($Move.kind -eq 'cycle') {
        foreach ($leg in $Move.legs) { $Model.LeaderGroup[[int]$leg[0]] = [int]$leg[1] }
    }
    else {
        $Model.LeaderGroup[$Move.b] = $savedLeaders[$Move.a]
        $Model.LeaderGroup[$Move.a] = 0
    }
    foreach ($c in $Move.courses) { Invoke-CourseAssignment $Model $c $true $script:LeaderCycleBudget }
    $after = New-Object long[] 6
    $keyAfter = $null
    $finalLeaders = [int[]]$Model.LeaderGroup.Clone()
    foreach ($c in $Move.courses) {
        $S = Get-ModelCourseState $Model $c
        $v = Get-StateVector $S
        for ($i = 0; $i -lt 6; $i++) { $after[$i] += $v[$i] }
        if ($c -eq $WatchCourse) { $keyAfter = Get-KeyTable $S }
    }
    $better = ((Compare-Vector $after $before) -lt 0)
    $assignment = $null
    if ($better -and $WatchCourse -ge 0) { $assignment = $Model.Assign }
    if (-not ($Keep -and $better)) {
        $Model.Assign = $savedAssign
        $Model.LeaderGroup = $savedLeaders
        for ($g = 0; $g -lt $Model.Groups.Count; $g++) { $Model.Groups[$g].Cap = $savedCaps[$g] }
    }
    return @{ better = $better; before = $before; after = $after; keyBefore = $keyBefore; keyAfter = $keyAfter; leaders = $finalLeaders; assignment = $assignment }
}

function Invoke-LeaderRefinement($Model) {
    $Model.LeaderEvals = 0
    $Model.LeaderCycleEvals = 0
    $Model.LeaderCycleHints = 0
    $Model.LeaderCycleTriples = 0
    $Model.LeaderCapped = $false
    if ($Model.Leaders.Count -lt 1) { return }
    $loose = 0
    while ($true) {
        $moves = Get-ScreenedLeaderMoves $Model -1
        $accepted = $false
        foreach ($move in $moves) {
            if ($Model.LeaderEvals -ge $script:LeaderEvalLimit) { $Model.LeaderCapped = $true; return }
            if ($move.tier -eq 1) {
                if ($loose -ge $script:LeaderLooseLimit) { $Model.LeaderCapped = $true; continue }
                $loose++
            }
            $Model.LeaderEvals++
            $result = Invoke-LeaderMove $Model $move $true
            if ($result.better) { $accepted = $true; break }
        }
        if ($accepted) { continue }
        # 두 조장 맞바꾸기·옮기기로 더 나아지지 않으면 세 조장 돌리기를 따집니다(정해진 횟수까지).
        if ($Model.LeaderCycleEvals -ge $script:LeaderCycleEvalLimit) { $Model.LeaderCapped = $true; return }
        foreach ($move in (Get-LeaderCycleMoves $Model)) {
            if ($Model.LeaderCycleEvals -ge $script:LeaderCycleEvalLimit) { $Model.LeaderCapped = $true; return }
            $Model.LeaderCycleEvals++
            $result = Invoke-LeaderMove $Model $move $true
            if ($result.better) { $accepted = $true; break }
        }
        if (-not $accepted) { return }
    }
}

# 세 조장 돌리기(검수 r5 권장 2): 서로 다른 세 곳(과정 셋, 또는 과정 둘과 남는 조장)에서 자리 하나씩을 골라 그 자리의 조장을
# 다음 자리로 돌립니다(가 → 나 → 다 → 가, 거꾸로도). 자리는 조(조장이 있거나 빈 조, 조가 정해진 조장이 있는 조는 뺌)와 남는 조장
# 한 명씩입니다. 두 조장 맞바꾸기·옮기기로는 나아지지 않고 셋을 함께 돌려야 나아지는 조장 배치를 찾습니다.
#   - 각 조장은 옮겨 가는 과정에 둘 수 있어야 합니다(과정 칸). 남는 조장 자리로는 누구나 갈 수 있습니다.
#   - 조에 놓인 조장 수는 그대로여야 합니다(조장을 가장 많이 두는 배치를 지킴). 빈 조 자리는 셋 중 하나까지입니다.
#   - 돌린 뒤 어느 과정이든 조장 묶음(센터·따로 둘 묶음)이 바뀌어야 합니다. 묶음이 같은 조장이 섞여 있어도, 과정 칸 때문에
#     바로 맞바꿀 수 없는 두 조장을 그 조장을 거쳐 바꾸는 효과가 있으므로 따집니다.
#   - 어림(바뀐 조장 묶음의 겹침 하한 변화와 지금 자리에서의 변화, 자리마다 Get-LeaderHintPart 를 더함)이 줄어드는 것만,
#     어림이 좋은 차례로 돌려줍니다. 세 자리가 서로 다른 과정이라 자리마다의 어림을 더하면 됩니다.
#   - 같은 과정의 자리를 건너뛰고 다른 과정의 세 자리 조합을 최대 LeaderCycleTripleLimit 개 봅니다. 어림은 (자리, 들어올 묶음)마다
#     재사용합니다. 조합·어림 상한에 걸리면 그때까지 찾은 후보만 씁니다. 실제 평가는 Invoke-LeaderRefinement 에서 제한합니다.
#     시간이 아닌 횟수 상한이라 PC 속도와 관계없이 결과가 같습니다.
function Get-LeaderCycleMoves($Model) {
    $list = New-Object System.Collections.Generic.List[object]
    if ($Model.Leaders.Count -lt 2 -or -not (Test-LeaderMovesUsable $Model)) { return , $list }
    $count = $Model.Leaders.Count
    $keyTexts = New-Object string[] $count
    $leaderKeys = New-Object 'object[]' $count
    for ($l = 0; $l -lt $count; $l++) { $keyTexts[$l] = Get-KeyText $Model.Leaders[$l]; $leaderKeys[$l] = [int[]](Get-PersonKeys $Model.Leaders[$l]) }
    # 자리: 과정(남는 조장은 -1), 조 번호(남는 조장은 0), 조장 번호(빈 조는 -1)
    $occupant = @{}
    $fixedNo = @{}
    for ($l = 0; $l -lt $count; $l++) {
        $no = [int]$Model.LeaderGroup[$l]
        if ($no -le 0) { continue }
        if ($Model.Leaders[$l].Fixed -gt 0 -or $occupant.ContainsKey($no)) { $fixedNo[$no] = $true } else { $occupant[$no] = $l }
    }
    $slotCourse = New-Object System.Collections.Generic.List[int]
    $slotNo = New-Object System.Collections.Generic.List[int]
    $slotWho = New-Object System.Collections.Generic.List[int]
    foreach ($group in $Model.Groups) {
        $no = [int]$group.No
        if ($fixedNo.ContainsKey($no)) { continue }
        $who = -1
        if ($occupant.ContainsKey($no)) { $who = [int]$occupant[$no] }
        $slotCourse.Add([int]$group.Course); $slotNo.Add($no); $slotWho.Add($who)
    }
    for ($l = 0; $l -lt $count; $l++) {
        if ($Model.LeaderGroup[$l] -le 0 -and $Model.Leaders[$l].Fixed -le 0) { $slotCourse.Add(-1); $slotNo.Add(0); $slotWho.Add($l) }
    }
    $n = $slotNo.Count
    if ($n -lt 3) { return , $list }
    # 조는 과정별로 이어지고 남는 조장들이 맨 뒤에 있습니다. 다음 그릇의 시작을 기억해 같은 과정의 자리를 한꺼번에 건너뜁니다.
    $nextBucket = New-Object int[] $n
    $buckets = 1
    $end = $n
    $slotKeys = New-Object string[] $n
    $required = New-Object int[] $n
    $hintBySlot = New-Object 'object[]' $n
    $zero = [long[]]@(0, 0, 0, 0)
    for ($s = $n - 1; $s -ge 0; $s--) {
        if ($s + 1 -lt $n -and $slotCourse[$s] -ne $slotCourse[$s + 1]) { $end = $s + 1; $buckets++ }
        $nextBucket[$s] = $end
        $who = $slotWho[$s]
        $slotKeys[$s] = ''; $required[$s] = -1
        if ($who -ge 0) { $slotKeys[$s] = $keyTexts[$who]; $required[$s] = $Model.Leaders[$who].Course }
        if ($slotCourse[$s] -ge 0) {
            $hintBySlot[$s] = @{}
            $hintBySlot[$s][$slotKeys[$s]] = $zero
        }
    }
    if ($buckets -lt 3) { return , $list }
    $states = @{}
    $minCache = @{}
    $none = New-Object int[] 0
    $hints = [int]$Model.LeaderCycleHints
    $triples = [int]$Model.LeaderCycleTriples
    $capped = $false
    $keys = New-Object System.Collections.Generic.List[string]
    $items = New-Object System.Collections.Generic.List[object]
    for ($i = 0; $i -lt $n -and -not $capped -and $nextBucket[$i] -lt $n; $i++) {
        for ($j = $nextBucket[$i]; $j -lt $n -and -not $capped -and $nextBucket[$j] -lt $n; $j++) {
            for ($k = $nextBucket[$j]; $k -lt $n -and -not $capped; $k++) {
                if ($triples -ge $script:LeaderCycleTripleLimit) { $capped = $true; break }
                $triples++
                $empty = [int]($slotWho[$i] -lt 0) + [int]($slotWho[$j] -lt 0) + [int]($slotWho[$k] -lt 0)
                if ($empty -gt 1) { continue }
                for ($direction = 0; $direction -lt 2; $direction++) {
                    $next = $j; $last = $k
                    if ($direction -eq 1) { $next = $k; $last = $j }
                    $nextCourse = $slotCourse[$next]; $lastCourse = $slotCourse[$last]
                    if (($nextCourse -ge 0 -and $required[$i] -ge 0 -and $required[$i] -ne $nextCourse) -or
                        ($lastCourse -ge 0 -and $required[$next] -ge 0 -and $required[$next] -ne $lastCourse) -or
                        ($required[$last] -ge 0 -and $required[$last] -ne $slotCourse[$i])) { continue }
                    # 빈 자리에서 남는 조장 자리로 가면 배정된 조장 수가 늘어납니다. 이 탐색은 그 수를 유지합니다.
                    if (($nextCourse -lt 0 -and $slotWho[$i] -lt 0) -or ($lastCourse -lt 0 -and $slotWho[$next] -lt 0)) { continue }
                    $partA = $hintBySlot[$i][$slotKeys[$last]]
                    $partB = $zero; if ($nextCourse -ge 0) { $partB = $hintBySlot[$next][$slotKeys[$i]] }
                    $partC = $zero; if ($lastCourse -ge 0) { $partC = $hintBySlot[$last][$slotKeys[$next]] }
                    if ($null -eq $partA -or $null -eq $partB -or $null -eq $partC) {
                        foreach ($leg in @(@($last, $i), @($i, $next), @($next, $last))) {
                            $from = $leg[0]; $to = $leg[1]
                            $c = $slotCourse[$to]
                            if ($c -lt 0 -or $hintBySlot[$to].ContainsKey($slotKeys[$from])) { continue }
                            if ($hints -ge $script:LeaderCycleHintLimit) { $capped = $true; break }
                            $hints++
                            if (-not $states.ContainsKey($c)) { $states[$c] = Get-ModelCourseState $Model $c }
                            $out = $none; $in = $none
                            if ($slotWho[$to] -ge 0) { $out = $leaderKeys[$slotWho[$to]] }
                            if ($slotWho[$from] -ge 0) { $in = $leaderKeys[$slotWho[$from]] }
                            $hintBySlot[$to][$slotKeys[$from]] = Get-LeaderHintPart $states[$c] $slotNo[$to] $out $in $minCache
                        }
                        if ($capped) { break }
                        $partA = $hintBySlot[$i][$slotKeys[$last]]
                        if ($nextCourse -ge 0) { $partB = $hintBySlot[$next][$slotKeys[$i]] }
                        if ($lastCourse -ge 0) { $partC = $hintBySlot[$last][$slotKeys[$next]] }
                    }
                    $overlap = $partA[0] + $partB[0] + $partC[0]
                    $crowding = $partA[1] + $partB[1] + $partC[1]
                    $hereOverlap = $partA[2] + $partB[2] + $partC[2]
                    $hereCrowding = $partA[3] + $partB[3] + $partC[3]
                    $boundBetter = ($overlap -lt 0 -or ($overlap -eq 0 -and $crowding -lt 0))
                    $directBetter = ($hereOverlap -lt 0 -or ($hereOverlap -eq 0 -and $hereCrowding -lt 0))
                    if (-not ($boundBetter -or $directBetter)) { continue }
                    $legs = New-Object System.Collections.Generic.List[object]
                    foreach ($leg in @(@($i, $next), @($next, $last), @($last, $i))) {
                        if ($slotWho[$leg[0]] -ge 0) { $legs.Add([int[]]@($slotWho[$leg[0]], $slotNo[$leg[1]])) }
                    }
                    $courses = [int[]]@($slotCourse[$i], $slotCourse[$j])
                    if ($slotCourse[$k] -ge 0) { $courses += $slotCourse[$k] }
                    $keys.Add(('{0:D9}|{1:D12}|{2:D9}|{3:D12}|{4:D9}' -f (500000000 + $overlap), (500000000000 + $crowding), (500000000 + $hereOverlap), (500000000000 + $hereCrowding), (2 * $triples + $direction)))
                    $items.Add(@{ kind = 'cycle'; a = -1; b = -1; legs = $legs.ToArray(); courses = $courses; tier = 0 })
                }
            }
        }
    }
    $Model.LeaderCycleHints = $hints
    $Model.LeaderCycleTriples = $triples
    if ($capped) { $Model.LeaderCapped = $true }
    $keyArray = $keys.ToArray()
    $itemArray = $items.ToArray()
    [Array]::Sort([Array]$keyArray, [Array]$itemArray, [Collections.IComparer][StringComparer]::Ordinal)
    foreach ($item in $itemArray) { $list.Add($item) }
    return , $list
}

function Get-LeaderMoveText($Model, $Move) {
    $nameA = $Model.Leaders[$Move.a].Display
    if ($Move.kind -eq 'shift') {
        return ('예: {0}조 조장 {1}{2} 조장이 없는 {3}조로 옮기고 두 과정의 참가자를 다시 나누면 더 낫습니다.' -f $Move.groupA, $nameA, (Get-Josa $nameA '을' '를'), $Move.groupB)
    }
    $nameB = $Model.Leaders[$Move.b].Display
    if ($Move.kind -eq 'swap') {
        return ('예: {0}조 조장 {1}{2} {3}조 조장 {4}{5} 맞바꾸고 두 과정의 참가자를 다시 나누면 더 낫습니다.' -f $Move.groupA, $nameA, (Get-Josa $nameA '과' '와'), $Move.groupB, $nameB, (Get-Josa $nameB '을' '를'))
    }
    return ('예: {0}조 조장 {1} 대신 남는 조장 {2}{3} 넣고 참가자를 다시 나누면 더 낫습니다.' -f $Move.groupA, $nameA, $nameB, (Get-Josa $nameB '을' '를'))
}

# 검사용: 과정 하나에 닿는 맞바꾸기 중 과정들의 목표 합이 실제로 주는 것(증거)을 찾아 둡니다. 모델은 그대로 둡니다.
function Get-LeaderWitnesses($Model, [int]$Course, $Cache) {
    if ($Cache.ContainsKey($Course)) { return $Cache[$Course] }
    $found = New-Object System.Collections.Generic.List[object]
    $moves = Get-ScreenedLeaderMoves $Model $Course
    $tried = 0
    foreach ($move in $moves) {
        if ($tried -ge $script:LeaderWitnessLimit) { break }
        $tried++
        $result = Invoke-LeaderMove $Model $move $false $Course
        if ($result.better) { $found.Add(@{ move = $move; keyBefore = $result.keyBefore; keyAfter = $result.keyAfter; assignment = $result.assignment }) }
    }
    $Cache[$Course] = $found
    return $found
}

# 조장 배치의 여유: 과정마다 조가 정해진 조장이 없는 조 수(slots), 그 과정 조장(own), 과정 칸 없는 조장(free),
# 그리고 조장을 가장 많이 둘 때 그 과정에 반드시 채워지는 조 수(m).
#   d(과정) = max(0, slots − own), D = d 의 합, f = 과정 칸 없는 조장 수
#   m = min(slots, own) + (f ≥ D 이면 d, 아니면 max(0, f − (D − d)))
function Get-LeaderLimits($Model) {
    $courseCount = $Model.Courses.Count
    $slots = New-Object int[] $courseCount
    $groups = New-Object int[] $courseCount
    $fixedNo = @{}
    for ($l = 0; $l -lt $Model.Leaders.Count; $l++) { if ($Model.Leaders[$l].Fixed -gt 0) { $fixedNo[[int]$Model.Leaders[$l].Fixed] = $true } }
    foreach ($group in $Model.Groups) {
        $groups[$group.Course]++
        if (-not $fixedNo.ContainsKey([int]$group.No)) { $slots[$group.Course]++ }
    }
    $own = New-Object 'object[]' $courseCount
    for ($c = 0; $c -lt $courseCount; $c++) { $own[$c] = New-Object System.Collections.Generic.List[int] }
    $free = New-Object System.Collections.Generic.List[int]
    for ($l = 0; $l -lt $Model.Leaders.Count; $l++) {
        $leader = $Model.Leaders[$l]
        if ($leader.Fixed -gt 0) { continue }
        if ($leader.Course -ge 0 -and $leader.Course -lt $courseCount) { $own[$leader.Course].Add($l) } else { $free.Add($l) }
    }
    $need = New-Object int[] $courseCount
    $needAll = 0
    for ($c = 0; $c -lt $courseCount; $c++) { if ($groups[$c] -gt 0) { $need[$c] = [Math]::Max(0, $slots[$c] - $own[$c].Count); $needAll += $need[$c] } }
    $m = New-Object int[] $courseCount
    for ($c = 0; $c -lt $courseCount; $c++) {
        if ($groups[$c] -eq 0) { continue }
        $m[$c] = [Math]::Min($slots[$c], $own[$c].Count)
        if ($free.Count -ge $needAll) { $m[$c] += $need[$c] } else { $m[$c] += [Math]::Max(0, $free.Count - ($needAll - $need[$c])) }
    }
    $maxPlaced = $Model.Groups.Count - [Math]::Max(0, $needAll - $free.Count)
    return @{ slots = $slots; own = $own; free = $free; m = $m; maxPlaced = $maxPlaced }
}

# 묶음 k(전체 번호)의 조장 중 과정 c 에 반드시 와야 하는 조장 수(조가 정해진 조장은 빼고 셈):
#   max(0, m − (그 과정 조장 중 k 가 아닌 수) − (과정 칸 없는 조장 중 k 가 아닌 수))
function Get-ForcedLeaders($Model, $Limits, [int]$Course, [int]$Key) {
    $other = 0
    foreach ($l in $Limits.own[$Course]) { if ((Get-PersonKeys $Model.Leaders[$l]) -notcontains $Key) { $other++ } }
    foreach ($l in $Limits.free) { if ((Get-PersonKeys $Model.Leaders[$l]) -notcontains $Key) { $other++ } }
    return [Math]::Max(0, $Limits.m[$Course] - $other)
}

# 과정들을 합친 묶음 하한. 조장을 가장 많이 둘 때 놓이는 조장(조가 정해지지 않음) 수 T 에서 이 묶음이 아닌 조장 수를 빼면
# 이 묶음 조장이 어느 과정에든 놓이는 수(forced)가 나옵니다. 과정 c 에 L 명을 두면 그 과정의 묶음 최소는
# Get-OverlapMinimum(그 과정 참가자, 조가 정해진 조장 + L 개 조) 이고, 과정마다 L ≥ Get-ForcedLeaders, L ≤ 빈 조 수,
# L 합 ≥ forced 인 모든 나눔 중 (겹침 합, 몰림 합)의 최소를 구합니다(과정 수만큼의 작은 동적 계획). 이것은 모든 조장 배치에서의
# 하한이므로, 지금 과정들의 합이 이것과 같으면 이 묶음은 더 줄일 수 없습니다(tight).
function Get-KeyGlobalBound($Model, $Limits, $Pre, [int]$Key, $Cache) {
    if ($Cache.ContainsKey($Key)) { return $Cache[$Key] }
    $placedCount = 0
    $needAll = 0
    for ($c = 0; $c -lt $Model.Courses.Count; $c++) {
        if (-not $Pre.ContainsKey($c)) { continue }
        $placedCount += [Math]::Min($Limits.slots[$c], $Limits.own[$c].Count)
        $needAll += [Math]::Max(0, $Limits.slots[$c] - $Limits.own[$c].Count)
    }
    $placedCount += [Math]::Min($Limits.free.Count, $needAll)
    $others = 0
    foreach ($leader in $Model.Leaders) { if ($leader.Fixed -le 0 -and (Get-PersonKeys $leader) -notcontains $Key) { $others++ } }
    $forced = [Math]::Max(0, $placedCount - $others)
    $now = [long[]]@(0, 0)
    $dp = @{ 0 = [long[]]@(0, 0) }
    $courseList = [int[]]@($Pre.Keys)
    [Array]::Sort($courseList)
    foreach ($c in $courseList) {
        $S = $Pre[$c].S; $M = $Pre[$c].M
        $k = -1
        for ($j = 0; $j -lt $S.keyGlobal.Count; $j++) { if ([int]$S.keyGlobal[$j] -eq $Key) { $k = $j } }
        $people = 0
        if ($k -ge 0) { $people = $M.members[$k]; $now[0] += $M.keyC[$k]; $now[1] += $M.keyQ[$k] }
        # 조가 정해진 이 묶음 조장이 있는 조(과정 안 번호)
        $column = New-Object int[] $S.G
        $fixedTaken = New-Object bool[] $S.G
        for ($l = 0; $l -lt $Model.Leaders.Count; $l++) {
            $leader = $Model.Leaders[$l]
            $no = $Model.LeaderGroup[$l]
            # 목록 조건과 최대 충원을 만족하는 배치에서만 이 함수를 부릅니다.
            if ($leader.Fixed -le 0 -or -not $S.localOf.ContainsKey($no)) { continue }
            $fixedTaken[$S.localOf[$no]] = $true
            if ((Get-PersonKeys $leader) -contains $Key) { $column[$S.localOf[$no]]++ }
        }
        $low = Get-ForcedLeaders $Model $Limits $c $Key
        $high = $Limits.slots[$c]
        $costs = @{}
        for ($L = $low; $L -le $high; $L++) {
            $trial = [int[]]$column.Clone()
            $left = $L
            for ($g = 0; $g -lt $S.G -and $left -gt 0; $g++) { if (-not $fixedTaken[$g]) { $trial[$g]++; $left-- } }
            if ($left -gt 0) { break }
            if ($people -eq 0) { $costs[$L] = [long[]]@(0, 0) }
            else { $costs[$L] = Get-OverlapMinimum $people $trial $M.total }
        }
        $next = @{}
        foreach ($have in @($dp.Keys)) {
            foreach ($L in @($costs.Keys)) {
                $sum = [Math]::Min($forced, [int]$have + [int]$L)
                $value = [long[]]@(($dp[$have][0] + $costs[$L][0]), ($dp[$have][1] + $costs[$L][1]))
                if (-not $next.ContainsKey($sum) -or (Compare-Vector $value $next[$sum]) -lt 0) { $next[$sum] = $value }
            }
        }
        $dp = $next
    }
    $result = @{ forced = $forced; now = $now; low = $null; tight = $false }
    if ($dp.ContainsKey($forced)) {
        $result.low = $dp[$forced]
        $result.tight = ((Compare-Vector $now $dp[$forced]) -eq 0)
    }
    $Cache[$Key] = $result
    return $result
}

# 목록대로 놓인 배치만 조장 목록을 전제로 한 증명에 쓸 수 있습니다.
function Test-ListLeaderPlacement($Model) {
    $courseOf = Get-CourseOfNo $Model
    for ($l = 0; $l -lt $Model.Leaders.Count; $l++) {
        $leader = $Model.Leaders[$l]
        $no = $Model.LeaderGroup[$l]
        if ($leader.Fixed -gt 0 -and $no -ne $leader.Fixed) { return $false }
        if ($no -gt 0 -and $leader.Course -ge 0 -and $courseOf[$no] -ne $leader.Course) { return $false }
    }
    return $true
}

# 조장 배치가 이 과정의 목표에 영향을 줄 수 없는지(바뀔 수 없음): 이 과정에 둘 수 있는 조장(그 과정 조장, 과정 칸 없는 조장)이
# 모두 이미 이 과정에 있고 그 수가 반드시 채워지는 조 수(m) 이하이거나, 그 조장들의 이 과정 묶음(참가자가 있는 묶음)이 모두 같고 채워지는 조 수도 정해져 있을 때.
function Test-CourseLeaderLocked($Model, $Limits, $S, $Measure, [int]$Course) {
    $present = @{}
    for ($k = 0; $k -lt $S.keyGlobal.Count; $k++) { if ($Measure.members[$k] -gt 0) { $present[[int]$S.keyGlobal[$k]] = $true } }
    $courseOf = Get-CourseOfNo $Model
    $pool = New-Object System.Collections.Generic.List[int]
    foreach ($l in $Limits.own[$Course]) { $pool.Add($l) }
    foreach ($l in $Limits.free) { $pool.Add($l) }
    $inside = New-Object System.Collections.Generic.List[int]
    for ($l = 0; $l -lt $Model.Leaders.Count; $l++) {
        $no = $Model.LeaderGroup[$l]
        if ($Model.Leaders[$l].Fixed -le 0 -and $no -gt 0 -and $courseOf.ContainsKey($no) -and $courseOf[$no] -eq $Course) { $inside.Add($l) }
    }
    # 모두 이미 들어와 있어도, 그 수가 반드시 와야 하는 수(m)보다 많으면 다른 과정의 빈 조로 나갈 수 있으므로 잠김이 아닙니다.
    $allInside = ($pool.Count -le $Limits.m[$Course])
    foreach ($l in $pool) { if (-not $inside.Contains($l)) { $allInside = $false; break } }
    if ($allInside) { return $true }
    $signature = $null
    $same = $true
    foreach ($l in ((Get-Items $pool) + (Get-Items $inside))) {
        $keys = @((Get-PersonKeys $Model.Leaders[$l]) | Where-Object { $present.ContainsKey([int]$_) } | Sort-Object)
        $text = ($keys | ForEach-Object { [string]$_ }) -join ','
        if ($null -eq $signature) { $signature = $text }
        elseif ($signature -cne $text) { $same = $false; break }
    }
    if (-not $same) { return $false }
    if (-not $signature) { return $true }
    return ($Limits.m[$Course] -eq $Limits.slots[$Course] -and $inside.Count -eq $Limits.slots[$Course])
}

# ---------- 기준 검사 (배정 함수와 따로, 처음부터 다시 셉니다) ----------

function Get-GroupLabel($Model, [int]$No) { return ('{0}조' -f $No) }

function Get-CourseRange($Model, [int]$Course) {
    $nos = @($Model.Groups | Where-Object { $_.Course -eq $Course } | ForEach-Object { $_.No })
    if ($nos.Count -eq 0) { return '' }
    if ($nos.Count -eq 1) { return ('{0}조' -f $nos[0]) }
    if ($nos[-1] - $nos[0] + 1 -ne $nos.Count) {
        return (($nos | ForEach-Object { '{0}조' -f $_ }) -join ', ')
    }
    return ('{0}~{1}조' -f $nos[0], $nos[-1])
}

# 분류 세 단계(직원 수정·자료 부족 말고):
#   unavoidable 피할 수 없음 — 증명된 하한과 같거나(묶음별 최소, 남녀·연령 비율 몫), 작은 과정을 모두 따져 문구대로임을 확인함
#   not_found   프로그램이 못 찾음 — 과정 전체 목표가 실제로 더 나은 배정(증거)을 프로그램이 찾아 손에 쥐고 있음
#   unconfirmed 더 고르게 하지 못함(추정) — 위 둘 다 아님. 더 나은 배정이 있는지 확인하지 못함
$script:KindText = @{ unavoidable = '피할 수 없음'; missing_data = '자료 부족'; staff_edit = '직원 수정 때문'; not_found = '프로그램이 못 찾음'; unconfirmed = '더 고르게 하지 못함(추정)' }

function Set-ViolationKind($Row, [string]$Kind, [string]$Edit) {
    $Row.kind = $Kind
    $Row.kind_text = $script:KindText[$Kind]
    $Row.edit = $Edit
    $prefix = ''
    if ($Kind -eq 'staff_edit') { $prefix = '직원이 고친 결과입니다(' + $Edit + '). ' }
    elseif ($Kind -eq 'not_found') { $prefix = '더 나은 배정이 실제로 있는데(프로그램이 찾아 확인함) 초안에 반영하지 못했습니다. ' }
    elseif ($Kind -eq 'unconfirmed') { $prefix = '다른 기준을 나쁘게 하지 않고 이 조를 더 고르게 하는 배정을 프로그램이 찾지 못했습니다. 그런 배정이 없을 수도 있습니다(추정). ' }
    $Row.why = ($prefix + $Row.reason).Trim()
}

# 받침에 맞는 조사(을/를, 과/와, 이/가, 은/는). 끝 글자가 한글이나 숫자가 아니면 「을(를)」처럼 둘 다 씁니다.
function Get-Josa([string]$Word, [string]$WithFinal, [string]$WithoutFinal) {
    $text = ([string]$Word).TrimEnd(' ', ')', '」', '』', '"', "'", ']')
    if (-not $text) { return ('{0}({1})' -f $WithFinal, $WithoutFinal) }
    $ch = [int]$text[$text.Length - 1]
    $final = $null
    if ($ch -ge 0xAC00 -and $ch -le 0xD7A3) { $final = ((($ch - 0xAC00) % 28) -ne 0) }
    elseif ($ch -ge 0x30 -and $ch -le 0x39) { $final = @(0, 1, 3, 6, 7, 8) -contains ($ch - 0x30) }
    if ($null -eq $final) { return ('{0}({1})' -f $WithFinal, $WithoutFinal) }
    if ($final) { return $WithFinal }
    return $WithoutFinal
}

function Get-CountText([long]$Lo, [long]$Hi) {
    if ($Lo -eq $Hi) { return ('{0}명' -f $Lo) }
    return ('{0}~{1}명' -f $Lo, $Hi)
}

function New-Violation($Model, [int]$No, [int]$Course, [string]$Criterion, [string]$What, [string]$Why, [string]$Kind, [string]$Signature, [int]$Excess = 0) {
    if ($Kind -eq 'avoidable') { $Kind = 'not_found' }
    $groupText = '-'
    if ($No -gt 0) { $groupText = '{0}조' -f $No }
    elseif ($No -lt 0) { $groupText = Get-CourseRange $Model $Course }
    $courseText = ''
    if ($Course -ge 0) { $courseText = $Model.Courses[$Course] }
    $row = [ordered]@{
        group = $groupText; group_no = $No; course = $courseText; course_index = $Course; criterion = $Criterion; what = $What; why = ''
        kind = ''; kind_text = ''; edit = ''; excess = $Excess; signature = $Signature; reason = $Why.Trim(); basis = ''
    }
    Set-ViolationKind $row $Kind ''
    return $row
}

function Test-LeaderFitsGroup($Leader, $Group) {
    return (($Leader.Fixed -le 0 -or $Leader.Fixed -eq $Group.No) -and
        ($Leader.Course -lt 0 -or $Leader.Course -eq $Group.Course))
}

function Test-GroupCriteria($Model) {
    $witnesses = @{}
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
        else { $spare.Add($l) }
    }
    # 한 짝을 양쪽 줄의 증거로 씁니다. 조 번호와 조장 목록의 정렬 순서에서 처음 맞는 것을 보관합니다.
    $emptyCount = 0
    $leaderForGroup = @{}
    $groupForLeader = @{}
    foreach ($group in $Model.Groups) {
        if ($groupsByNo[$group.No].Leaders.Count -gt 0) { continue }
        $emptyCount++
        foreach ($l in $spare) {
            if (-not (Test-LeaderFitsGroup $Model.Leaders[$l] $group)) { continue }
            if (-not $leaderForGroup.ContainsKey($group.No)) { $leaderForGroup[$group.No] = $l }
            if (-not $groupForLeader.ContainsKey($l)) { $groupForLeader[$l] = $group.No }
        }
    }
    $stats = [ordered]@{ center_excess_total = 0; center_excess_minimum = 0 }
    $measures = New-Object System.Collections.Generic.List[object]
    # 조장 배치: 과정 칸 없는 조장이나 남는 조장이 있으면 조장을 바꿔 목표를 줄일 수 있습니다. 하한은 그 과정에
    # 반드시 와야 하는 조장만 세고, 조장 맞바꾸기 증거는 과정마다 한 번 찾아 둡니다.
    $limits = Get-LeaderLimits $Model
    $witnessCache = @{}
    $globalCache = @{}
    $leaderMovesUsable = Test-LeaderMovesUsable $Model
    $listBounds = ((Test-ListLeaderPlacement $Model) -and $Model.Groups.Count - $emptyCount -eq $limits.maxPlaced)
    $allBalanced = $true
    $pre = @{}
    for ($c = 0; $c -lt $Model.Courses.Count; $c++) {
        if (@($Model.Groups | Where-Object { $_.Course -eq $c }).Count -eq 0) { continue }
        $state = Get-ModelCourseState $Model $c
        $sizes = $state.size | Measure-Object -Minimum -Maximum
        $balanced = ($sizes.Maximum - $sizes.Minimum -le 1)
        if (-not $balanced) { $allBalanced = $false }
        $pre[$c] = @{ S = $state; M = (Get-CourseMeasure $state); balanced = $balanced }
    }
    for ($c = 0; $c -lt $Model.Courses.Count; $c++) {
        $groups = @($Model.Groups | Where-Object { $_.Course -eq $c } | ForEach-Object { $groupsByNo[$_.No] })
        if ($groups.Count -eq 0) { continue }
        $groupTotal = $groups.Count
        $courseName = $Model.Courses[$c]
        # 기준 1: 과정 분리
        foreach ($group in $groups) {
            foreach ($person in $group.Members) {
                if ($person.Course -ne $c) {
                    $rows.Add((New-Violation $Model $group.No $c '1' ('{0} 과정의 {1}{3} {2} 조에 있음' -f $Model.Courses[$person.Course], $person.Display, $courseName, (Get-Josa $person.Display '이' '가')) '과정이 다른 사람은 섞지 않습니다.' 'avoidable' ('1|{0}|{1}|{2}' -f $group.No, $person.Key, $person.Row)))
                }
            }
            foreach ($leader in $group.Leaders) {
                if ($leader.Course -ge 0 -and $leader.Course -ne $c) {
                    $what1 = '{0} 과정 조장 {1}{3} {2} 조에 있음' -f $Model.Courses[$leader.Course], $leader.Display, $courseName, (Get-Josa $leader.Display '이' '가')
                    $signature1 = '1L|{0}|{1}|{2}' -f $group.No, $leader.Key, $leader.Row
                    if ($leader.Fixed -eq $group.No) {
                        # 조장 목록의 조 칸과 과정 칸이 서로 맞지 않음(입력 모순). 프로그램이 더 나은 배정을 찾은 것이 아니므로 「확인 필요」로 알립니다.
                        $why1 = '확인 필요: 조장 목록의 조 칸은 {0}조({1} 과정)인데 과정 칸은 {2}입니다. 조 칸대로 두었습니다. 어느 쪽이 맞는지 확인해 주세요.' -f $group.No, $courseName, $Model.Courses[$leader.Course]
                        $rows.Add((New-Violation $Model $group.No $c '1' $what1 $why1 'missing_data' $signature1))
                    }
                    else {
                        $rows.Add((New-Violation $Model $group.No $c '1' $what1 '조장 목록의 과정과 조의 과정이 다릅니다. 조장을 목록의 과정 조로 옮기면 맞습니다.' 'avoidable' $signature1))
                    }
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
        # 이 과정 조에 실제로 들어 있는 사람으로 만든 계산 상태(Get-ModelCourseState, 위에서 과정마다 만들어 둠)
        $S = $pre[$c].S
        $M = $pre[$c].M
        # 조장 배치가 이 과정에 영향을 줄 수 없으면(locked) 지금 조장 자리에서 따진 것이 곧 모든 배치에서 따진 것입니다.
        $balanced = $pre[$c].balanced
        $locked = $listBounds -and (Test-CourseLeaderLocked $Model $limits $S $M $c)
        # 작은 과정: 지금 조장 자리에서 참가자 배정을 모두 따져, 과정 전체 목표가 지금보다 나은 배정이 하나도 없으면 「모두 확인함」.
        # 조장을 다른 과정 조장·남는 조장과 바꿀 수 있으면(locked 아님) 그것까지 따진 것은 아니므로 증명으로 쓰지 않습니다.
        $proven = $false
        $exhausted = $false
        if ($balanced -and (Get-AssignmentCount $S.n $S.G) -le $script:ExhaustLimit) {
            $exhausted = $true
            $nowVector = Get-PartVector $S ([int[]](0..($S.G - 1))) ([int[]](0..($S.K - 1)))
            $proven = -not (Find-BestPlacement $S $nowVector $true).found
        }
        $measures.Add(@{ course = $c; state = $S; measure = $M; proven = $proven; exhausted = $exhausted; locked = $locked })
        $fixedProven = $proven
        $proven = ($proven -and $locked)
        $all = @($groups | ForEach-Object { $_.Members } | ForEach-Object { $_ })
        # 기준 3: 남녀, 기준 2: 연령
        foreach ($spec in @(
                @{ criterion = '3'; kind = 'gender'; field = 'Gender'; a = '남'; b = '여'; one = '남자'; other = '여자'; states = $M.genderState; minKnown = 1; label = '성별' },
                @{ criterion = '2'; kind = 'age'; field = 'AgeGroup'; a = '연령1'; b = '연령2'; one = ''; other = ''; states = $M.ageState; minKnown = 2; label = '연령' })) {
            $field = $spec.field
            [long]$courseA = @($all | Where-Object { $_.$field -eq 0 }).Count
            [long]$courseB = @($all | Where-Object { $_.$field -eq 1 }).Count
            if ($courseA + $courseB -gt 0 -and ($courseA -eq 0 -or $courseB -eq 0)) {
                if (@($groups | Where-Object { @($_.Members | Where-Object { $_.$field -lt 2 }).Count -ge 2 }).Count -gt 0) {
                    if ($spec.kind -eq 'gender') {
                        $only = '여자'
                        if ($courseB -eq 0) { $only = '남자' }
                        $rows.Add((New-Violation $Model -1 $c '3' ('이 과정은 성별을 아는 사람이 모두 {0}' -f $only) '과정을 섞지 않으므로 남녀를 맞출 수 없습니다.' 'unavoidable' ('3|course|{0}' -f $c)))
                    }
                    else {
                        $rows.Add((New-Violation $Model -1 $c '2' '이 과정은 나이를 아는 사람이 모두 한 연령 그룹' '나이가 모두 같거나 기준 나이의 한쪽에만 있어 섞을 수 없습니다.' 'unavoidable' ('2|course|{0}' -f $c)))
                    }
                }
            }
            for ($g = 0; $g -lt $groups.Count; $g++) {
                $group = $groups[$g]
                [long]$a = @($group.Members | Where-Object { $_.$field -eq 0 }).Count
                [long]$b = @($group.Members | Where-Object { $_.$field -eq 1 }).Count
                $unknownCount = @($group.Members | Where-Object { $_.$field -eq 2 }).Count
                if ($unknownCount -gt 0) {
                    if ($spec.kind -eq 'gender') {
                        $rows.Add((New-Violation $Model $group.No $c '3' ('성별 모름 {0}명' -f $unknownCount) '성별 칸이 비었거나 알아볼 수 없어 남녀 계산에서 따로 셌습니다.' 'missing_data' ('3|unknown|{0}' -f $group.No)))
                    }
                    else {
                        $rows.Add((New-Violation $Model $group.No $c '2' ('연령 모름 {0}명' -f $unknownCount) '생년월일·나이가 비었거나 알아볼 수 없어 연령 계산에서 따로 셌습니다.' 'missing_data' ('2|unknown|{0}' -f $group.No)))
                    }
                }
                $state = $spec.states[$g]
                if ($state -eq 0) { continue }
                $known = $a + $b
                $lo = [long][Math]::Floor([double]($courseA * $known) / ($courseA + $courseB))
                $hi = [long][Math]::Ceiling([double]($courseA * $known) / ($courseA + $courseB))
                $range = Get-CountText $lo $hi
                if ($spec.kind -eq 'gender') {
                    $what = '남 {0}·여 {1}' -f $a, $b
                    $intro = '과정 전체가 남 {0}·여 {1}{3} 성별을 아는 사람이 {2}명인 이 조는 ' -f $courseA, $courseB, $known, (Get-Josa ([string]$courseB) '이라' '라')
                    $unit = '남'; $whole = '남녀가 대등할'; $wholeTo = '대등하게'; $more = '남자'; $side = '한쪽 성별로'
                }
                else {
                    $what = '연령1 {0}·연령2 {1}' -f $a, $b
                    $intro = '과정 전체가 연령1 {0}·연령2 {1}{3} 나이를 아는 사람이 {2}명인 이 조는 ' -f $courseA, $courseB, $known, (Get-Josa ([string]$courseB) '이라' '라')
                    $unit = '연령1'; $whole = '두 연령 그룹이 반반으로 섞일'; $wholeTo = '반반으로'; $more = '연령1'; $side = '한쪽 연령으로'
                }
                $move = $null
                if (-not $fixedProven) { $move = Find-ShareWitness $S $g $spec.kind }
                if ($state -eq 2 -and $null -eq $move) {
                    # 비율 몫 안이지만 과정 비율이 기울어 이 조가 대등할 수 없음. 이 조를 대등하게 하면 다른 조들이 합해서 비율에서 벗어납니다(사실).
                    $fewer = '적어'
                    if ([long]2 * $lo -gt $known) { $fewer = '많아' }
                    $why = '{0}과정 비율대로면 {1} {2}이고, 그러면 {3} 수 없습니다. 이 조를 {4} 하려면 다른 조들이 합해서 과정 비율보다 {5}{6} {7}집니다(다른 조를 {8} 몰게 됨).' -f $intro, $unit, $range, $whole, $wholeTo, $more, (Get-Josa $more '이' '가'), $fewer, $side
                    $row = New-Violation $Model $group.No $c $spec.criterion $what $why 'unavoidable' ('{0}|share|{1}' -f $spec.criterion, $group.No)
                    $row.basis = 'share_bound'
                    $rows.Add($row)
                    continue
                }
                $reason = '{0}{1} {2}이면 과정 비율에 맞습니다.' -f $intro, $unit, $range
                $kind = 'unconfirmed'; $basis = ''
                if ($null -ne $move) {
                    $kind = 'not_found'; $basis = 'witness'
                    $reason += ' ' + (Get-WitnessText $Model $S $move)
                }
                elseif ($proven) {
                    $kind = 'unavoidable'; $basis = 'exhaustive'
                    if ($spec.kind -eq 'gender') {
                        $reason += ' 이 과정의 배정을 모두 따져 보니, 같은 센터·따로 둘 사람을 더 겹치거나 한 조에 더 몰지 않고는, 또는 다른 조를 남녀 비율 밖으로 만들지 않고는 이 조를 비율에 맞출 수 없습니다.'
                    }
                    else {
                        $reason += ' 이 과정의 배정을 모두 따져 보니, 같은 센터·따로 둘 사람을 더 겹치거나 한 조에 더 몰지 않고는, 남녀를 더 치우치게 하지 않고는, 또는 다른 조의 연령을 비율 밖으로 만들지 않고는 이 조를 비율에 맞출 수 없습니다.'
                    }
                }
                $signature = '{0}|{1}' -f $spec.criterion, $group.No
                if ($state -eq 2) { $signature = '{0}|share|{1}' -f $spec.criterion, $group.No }
                $row = New-Violation $Model $group.No $c $spec.criterion $what $reason $kind $signature
                $row.basis = $basis
                if ($null -ne $move) {
                    $witness = Get-ParticipantWitness $Model $S $move $c
                    $witness.share = $spec.kind
                    $witness.group = $group.No
                    $witnesses[$signature] = $witness
                }
                $rows.Add($row)
            }
        }
        # 기준 4·5: 센터 묶음과 따로 둘 묶음. 조장을 그 조의 첫 사람으로 셉니다.
        foreach ($group in $groups) {
            $unknown = @($group.Members | Where-Object { $_.Center -lt 0 })
            if ($unknown.Count -gt 0) {
                $rows.Add((New-Violation $Model $group.No $c '4' ('센터 모름 {0}명: {1}' -f $unknown.Count, (($unknown | ForEach-Object { $_.Display }) -join ', ')) '센터 칸이 비어 같은 센터인지 검사하지 못했습니다(기준 5도 마찬가지).' 'missing_data' ('4|unknown|{0}' -f $group.No)))
            }
        }
        for ($k = 0; $k -lt $S.K; $k++) {
            if ($k -ge $S.keyGlobal.Count) { break }
            $info = $Model.KeyInfo[$S.keyGlobal[$k]]
            $stats.center_excess_total += $M.keyC[$k]
            $stats.center_excess_minimum += $M.minC[$k]
            # 겹침이 0이면 이 묶음의 줄이 없습니다.
            if ($M.keyC[$k] -eq 0) { continue }
            $leaderGroups = 0
            for ($g = 0; $g -lt $S.G; $g++) { if ($S.lead[$g][$k] -gt 0) { $leaderGroups++ } }
            $people = $M.members[$k]
            # 하한: 조장 배치가 바뀔 수 없으면 지금 조장 자리의 묶음 최소(minC, minQ).
            # 바뀔 수 있으면 이 과정에 반드시 와야 하는 이 묶음 조장(조가 정해진 조장 + Get-ForcedLeaders)만 둔 최소.
            # 목록 조건과 최대 충원을 만족할 때만 반드시 와야 하는 조장 수를 셉니다.
            $mustLead = $leaderGroups
            $lowC = $M.minC[$k]; $lowQ = $M.minQ[$k]
            if (-not $locked) {
                $column = New-Object int[] $S.G
                if ($listBounds) {
                    $freeGroups = 0
                    for ($g = 0; $g -lt $S.G; $g++) {
                        foreach ($leader in $groups[$g].Leaders) {
                            if ((Get-PersonKeys $leader) -notcontains [int]$S.keyGlobal[$k]) { continue }
                            if ($leader.Fixed -eq $groups[$g].No) { $column[$g]++ } else { $freeGroups++ }
                        }
                    }
                    $extra = [Math]::Min((Get-ForcedLeaders $Model $limits $c ([int]$S.keyGlobal[$k])), $freeGroups)
                    for ($g = 0; $g -lt $S.G -and $extra -gt 0; $g++) { if ($column[$g] -eq 0) { $column[$g] = 1; $extra-- } }
                }
                # 목록 전제를 쓸 수 없으면 어느 조장도 반드시 있어야 한다고 세지 않습니다.
                $mustLead = 0
                for ($g = 0; $g -lt $S.G; $g++) { if ($column[$g] -gt 0) { $mustLead++ } }
                $low = Get-OverlapMinimum $people $column $M.total
                $lowC = $low[0]; $lowQ = $low[1]
            }
            $settled = ($balanced -and $M.keyC[$k] -eq $lowC -and $M.keyQ[$k] -eq $lowQ)
            $wide = $null
            if (-not $settled -and -not $locked -and $listBounds -and $allBalanced) {
                # 과정들을 합친 하한: 이 묶음 조장이 어느 과정에든 반드시 놓이는 수를 과정에 가장 싸게 나눈 값과 지금 합이 같은지
                $wide = Get-KeyGlobalBound $Model $limits $pre ([int]$S.keyGlobal[$k]) $globalCache
                if (-not $wide.tight) { $wide = $null }
            }
            # 지금 조장 자리를 고정한 최소/전수로 바로 배제할 수 없으면 직접 옮기기·맞바꾸기를 확인합니다.
            $move = $null
            $witness = $null
            if (-not $fixedProven -and (-not $balanced -or $M.keyC[$k] -ne $M.minC[$k] -or $M.keyQ[$k] -ne $M.minQ[$k])) {
                $move = Find-KeyWitness $S $k
                if ($null -ne $move) {
                    $settled = $false; $wide = $null
                    $witness = Get-ParticipantWitness $Model $S $move $c
                    $witness.key = [int]$S.keyGlobal[$k]
                }
            }
            if ($null -ne $wide) {
                if ($wide.forced -gt 0) {
                    $why = '이 묶음 조장 중 {0}명은 어느 과정이든 조에 두어야 합니다(조장이 조보다 많지 않아 대신할 조장이 없음). 과정마다 이 묶음 참가자가 있어 어디에 두어도 겹치고, 조장도 그 조의 한 사람으로 세면 과정들을 합친 겹침 {1}{2} 가장 적고 지금이 그 배치입니다(기준 4와 5가 맞섬).' -f $wide.forced, $wide.low[0], (Get-Josa ([string]$wide.low[0]) '이' '가')
                }
                else {
                    $why = '과정들을 합쳐 보면 조장을 어느 과정에 두든 이 묶음의 겹침 {0}{1} 가장 적고 지금이 그 배치입니다.' -f $wide.low[0], (Get-Josa ([string]$wide.low[0]) '이' '가')
                }
                $kind = 'unavoidable'
                $basis = 'bound_all'
            }
            elseif ($settled) {
                if ($mustLead -gt 0 -and $people -gt 0) {
                    $why = '이 과정에 이 묶음 참가자가 {0}명, 조가 {1}개이고, 이 묶음 조장 {2}명은 이 과정 조에 둘 수밖에 없습니다(조가 정해졌거나 대신할 조장이 없음). 조장도 그 조의 한 사람으로 세면 겹침 {3}{4} 가장 적고 지금이 그 배치입니다(기준 4와 5가 맞섬: 조장 조에서 빼면 다른 조에 더 몰립니다).' -f $people, $groupTotal, $mustLead, $lowC, (Get-Josa ([string]$lowC) '이' '가')
                }
                elseif ($leaderGroups -gt 0) {
                    $why = '이 과정에 이 묶음 참가자가 {0}명, 조가 {1}개라 조장을 누구로 정하든 겹침 {2}{3} 가장 적고 지금이 그 배치입니다.' -f $people, $groupTotal, $lowC, (Get-Josa ([string]$lowC) '이' '가')
                }
                else {
                    $why = '이 과정에 이 묶음이 {0}명이고 조가 {1}개라 조마다 {2}명까지 겹칠 수밖에 없습니다.' -f $people, $groupTotal, [Math]::Ceiling([double]$people / $groupTotal)
                }
                $kind = 'unavoidable'
                $basis = 'bound'
            }
            else {
                # 하한보다 큽니다. 묶음끼리(한 사람이 센터 묶음과 따로 둘 묶음에 함께 듦), 조 인원 한도, 조장 배치와 얽히면
                # 묶음마다의 최소를 모두 함께 이룰 수 없으므로, 그것만으로 「프로그램이 못 찾음」이라 하지 않습니다.
                if (-not $balanced) {
                    $why = '이 과정의 조 인원 차이가 2명 이상이어서 조 인원이 고른 배치의 최소와 비교할 수 없습니다.'
                }
                elseif ($M.keyC[$k] -gt $M.minC[$k]) {
                    $why = '이 과정에 이 묶음 참가자가 {0}명, 조가 {1}개(같은 묶음 조장이 있는 조 {2}개)라 이 묶음만 보면 겹침을 {3}까지 줄일 수 있는데 지금은 {4}입니다.' -f $people, $groupTotal, $leaderGroups, $M.minC[$k], $M.keyC[$k]
                }
                elseif ($M.keyQ[$k] -gt $M.minQ[$k]) {
                    $why = '이 묶음만 보면 겹침 수는 가장 적지만 한 조에 더 몰려 있습니다.'
                }
                elseif (-not $listBounds) {
                    $why = '지금 조장 자리에서는 이 묶음이 가장 고르게 나뉘었습니다. 조장 목록대로 최대한 채운 배치에서의 최소는 지금 조장 자리에 적용할 수 없습니다.'
                }
                else {
                    $why = '지금 조장 자리에서는 이 묶음이 가장 고르게 나뉘었지만, 이 묶음 조장을 다른 과정 조장이나 남는 조장과 바꾸거나 조장이 없는 다른 과정 조로 옮기면 겹침이 줄 수도 있습니다(조장 {0}명 중 이 과정에 꼭 와야 하는 조장은 {1}명).' -f $leaderGroups, $mustLead
                }
                $basis = ''
                if ($proven) {
                    $kind = 'unavoidable'; $basis = 'exhaustive'
                    $why += ' 이 과정의 배정을 모두 따져 보니, 이 묶음을 더 줄이면 다른 묶음(같은 센터·따로 둘 사이)이 더 겹치거나 한 조에 더 몰립니다(묶음끼리 얽혀 있음).'
                }
                else {
                    $kind = 'unconfirmed'
                    if ($null -ne $move) { $kind = 'not_found'; $basis = 'witness'; $why += ' ' + (Get-WitnessText $Model $S $move) }
                    elseif (-not $locked -and $leaderMovesUsable) {
                        # 조장 맞바꾸기 하나로 과정들의 목표 합이 줄고 이 묶음도 줄어드는 증거
                        $kg = [int]$S.keyGlobal[$k]
                        foreach ($found in (Get-LeaderWitnesses $Model $c $witnessCache)) {
                            $was = $found.keyBefore[$kg]; $now = [long[]]@(0, 0)
                            if ($found.keyAfter.ContainsKey($kg)) { $now = $found.keyAfter[$kg] }
                            if ($null -eq $was -or -not ($now[0] -lt $was[0] -or ($now[0] -eq $was[0] -and $now[1] -lt $was[1]))) { continue }
                            $kind = 'not_found'; $basis = 'leader_witness'; $why += ' ' + (Get-LeaderMoveText $Model $found.move)
                            $witness = @{ kind = 'leader'; course = $c; key = $kg; move = $found.move; assignment = $found.assignment }
                            break
                        }
                    }
                }
            }
            for ($g = 0; $g -lt $S.G; $g++) {
                $group = $groups[$g]
                $x = $S.cnt[$g][$k]
                $same = @($group.Members | Where-Object { $_.Center -eq $S.keyGlobal[$k] -or $_.Apart.Contains($S.keyGlobal[$k]) })
                $names = ($same | ForEach-Object { $_.Display }) -join ', '
                $keyLeaders = @($group.Leaders | Where-Object { $_.Center -eq $S.keyGlobal[$k] -or $_.Apart.Contains($S.keyGlobal[$k]) })
                if ($info.kind -eq 'center') {
                    if ($x -ge 2) {
                        $row = New-Violation $Model $group.No $c '4' ('같은 센터 묶음 「{0}」 {1}명: {2}' -f $info.label, $x, $names) $why $kind ('4|{0}|{1}' -f $group.No, $info.key) ($x - 1)
                        $row.basis = $basis; $rows.Add($row)
                        if ($null -ne $witness) { $witnesses[$row.signature] = $witness }
                    }
                    if ($x -ge 1) {
                        foreach ($leader in $keyLeaders) {
                            if ($leader.Center -ne $S.keyGlobal[$k]) { continue }
                            $row = New-Violation $Model $group.No $c '5' ('조장 {0}(「{1}」){2} 같은 센터 참가자 {3}명: {4}' -f $leader.Display, $info.label, (Get-Josa $leader.Display '과' '와'), $x, $names) $why $kind ('5|{0}|{1}|{2}' -f $group.No, $info.key, $leader.Row) $x
                            $row.basis = $basis; $rows.Add($row)
                            if ($null -ne $witness) { $witnesses[$row.signature] = $witness }
                        }
                    }
                }
                else {
                    $leaderText = ''
                    if ($keyLeaders.Count -gt 0) { $leaderText = ' 조장 ' + (($keyLeaders | ForEach-Object { $_.Display }) -join ', ') + ' 포함' }
                    if ($x -ge 2 -or ($x -ge 1 -and $keyLeaders.Count -gt 0)) {
                        $excess = $x - 1
                        if ($keyLeaders.Count -gt 0) { $excess = $x }
                        $row = New-Violation $Model $group.No $c '4' ('따로 둘 묶음 「{0}」{1} {2}명: {3}' -f $info.label, $leaderText, ($x + $keyLeaders.Count), $names) $why $kind ('4|{0}|{1}' -f $group.No, $info.key) $excess
                        $row.basis = $basis; $rows.Add($row)
                        if ($null -ne $witness) { $witnesses[$row.signature] = $witness }
                    }
                }
            }
        }
        # 기준 5: 조장 없음(조장 목록이 있을 때만), 조장 센터 모름
        foreach ($group in $groups) {
            if ($group.Leaders.Count -eq 0) {
                if (-not $Model.HasLeaderList) { continue }
                $kind = 'unavoidable'
                $why = '조장 목록의 조·과정 조건에 맞는 남는 조장이 없습니다.'
                $signature = '5|none|{0}' -f $group.No
                if ($leaderForGroup.ContainsKey($group.No)) {
                    $l = $leaderForGroup[$group.No]
                    $fit = $Model.Leaders[$l]
                    $kind = 'not_found'
                    $why = '예: 남는 조장 {0}{1} 이 조에 넣을 수 있습니다.' -f $fit.Display, (Get-Josa $fit.Display '을' '를')
                    $witnesses[$signature] = @{ kind = 'fill'; a = $l; to = $group.No }
                }
                $rows.Add((New-Violation $Model $group.No $c '5' '조장 없음' $why $kind $signature))
                continue
            }
            foreach ($leader in $group.Leaders) {
                if ($leader.Center -lt 0) {
                    $rows.Add((New-Violation $Model $group.No $c '5' ('조장 {0} 센터 모름' -f $leader.Display) '조장 목록의 센터가 비어 검사하지 못했습니다.' 'missing_data' ('5|unknown|{0}|{1}' -f $group.No, $leader.Row)))
                }
            }
        }
    }
    foreach ($l in $spare) {
        $leader = $Model.Leaders[$l]
        $signature = '5|spare|{0}' -f $leader.Row
        $kind = 'unavoidable'
        $why = '조장이 없는 조 중 조장 목록의 조·과정 조건에 맞는 곳이 없습니다.'
        if ($emptyCount -eq 0) { $why = '조장이 없는 조가 없습니다.' }
        if ($groupForLeader.ContainsKey($l)) {
            $kind = 'not_found'
            $why = '예: 조장이 없는 {0}조에 넣을 수 있습니다.' -f $groupForLeader[$l]
            $witnesses[$signature] = @{ kind = 'fill'; a = $l; to = $groupForLeader[$l] }
        }
        $rows.Add((New-Violation $Model 0 $leader.Course '5' ('남는 조장 {0}' -f $leader.Display) $why $kind $signature))
    }
    return @{ rows = (Get-SortedViolations $Model $rows); stats = $stats; measures = $measures; witnesses = $witnesses }
}

function Get-SortedViolations($Model, $Rows) {
    # 조 번호 → 기준 → 묶음 이름(서수) 순서. 같은 자리는 검사한 순서 그대로.
    $order = @{ '1' = 1; '인원' = 2; '2' = 4; '3' = 3; '4' = 5; '5' = 6 }
    $items = (Get-Items $Rows)
    $keys = New-Object string[] $items.Count
    for ($i = 0; $i -lt $items.Count; $i++) {
        $no = $items[$i].group_no
        if ($no -lt 0) {
            $first = @($Model.Groups | Where-Object { $_.Course -eq $items[$i].course_index } | Select-Object -First 1)
            $no = 0
            if ($first.Count -gt 0) { $no = $first[0].No }
        }
        elseif ($no -eq 0) { $no = 999 }
        $keys[$i] = '{0:D3}|{1}|{2}|{3:D5}' -f $no, $order[[string]$items[$i].criterion], $items[$i].signature, $i
    }
    [Array]::Sort([Array]$keys, [Array]$items, [Collections.IComparer][StringComparer]::Ordinal)
    $sorted = New-Object System.Collections.Generic.List[object]
    foreach ($item in $items) { $sorted.Add($item) }
    return , $sorted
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
            $list.Add(@([string]$group.No, '조장', $leader.Name, $courseText, $genderText, '', $leader.CenterText, ('조장 {0}' -f $leader.Row), ''))
        }
        for ($p = 0; $p -lt $Model.People.Count; $p++) {
            if ($Model.Assign[$p] -ne $group.No) { continue }
            $person = $Model.People[$p]
            $ageText = @('연령1', '연령2', '모름')[$person.AgeGroup]
            $list.Add(@([string]$group.No, '참가자', $person.Name, $Model.Courses[$person.Course], $person.GenderText, $ageText, $person.CenterText, [string]$person.Row, $person.Division))
        }
    }
    for ($l = 0; $l -lt $Model.Leaders.Count; $l++) {
        if ($Model.LeaderGroup[$l] -gt 0) { continue }
        $leader = $Model.Leaders[$l]
        $courseText = ''
        if ($leader.Course -ge 0) { $courseText = $Model.Courses[$leader.Course] }
        $list.Add(@('남는 조장', '조장', $leader.Name, $courseText, $leader.GenderText, '', $leader.CenterText, ('조장 {0}' -f $leader.Row), ''))
    }
    foreach ($item in $Model.Unassigned) {
        $list.Add(@('배정 못 함', '참가자', $item.name, '', '', '', '', [string]$item.row, $Model.UnassignedDivision[[int]$item.row]))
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
    $counts = [ordered]@{ unavoidable = 0; missing_data = 0; staff_edit = 0; not_found = 0; unconfirmed = 0 }
    foreach ($row in $Rows) { $counts[$row.kind]++ }
    return $counts
}

function Get-DraftMarkdown($Model, $Summary, $Check, [string]$RoundName, [string]$VersionName, $Info, $Changes) {
    $lines = New-Object System.Collections.Generic.List[string]
    $rows = (Get-Items $Check.rows)
    $kinds = Get-KindCounts $rows
    $real = $kinds.unavoidable + $kinds.staff_edit + $kinds.not_found + $kinds.unconfirmed
    $lines.Add(('# {0} 조 배정 초안 {1}' -f $RoundName, $VersionName))
    $lines.Add('')
    $lines.Add(('**결론**: 참가자 {0}명을 {1}개 조로 나눴습니다. 기준 어긋남 {2}건(피할 수 없음 {3}, 더 고르게 하지 못함(추정) {4}, 직원 수정 때문 {5}, 프로그램이 못 찾음 {6}), 자료 부족 {7}건, 배정 못 한 사람 {8}명.' -f
        $Model.People.Count, $Model.Groups.Count, $real, $kinds.unavoidable, $kinds.unconfirmed, $kinds.staff_edit, $kinds.not_found, $kinds.missing_data, $Model.Unassigned.Count))
    if (-not $Model.HasLeaderList) { $lines.Add(''); $lines.Add('조장 목록 없음 — 기준 5는 검사하지 않음.') }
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
    if ($Info.roster_change) {
        $change = $Info.roster_change
        $lines.Add('')
        $lines.Add(('앞 확정 {0}과 비교해 조 이동 {1}명, 추가 {2}명, 제외 {3}명, 분반 변경 {4}명입니다.' -f
            $change.previous_version, $change.moved, $change.added, $change.removed, $change.division_changed))
        foreach ($item in $change.moved_rows) { $lines.Add(('- 명단 {0}행 {1}조 → {2}조' -f $item.row, $item.from, $item.to)) }
        if ($change.added) { $lines.Add(('- 추가한 현재 명단 행 {0}' -f ($change.added_rows -join ', '))) }
        if ($change.removed) { $lines.Add(('- 제외한 앞 명단 행 {0}' -f ($change.removed_previous_rows -join ', '))) }
        if ($change.division_changed) { $lines.Add(('- 분반이 달라진 현재 명단 행 {0}' -f ($change.division_changed_rows -join ', '))) }
        $lines.Add(('조장 이동 {0}명, 추가 {1}명, 제외 {2}명입니다.' -f $change.leader_moved, $change.leader_added, $change.leader_removed))
    }
    if ($Changes) {
        $lines.Add('')
        $lines.Add('## 이번 수정')
        $lines.Add('')
        foreach ($edit in $Changes.edits) { $lines.Add('- ' + $edit) }
        foreach ($moved in $Changes.moved) { $lines.Add(('- 옮긴 사람: {0} {1}조 → {2}' -f $moved.name, $moved.from, $moved.to)) }
        $lines.Add(('- 이번 수정으로 생긴 어긋남 {0}건, 없어진 어긋남 {1}건, 분류가 바뀐 줄 {2}건' -f @($Changes.new_violations).Count, @($Changes.resolved_violations).Count, @($Changes.reclassified).Count))
        foreach ($item in $Changes.new_violations) { $lines.Add('  - 생김: ' + $item) }
        foreach ($item in $Changes.resolved_violations) { $lines.Add('  - 없어짐: ' + $item) }
        foreach ($item in $Changes.reclassified) { $lines.Add('  - 분류 바뀜: ' + $item) }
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
    $events = @(Get-ChildItem -LiteralPath $dir -Force | Where-Object { $_.Name -cmatch '\A[0-9]{8}\.json\z' })
    $events = @($events | ForEach-Object { $_ })
    $eventNames = [string[]]@($events | ForEach-Object { $_.Name })
    $eventArray = [object[]]$events
    [Array]::Sort([Array]$eventNames, [Array]$eventArray, [Collections.IComparer][StringComparer]::Ordinal)
    $events = $eventArray
    $state = $null
    $confirmed = New-Object System.Collections.Generic.List[object]
    $versions = @{}
    for ($i = 0; $i -lt $events.Count; $i++) {
        if ($events[$i].Name -cne ('{0:D8}.json' -f ($i + 1))) { Stop-Group 'history_invalid' }
        $prior = $state
        $state = (Read-JsonFile $events[$i].FullName 'history_invalid').value
        if ($state.phase -cnotin @('pending', 'confirmed', 'cancelled', 'invalidated') -or
            $state.version -cnotmatch '\Av[0-9]{3}\z' -or $state.digest -cnotmatch '\A[A-F0-9]{64}\z') { Stop-Group 'history_invalid' }
        if ($state.phase -ceq 'pending') {
            if ($versions.ContainsKey($state.version) -or ($prior -and $script:Ord.Compare($state.version, $prior.version) -le 0)) {
                Stop-Group 'history_invalid'
            }
            $versions[$state.version] = $state.digest
        }
        elseif (-not $prior -or $prior.phase -cne 'pending' -or $state.version -cne $prior.version -or $state.digest -cne $prior.digest) {
            Stop-Group 'history_invalid'
        }
        if ($state.phase -ceq 'confirmed') {
            if ($state.confirmed.version -cne $state.version -or $state.confirmed.digest -cne $state.digest) { Stop-Group 'history_invalid' }
            $confirmed.Add($state)
        }
        elseif ($confirmed.Count -gt 0) {
            $anchor = $confirmed[$confirmed.Count - 1].confirmed
            if ($state.confirmed.version -cne $anchor.version -or $state.confirmed.digest -cne $anchor.digest -or
                $state.confirmed.receipt_sha256 -cne $anchor.receipt_sha256) { Stop-Group 'history_invalid' }
        }
        elseif ($state.confirmed) { Stop-Group 'history_invalid' }
    }
    return @{ dir = $dir; count = $events.Count; state = $state; confirmed_history = $confirmed; versions = $versions }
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
    if ((Get-FileStamp $path).sha256 -cne $file.hash) { Stop-Group 'source_changed_during_run' }
    return @{ lines = ($text -split "\r\n|\n|\r"); stamp = [ordered]@{ sha256 = $file.hash; size = $file.size } }
}

function Get-Inputs([string]$Work, [string]$RoundName, $Paths, [string]$EventText) {
    $config = Read-GroupConfig $Work
    $event = Get-EventDate $EventText
    if (-not $Paths.roster) { Stop-Group 'invalid_arguments' }
    $rosterPath = Assert-InputPath $Paths.roster
    $rosterTable = Read-SourceTable $rosterPath $Paths.roster_sheet $Paths.columns '명단' $config @('name', 'gender', 'birth', 'birth_year', 'age', 'course', 'center', 'status', 'apart', 'division')
    $leaderTable = $null
    $leaderPath = ''
    if ($Paths.leaders) {
        $leaderPath = Assert-InputPath $Paths.leaders
        $leaderTable = Read-SourceTable $leaderPath $Paths.leaders_sheet $Paths.leader_columns '조장 목록' $config @('name', 'center', 'gender', 'course', 'group', 'status', 'apart')
    }
    $apart = Read-ApartFile $Work $RoundName
    $model = New-Model $config $rosterTable $leaderTable $event.date $apart.lines
    return @{
        config = $config; event = $event; roster = $rosterTable; leaders = $leaderTable; apart = $apart; model = $model
        roster_path = $rosterPath; leader_path = $leaderPath
    }
}

function Assert-SourcesUnchanged($Inputs, [string]$Work, [string]$RoundName) {
    $after = Get-FileStamp $Inputs.roster_path
    if ($after.sha256 -cne $Inputs.roster.stamp.sha256) { Stop-Group 'source_changed_during_run' }
    $result = [ordered]@{ roster = $after; leaders = $null }
    if ($Inputs.leaders) {
        $leaderAfter = Get-FileStamp $Inputs.leader_path
        if ($leaderAfter.sha256 -cne $Inputs.leaders.stamp.sha256) { Stop-Group 'source_changed_during_run' }
        $result.leaders = $leaderAfter
    }
    $configAfter = Read-GroupConfig $Work
    $apartAfter = Read-ApartFile $Work $RoundName
    if ($configAfter.source -cne $Inputs.config.source -or $configAfter.sha256 -cne $Inputs.config.sha256 -or
        $apartAfter.stamp.sha256 -cne $Inputs.apart.stamp.sha256) { Stop-Group 'source_changed_during_run' }
    return $result
}

function Get-InputRecord($Inputs) {
    $leaders = $null
    if ($Inputs.leaders) {
        $leaders = [ordered]@{
            sha256 = $Inputs.leaders.stamp.sha256; size = $Inputs.leaders.stamp.size; sheet = $Inputs.leaders.sheet
            header_row = $Inputs.leaders.header_row; columns = $Inputs.leaders.columns; unread_columns = $Inputs.leaders.unread_columns
            confirm_columns = $Inputs.leaders.confirm_columns
        }
    }
    return [ordered]@{
        roster = [ordered]@{
            sha256 = $Inputs.roster.stamp.sha256; size = $Inputs.roster.stamp.size; sheet = $Inputs.roster.sheet
            header_row = $Inputs.roster.header_row; columns = $Inputs.roster.columns; unread_columns = $Inputs.roster.unread_columns
            confirm_columns = $Inputs.roster.confirm_columns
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

# 확정 조편성표와 지금 명단의 네 칸을 비교합니다. 행 번호는 각 버전에서 위치를 알릴 때만 씁니다.
function Get-RosterIdentity([string]$Name, [string]$Center, [string]$Course, [string]$Gender) {
    return ConvertTo-StableJson @($Name, $Center, $Course, $Gender)
}

function Join-ConfirmedPeople($Before, $After, [string]$Role) {
    $oldByKey = [System.Collections.Generic.Dictionary[string,object]]::new($script:Ord)
    $newByKey = [System.Collections.Generic.Dictionary[string,object]]::new($script:Ord)
    foreach ($side in @(@{ list = $Before; map = $oldByKey; label = 'previous_rows' }, @{ list = $After; map = $newByKey; label = 'rows' })) {
        foreach ($person in $side.list) {
            if ($side.map.ContainsKey($person.key)) {
                $detail = @{ role = $Role }
                $detail[$side.label] = @($side.map[$person.key].row, $person.row)
                Stop-Group 'ambiguous_roster_change' $detail
            }
            $side.map[$person.key] = $person
        }
    }
    $matched = @{}
    $removed = @($Before | Where-Object { -not $newByKey.ContainsKey($_.key) })
    $added = @($After | Where-Object { -not $oldByKey.ContainsKey($_.key) })
    $unmatchedNames = @{}
    foreach ($person in $removed) {
        if (-not $unmatchedNames.ContainsKey($person.name_key)) {
            $unmatchedNames[$person.name_key] = New-Object System.Collections.Generic.List[int]
        }
        $unmatchedNames[$person.name_key].Add($person.row)
    }
    foreach ($person in $added) {
        if ($unmatchedNames.ContainsKey($person.name_key)) {
            $rows = @($added | Where-Object { $_.name_key -ceq $person.name_key } | ForEach-Object { $_.row })
            Stop-Group 'ambiguous_roster_change' @{ role = $Role; rows = $rows; previous_rows = $unmatchedNames[$person.name_key].ToArray() }
        }
    }
    foreach ($person in $After) {
        if ($oldByKey.ContainsKey($person.key)) { $matched[$person.index] = $oldByKey[$person.key] }
    }
    return @{ matched = $matched; added = $added; removed = $removed }
}

function Get-ConfirmedPeople($Model, $Previous) {
    $people = New-Object System.Collections.Generic.List[object]
    $leaders = New-Object System.Collections.Generic.List[object]
    foreach ($row in $Previous.csv_rows) {
        $isLeader = $row.'역할' -ceq '조장'
        if ($row.'조' -ceq '배정 못 함') { continue }
        $rowNo = [int]($row.'명단 행' -replace '^조장 ', '')
        # 앞 조편성표에서 수식 방지용으로 붙인 작은따옴표와 원래 들어 있던 작은따옴표를 구별할 수 없습니다.
        foreach ($value in @($row.'이름', $row.'센터', $row.'과정', $row.'성별')) {
            if ($value -cmatch "^'[=+@-]") {
                Stop-Group 'ambiguous_roster_change' @{ role = $row.'역할'; previous_rows = @($rowNo) }
            }
        }
        $no = 0
        if ($row.'조' -cmatch '\A\d+\z') { $no = [int]$row.'조' }
        $entry = @{ key = (Get-RosterIdentity $row.'이름' $row.'센터' $row.'과정' $row.'성별')
            name_key = (ConvertTo-HeaderKey $row.'이름'); row = $rowNo; group = $no; division = [string]$row.'분반' }
        if ($isLeader) { $leaders.Add($entry) } else { $people.Add($entry) }
    }
    $after = @{}
    foreach ($role in @('People', 'Leaders')) {
        $list = New-Object System.Collections.Generic.List[object]
        $holders = $Model[$role]
        for ($i = 0; $i -lt $holders.Count; $i++) {
            $person = $holders[$i]
            $course = ''
            if ($person.Course -ge 0) { $course = $Model.Courses[$person.Course] }
            $list.Add(@{ key = (Get-RosterIdentity $person.Name $person.CenterText $course $person.GenderText)
                name_key = (ConvertTo-HeaderKey $person.Name); row = [int]$person.Row; index = $i; division = [string]$person.Division })
        }
        $after[$role] = $list
    }
    return @{ people = (Join-ConfirmedPeople $people $after.People '참가자'); leaders = (Join-ConfirmedPeople $leaders $after.Leaders '조장') }
}

function Get-ContinuationDecision($Model, $Previous) {
    if ($script:Opt.Groups -or $script:Opt.GroupSize -ne 0) {
        return Get-GroupDecision $Model $script:Opt.Groups $script:Opt.GroupSize
    }
    $counts = Get-CourseCounts $Model
    $oldCounts = [System.Collections.Generic.Dictionary[string,int]]::new($script:Ord)
    foreach ($item in $Previous.review.decision.by_course) { $oldCounts[[string]$item.course] = [int]$item.groups }
    $groups = New-Object int[] $counts.Count
    for ($c = 0; $c -lt $groups.Count; $c++) {
        if ($counts[$c] -eq 0) { continue }
        $key = $Model.Courses[$c]
        if ($oldCounts[$key] -gt 0) { $groups[$c] = [Math]::Min($oldCounts[$key], $counts[$c]) }
        else { $groups[$c] = [int][Math]::Ceiling([double]$counts[$c] / $Model.Config.default_group_size) }
    }
    if (($groups | Measure-Object -Sum).Sum -gt 99) { Stop-Group 'invalid_groups' }
    return @{ groups = $groups; basis = '직전 확정의 과정별 조 수를 유지하고 인원이 부족하거나 새 과정이 있으면 조정' }
}

function Set-ContinuationAssignment($Model, $Previous, $Links, [int[]]$PerCourse) {
    $counts = Get-CourseCounts $Model
    $oldGroups = @{}
    $highWater = [int]$Previous.review.settings.group_number_high_water
    foreach ($layout in (Get-Items $Previous.review.assignment.groups)) {
        $no = [int]$layout[0]
        $highWater = [Math]::Max($highWater, $no)
        $course = $Previous.review.decision.by_course[[int]$layout[1]].course
        $oldGroups[$no] = @{ No = $no; CourseName = $course; Incumbents = (New-Object System.Collections.Generic.List[int]); HasLeader = 0 }
    }
    foreach ($old in $Links.leaders.matched.Values) {
        if ($oldGroups.ContainsKey($old.group)) { $oldGroups[$old.group].HasLeader = 1 }
    }
    for ($p = 0; $p -lt $Model.People.Count; $p++) {
        $old = $Links.people.matched[$p]
        if (-not $old -or -not $oldGroups.ContainsKey($old.group)) { continue }
        $group = $oldGroups[$old.group]
        if ($group.CourseName -ceq $Model.Courses[$Model.People[$p].Course]) { $group.Incumbents.Add($p) }
    }

    $Model.Assign = New-Object int[] $Model.People.Count
    $Model.Groups.Clear()
    for ($c = 0; $c -lt $PerCourse.Count; $c++) {
        $wanted = $PerCourse[$c]
        if ($wanted -eq 0) { continue }
        $floor = [int][Math]::Floor([double]$counts[$c] / $wanted)
        $extra = $counts[$c] % $wanted
        $ceiling = $floor + [int]($extra -gt 0)
        $key = $Model.Courses[$c]
        # 남길 조 수가 줄면 기존 인원을 가장 많이 수용할 조부터 남깁니다.
        $kept = @($oldGroups.Values | Where-Object { $_.CourseName -ceq $key } | Sort-Object -Property @(
            @{ Expression = { [Math]::Min($ceiling, $_.Incumbents.Count) }; Descending = $true },
            @{ Expression = { $_.HasLeader }; Descending = $true }, @{ Expression = { $_.No } }) | Select-Object -First $wanted)
        while ($kept.Count -lt $wanted) {
            $highWater++
            if ($highWater -gt 99) { Stop-Group 'invalid_groups' }
            $kept += @{ No = $highWater; Incumbents = (New-Object System.Collections.Generic.List[int]) }
        }

        # 올림 정원은 기존 인원이 한 명 더 남을 수 있는 조에 먼저 줍니다.
        $ordered = @($kept | Sort-Object -Property @(
            @{ Expression = { $_.Incumbents.Count -gt $floor }; Descending = $true }, @{ Expression = { $_.No } }))
        $vacancies = New-Object System.Collections.Generic.Queue[int]
        for ($g = 0; $g -lt $ordered.Count; $g++) {
            $group = $ordered[$g]
            $cap = $floor + [int]($g -lt $extra)
            $keptCount = [Math]::Min($cap, $group.Incumbents.Count)
            for ($i = 0; $i -lt $keptCount; $i++) { $Model.Assign[$group.Incumbents[$i]] = $group.No }
            for ($i = $keptCount; $i -lt $cap; $i++) { $vacancies.Enqueue($group.No) }
            $Model.Groups.Add(@{ No = $group.No; Course = $c; Cap = $cap })
        }
        for ($p = 0; $p -lt $Model.People.Count; $p++) {
            if ($Model.People[$p].Course -eq $c -and $Model.Assign[$p] -eq 0) { $Model.Assign[$p] = $vacancies.Dequeue() }
        }
    }
    $orderedGroups = @($Model.Groups | Sort-Object -Property { $_.No })
    $Model.Groups.Clear()
    foreach ($group in $orderedGroups) { $Model.Groups.Add($group) }
    $Model.GroupNumberHighWater = $highWater
    $preferred = @{}
    foreach ($l in $Links.leaders.matched.Keys) { $preferred[$l] = $Links.leaders.matched[$l].group }
    Set-LeaderPlacement $Model $preferred
}

function Get-RosterChangeRecord($Model, $Previous, $Links, $PreviousChange = $null) {
    $moved = New-Object System.Collections.Generic.List[object]
    $divisionRows = New-Object System.Collections.Generic.List[int]
    $groupCourse = Get-CourseOfNo $Model
    $priorMoves = @{}
    if ($PreviousChange) { foreach ($item in $PreviousChange.moved_rows) { $priorMoves[[int]$item.row] = $item } }
    foreach ($p in ($Links.people.matched.Keys | Sort-Object)) {
        $old = $Links.people.matched[$p]
        $row = $Model.People[$p].Row
        if ($old.group -ne $Model.Assign[$p]) {
            $reason = 'balance'
            if (-not $groupCourse.ContainsKey([int]$old.group)) { $reason = 'group_removed' }
            elseif ($groupCourse[[int]$old.group] -ne $Model.People[$p].Course) { $reason = 'course' }
            if ($PreviousChange) {
                if ($priorMoves.ContainsKey($row) -and $priorMoves[$row].to -eq $Model.Assign[$p]) { $reason = $priorMoves[$row].reason }
                else { $reason = 'staff_edit' }
            }
            $moved.Add([ordered]@{ row = $row; previous_row = $old.row; from = $old.group; to = $Model.Assign[$p]; reason = $reason })
        }
        if ($old.division -cne $Model.People[$p].Division) { $divisionRows.Add($row) }
    }
    $leaderMoves = New-Object System.Collections.Generic.List[object]
    foreach ($l in ($Links.leaders.matched.Keys | Sort-Object)) {
        $old = $Links.leaders.matched[$l]
        if ($old.group -ne $Model.LeaderGroup[$l]) {
            $leaderMoves.Add([ordered]@{ row = $Model.Leaders[$l].Row; previous_row = $old.row; from = $old.group; to = $Model.LeaderGroup[$l] })
        }
    }
    return [ordered]@{
        previous_version = $Previous.version; previous_digest = $Previous.digest
        moved = $moved.Count; added = $Links.people.added.Count; removed = $Links.people.removed.Count; division_changed = $divisionRows.Count
        moved_rows = $moved.ToArray()
        added_rows = @($Links.people.added | ForEach-Object { $_.row } | Sort-Object)
        removed_previous_rows = @($Links.people.removed | ForEach-Object { $_.row } | Sort-Object)
        division_changed_rows = @($divisionRows.ToArray() | Sort-Object)
        leader_moved = $leaderMoves.Count; leader_added = $Links.leaders.added.Count; leader_removed = $Links.leaders.removed.Count
        leader_moved_rows = $leaderMoves.ToArray()
        leader_added_rows = @($Links.leaders.added | ForEach-Object { $_.row } | Sort-Object)
        leader_removed_previous_rows = @($Links.leaders.removed | ForEach-Object { $_.row } | Sort-Object)
    }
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

# 조장 교체 증거는 당시 다시 나눈 참가자 배치까지 포함합니다. 앞 버전에서도 같은 조장을
# 같은 자리에서 움직일 수 있고, 같은 참가자를 배치해서 목표와 묶음이 함께 줄어드는지 봅니다.
function Test-PreviousLeaderWitness($Model, $Witness) {
    $move = $Witness.move
    if ($Model.LeaderGroup[$move.a] -ne $move.groupA) { return $false }
    if ($move.b -ge 0) {
        if ($Model.LeaderGroup[$move.b] -ne $move.groupB) { return $false }
    }
    elseif ($Model.LeaderGroup -contains $move.groupB) { return $false }

    $trial = $Model.Clone()
    $trial.LeaderGroup = [int[]]$Model.LeaderGroup.Clone()
    $trial.LeaderGroup[$move.a] = $move.groupB
    if ($move.b -ge 0) { $trial.LeaderGroup[$move.b] = $move.groupA }
    $trial.Assign = $Witness.assignment
    $before = New-Object long[] 6
    $after = New-Object long[] 6
    $keyBetter = $false
    foreach ($c in $move.courses) {
        $old = Get-ModelCourseState $Model $c
        $new = Get-ModelCourseState $trial $c
        # 조장 교체에 닿는 과정에서만 같은 참가자를 다시 나눌 수 있는지 확인합니다.
        if ($old.n -ne $new.n -or (Compare-Vector $old.members $new.members) -ne 0) { return $false }
        $v0 = Get-StateVector $old
        $v1 = Get-StateVector $new
        for ($i = 0; $i -lt 6; $i++) { $before[$i] += $v0[$i]; $after[$i] += $v1[$i] }
        if ($c -ne $Witness.course) { continue }
        $k0 = [Array]::IndexOf($old.keyGlobal, [int]$Witness.key)
        if ($k0 -lt 0) { continue }
        $k1 = [Array]::IndexOf($new.keyGlobal, [int]$Witness.key)
        $oldKeys = Get-CourseMeasure $old
        $newPair = [long[]]@(0, 0)
        if ($k1 -ge 0) {
            $newKeys = Get-CourseMeasure $new
            $newPair = [long[]]@($newKeys.keyC[$k1], $newKeys.keyQ[$k1])
        }
        $keyBetter = ((Compare-Vector $newPair ([long[]]@($oldKeys.keyC[$k0], $oldKeys.keyQ[$k0]))) -lt 0)
    }
    return ($keyBetter -and (Compare-Vector $after $before) -lt 0)
}

function Test-PreviousWitness($Model, $Witness, $CourseStates) {
    if ($Witness.kind -ceq 'fill') {
        $g = Get-GroupIndexByNo $Model $Witness.to
        return ($g -ge 0 -and $Model.LeaderGroup[$Witness.a] -eq 0 -and $Model.LeaderGroup -notcontains $Witness.to -and
            (Test-LeaderFitsGroup $Model.Leaders[$Witness.a] $Model.Groups[$g]))
    }
    if ($Witness.kind -ceq 'leader') { return (Test-PreviousLeaderWitness $Model $Witness) }

    if ($Model.Assign[$Witness.a] -ne $Witness.from) { return $false }
    $b = -1
    if ($Witness.b -ge 0 -and $Model.Assign[$Witness.b] -ne $Witness.to) { return $false }
    $c = [int]$Witness.course
    if (-not $CourseStates.ContainsKey($c)) { $CourseStates[$c] = Get-ModelCourseState $Model $c }
    $S = $CourseStates[$c]
    $a = [Array]::IndexOf($S.members, [int]$Witness.a)
    $to = $S.localOf[[int]$Witness.to]
    if ($Witness.b -ge 0) { $b = [Array]::IndexOf($S.members, [int]$Witness.b) }
    elseif ($S.size[$S.pg[$a]] -ne $S.size[$to] + 1) { return $false }
    if ($Witness.share) { return (Test-ShareMoveBetter $S $S.localOf[[int]$Witness.group] $Witness.share $a $b $to) }
    $k = [Array]::IndexOf($S.keyGlobal, [int]$Witness.key)
    return ($k -ge 0 -and (Test-KeyMoveBetter $S $k $a $b $to))
}

# 직원 수정 뒤 버전에서 「초안과 같은 배치」로 돌아온 과정들. 그 과정의 조에 있는 참가자(명단 행)와 조장(조장 목록 행)이
# 조마다 초안과 모두 같을 때만입니다(조 번호와 과정의 짝도 같아야 함). 다른 과정의 사람·조장이 이 과정 조에 들어왔거나,
# 이 과정 사람·조장이 다른 조로 갔으면 같지 않습니다. 초안이 없거나 읽은 초안에 직원 수정 기록이 있으면 빈 표를 돌려줍니다.
function Get-DraftSameCourses($Model, $Draft) {
    $same = @{}
    if ($null -eq $Draft -or $null -eq $Draft.review -or $null -eq $Draft.review.assignment) { return $same }
    if ((Get-Items $Draft.review.edit_history).Count -gt 0) { return $same }
    $courseOfNo = @{}
    foreach ($group in $Model.Groups) { $courseOfNo[[int]$group.No] = [int]$group.Course }
    $draftGroups = Get-Items $Draft.review.assignment.groups
    if ($draftGroups.Count -ne $Model.Groups.Count) { return $same }
    foreach ($item in $draftGroups) {
        $parts = Get-Items $item
        if (-not $courseOfNo.ContainsKey([int]$parts[0]) -or $courseOfNo[[int]$parts[0]] -ne [int]$parts[1]) { return $same }
    }
    $draftPeople = @{}
    foreach ($pair in (Get-Items $Draft.review.assignment.participants)) { $draftPeople[[int]$pair[0]] = [int]$pair[1] }
    $draftLeaders = @{}
    foreach ($pair in (Get-Items $Draft.review.assignment.leaders)) { $draftLeaders[[int]$pair[0]] = [int]$pair[1] }
    if ($draftPeople.Count -ne $Model.People.Count -or $draftLeaders.Count -ne $Model.Leaders.Count) { return $same }
    for ($c = 0; $c -lt $Model.Courses.Count; $c++) { $same[$c] = $true }
    $mark = {
        param($Then, $Now)
        if ($Then -eq $Now) { return }
        foreach ($no in @($Then, $Now)) { if ($no -gt 0 -and $courseOfNo.ContainsKey([int]$no)) { $same.Remove($courseOfNo[[int]$no]) } }
    }
    for ($p = 0; $p -lt $Model.People.Count; $p++) {
        $row = [int]$Model.People[$p].Row
        if (-not $draftPeople.ContainsKey($row)) { $same.Clear(); return $same }
        & $mark $draftPeople[$row] ([int]$Model.Assign[$p])
    }
    for ($l = 0; $l -lt $Model.Leaders.Count; $l++) {
        $row = [int]$Model.Leaders[$l].Row
        if (-not $draftLeaders.ContainsKey($row)) { $same.Clear(); return $same }
        & $mark $draftLeaders[$row] ([int]$Model.LeaderGroup[$l])
    }
    return $same
}

function Set-EditClassification($Model, $Check, $Previous, $EditHistory, [string]$VersionName, $Draft = $null) {
    $prefix = $VersionName
    $courseOfNo = @{}
    foreach ($group in $Model.Groups) { $courseOfNo[[int]$group.No] = [int]$group.Course }
    $nowCourses = @{}
    $courseEdits = @{}
    $nowLabels = New-Object System.Collections.Generic.List[string]
    $origin = @{}
    foreach ($item in (Get-Items $EditHistory)) {
        $label = [string]$item.label
        $isNow = $label.StartsWith($prefix + ' ', [StringComparison]::Ordinal)
        if ($isNow -and -not $nowLabels.Contains($label)) { $nowLabels.Add($label) }
        foreach ($no in (Get-Items $item.groups)) {
            if (-not $courseOfNo.ContainsKey([int]$no)) { continue }
            $course = $courseOfNo[[int]$no]
            if (-not $courseEdits.ContainsKey($course)) { $courseEdits[$course] = New-Object System.Collections.Generic.List[string] }
            if (-not $courseEdits[$course].Contains($label)) { $courseEdits[$course].Add($label) }
            if ($isNow) { $nowCourses[$course] = $true }
        }
        $moves = $null
        if ($item -is [System.Collections.IDictionary]) { if ($item.Contains('leaders')) { $moves = $item['leaders'] } }
        elseif ($null -ne $item.PSObject.Properties['leaders']) { $moves = $item.leaders }
        foreach ($move in (Get-Items $moves)) {
            # Get-Items 는 배열을 한 덩이로 돌려주므로 @( ) 로 다시 싸지 않습니다(싸면 칸이 하나가 됨).
            $parts = Get-Items $move
            if ($parts.Count -lt 3) { continue }
            if (-not $origin.ContainsKey([int]$parts[0])) { $origin[[int]$parts[0]] = [int]$parts[1] }
        }
    }
    # 처음 자리와 지금 자리가 다른 조장의 묶음 줄(확인 이름)
    $movedLines = @{}
    for ($l = 0; $l -lt $Model.Leaders.Count; $l++) {
        $leader = $Model.Leaders[$l]
        $no = [int]$Model.LeaderGroup[$l]
        if (-not $origin.ContainsKey([int]$leader.Row) -or $origin[[int]$leader.Row] -eq $no -or $no -le 0) { continue }
        foreach ($kid in (Get-PersonKeys $leader)) {
            $info = $Model.KeyInfo[$kid]
            $movedLines[('4|{0}|{1}' -f $no, $info.key)] = $true
            $movedLines[('5|{0}|{1}|{2}' -f $no, $info.key, $leader.Row)] = $true
        }
    }
    $old = @{}
    foreach ($row in (Get-Items $Previous.review.violations)) { $old[[string]$row.signature] = $row }
    # 초안과 같은 배치로 돌아온 과정(그 과정 조의 참가자와 조장이 초안과 모두 같음)과 초안의 줄(검수 r5 권장 1)
    $draftSame = Get-DraftSameCourses $Model $Draft
    $draftRows = @{}
    if ($draftSame.Count -gt 0) { foreach ($row in (Get-Items $Draft.review.violations)) { $draftRows[[string]$row.signature] = $row } }
    $previousModel = $null
    $previousStates = @{}
    foreach ($row in $Check.rows) {
        if ($row.kind -ceq 'missing_data') { continue }
        $course = [int]$row.course_index
        $labels = ($nowLabels -join ', ')
        if ($courseEdits.ContainsKey($course)) { $labels = ($courseEdits[$course] -join ', ') }
        $before = $null
        if ($old.ContainsKey([string]$row.signature)) { $before = $old[[string]$row.signature] }
        $sameLine = ($null -ne $before -and [string]$before.what -ceq $row.what)
        # 다른 과정이 바뀌어도 빈 조와 남는 조장 사이에 새 짝이 생기거나, 전체 배정을 더 고르게 할 길이 생길 수 있습니다.
        $newlyPossible = ($sameLine -and $before.kind -ceq 'unavoidable' -and $row.kind -ceq 'not_found' -and $nowLabels.Count -gt 0)
        if ($newlyPossible) {
            $witness = $Check.witnesses[[string]$row.signature]
            # 앞 배정에서 같은 수가 이미 더 나았다면 예는 보여 주되 이번 수정을 원인으로 붙이지 않습니다.
            if ($null -eq $witness -or $null -eq $Previous.review.assignment) { continue }
            if ($null -eq $previousModel) {
                $previousModel = $Model.Clone()
                Restore-Layout $previousModel $Previous.review
                Read-VersionAssignment $previousModel $Previous.review
            }
            if (Test-PreviousWitness $previousModel $witness $previousStates) { continue }
            $labels = ($nowLabels -join ', ')
        }
        if ($movedLines.ContainsKey([string]$row.signature)) {
            if ($sameLine -and [string]$before.kind -ceq 'staff_edit') { Set-ViolationKind $row 'staff_edit' ([string]$before.edit) }
            else { Set-ViolationKind $row 'staff_edit' $labels }
            continue
        }
        # 직원이 고쳤다가 초안 배치로 되돌린 과정: 초안에 같은 줄(확인 이름과 무엇이)이 있으면 초안의 분류를 잇습니다.
        # 「피할 수 없음」은 이 버전 검사도 「피할 수 없음」일 때만(다시 증명될 때만), 「못 찾음」은 이 버전에서 증거를 다시 찾을 때만
        # 잇습니다(L3-b). 초안의 「추정」도 앞에서 불가였다가 이번 수정으로 가능해진 증거까지 덮지는 않습니다.
        if ($draftSame.ContainsKey($course) -and $draftRows.ContainsKey([string]$row.signature)) {
            $draftRow = $draftRows[[string]$row.signature]
            if ([string]$draftRow.what -ceq $row.what) {
                $draftKind = [string]$draftRow.kind
                $inherit = ''
                if ($draftKind -ceq 'unavoidable') { if ($row.kind -ceq 'unavoidable') { $inherit = 'unavoidable' } }
                elseif ($draftKind -ceq 'not_found' -or ($draftKind -ceq 'unconfirmed' -and -not $newlyPossible)) {
                    $inherit = 'unconfirmed'
                    if ($row.kind -ceq 'not_found') { $inherit = 'not_found' }
                }
                if ($inherit) {
                    if ($inherit -cne $row.kind) { Set-ViolationKind $row $inherit '' }
                    continue
                }
            }
        }
        if ($null -eq $before) {
            if ($labels) { Set-ViolationKind $row 'staff_edit' $labels }
            continue
        }
        if ($newlyPossible) {
            Set-ViolationKind $row 'staff_edit' $labels
            continue
        }
        $keep = @('not_found', 'unconfirmed', 'staff_edit') -ccontains [string]$before.kind
        # 「프로그램이 못 찾음」은 이 버전에서 다시 찾은 증거가 있을 때만 이어받습니다. 없으면 「더 고르게 하지 못함(추정)」.
        $keptKind = ''
        if ($keep) {
            $keptKind = [string]$before.kind
            if ($keptKind -ceq 'not_found' -and $row.kind -cne 'not_found') { $keptKind = 'unconfirmed' }
            elseif ($keptKind -ceq 'unconfirmed' -and $row.kind -ceq 'not_found') { $keptKind = 'not_found' }
        }
        if ($nowCourses.ContainsKey($course)) {
            if ($sameLine -and $keep) { Set-ViolationKind $row $keptKind ([string]$before.edit) }
            elseif ($sameLine -and [string]$before.kind -ceq $row.kind) { }
            else { Set-ViolationKind $row 'staff_edit' $labels }
        }
        elseif ($keep) { Set-ViolationKind $row $keptKind ([string]$before.edit) }
    }
}

function Build-Version($Work, [string]$RoundName, $Inputs, $Model, $Decision, $Previous, $Changes, $EditHistory, [string]$BaseVersion) {
    $roundDir = Get-ResultRoundDir $Work $RoundName $true
    $versionName = Get-NextVersionName $roundDir
    if (-not $BaseVersion) { $BaseVersion = $versionName }
    $check = Test-GroupCriteria $Model
    if ($Previous -and (Get-Items $EditHistory).Count -gt 0) {
        Set-EditClassification $Model $check $Previous $EditHistory $versionName $Inputs.base_review
    }
    $summary = Get-Summary $Model $check
    $info = @{ event_date = $Inputs.event.date.ToString('yyyy-MM-dd'); event_date_source = $Inputs.event.source
        basis = $Decision.basis; roster_change = $Inputs.roster_change }
    $changeRecord = $null
    if ($Previous) {
        $oldSignatures = @{}
        $oldRows = @{}
        foreach ($row in (Get-Items $Previous.review.violations)) { $oldSignatures[$row.signature] = $row.what; $oldRows[$row.signature] = $row }
        $newSignatures = @{}
        foreach ($row in $check.rows) { $newSignatures[$row.signature] = $row.what }
        $reclassified = @($check.rows | Where-Object { $oldRows.ContainsKey($_.signature) -and $oldRows[$_.signature].kind -cne $_.kind } | ForEach-Object {
            '{0} 기준 {1}: {2} — {3} → {4}' -f $_.group, $_.criterion, $_.what, $oldRows[$_.signature].kind_text, $_.kind_text })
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
            new_violations = $created; resolved_violations = $resolved; reclassified = $reclassified
        }
    }
    $markdown = Get-DraftMarkdown $Model $summary $check $RoundName $versionName $info $changeRecord
    $files = [ordered]@{}
    $files['조편성표.csv'] = ConvertTo-CsvBytes @('조', '역할', '이름', '과정', '성별', '연령그룹', '센터', '명단 행', '분반') (Get-GroupRows $Model)
    $violationRows = @($check.rows | ForEach-Object { , @($_.group, $_.course, $_.criterion, $_.what, $_.why, $_.kind_text, $_.edit) })
    $files['기준어긋남.csv'] = ConvertTo-CsvBytes @('조', '과정', '기준', '무엇이', '왜', '분류', '관련 수정') $violationRows
    $summaryRows = @($summary | ForEach-Object { , @([string]$_.group, $_.course, [string]$_.size, [string]$_.male, [string]$_.female, [string]$_.gender_unknown,
        [string]$_.age1, [string]$_.age2, [string]$_.age_unknown, [string]$_.centers, $_.leader, [string]$_.issues) })
    $files['조별요약.csv'] = ConvertTo-CsvBytes @('조', '과정', '인원', '남', '여', '성별 모름', '연령1', '연령2', '연령 모름', '센터 수', '조장', '어긋남 수') $summaryRows
    $files['초안.md'] = ConvertTo-TextBytes $markdown
    $after = Assert-SourcesUnchanged $Inputs $Work $RoundName
    $fileList = New-Object System.Collections.Generic.List[object]
    foreach ($name in @($files.Keys)) { $fileList.Add([ordered]@{ name = $name; sha256 = (Get-Hash $files[$name]); size = $files[$name].Length }) }
    $inputRecord = Get-InputRecord $Inputs
    $inputRecord.roster['sha256_after'] = $after.roster.sha256
    if ($after.leaders) { $inputRecord.leaders['sha256_after'] = $after.leaders.sha256 }
    $previousName = $null
    if ($Previous) { $previousName = $Previous.version }
    elseif ($Inputs.roster_change) { $previousName = $Inputs.roster_change.previous_version }
    $highWater = [int]$Model.GroupNumberHighWater
    if ($highWater -eq 0) { $highWater = ($Model.Groups | ForEach-Object { $_.No } | Measure-Object -Maximum).Maximum }
    $division = [ordered]@{
        required = $Inputs.config.require_division; column = $Inputs.roster.columns['분반'].column
        csv_sha256 = (Get-Hash $files['조편성표.csv'])
    }
    $review = [ordered]@{
        schema = $script:Schema; round = $RoundName; version = $versionName; previous_version = $previousName; base_version = $BaseVersion
        state = 'pending'; inputs = $inputRecord
        settings = [ordered]@{
            event_date = $info.event_date; event_date_source = $Inputs.event.source; age_rule = $Model.AgeRule
            groups = $Inputs.groups_spec; group_size = $Inputs.group_size; group_number_high_water = $highWater
        }
        division = $division
        roster_change = $Inputs.roster_change
        decision = (Get-DecisionRecord $Model $Decision)
        counts = [ordered]@{
            participants = $Model.People.Count; leaders = $Model.Leaders.Count; excluded = $Model.ExcludedCount; excluded_by_status = $Model.Excluded
            unassigned = $Model.Unassigned.Count; needs_check = $Model.NeedsCheck.Count
        }
        violations_summary = (Get-KindCounts $check.rows)
        leader_list = [bool]$Model.HasLeaderList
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
        confirm_columns = @(@($Built.review.inputs.roster.confirm_columns, $(if ($Built.review.inputs.leaders) { $Built.review.inputs.leaders.confirm_columns } else { '' })) | Where-Object { $_ })
        violations_summary = $Built.review.violations_summary; leader_list = $Built.review.leader_list; groups = $Built.summary; violations = $rows
        unassigned = (Get-Items $Model.Unassigned); needs_check = (Get-Items $Model.NeedsCheck); changes = $Built.changes; roster_change = $Built.review.roster_change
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
    $null = Assert-SourcesUnchanged $inputs $Work $RoundName
    $byCourse = [ordered]@{}
    for ($c = 0; $c -lt $model.Courses.Count; $c++) { if ($recommend.groups[$c] -gt 0) { $byCourse[$model.Courses[$c]] = $recommend.groups[$c] } }
    $spec = (@($byCourse.Keys | ForEach-Object { '{0}={1}' -f $_, $byCourse[$_] }) -join ',')
    $leaderInfo = $null
    if ($inputs.leaders) {
        $leaderInfo = [ordered]@{
            count = $model.Leaders.Count; header_row = $inputs.leaders.header_row; columns = $inputs.leaders.columns
            confirm_columns = $inputs.leaders.confirm_columns; unread_columns = $inputs.leaders.unread_columns; sheet = $inputs.leaders.sheet
            fixed_group = @($model.Leaders | Where-Object { $_.Fixed -gt 0 }).Count
            center_unknown = @($model.Leaders | Where-Object { $_.Center -lt 0 }).Count
        }
    }
    return [ordered]@{
        state = 'plan'; round = $RoundName
        roster = [ordered]@{
            sheet = $inputs.roster.sheet; header_row = $inputs.roster.header_row; columns = $inputs.roster.columns
            confirm_columns = $inputs.roster.confirm_columns; unread_columns = $inputs.roster.unread_columns; excluded = $model.ExcludedCount; excluded_by_status = $model.Excluded
            participants = $model.People.Count; unassigned = (Get-Items $model.Unassigned)
        }
        leaders = $leaderInfo
        courses = (Get-CourseOverview $model)
        event_date = [ordered]@{ value = $inputs.event.date.ToString('yyyy-MM-dd'); source = $inputs.event.source }
        age_rule = $model.AgeRule
        config = [ordered]@{ source = $inputs.config.source; default_group_size = $inputs.config.default_group_size; require_division = $inputs.config.require_division }
        recommendation = [ordered]@{ groups = $spec; total = (($recommend.groups | Measure-Object -Sum).Sum); basis = $recommend.basis
            warnings = (Get-PigeonWarnings $model $recommend.groups); ask = '이 조 수로 만들까요?' }
        needs_check = (Get-Items $model.NeedsCheck)
        files_written = 0; delivery = 'not_sent'
    }
}

function Invoke-Draft([string]$Work, [string]$RoundName) {
    $state = Open-RoundState $Work $RoundName $true
    if ($state.state -and $state.state.phase -ceq 'pending') { Stop-Group 'review_pending' @{ version = $state.state.version } }
    $previous = Read-ConfirmedVersion $Work $RoundName $state
    $paths = @{ roster = $script:Opt.Roster; roster_sheet = $script:Opt.RosterSheet; leaders = $script:Opt.Leaders; leaders_sheet = $script:Opt.LeadersSheet
        columns = $script:Opt.Columns; leader_columns = $script:Opt.LeaderColumns }
    $eventDate = $script:Opt.EventDate
    if (-not $eventDate -and $previous) { $eventDate = $previous.review.settings.event_date }
    $inputs = Get-Inputs $Work $RoundName $paths $eventDate
    $model = $inputs.model
    if ($model.People.Count -eq 0) { Stop-Group 'no_participants' }
    if ($previous) {
        if ($model.Unassigned.Count -gt 0) {
            Stop-Group 'roster_change_unassigned' @{ rows = @($model.Unassigned | ForEach-Object { $_.row }); count = $model.Unassigned.Count }
        }
        if ($previous.review.division.required -and -not $inputs.config.require_division) { Stop-Group 'config_invalid' }
        $links = Get-ConfirmedPeople $model $previous
        $decision = Get-ContinuationDecision $model $previous
        Set-ContinuationAssignment $model $previous $links $decision.groups
        $inputs.roster_change = Get-RosterChangeRecord $model $previous $links
    }
    else {
        $decision = Get-GroupDecision $model $script:Opt.Groups $script:Opt.GroupSize
        Set-GroupLayout $model $decision.groups
        Invoke-Assignment $model
    }
    $inputs.groups_spec = [string]$script:Opt.Groups
    $inputs.group_size = [int]$script:Opt.GroupSize
    $built = Build-Version $Work $RoundName $inputs $model $decision $null $null @() ''
    $record = [ordered]@{
        version = $built.version; digest = $built.digest; base_version = $built.version
        paths = [ordered]@{ roster = $inputs.roster_path; roster_sheet = $script:Opt.RosterSheet; leaders = $inputs.leader_path; leaders_sheet = $script:Opt.LeadersSheet
            columns = $script:Opt.Columns; leader_columns = $script:Opt.LeaderColumns; event_date = $inputs.event.date.ToString('yyyy-MM-dd')
            groups = $script:Opt.Groups; group_size = $script:Opt.GroupSize }
        confirmed = $null
    }
    if ($previous) { $record.confirmed = $previous.confirmed }
    $null = Write-RoundEvent $state 'pending' $record
    return Get-ReviewOutput $built $RoundName $model
}

function Read-Version([string]$Work, [string]$RoundName, [string]$VersionName, [string]$ExpectedDigest, [bool]$ReadAssignmentCsv = $false) {
    if ($VersionName -cnotmatch '\Av[0-9]{3}\z') { Stop-Group 'review_not_current' }
    $roundDir = Get-ResultRoundDir $Work $RoundName $false
    $dir = Join-Path $roundDir $VersionName
    if (-not (Get-SafeItem $dir $true $true)) { Stop-Group 'version_changed' }
    $file = Read-JsonFile (Join-Path $dir 'review.json') 'version_changed'
    if ($ExpectedDigest -and $file.hash -cne $ExpectedDigest) { Stop-Group 'version_changed' }
    $review = $file.value
    if ($review.schema -cne $script:Schema -or $review.round -cne $RoundName -or $review.version -cne $VersionName) {
        Stop-Group 'version_changed'
    }
    $expected = @('조편성표.csv', '기준어긋남.csv', '조별요약.csv', '초안.md')
    $entries = Get-Items $review.files
    if ($entries.Count -ne $expected.Count -or (Compare-Object $expected @($entries | ForEach-Object { $_.name }) -CaseSensitive)) {
        Stop-Group 'version_changed'
    }
    $actual = @(Get-ChildItem -LiteralPath $dir -Force | ForEach-Object { $_.Name })
    if (Compare-Object ($expected + 'review.json') $actual -CaseSensitive) { Stop-Group 'version_changed' }
    $csv = $null
    $csvHash = ''
    foreach ($entry in $entries) {
        $local = Read-LocalBytes (Join-Path $dir $entry.name) 'version_changed'
        if ($local.hash -cne $entry.sha256 -or $local.size -ne $entry.size) { Stop-Group 'version_changed' }
        if ($entry.name -ceq '조편성표.csv') {
            $csvHash = $local.hash
            if ($ReadAssignmentCsv) {
                $csv = @($script:Utf8.GetString($local.bytes).TrimStart([char]0xFEFF) | ConvertFrom-Csv)
            }
        }
    }
    if ($review.division -and $review.division.csv_sha256 -cne $csvHash) { Stop-Group 'version_changed' }
    return @{ version = $VersionName; digest = $file.hash; review = $review; dir = $dir; csv_rows = $csv; csv_sha256 = $csvHash }
}

function Assert-ConfirmationReceipt($Work, [string]$RoundName, $Confirmed, $Version) {
    $dir = Join-Path (Join-Path (Get-ResultRoundDir $Work $RoundName $false) '확정') $Version.version
    if (-not (Get-SafeItem $dir $true $true)) { Stop-Group 'version_changed' }
    $noticePath = Join-Path $dir '알림초안_후보.md'
    $path = Join-Path $dir 'confirmation.json'
    if (-not $Confirmed.receipt_sha256) {
        # 0.6.1 확정은 상태에 기록된 review.json 해시를 쓰고 알림 파일의 존재만 확인합니다.
        if ($Version.review.division -or (Get-SafeItem $path $false $true)) { Stop-Group 'version_changed' }
        $null = Read-LocalBytes $noticePath 'version_changed'
        return
    }
    $file = Read-JsonFile $path 'version_changed'
    $receipt = $file.value
    if ($file.hash -cne $Confirmed.receipt_sha256 -or $receipt.schema -cne 'staff-group-assign-confirmation/1' -or
        $receipt.round -cne $RoundName -or $receipt.version -cne $Version.version -or $receipt.digest -cne $Version.digest -or
        $receipt.csv_sha256 -cne $Version.csv_sha256 -or
        $null -eq $receipt.PSObject.Properties['division'] -or $null -eq $receipt.PSObject.Properties['roster_change'] -or
        $null -eq $receipt.PSObject.Properties['notice_sha256']) { Stop-Group 'version_changed' }
    if ($null -eq $receipt.notice_sha256) {
        if (Get-SafeItem $noticePath $false $true) { Stop-Group 'version_changed' }
    }
    else {
        $notice = Read-LocalBytes $noticePath 'version_changed'
        if ($receipt.notice_sha256 -isnot [string] -or $receipt.notice_sha256 -cne $notice.hash) { Stop-Group 'version_changed' }
    }
}

function Assert-ContinuationAnchor($Review, $Previous) {
    if (-not $Review.roster_change) { return }
    if (-not $Previous -or $Review.roster_change.previous_version -cne $Previous.version -or
        $Review.roster_change.previous_digest -cne $Previous.digest) { Stop-Group 'version_changed' }
}

function Read-ConfirmedVersion([string]$Work, [string]$RoundName, $State, [bool]$ReadAssignmentCsv = $true) {
    $previous = $null
    for ($i = 0; $i -lt $State.confirmed_history.Count; $i++) {
        $entry = $State.confirmed_history[$i]
        $readCsv = $ReadAssignmentCsv -and ($i -eq $State.confirmed_history.Count - 1)
        $version = Read-Version $Work $RoundName $entry.version $entry.digest $readCsv
        Assert-ConfirmationReceipt $Work $RoundName $entry.confirmed $version
        # 확정 v002에서 곧바로 Revise한 v003은 v002와 같은 명단의 첫 변동 근거를 계속 가리킵니다.
        if ($version.review.roster_change -and $previous -and
            $version.review.base_version -ceq $previous.review.base_version) {
            Assert-ContinuationAnchor $version.review $previous.refresh_anchor
            $version.refresh_anchor = $previous.refresh_anchor
        }
        else {
            Assert-ContinuationAnchor $version.review $previous
            if ($version.review.roster_change) {
                $version.refresh_anchor = @{ version = $previous.version; digest = $previous.digest }
            }
        }
        $version.confirmed = $entry.confirmed
        $previous = $version
    }
    return $previous
}

function Get-ContinuationAnchor($Work, [string]$RoundName, $Current, $Confirmed, [bool]$ReadAssignmentCsv = $false) {
    if (-not $Current.review.roster_change) { return $null }
    if ($Confirmed -and $Current.review.base_version -ceq $Confirmed.review.base_version) {
        Assert-ContinuationAnchor $Current.review $Confirmed.refresh_anchor
        if ($ReadAssignmentCsv) {
            return Read-Version $Work $RoundName $Confirmed.refresh_anchor.version $Confirmed.refresh_anchor.digest $true
        }
        return $Confirmed.refresh_anchor
    }
    Assert-ContinuationAnchor $Current.review $Confirmed
    return $Confirmed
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
        if ($config.require_division -and (-not $Review.division.required -or -not $Review.division.column)) { return $false }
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

# 직원 수정 하나를 모델에 적용하고 수정 기록 한 줄(label, text, groups, 조장을 옮겼으면 leaders)을 돌려줍니다.
function Invoke-EditChange($Model, $Change, [string]$Label) {
    $label = $Label
    $touched = @()
    $leaderMoves = @()
    $text = ''
    switch ($Change.op) {
        'swap' {
            $a = Resolve-Person $Model $Change.a '첫 사람'
            $b = Resolve-Person $Model $Change.b '둘째 사람'
            if ($a -eq $b) { Stop-Group 'request_invalid' }
            $ga = $Model.Assign[$a]; $gb = $Model.Assign[$b]
            $Model.Assign[$a] = $gb; $Model.Assign[$b] = $ga
            $touched = @($ga, $gb)
            $text = ('{0}: {1}조 {2} ↔ {3}조 {4} 맞바꿈' -f $label, $ga, $Model.People[$a].Display, $gb, $Model.People[$b].Display)
        }
        'move' {
            $a = Resolve-Person $Model $Change.person '사람'
            $to = 0
            if ($null -ne $Change.to) { $to = [int]$Change.to }
            if ((Get-GroupIndexByNo $Model $to) -lt 0) { Stop-Group 'group_not_found' @{ group = $to } }
            $from = $Model.Assign[$a]
            if ($from -eq $to) { Stop-Group 'request_invalid' }
            $Model.Assign[$a] = $to
            $touched = @($from, $to)
            $text = ('{0}: {1} {2}조 → {3}조 옮김' -f $label, $Model.People[$a].Display, $from, $to)
        }
        'leader' {
            $to = 0
            if ($null -ne $Change.group) { $to = [int]$Change.group }
            if ((Get-GroupIndexByNo $Model $to) -lt 0) { Stop-Group 'group_not_found' @{ group = $to } }
            if ($Change.name -isnot [string]) { Stop-Group 'request_invalid' }
            $key = ConvertTo-NameKey ($Change.name -replace '\(.*\)\s*\z', '')
            $wantRow = 0
            if ($null -ne $Change.row) { $wantRow = [int]$Change.row }
            $hits = @()
            for ($l = 0; $l -lt $Model.Leaders.Count; $l++) {
                if ($Model.Leaders[$l].Key -ceq $key -and ($wantRow -eq 0 -or $Model.Leaders[$l].Row -eq $wantRow)) { $hits += $l }
            }
            if ($hits.Count -eq 0) { Stop-Group 'leader_not_found' @{ name = (Get-CleanText $Change.name 40) } }
            if ($hits.Count -gt 1) { Stop-Group 'ambiguous_person' @{ name = (Get-CleanText $Change.name 40); rows = @($hits | ForEach-Object { $Model.Leaders[$_].Row }) } }
            $l = $hits[0]
            $from = $Model.LeaderGroup[$l]
            if ($from -eq $to) { Stop-Group 'request_invalid' }
            for ($o = 0; $o -lt $Model.Leaders.Count; $o++) {
                if ($o -ne $l -and $Model.LeaderGroup[$o] -eq $to) { $Model.LeaderGroup[$o] = $from; $leaderMoves += , @([int]$Model.Leaders[$o].Row, [int]$to, [int]$from) }
            }
            $Model.LeaderGroup[$l] = $to
            $leaderMoves = @(, @([int]$Model.Leaders[$l].Row, [int]$from, [int]$to)) + $leaderMoves
            $touched = @($to)
            if ($from -gt 0) { $touched += $from }
            $fromText = '남는 조장'
            if ($from -gt 0) { $fromText = '{0}조' -f $from }
            $text = ('{0}: 조장 {1}{4} {2}에서 {3}조로(그 조의 조장은 {2}{5})' -f $label, $Model.Leaders[$l].Display, $fromText, $to, (Get-Josa $Model.Leaders[$l].Display '을' '를'), (Get-Josa $fromText '으로' '로'))
        }
        default { Stop-Group 'request_invalid' }
    }
    $entry = [ordered]@{ label = $label; text = $text; groups = @($touched) }
    # 조장을 옮긴 수정은 누가 어디서 어디로 갔는지(조장 목록 행, 전 조, 새 조; 0 은 남는 조장)를 남깁니다. 분류가 씁니다.
    if ($leaderMoves.Count -gt 0) { $entry['leaders'] = $leaderMoves }
    return $entry
}

# 옮기기로 조 인원이 바뀌었을 수 있어 조마다 정원을 실제 인원으로 맞춥니다(조별 요약·알림 초안 후보의 조당 인원).
function Update-GroupCaps($Model) {
    foreach ($group in $Model.Groups) {
        $members = 0
        foreach ($no in $Model.Assign) { if ($no -eq $group.No) { $members++ } }
        $group.Cap = $members
    }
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
    $confirmed = Read-ConfirmedVersion $Work $RoundName $state
    $anchor = Get-ContinuationAnchor $Work $RoundName $current $confirmed $true
    if ($record.base_version -cne $current.review.base_version -or -not $state.versions.ContainsKey([string]$record.base_version)) {
        Stop-Group 'history_invalid'
    }
    $baseReview = $current
    if ($record.base_version -cne $current.version) {
        $baseReview = Read-Version $Work $RoundName $record.base_version $state.versions[$record.base_version]
    }
    $requestPath = Join-Path (Join-Path (Get-ResultRoundDir $Work $RoundName $false) '요청') ($script:Opt.Request + '.json')
    $request = (Read-JsonFile $requestPath 'request_missing').value
    if ($null -eq $request.changes -or (Get-Items $request.changes).Count -lt 1 -or (Get-Items $request.changes).Count -gt 30) { Stop-Group 'request_invalid' }
    $paths = @{ roster = $record.paths.roster; roster_sheet = $record.paths.roster_sheet; leaders = $record.paths.leaders; leaders_sheet = $record.paths.leaders_sheet
        columns = $record.paths.columns; leader_columns = $record.paths.leader_columns }
    $inputs = Get-Inputs $Work $RoundName $paths $record.paths.event_date
    $expected = $current.review.inputs
    if ($inputs.roster.stamp.sha256 -cne $expected.roster.sha256 -or
        $inputs.leaders.stamp.sha256 -cne $expected.leaders.sha256 -or
        $inputs.config.source -cne $expected.config.source -or $inputs.config.sha256 -cne $expected.config.sha256 -or
        $inputs.apart.stamp.sha256 -cne $expected.apart_file.sha256) {
        if ($state.state.phase -ceq 'pending') { $null = Write-RoundEvent $state 'invalidated' $record }
        Stop-Group 'basis_changed'
    }
    $model = $inputs.model
    $inputs.groups_spec = [string]$record.paths.groups
    $inputs.group_size = [int]$record.paths.group_size
    Restore-Layout $model $current.review
    Read-VersionAssignment $model $current.review
    # 초안 때와 같이, 이번 배정에 없는 조를 적은 조장 목록의 조 칸은 없는 것으로 봅니다(초안은 「조장 조 번호 확인 필요」로 알림).
    foreach ($leader in $model.Leaders) { if ($leader.Fixed -gt 0 -and (Get-GroupIndexByNo $model $leader.Fixed) -lt 0) { $leader.Fixed = 0 } }
    $history = New-Object System.Collections.Generic.List[object]
    foreach ($item in (Get-Items $current.review.edit_history)) { $history.Add($item) }
    $nextVersion = Get-NextVersionName (Get-ResultRoundDir $Work $RoundName $false)
    $texts = New-Object System.Collections.Generic.List[string]
    $index = 0
    foreach ($change in (Get-Items $request.changes)) {
        $index++
        $entry = Invoke-EditChange $model $change ('{0} 수정 {1}' -f $nextVersion, $index)
        $texts.Add($entry.text)
        $history.Add($entry)
    }
    Update-GroupCaps $model
    $model.GroupNumberHighWater = [int]$current.review.settings.group_number_high_water
    $inputs.base_review = $baseReview
    if ($anchor) { $inputs.roster_change = Get-RosterChangeRecord $model $anchor (Get-ConfirmedPeople $model $anchor) $current.review.roster_change }
    $decision = @{ groups = @(); basis = $current.review.decision.basis }
    $built = Build-Version $Work $RoundName $inputs $model $decision $current $texts.ToArray() $history.ToArray() ([string]$record.base_version)
    $record.version = $built.version
    $record.digest = $built.digest
    if ($confirmed) { $record.confirmed = $confirmed.confirmed }
    $null = Write-RoundEvent $state 'pending' $record
    return Get-ReviewOutput $built $RoundName $model
}

function Invoke-Status([string]$Work, [string]$RoundName) {
    $state = Open-RoundState $Work $RoundName $false
    if (-not $state -or -not $state.state) { return [ordered]@{ state = 'empty'; round = $RoundName; delivery = 'not_sent' } }
    $record = Get-StateRecord $state.state
    $result = [ordered]@{ state = $state.state.phase; round = $RoundName; version = $state.state.version; digest = $state.state.digest
        basis = 'same'; confirmed = $null; confirmed_current = $false }
    try {
        $current = Read-Version $Work $RoundName $state.state.version $state.state.digest
        $confirmed = Read-ConfirmedVersion $Work $RoundName $state $false
        if ($current.version -ne $confirmed.version) { $null = Get-ContinuationAnchor $Work $RoundName $current $confirmed }
        if (-not (Test-Basis $Work $RoundName $record $current.review)) { $result.basis = 'changed'; $result.code = 'basis_changed' }
        if ($confirmed) {
            $result.confirmed = $confirmed.confirmed
            $result.confirmed_current = $state.state.phase -ceq 'confirmed' -and $result.basis -ceq 'same'
        }
        $result.folder = '결과/조배정/{0}/{1}' -f $RoundName, $state.state.version
        $result.decision = $current.review.decision
        $result.violations_summary = $current.review.violations_summary
        $result.counts = $current.review.counts
        $result.roster_change = $current.review.roster_change
    }
    catch {
        $result.basis = 'unknown'
        $result.code = Get-GroupCode $_.Exception
    }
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

function Get-RoutingWorkSections([string]$Text) {
    $helper = Join-Path (Split-Path -Parent $PSScriptRoot) 'staff-knowledge/route-markdown.ps1'
    if (-not [IO.File]::Exists($helper)) { $helper = Join-Path $PSScriptRoot '../../../work-folder/skills/staff-knowledge/route-markdown.ps1' }
    if (-not [IO.File]::Exists($helper)) { return }
    . $helper
    if (Test-Path Function:\Get-StaffRoutingWorkSections) { Get-StaffRoutingWorkSections $Text }
}

function Find-RoutingTableHeading([string[]]$Lines, [string]$Title) {
    $heading = '\A(?<marks>#{1,6}) ' + [regex]::Escape($Title) + '\z'
    for ($i = 0; $i -lt $Lines.Count; $i++) {
        if ($Lines[$i] -cmatch $heading) {
            @{ index = $i; valid = $Matches.marks.Length -in @(2,3) }
        }
    }
}

function Read-RoutingTable([string[]]$Lines, [string]$Title) {
    $headings = @(Find-RoutingTableHeading $Lines $Title)
    if ($headings.Count -ne 1 -or -not $headings[0].valid) { return $null }
    $index = $headings[0].index + 1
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
    if ($rows.Count -lt 2 -or $rows[0].Count -ne $rows[1].Count -or
        @($rows[1] | Where-Object { $_ -cnotmatch '\A:?-{3,}:?\z' }).Count -gt 0) { return $null }
    $columns = @{}
    for ($i = 0; $i -lt $rows[0].Count; $i++) {
        $name = $rows[0][$i]
        if ($columns.ContainsKey($name)) { return $null }
        $columns.Add($name, $i)
    }
    $entries = New-Object System.Collections.Generic.List[object]
    for ($i = 2; $i -lt $rows.Count; $i++) {
        if ($rows[$i].Count -ne $columns.Count) { return $null }
        $entries.Add($rows[$i])
    }
    return @{ columns = $columns; entries = $entries }
}

function Get-Routing([string]$Work, $Config) {
    $result = @{ source = 'none'; work = ''; targets = @(); steps = @(); problem = '연쇄순서를 찾지 못함'; suppress_draft = $false }
    $path = $null
    foreach ($choice in @(@{ source = 'institution'; path = (Join-Path (Join-Path $Work '기관설정') '연쇄순서.md') },
            @{ source = 'personal'; path = (Join-Path (Join-Path $Work '내설정') '연쇄순서.md') },
            @{ source = 'example'; path = (Join-Path (Join-Path (Join-Path $Work '지식') '양식') '연쇄순서_예시.md') })) {
        try { if (Get-SafeItem $choice.path $false $true) { $path = $choice.path; $result.source = $choice.source; break } } catch { }
    }
    if (-not $path) { return $result }
    $blocks = @(Get-RoutingWorkSections (Read-TextFile $path))
    $chosen = @($blocks | Where-Object { $Config.routing_work -and $_.Groups['name'].Value.Trim() -ceq $Config.routing_work })
    if ($chosen.Count -eq 0 -and -not $Config.routing_work -and $blocks.Count -eq 1) { $chosen = @($blocks[0]) }
    if ($chosen.Count -ne 1) { $result.problem = '연쇄순서에서 업무를 하나로 고르지 못함(기관 설정 routing_work 확인)'; return $result }
    if ($chosen[0].Groups['marks'].Value -cne '##') { $result.problem = '연쇄순서의 업무 제목은 ##으로 써 주세요'; return $result }
    $result.work = $chosen[0].Groups['name'].Value.Trim()
    $lines = $chosen[0].Groups['body'].Value.Split([char]10)
    $roleHeadings = @(Find-RoutingTableHeading $lines '알릴 곳')
    if ($roleHeadings.Count -gt 1 -or ($roleHeadings.Count -eq 1 -and -not $roleHeadings[0].valid)) {
        $result.problem = '「알릴 곳」 표의 제목을 확인해 주세요'
        return $result
    }
    $changes = Read-RoutingTable $lines '변경 종류별 알릴 곳'
    if (-not $changes) { $result.problem = '「변경 종류별 알릴 곳」 표가 없거나 형식이 다름'; return $result }
    $orderKey = '알릴 곳(차례대로)'
    if ($changes.columns.ContainsKey($orderKey) -and $changes.columns.ContainsKey('알릴 곳')) {
        $result.problem = '「변경 종류별 알릴 곳」 표에 같은 뜻의 알릴 곳 칸이 두 개 있음'
        return $result
    }
    if (-not $changes.columns.ContainsKey($orderKey)) { $orderKey = '알릴 곳' }
    if (-not $changes.columns.ContainsKey('변경') -or -not $changes.columns.ContainsKey($orderKey)) {
        $result.problem = '「변경 종류별 알릴 곳」 표의 칸 이름이 다름'
        return $result
    }

    $wanted = $Config.routing_change
    $missingRow = '「변경 종류별 알릴 곳」에 「{0}」 줄이 없음' -f $wanted
    $changeColumn = $changes.columns['변경']
    $changeNames = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    foreach ($entry in $changes.entries) {
        $name = $entry[$changeColumn]
        if (-not $name -or -not $changeNames.Add($name)) {
            $result.problem = '「변경 종류별 알릴 곳」의 각 줄에 서로 다른 변경 이름을 써 주세요'
            return $result
        }
    }
    $row = @($changes.entries | Where-Object { [string]::Equals($_[$changeColumn], $wanted, [StringComparison]::Ordinal) })
    $exact = $row.Count -eq 1
    if (-not $exact) {
        $row = @($changes.entries | Where-Object { ($_[$changeColumn] -replace '\s', '') -match '조배정' })
    }
    if ($row.Count -ne 1) { $result.problem = $missingRow; return $result }
    $changeName = $row[0][$changeColumn]
    $targetText = $row[0][$changes.columns[$orderKey]]
    $result.suppress_draft = $exact -and $targetText -ceq ''
    $targetNames = @($targetText -split '[,→]' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    if (-not $result.suppress_draft) {
        if ($targetNames.Count -eq 0) {
            $result.problem = if ($exact) { '「변경 종류별 알릴 곳」 표에서 알릴 곳 이름을 확인해 주세요' } else { $missingRow }
            return $result
        }
        $roles = Read-RoutingTable $lines '알릴 곳'
        if (-not $roles) { $result.problem = '「알릴 곳」 표가 없거나 형식이 다름'; return $result }
        $roleKey = if ($roles.columns.ContainsKey('알릴 곳')) { '알릴 곳' } else { '받는 곳' }
        if (-not $roles.columns.ContainsKey($roleKey)) { $result.problem = '알릴 곳 표의 칸 이름이 다름'; return $result }
    }

    $targets = New-Object System.Collections.Generic.List[object]
    foreach ($name in $targetNames) {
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
    $views = Read-RoutingTable $lines '변경 종류별로 보는 곳'
    $order = Read-RoutingTable $lines '고치는 순서'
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

function New-GroupNotice([string]$RoundName, $Current, $Routing, [string]$Folder, [bool]$HasNotice) {
    $decision = $current.review.decision
    $sizes = @($decision.by_course | Where-Object { $_.groups -gt 0 } | ForEach-Object { '{0} {1}({2}, 조당 {3})' -f $_.course, $_.group_range, ('{0}명' -f $_.people), $_.sizes })
    # 조당 인원은 확정 버전의 실제 배정에서 셉니다.
    $groupSizes = @{}
    foreach ($item in (Get-Items $current.review.assignment.groups)) { $groupSizes[[int]$item[0]] = 0 }
    foreach ($pair in (Get-Items $current.review.assignment.participants)) { if ($groupSizes.ContainsKey([int]$pair[1])) { $groupSizes[[int]$pair[1]]++ } }
    $allCaps = @($groupSizes.Values | ForEach-Object { [int]$_ })
    $capText = '{0}명' -f ($allCaps | Measure-Object -Minimum).Minimum
    if (($allCaps | Measure-Object -Minimum).Minimum -ne ($allCaps | Measure-Object -Maximum).Maximum) {
        $capText = '{0}~{1}명' -f ($allCaps | Measure-Object -Minimum).Minimum, ($allCaps | Measure-Object -Maximum).Maximum
    }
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
    if ($hasNotice) { $lines.Add('공지 도우미가 설치돼 있습니다. 단톡방에 알릴 글은 공지 도우미로 이어서 검토하고, 보낼지 따로 정합니다.') }
    return (($lines.ToArray()) -join "`r`n") + "`r`n"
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
    $confirmed = Read-ConfirmedVersion $Work $RoundName $state $false
    $null = Get-ContinuationAnchor $Work $RoundName $current $confirmed
    $config = Read-GroupConfig $Work
    $routing = Get-Routing $Work $config
    $folder = '결과/조배정/{0}/{1}' -f $RoundName, $current.version
    $noticeSkill = Join-Path (Split-Path -Parent $PSScriptRoot) 'staff-notice-send'
    $hasNotice = [IO.Directory]::Exists($noticeSkill)
    $files = [ordered]@{}
    $noticePath = $null
    $noticeHash = $null
    if (-not $routing.suppress_draft) {
        $noticeBytes = ConvertTo-TextBytes (New-GroupNotice $RoundName $current $routing $folder $hasNotice)
        $files['알림초안_후보.md'] = $noticeBytes
        $noticeHash = Get-Hash $noticeBytes
        $noticePath = '결과/조배정/{0}/확정/{1}/알림초안_후보.md' -f $RoundName, $current.version
    }
    $roundDir = Get-ResultRoundDir $Work $RoundName $false
    $confirmRoot = Get-Folder $roundDir '확정' $true
    $target = Join-Path $confirmRoot $current.version
    $receipt = [ordered]@{
        schema = 'staff-group-assign-confirmation/1'; round = $RoundName; version = $current.version
        digest = $current.digest; csv_sha256 = $current.csv_sha256; division = $current.review.division
        roster_change = $current.review.roster_change; notice_sha256 = $noticeHash
    }
    $receiptBytes = ConvertTo-TextBytes ((ConvertTo-StableJson $receipt) + "`n")
    $record.confirmed = [ordered]@{ version = $current.version; digest = $current.digest; receipt_sha256 = (Get-Hash $receiptBytes) }
    if (-not (Test-Basis $Work $RoundName $record $current.review)) {
        $record.confirmed = $state.state.confirmed
        $null = Write-RoundEvent $state 'invalidated' $record
        Stop-Group 'basis_changed'
    }
    if (Get-SafeItem $target $true $true) {
        # 기록을 쓰기 직전에 중단되었다면 같은 내용으로 저장된 확인 폴더만 이어받습니다.
        Assert-ConfirmationReceipt $Work $RoundName $record.confirmed $current
    }
    else {
        $files['confirmation.json'] = $receiptBytes
        $null = Write-VersionFolder $confirmRoot $current.version $files
    }
    $null = Write-RoundEvent $state 'confirmed' $record
    return [ordered]@{
        state = 'confirmed'; round = $RoundName; version = $current.version; digest = $current.digest; folder = $folder
        confirmed_current = $true; confirmed = $record.confirmed; roster_change = $current.review.roster_change
        confirmation = ('결과/조배정/{0}/확정/{1}/confirmation.json' -f $RoundName, $current.version)
        notice_draft = $noticePath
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
    $lines.Add('이름,성별,생년월일,연락처,과정,센터,상태,메모,분반')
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
            $lines.Add(('{0},{1},{2},{3},{4},{5},{6},연습 메모,{7}' -f $name, $gender, $birth, $phone, $course.name, $center, $status, @('가반', '나반')[$n % 2]))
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
