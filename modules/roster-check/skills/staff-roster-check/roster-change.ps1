param(
    [string]$Action,
    [string]$WorkDir,
    [string]$Case,
    [string]$Request,
    [string]$Candidate,
    [string]$Digest,
    [string]$Target,
    [switch]$UseFreshSources
)

$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [Text.UTF8Encoding]::new($false) } catch { }
$utf8 = [Text.UTF8Encoding]::new($false, $true)
$streams = [Collections.Generic.List[IO.FileStream]]::new()
$slug = '\A[a-z][a-z0-9-]{0,31}\z'
$guidPattern = '\A[a-f0-9]{32}\z'
$hashPattern = '\A[A-F0-9]{64}\z'
$idPattern = '\ASIM-[0-9]{4}\z'
$reviewSchema = 'staff-roster-change/5'
$valuePatterns = @{ group = '\A[1-9][0-9]?조\z'; status = '\A(?:참가|대기|취소)\z' }
$unavailable = @{
    print = '인쇄물·현장 물품은 교체 여부와 수량 확인이 필요합니다.'
    unsupported = '파일 형식과 수정 후 보존을 검증하지 않았습니다.'
    unverified = '파일 위치, 현재 버전, 값 또는 사용 허용을 확인하지 못했습니다.'
    'read-only' = '원본은 보기만 허용되어 후보 생성 대상에 포함되지 않았습니다.'
    'not-applicable' = '연쇄 순서를 확인한 결과 이번 변경에 해당하지 않습니다.'
}
$fileReasons = @{
    unsupported_table = '정해진 머리글·열·줄바꿈 또는 값 형식이 아닙니다.'
    invalid_utf8 = 'UTF-8로 읽을 수 없는 파일입니다.'
    ambiguous_target = '같은 합성 번호가 표에 두 번 이상 있습니다.'
    target_missing = '이 표에 해당 합성 번호가 없습니다.'
    value_changed = '지정한 이전 값이 현재 표의 값과 다릅니다.'
    approved_source_missing = '허용 목록에 있는 입력 파일을 찾지 못했습니다.'
    unsafe_path = '허용된 로컬 파일 경로를 확인하지 못했습니다.'
    file_busy_or_unreadable = '파일이 사용 중이거나 열 수 없습니다.'
    file_too_large = '지원하는 최대 파일 크기를 넘었습니다.'
    io_or_permission_error = '파일 또는 접근 권한을 확인해야 합니다.'
}
$noticeReasons = @{
    'group-count' = '바뀐 조와 조별 인원 확인'
    headcount = '전체 참가 인원 확인'
    printing = '교체할 출력물과 수량 확인'
    schedule = '배정과 일정에 영향이 있는지 확인'
    preparation = '좌석, 숙소 또는 준비 수량에 영향이 있는지 확인'
}

function Stop-Change([string]$Code, $Files) {
    $errorDetail = [InvalidOperationException]::new('roster_change:' + $Code)
    if ($Files) { $errorDetail.Data['files'] = @($Files) }
    throw $errorDetail
}

function Get-ChangeCode($Failure) {
    if ($Failure.Message -cmatch '\Aroster_change:([a-z0-9_]+)\z') { return $Matches[1] }
    return 'io_or_permission_error'
}

function Get-SafeItem([string]$Path, [bool]$IsFolder, [bool]$Optional = $false) {
    try { $item = Get-Item -LiteralPath $Path -Force -ErrorAction Stop }
    catch [System.Management.Automation.ItemNotFoundException] {
        if ($Optional) { return }
        Stop-Change 'missing_path'
    }
    $unsafe = [IO.FileAttributes]::ReparsePoint -bor [IO.FileAttributes]::Offline -bor [IO.FileAttributes]::Device
    if ($item.PSProvider.Name -ne 'FileSystem' -or $item.PSIsContainer -ne $IsFolder -or ($item.Attributes -band $unsafe)) {
        Stop-Change 'unsafe_path'
    }
    return $item
}

function Get-LocalWorkRoot([string]$Path) {
    if (-not [IO.Path]::IsPathRooted($Path) -or $Path -match '\A[\\/]{2}|(?:^|[/\\])\.{1,2}(?:[/\\]|$)') { Stop-Change 'unsafe_path' }
    $full = [IO.Path]::GetFullPath($Path)
    $root = [IO.Path]::GetPathRoot($full)
    if ($env:OS -eq 'Windows_NT') {
        if ($Path -notmatch '\A[A-Za-z]:[\\/]' -or ([IO.DriveInfo]::new($root)).DriveType -ne 'Fixed') {
            Stop-Change 'unsafe_path'
        }
    }
    $parent = $full
    while ($parent) {
        $null = Get-SafeItem $parent $true
        $parent = [IO.Path]::GetDirectoryName($parent)
    }
    if ($full -eq $root) { Stop-Change 'unsafe_path' }
    return $full
}

function Get-Folder([string]$Parent, [string]$Name, [bool]$Create = $false) {
    $path = Join-Path $Parent $Name
    if ($Create -and -not (Get-SafeItem $path $true $true)) {
        $null = [IO.Directory]::CreateDirectory($path)
    }
    $null = Get-SafeItem $path $true
    return $path
}

function Get-Hash([byte[]]$Bytes) {
    $sha = [Security.Cryptography.SHA256]::Create()
    try { return [BitConverter]::ToString($sha.ComputeHash($Bytes)).Replace('-', '') }
    finally { $sha.Dispose() }
}

function Read-LocalFile([string]$Path, [string]$Missing = 'missing_path') {
    if (-not (Get-SafeItem $Path $false $true)) { Stop-Change $Missing }
    try { $stream = [IO.File]::Open($Path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::None) }
    catch [IO.IOException] { Stop-Change 'file_busy_or_unreadable' }
    $streams.Add($stream)
    if ($stream.Length -gt 1MB) { Stop-Change 'file_too_large' }
    $buffer = [IO.MemoryStream]::new()
    try {
        $stream.CopyTo($buffer)
        $bytes = $buffer.ToArray()
    }
    finally { $buffer.Dispose() }
    return @{ bytes = $bytes; hash = (Get-Hash $bytes) }
}

function Read-Utf8([byte[]]$Bytes) {
    $hasBom = $Bytes.Length -ge 3 -and $Bytes[0] -eq 239 -and $Bytes[1] -eq 187 -and $Bytes[2] -eq 191
    $offset = 0
    if ($hasBom) { $offset = 3 }
    try { $body = $utf8.GetString($Bytes, $offset, $Bytes.Length - $offset) }
    catch { Stop-Change 'invalid_utf8' }
    return @{ text = $body; bom = $hasBom }
}

function Read-Json($File) {
    try {
        $text = (Read-Utf8 $File.bytes).text
        if (-not $text.TrimStart().StartsWith('{')) { Stop-Change 'invalid_json' }
        return $text | ConvertFrom-Json -ErrorAction Stop
    }
    catch { Stop-Change 'invalid_json' }
}

function Assert-Keys($Object, [string[]]$Keys, [string]$Code) {
    if ($Object -isnot [pscustomobject]) { Stop-Change $Code }
    $actual = @($Object.PSObject.Properties.Name)
    if ($actual.Count -ne $Keys.Count) { Stop-Change $Code }
    foreach ($key in $Keys) {
        if ($actual -cnotcontains $key) { Stop-Change $Code }
    }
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
        if ($saved -cne (Get-Hash $Bytes)) { Stop-Change 'write_unverified' }
    }
    finally { $stream.Dispose() }
}

function ConvertTo-JsonBytes($Object) {
    return ,($utf8.GetBytes(($Object | ConvertTo-Json -Depth 16) + "`n"))
}

function Read-Table($File, [string]$Kind) {
    $decoded = Read-Utf8 $File.bytes
    $newline = "`n"
    if ($decoded.text.Contains("`r`n")) { $newline = "`r`n" }
    $lines = $decoded.text.Split([string[]]@($newline), [StringSplitOptions]::None)
    $delimiter = ','
    if ($Kind -ceq 'tsv') { $delimiter = "`t" }
    if ($lines[0] -cne (@('id', 'group', 'status') -join $delimiter)) { Stop-Change 'unsupported_table' }
    $end = $lines.Length - 1
    if ($lines[$end] -ceq '') { $end-- }
    if ($end -gt 2000) { Stop-Change 'unsupported_table' }
    $rows = @{}
    for ($line = 1; $line -le $end; $line++) {
        $cells = $lines[$line].Split([char]$delimiter)
        if ($cells.Count -ne 3 -or $cells[0] -cnotmatch $idPattern -or
            $cells[1] -cnotmatch $valuePatterns.group -or $cells[2] -cnotmatch $valuePatterns.status) {
            Stop-Change 'unsupported_table'
        }
        if ($rows.ContainsKey($cells[0])) { Stop-Change 'ambiguous_target' }
        $rows[$cells[0]] = @{ line = $line; group = $cells[1]; status = $cells[2] }
    }
    return @{
        rows = $rows; lines = $lines; newline = $newline; delimiter = $delimiter; bom = $decoded.bom
    }
}

function Update-Table($Table, $Patch) {
    if ($Patch) {
        $row = $Table.rows[$Patch.id]
        $row[$Patch.column] = $Patch.after
        $Table.lines[$row.line] = @($Patch.id, $row.group, $row.status) -join $Table.delimiter
    }
    $encoding = [Text.UTF8Encoding]::new($Table.bom, $true)
    $body = $encoding.GetBytes($Table.lines -join $Table.newline)
    return ,([byte[]]($encoding.GetPreamble() + $body))
}

function Measure-Table($Table) {
    $groupCounts = [ordered]@{}
    $active = @($Table.rows.Values | Where-Object { $_.status -ceq '참가' })
    foreach ($group in ($active | Group-Object -Property { $_.group } | Sort-Object Name)) {
        $groupCounts[$group.Name] = $group.Count
    }
    return @{ rows = $Table.rows.Count; active = $active.Count; active_by_group = $groupCounts }
}

function Compare-Tables($Before, $After) {
    foreach ($key in ($Before.rows.Keys | Sort-Object { $Before.rows[$_].line })) {
        $old = $Before.rows[$key]
        $new = $After.rows[$key]
        foreach ($column in @('group', 'status')) {
            if ($old[$column] -cne $new[$column]) {
                @{ id = $key; row = $new.line + 1; column = $column; before = $old[$column]; after = $new[$column] }
            }
        }
    }
}

function Read-ScopeFile {
    $dir = Get-Folder (Get-Folder $work '내설정') '명단변경연습'
    return Read-LocalFile (Join-Path $dir ($Case + '.json')) 'scope_missing'
}

function Read-Scope($PolicyFile) {
    $scope = Read-Json $PolicyFile
    Assert-Keys $scope @('scope', 'routing_source', 'files') 'scope_invalid'
    if ($scope.scope -isnot [string] -or $scope.scope -cne 'synthetic-only' -or $scope.routing_source -cnotin @('institution','personal','example','unverified') -or
        $scope.files -isnot [array] -or $scope.files.Count -lt 1 -or $scope.files.Count -gt 20) {
        Stop-Change 'scope_invalid'
    }
    $ids = @{}
    foreach ($entry in $scope.files) {
        Assert-Keys $entry @('id','kind') 'scope_invalid'
        if ($entry.id -isnot [string] -or $entry.id -cnotmatch $slug -or $ids.ContainsKey($entry.id) -or
            $entry.id -match '\A(?:con|prn|aux|nul|com[1-9]|lpt[1-9])\z' -or
            $entry.kind -cnotin (@('csv','tsv') + @($unavailable.Keys))) { Stop-Change 'scope_invalid' }
        $ids[$entry.id] = $entry.kind
    }
    if (-not @($ids.Values | Where-Object { $_ -cin @('csv','tsv') }).Count) { Stop-Change 'scope_invalid' }
    return $scope
}

function Get-RoutingPath([string]$Source) {
    if ($Source -ceq 'unverified') { return }
    foreach ($choice in @(
        @{ source = 'institution'; folder = '기관설정' },
        @{ source = 'personal'; folder = '내설정' }
    )) {
        $dir = Join-Path $work $choice.folder
        $path = Join-Path $dir '연쇄순서.md'
        if ((Get-SafeItem $dir $true $true) -and (Get-SafeItem $path $false $true)) {
            if ($choice.source -cne $Source) { Stop-Change 'routing_basis_changed' }
            return $path
        }
    }
    if ($Source -cne 'example') { Stop-Change 'routing_basis_changed' }
    $path = Join-Path (Get-Folder (Get-Folder $work '지식') '양식') '연쇄순서_예시.md'
    if (-not (Get-SafeItem $path $false $true)) { Stop-Change 'routing_basis_changed' }
    return $path
}

function Read-Request($RequestFile, $Scope, [string]$BasisHash) {
    $plan = Read-Json $RequestFile
    $keys = @('change', 'routing_sha256', 'targets', 'patches')
    if ($plan.PSObject.Properties.Name -ccontains 'routing_work' -or $plan.PSObject.Properties.Name -ccontains 'routing_change') {
        Assert-Keys $plan ($keys + @('routing_work', 'routing_change')) 'request_invalid'
        foreach ($name in @($plan.routing_work, $plan.routing_change)) {
            if ($name -isnot [string] -or $name -cnotmatch '\A[^\p{C}]{1,120}\z' -or $name -cne $name.Trim()) {
                Stop-Change 'request_invalid'
            }
        }
    }
    else { Assert-Keys $plan $keys 'request_invalid' }
    if ($plan.change -cnotin @('group','status') -or $plan.routing_sha256 -isnot [string] -or
        $plan.routing_sha256 -cne $BasisHash -or $plan.targets -isnot [array] -or $plan.targets.Count -gt 12 -or
        ($Scope.routing_source -ceq 'unverified' -and $plan.targets.Count) -or
        $plan.patches -isnot [array] -or $plan.patches.Count -lt 1 -or $plan.patches.Count -gt 100) {
        Stop-Change 'request_invalid'
    }
    $roles = @{}
    foreach ($recipient in $plan.targets) {
        Assert-Keys $recipient @('role','kind','reason') 'request_invalid'
        if ($recipient.role -isnot [string] -or $recipient.role -cnotmatch '\A[가-힣A-Za-z][가-힣A-Za-z ]{1,39}\z' -or
            $recipient.role -cne $recipient.role.Trim() -or $recipient.kind -cnotin @('room','person') -or
            $recipient.reason -cnotin @($noticeReasons.Keys) -or $roles.ContainsKey($recipient.role)) { Stop-Change 'request_invalid' }
        $roles[$recipient.role] = $true
    }
    $edited = @{}
    $targetId = $null
    $supported = @($Scope.files | Where-Object { $_.kind -cin @('csv','tsv') } | ForEach-Object { $_.id })
    foreach ($patch in $plan.patches) {
        Assert-Keys $patch @('file','id','column','before','after') 'request_invalid'
        if ($patch.file -isnot [string] -or $supported -cnotcontains $patch.file -or
            $patch.id -isnot [string] -or $patch.id -cnotmatch $idPattern -or $patch.column -cne $plan.change -or
            $patch.before -isnot [string] -or $patch.before -cnotmatch $valuePatterns[$plan.change] -or
            $patch.after -isnot [string] -or $patch.after -cnotmatch $valuePatterns[$plan.change]) {
            Stop-Change 'request_invalid'
        }
        if ($targetId -and $targetId -cne $patch.id) { Stop-Change 'target_mismatch' }
        if ($edited.ContainsKey($patch.file)) { Stop-Change 'ambiguous_patch' }
        $targetId = $patch.id
        $edited[$patch.file] = $true
    }
    return $plan
}

function Get-RoutingMarkup([string]$Line) {
    if (!$Line.Contains('<')) { return }
    # Escaped characters, inline code and comments are consumed before tags.
    [regex]::Matches($Line, '\\.|(?<!`)(?<ticks>`+)(?!`).*?(?<!`)\k<ticks>(?!`)|<!--(?:(?:.*?)-->|(?<open>.*)\z)|<(?<tag>[a-zA-Z][a-zA-Z0-9-]*)(?=[\s/>]|\z)')
}

function Get-LastRoutingComment([string]$Line) {
    Get-RoutingMarkup $Line | Where-Object { $_.Value.StartsWith('<!--') } | Select-Object -Last 1
}

function Get-RoutingHtmlEnd([string]$Line, [string]$EndPattern, [switch]$RawBlock) {
    $end = [regex]::Match($Line, $EndPattern, [Text.RegularExpressions.RegexOptions]::IgnoreCase)
    if ($RawBlock) {
        $nested = [regex]::Match($Line, '(?i:<[a-z!?])')
        if ($nested.Success -and (!$end.Success -or $nested.Index -lt $end.Index)) {
            # A quoted, nested or comment close-looking tag cannot establish a boundary.
            return '(?!)'
        }
    }
    if (!$end.Success) { return $EndPattern }
    $comment = Get-LastRoutingComment $Line.Substring($end.Index + $end.Length)
    if ($comment -and $comment.Groups['open'].Success) { return '-->' }
}

function Get-RoutingBody([string]$Text) {
    $fenceEnd = $null
    $htmlEnd = $null
    $rawTag = $null
    $lines = foreach ($line in ($Text -split '\r\n|\n|\r')) {
        # Keep block boundaries so removing an example cannot join two table fragments.
        if ($fenceEnd) {
            if ($line -cmatch $fenceEnd) { $fenceEnd = $null }
            ''
            continue
        }
        if ($htmlEnd) {
            $htmlEnd = Get-RoutingHtmlEnd $line $htmlEnd -RawBlock:([bool]$rawTag)
            if ($htmlEnd -in @('-->','(?!)') -or !$htmlEnd) { $rawTag = $null }
            ''
            continue
        }
        if ($line -cmatch '\A {0,3}(?<fence>`{3,}|~{3,})(?<info>.*)\z') {
            $fence = $Matches.fence
            if ($fence[0] -eq '~' -or -not $Matches.info.Contains('`')) {
                $fenceEnd = '\A {0,3}' + $fence[0] + '{' + $fence.Length + ',}[ \t]*\z'
                ''
                continue
            }
        }
        if ($line -cmatch '\A(?: {4}| {0,3}\t)') {
            ''
            continue
        }
        if ($line -cmatch '\A {0,3}(?:<\?|<!\[CDATA\[|<![A-Z])') {
            $htmlEnd = switch -Regex ($Matches[0].TrimStart()) {
                '^<\?' { '\?>' }
                '^<!\[' { '\]\]>' }
                default { '>' }
            }
            $htmlEnd = Get-RoutingHtmlEnd $line $htmlEnd
            ''
            continue
        }
        $raw = if ($line -cnotmatch '\A {0,3}>') {
            Get-RoutingMarkup $line | Where-Object { $_.Groups['tag'].Success } | Select-Object -First 1
        }
        if ($raw) {
            $tag = $raw.Groups['tag'].Value
            $tagPrefixLength = $raw.Index + $raw.Length
            $opening = [regex]::Match($line.Substring($tagPrefixLength), '\A(?:[^<>"'']|"[^"]*"|''[^'']*'')*>')
            if (!$opening.Success -or $tag -ieq 'plaintext') {
                $htmlEnd = '(?!)'
            } elseif ($tag -notin @('area','base','br','col','embed','hr','img','input','link','meta','param','source','track','wbr')) {
                $rawTag = $tag
                $rest = $line.Substring($tagPrefixLength + $opening.Length)
                $htmlEnd = '</' + $tag + '[ \t]*>'
                $htmlEnd = Get-RoutingHtmlEnd $rest $htmlEnd -RawBlock
                if ($htmlEnd -in @('-->','(?!)') -or !$htmlEnd) { $rawTag = $null }
            }
            ''
            continue
        }
        if ($line -cnotmatch '\A {0,3}>' -and $line.Contains('<!--')) {
            $lastComment = Get-LastRoutingComment $line
            if ($lastComment) {
                if ($lastComment.Groups['open'].Success) { $htmlEnd = '-->' }
                ''
                continue
            }
        }
        $line
    }
    return $lines -join "`n"
}

function Read-RoutingTable([string[]]$Lines, [string]$Title) {
    $heading = '\A#{2,3} ' + [regex]::Escape($Title) + '\z'
    $index = -1
    for ($i = 0; $i -lt $Lines.Count; $i++) {
        if ($Lines[$i] -cnotmatch $heading) { continue }
        if ($index -ge 0) { return }
        $index = $i + 1
    }
    if ($index -lt 0) { return }
    while ($index -lt $Lines.Count -and $Lines[$index] -match '^\s*(?:>|$)') { $index++ }
    $rows = [Collections.Generic.List[object]]::new()
    while ($index -lt $Lines.Count -and $Lines[$index] -match '^ {0,3}\|') {
        $line = $Lines[$index].Trim()
        if ($line.Contains('\|')) { return }
        $line = $line.Substring(1)
        if ($line.EndsWith('|')) { $line = $line.Substring(0, $line.Length - 1) }
        $rows.Add(@($line.Split('|') | ForEach-Object { $_.Trim() }))
        $index++
    }
    if ($rows.Count -lt 2 -or @($rows[1] | Where-Object { $_ -cnotmatch '\A:?-{3,}:?\z' }).Count) { return }
    $columns = [Collections.Generic.Dictionary[string,int]]::new([StringComparer]::Ordinal)
    for ($i = 0; $i -lt $rows[0].Count; $i++) {
        if ($columns.ContainsKey($rows[0][$i])) { return }
        $columns.Add($rows[0][$i], $i)
    }
    if (@($rows | Where-Object { $_.Count -ne $columns.Count }).Count) { return }
    $entries = [Collections.Generic.List[object]]::new()
    for ($i = 2; $i -lt $rows.Count; $i++) { $entries.Add($rows[$i]) }
    return @{ columns = $columns; entries = $entries.ToArray() }
}

function Test-RoutingTargets($Plan, $Basis) {
    if (-not $Basis -or -not $Plan.routing_work -or -not $Plan.targets.Count) { return $false }
    try { $decoded = Read-Utf8 $Basis.bytes }
    catch { return $false }
    $body = Get-RoutingBody $decoded.text
    $blocks = [regex]::Matches($body, '(?m)^## 업무:[ \t]*(?<name>[^\n]*)\n?(?<body>[\s\S]*?)(?=^## 업무:|\z)')
    $workBlock = @($blocks | Where-Object { $_.Groups['name'].Value.Trim() -ceq $Plan.routing_work })
    if ($workBlock.Count -ne 1) { return $false }
    $lines = $workBlock[0].Groups['body'].Value.Split([char]10)
    $roles = Read-RoutingTable $lines '알릴 곳'
    $changes = Read-RoutingTable $lines '변경 종류별 알릴 곳'
    if (-not $roles -or -not $changes) { return $false }
    $roleKey = '알릴 곳'
    if (-not $roles.columns.ContainsKey($roleKey)) { $roleKey = '받는 곳' }
    $orderKey = '알릴 곳(차례대로)'
    if (-not $changes.columns.ContainsKey($orderKey)) { $orderKey = '알릴 곳' }
    if (-not $roles.columns.ContainsKey($roleKey) -or -not $roles.columns.ContainsKey('종류') -or
        -not $changes.columns.ContainsKey('변경') -or -not $changes.columns.ContainsKey($orderKey)) { return $false }
    $byRole = [Collections.Generic.Dictionary[string,string]]::new([StringComparer]::Ordinal)
    foreach ($row in $roles.entries) {
        $name = $row[$roles.columns[$roleKey]]
        if (-not $name -or $byRole.ContainsKey($name)) { return $false }
        $byRole.Add($name, $row[$roles.columns['종류']])
    }
    $selected = @($changes.entries | Where-Object { $_[$changes.columns['변경']] -ceq $Plan.routing_change })
    if ($selected.Count -ne 1) { return $false }
    $orderedRoles = $selected[0][$changes.columns[$orderKey]] -split '[,→]'
    if ($orderedRoles.Count -ne $Plan.targets.Count) { return $false }
    for ($i = 0; $i -lt $orderedRoles.Count; $i++) {
        $name = $orderedRoles[$i].Trim()
        $recipient = $Plan.targets[$i]
        $kind = '방'
        if ($recipient.kind -ceq 'person') { $kind = '사람' }
        if ($name -cne $recipient.role -or -not $byRole.ContainsKey($name) -or $byRole[$name] -cne $kind) { return $false }
    }
    return $true
}

function Read-Version($Record, $Scope, $Sources, [string]$PolicyHash, [string]$RoutingHash, [bool]$IsPending = $false) {
    if ($Record.id -cnotmatch $guidPattern -or $Record.sha256 -cnotmatch $hashPattern) { Stop-Change 'history_invalid' }
    $resultRoot = Get-Folder (Get-Folder $work '결과') '변경영향'
    $caseFolder = Get-Folder (Get-Folder $resultRoot '후보') $Case
    $dir = Join-Path $caseFolder $Record.id
    if (-not (Get-SafeItem $dir $true $true)) { Stop-Change 'candidate_changed' }
    $file = Read-LocalFile (Join-Path $dir 'review.json') 'candidate_changed'
    if ($file.hash -cne $Record.sha256) { Stop-Change 'candidate_changed' }
    $review = Read-Json $file
    if ($review.candidate -cne $Record.id -or $review.policy_sha256 -cne $PolicyHash -or
        $review.routing.sha256 -cne $RoutingHash) { Stop-Change 'basis_changed' }
    $tables = @{}
    $expectedNames = @('review.json')
    foreach ($entry in $Scope.files) {
        if ($entry.kind -cnotin @('csv','tsv')) { continue }
        $name = $entry.id + '.' + $entry.kind
        $expectedNames += $name
        $original = $Sources[$entry.id]
        $saved = @($review.files | Where-Object { $_.id -ceq $entry.id })
        if ($saved.Count -ne 1 -or $original.hash -cne $saved[0].source_sha256) { Stop-Change 'basis_changed' }
        $local = Read-LocalFile (Join-Path $dir $name) 'candidate_changed'
        if ($local.hash -cne $saved[0].candidate_sha256) { Stop-Change 'candidate_changed' }
        $tables[$entry.id] = $local
    }
    $actualNames = @(Get-ChildItem -LiteralPath $dir -Force | ForEach-Object { $_.Name })
    if (Compare-Object $expectedNames $actualNames -CaseSensitive) { Stop-Change 'candidate_changed' }
    if ($review.schema -cne $reviewSchema) {
        $hasUncheckedTargets = $review.routing.state -ceq 'verified' -or $review.routing.targets.Count -gt 0
        if ($IsPending -and ($review.schema -cnotin @('staff-roster-change/2','staff-roster-change/3','staff-roster-change/4') -or $hasUncheckedTargets)) {
            Stop-Change 'review_needs_refresh'
        }
        if ($hasUncheckedTargets) {
            # Keep confirmed files usable while retiring routing evidence from the old parser.
            $review.routing | Add-Member -NotePropertyName state -NotePropertyValue 'needs_confirmation' -Force
            $review.routing | Add-Member -NotePropertyName targets -NotePropertyValue @() -Force
        }
    }
    return @{ review = $review; files = $tables }
}

function Write-Event([string]$Phase, $Record, $Accepted) {
    $event = [ordered]@{
        phase = $Phase; record = $Record; accepted = $Accepted; utc = [DateTime]::UtcNow.ToString('o')
    }
    $temp = Join-Path $caseHistory ([Guid]::NewGuid().ToString('N') + '.tmp')
    $nextName = '{0:D8}.json' -f ($sequence + 1)
    Write-NewBytes $temp (ConvertTo-JsonBytes $event)
    [IO.File]::Move($temp, (Join-Path $caseHistory $nextName))
    return $event
}

function Get-ReviewResult([string]$Phase, $Record, $Review) {
    return @{
        state = $Phase; candidate = $Record.id; digest = $Record.sha256
        folder = "결과/변경영향/후보/$Case/$($Record.id)"; review = $Review
        delivery = 'not_sent'; choices = @('1. 이 버전으로 확정한다', '2. 수정하고 다시 확인한다', '취소')
    }
}

function Get-AcceptedResult($Record, $Version, [string]$Problem) {
    if (-not $Record) { return }
    $result = @{ candidate = $Record.id; digest = $Record.sha256 }
    if ($Version) {
        $result.state = 'confirmed'
        $result.review = $Version.review
    }
    else {
        $result.state = 'unavailable'
        $result.code = $Problem
    }
    return $result
}

function Test-BasisFailure([string]$Code) {
    return $Code -cin @('scope_missing','scope_invalid','invalid_json','missing_path','unsafe_path',
        'approved_source_missing','candidate_changed','basis_changed','routing_basis_changed','file_too_large','review_needs_refresh')
}

function Get-FileCheck($Entry, $Source, [string]$TargetId, $Patch, [string]$SourceFailure) {
    $result = @{ id = $Entry.id; candidate_created = $false }
    if ($Entry.kind -cnotin @('csv','tsv')) {
        $result.status = $Entry.kind
        $result.reason = $unavailable[$Entry.kind]
        return @{ result = $result }
    }
    $result.name = $Entry.id + '.' + $Entry.kind
    if ($SourceFailure) {
        $result.status = 'source_unavailable'
        $result.code = $SourceFailure
        $result.reason = $fileReasons[$SourceFailure]
        return @{ result = $result; blocked = $SourceFailure }
    }
    try { $table = Read-Table $Source $Entry.kind }
    catch {
        $code = Get-ChangeCode $_.Exception
        $result.status = 'format_failed'
        $result.code = $code
        $result.reason = $fileReasons[$code]
        return @{ result = $result; blocked = $code }
    }
    if (-not $TargetId) {
        $result.status = 'not_created'
        $result.reason = '다른 입력 파일을 확인하지 못해 후보 묶음이 만들어지지 않았습니다.'
        return @{ result = $result }
    }
    $row = $table.rows[$TargetId]
    $blocked = $null
    $result.found = [bool]$row
    if (-not $row) {
        $result.status = 'target_missing'
        $result.reason = $fileReasons.target_missing
        if ($Patch) { $blocked = 'target_missing' }
    }
    else {
        $result.status = 'target_found'
        $result.row = @{ number = $row.line + 1; group = $row.group; status = $row.status }
        if ($Patch -and $row[$Patch.column] -cne $Patch.before) {
            $result.status = 'value_changed'
            $result.reason = $fileReasons.value_changed
            $blocked = 'value_changed'
        }
    }
    $result.counts = Measure-Table $table
    return @{ result = $result; table = $table; blocked = $blocked }
}

function Invoke-Change {
    if ($Action -cnotin @('Inspect','Propose','Revise','Status','Confirm','Cancel') -or $Case -cnotmatch $slug -or $Case -match '\A(?:con|prn|aux|nul|com[1-9]|lpt[1-9])\z' -or
        ($Action -cin @('Propose','Revise') -and $Request -cnotmatch $guidPattern) -or
        ($Action -cin @('Revise','Confirm','Cancel') -and ($Candidate -cnotmatch $guidPattern -or $Digest -cnotmatch $hashPattern)) -or
        ($Action -ceq 'Inspect' -and $Target -cnotmatch $idPattern) -or
        ($UseFreshSources -and $Action -cnotin @('Propose','Inspect'))) { Stop-Change 'invalid_arguments' }

    $work = Get-LocalWorkRoot $WorkDir
    $caseHistory = $work
    foreach ($part in @('.상태','roster-check','change-loop',$Case)) {
        $caseHistory = Join-Path $caseHistory $part
        if (-not (Get-SafeItem $caseHistory $true $true)) { $caseHistory = $null; break }
    }
    $scopeFile = $null
    if (-not $caseHistory) {
        if ($Action -ceq 'Status') { return @{ state = 'empty'; delivery = 'not_sent' } }
        if ($Action -cin @('Revise','Confirm','Cancel')) { Stop-Change 'review_not_current' }
        $scopeFile = Read-ScopeFile
        $scope = Read-Scope $scopeFile
        if ($Action -ceq 'Propose') {
            $caseHistory = Get-Folder (Get-Folder (Get-Folder (Get-Folder $work '.상태' $true) 'roster-check' $true) 'change-loop' $true) $Case $true
        }
    }
    $events = @()
    if ($caseHistory) {
        $lockPath = Join-Path $caseHistory 'write.lock'
        $null = Get-SafeItem $lockPath $false $true
        try { $streams.Add([IO.File]::Open($lockPath, [IO.FileMode]::OpenOrCreate, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)) }
        catch [IO.IOException] { Stop-Change 'case_busy' }
        $events = @(Get-ChildItem -LiteralPath $caseHistory -Force | Where-Object { $_.Name -cmatch '\A[0-9]{8}\.json\z' } | Sort-Object Name)
    }
    $sequence = $events.Count
    $state = @{ phase = 'empty'; accepted = $null; record = $null }
    if ($sequence) {
        $latest = $events[-1]
        if ($latest.Name -cne ('{0:D8}.json' -f $sequence)) { Stop-Change 'history_invalid' }
        $state = Read-Json (Read-LocalFile $latest.FullName 'history_invalid')
        if ($state.phase -cnotin @('pending','confirmed','cancelled','invalidated')) { Stop-Change 'history_invalid' }
    }
    $isPending = $state.phase -ceq 'pending'
    if ($Action -cin @('Revise','Confirm','Cancel') -and
        (-not $isPending -or $Candidate -cne $state.record.id -or $Digest -cne $state.record.sha256)) {
        Stop-Change 'review_not_current'
    }
    if ($Action -ceq 'Cancel') {
        $null = Write-Event 'cancelled' $state.record $state.accepted
        return @{ state = 'cancelled'; candidate = $Candidate; delivery = 'not_sent' }
    }
    if (($Action -ceq 'Propose' -and $isPending) -or ($UseFreshSources -and $isPending)) { Stop-Change 'review_pending' }
    if ($Action -ceq 'Status' -and -not $isPending -and -not $state.accepted) {
        return @{ state = $state.phase; candidate = $state.record.id; delivery = 'not_sent' }
    }

    $routingHash = ''
    $routingBasis = $null
    try {
        if (-not $scopeFile) {
            $scopeFile = Read-ScopeFile
            $scope = Read-Scope $scopeFile
        }
        $routingPath = Get-RoutingPath $scope.routing_source
        if ($routingPath) {
            $routingBasis = Read-LocalFile $routingPath 'routing_basis_changed'
            $routingHash = $routingBasis.hash
        }
        $inputFolderFailure = $null
        try { $inputFolder = Get-Folder (Get-Folder (Get-Folder $work '지식') '명단변경연습') $Case }
        catch { $inputFolderFailure = Get-ChangeCode $_.Exception }
        $sources = @{}
        $sourceFailures = @{}
        $firstSourceFailure = $inputFolderFailure
        foreach ($entry in $scope.files) {
            if ($entry.kind -cnotin @('csv','tsv')) { continue }
            $code = $inputFolderFailure
            if (-not $code) {
                try {
                    $sources[$entry.id] = Read-LocalFile (Join-Path $inputFolder ($entry.id + '.' + $entry.kind)) 'approved_source_missing'
                }
                catch { $code = Get-ChangeCode $_.Exception }
            }
            if ($code) {
                if (-not $firstSourceFailure) { $firstSourceFailure = $code }
                if ($code -ceq 'missing_path') { $code = 'approved_source_missing' }
                $sourceFailures[$entry.id] = $code
            }
        }
        if ($firstSourceFailure) {
            $files = foreach ($entry in $scope.files) {
                (Get-FileCheck $entry $sources[$entry.id] '' $null $sourceFailures[$entry.id]).result
            }
            Stop-Change $firstSourceFailure $files
        }
    }
    catch {
        $code = Get-ChangeCode $_.Exception
        if ($isPending -and (Test-BasisFailure $code)) {
            $state = Write-Event 'invalidated' $state.record $state.accepted
        }
        if ($Action -ceq 'Status' -and $state.phase -cne 'pending') {
            $result = @{ state = $state.phase; candidate = $state.record.id; delivery = 'not_sent'
                accepted = (Get-AcceptedResult $state.accepted $null $code) }
            if ($_.Exception.Data.Contains('files')) { $result.files = $_.Exception.Data['files'] }
            return $result
        }
        throw
    }
    $accepted = $null
    $acceptedProblem = $null
    if ($state.accepted) {
        try { $accepted = Read-Version $state.accepted $scope $sources $scopeFile.hash $routingHash }
        catch { $acceptedProblem = $_ }
    }
    $acceptedResult = Get-AcceptedResult $state.accepted $accepted (Get-ChangeCode $acceptedProblem.Exception)
    $pending = $null
    if ($isPending) {
        try {
            $pending = Read-Version $state.record $scope $sources $scopeFile.hash $routingHash $true
            if ($pending.review.base_candidate -and $pending.review.base_candidate -cne $state.accepted.id) {
                Stop-Change 'history_invalid'
            }
            if ($acceptedProblem -and
                ($pending.review.base_candidate -or -not (Test-BasisFailure (Get-ChangeCode $acceptedProblem.Exception)))) {
                throw $acceptedProblem
            }
            if (-not $pending.review.base_candidate -and $accepted) { Stop-Change 'basis_changed' }
            if ($Action -ceq 'Confirm') { $null = Get-RoutingPath $scope.routing_source }
        }
        catch {
            $code = Get-ChangeCode $_.Exception
            if (-not (Test-BasisFailure $code)) { throw }
            $state = Write-Event 'invalidated' $state.record $state.accepted
            if ($Action -ceq 'Status') {
                return @{ state = $state.phase; candidate = $state.record.id; code = $code
                    accepted = $acceptedResult; delivery = 'not_sent' }
            }
            throw
        }
    }
    if ($Action -ceq 'Status') {
        $result = @{ state = $state.phase; candidate = $state.record.id; delivery = 'not_sent' }
        if ($isPending) { $result = Get-ReviewResult 'pending' $state.record $pending.review }
        elseif ($state.phase -ceq 'confirmed' -and $accepted) {
            $result.digest = $state.record.sha256
            $result.review = $accepted.review
        }
        $result.accepted = $acceptedResult
        return $result
    }
    if ($Action -ceq 'Confirm') {
        $null = Write-Event 'confirmed' $state.record $state.record
        return @{ state = 'confirmed'; candidate = $Candidate; digest = $Digest; delivery = 'not_sent' }
    }
    if (-not $isPending -and -not $accepted) {
        if ($state.phase -ceq 'invalidated' -and -not $UseFreshSources) { Stop-Change 'fresh_sources_required' }
        if ($acceptedProblem -and (-not $UseFreshSources -or -not (Test-BasisFailure (Get-ChangeCode $acceptedProblem.Exception)))) {
            throw $acceptedProblem
        }
    }

    $prior = $sources
    $baseline = $sources
    $baselineId = $null
    if ($accepted) {
        $prior = $accepted.files
        $baseline = $accepted.files
        $baselineId = $state.accepted.id
    }
    if ($pending) {
        $prior = $pending.files
        $baselineId = $pending.review.base_candidate
        if (-not $baselineId) { $baseline = $sources }
    }
    if ($Action -ceq 'Inspect') {
        $locations = foreach ($entry in $scope.files) {
            (Get-FileCheck $entry $prior[$entry.id] $Target $null).result
        }
        $inspectedCandidate = $baselineId
        if ($pending) { $inspectedCandidate = $state.record.id }
        return @{
            state = $state.phase; scope = $scope.scope; target_id = $Target
            basis_candidate = $inspectedCandidate; files = @($locations); routing_source = $scope.routing_source
            routing_sha256 = $routingHash; delivery = 'not_sent'
        }
    }

    $resultRoot = Get-Folder (Get-Folder $work '결과') '변경영향'
    $requestDir = Get-Folder (Get-Folder $resultRoot '요청') $Case
    $plan = Read-Request (Read-LocalFile (Join-Path $requestDir ($Request + '.json'))) $scope $routingHash
    if ($pending -and $plan.change -cne $pending.review.change) { Stop-Change 'request_invalid' }
    $targetId = $plan.patches[0].id
    if ($pending -and $targetId -cne $pending.review.target_id) { Stop-Change 'target_mismatch' }
    $patches = @{}
    foreach ($patch in $plan.patches) { $patches[$patch.file] = $patch }
    $checks = @{}
    $files = foreach ($entry in $scope.files) {
        $check = Get-FileCheck $entry $prior[$entry.id] $targetId $patches[$entry.id]
        $checks[$entry.id] = $check
        $check.result
    }
    $failure = @($scope.files | ForEach-Object { $checks[$_.id].blocked } | Where-Object { $_ } | Select-Object -First 1)
    if ($failure.Count) {
        foreach ($file in $files) {
            if ($file.status -ceq 'target_found') {
                $file.status = 'not_created'
                $file.reason = '다른 파일의 변경 조건을 확인하지 못해 후보 묶음이 만들어지지 않았습니다.'
            }
        }
        Stop-Change $failure[0] $files
    }
    $outputs = @{}
    $files = foreach ($entry in $scope.files) {
        $check = $checks[$entry.id]
        $file = $check.result
        if (-not $check.table) {
            $file
            continue
        }
        $table = $check.table
        $patch = $patches[$entry.id]
        $candidateBytes = Update-Table $table $patch
        $name = $file.name
        $outputs[$name] = $candidateBytes
        $baseTable = Read-Table $baseline[$entry.id] $entry.kind
        $priorTable = Read-Table $prior[$entry.id] $entry.kind
        $baseDiff = @(Compare-Tables $baseTable $table)
        $priorDiff = @(Compare-Tables $priorTable $table)
        if ($file.found) {
            $file.status = 'unchanged'
            if ($baseDiff.Count) { $file.status = 'changed' }
        }
        $file.Remove('counts')
        $file.Remove('row')
        $file.candidate_created = $true
        $file += @{
            patches = [int]($null -ne $patch)
            source_sha256 = $sources[$entry.id].hash; base_sha256 = $baseline[$entry.id].hash
            previous_sha256 = $prior[$entry.id].hash; candidate_sha256 = (Get-Hash $candidateBytes)
            changes_from_base = $baseDiff; changes_from_previous = $priorDiff
            base_counts = (Measure-Table $baseTable); previous_counts = (Measure-Table $priorTable)
            candidate_counts = (Measure-Table $table)
        }
        $file
    }
    $id = [Guid]::NewGuid().ToString('N')
    $precedingId = $baselineId
    if ($pending) { $precedingId = $state.record.id }
    $targets = @()
    $routingStatus = 'needs_confirmation'
    if (Test-RoutingTargets $plan $routingBasis) {
        $routingStatus = 'verified'
        $targets = @(foreach ($recipient in $plan.targets) {
            @{ role = $recipient.role; kind = $recipient.kind; reason = $noticeReasons[$recipient.reason] }
        })
    }
    $review = [ordered]@{
        schema = $reviewSchema; scope = $scope.scope; target_id = $targetId
        case = $Case; candidate = $id; base_candidate = $baselineId
        previous_candidate = $precedingId; policy_sha256 = $scopeFile.hash; change = $plan.change
        created_utc = [DateTime]::UtcNow.ToString('o'); files = @($files)
        routing = @{
            source = $scope.routing_source; sha256 = $routingHash; targets = $targets; state = $routingStatus
            delivery = 'not_sent'; approval = 'separate'
        }
    }
    $reviewBytes = ConvertTo-JsonBytes $review
    if ($reviewBytes.Length -gt 1MB) { Stop-Change 'review_too_large' }
    $record = @{ id = $id; sha256 = (Get-Hash $reviewBytes) }
    $null = Get-RoutingPath $scope.routing_source
    $caseFolder = Get-Folder (Get-Folder $resultRoot '후보' $true) $Case $true
    $stage = Get-Folder $caseFolder ('.building-' + $id) $true
    foreach ($name in $outputs.Keys) { Write-NewBytes (Join-Path $stage $name) $outputs[$name] }
    Write-NewBytes (Join-Path $stage 'review.json') $reviewBytes
    [IO.Directory]::Move($stage, (Join-Path $caseFolder $id))
    $null = Write-Event 'pending' $record $state.accepted
    return Get-ReviewResult 'pending' $record $review
}

try {
    Invoke-Change | ConvertTo-Json -Depth 16
    exit 0
}
catch {
    $result = @{ state = 'blocked'; code = (Get-ChangeCode $_.Exception); delivery = 'not_sent' }
    if ($Action -cin @('Propose','Revise')) { $result.candidate_created = $false }
    if ($_.Exception.Data.Contains('files')) { $result.files = $_.Exception.Data['files'] }
    $result | ConvertTo-Json -Depth 8
    exit 2
}
finally {
    foreach ($stream in $streams) { $stream.Dispose() }
}
