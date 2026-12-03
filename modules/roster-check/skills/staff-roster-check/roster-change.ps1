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
$valuePatterns = @{ group = '\A[1-9][0-9]?조\z'; status = '\A(?:참가|대기|취소)\z' }
$unavailable = @{
    print = '인쇄물·현장 물품은 교체 여부와 수량 확인이 필요합니다.'
    unsupported = '파일 형식과 수정 후 보존을 검증하지 않았습니다.'
    unverified = '파일 위치, 현재 버전, 값 또는 사용 허용을 확인하지 못했습니다.'
    'read-only' = '원본은 보기만 허용되어 후보 생성 대상에 포함되지 않았습니다.'
    'not-applicable' = '연쇄 순서를 확인한 결과 이번 변경에 해당하지 않습니다.'
}
$noticeReasons = @{
    'group-count' = '바뀐 조와 조별 인원 확인'
    headcount = '전체 참가 인원 확인'
    printing = '교체할 출력물과 수량 확인'
    schedule = '배정과 일정에 영향이 있는지 확인'
    preparation = '좌석, 숙소 또는 준비 수량에 영향이 있는지 확인'
}

function Stop-Change([string]$Code) { throw ('roster_change:' + $Code) }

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

function Update-Table($Table, $Patches) {
    foreach ($patch in $Patches) {
        $row = $Table.rows[$patch.id]
        if (-not $row) { Stop-Change 'target_missing' }
        if ($row[$patch.column] -cne $patch.before) { Stop-Change 'value_changed' }
        $row[$patch.column] = $patch.after
        $Table.lines[$row.line] = @($patch.id, $row.group, $row.status) -join $Table.delimiter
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
                @{ row = $new.line + 1; column = $column; before = $old[$column]; after = $new[$column] }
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

function Read-RoutingBasis($Scope) {
    $path = switch -Case ($Scope.routing_source) {
        'institution' { Join-Path (Get-Folder $work '기관설정') '연쇄순서.md' }
        'personal' {
            $org = Join-Path $work '기관설정'
            if ((Get-SafeItem $org $true $true) -and (Get-SafeItem (Join-Path $org '연쇄순서.md') $false $true)) {
                Stop-Change 'routing_basis_changed'
            }
            Join-Path (Get-Folder $work '내설정') '연쇄순서.md'
        }
        'example' { Join-Path (Get-Folder (Get-Folder $work '지식') '양식') '연쇄순서_예시.md' }
    }
    if ($path) { return (Read-LocalFile $path 'routing_basis_changed').hash }
    return ''
}

function Read-Request($RequestFile, $Scope, [string]$BasisHash) {
    $plan = Read-Json $RequestFile
    Assert-Keys $plan @('change', 'routing_sha256', 'targets', 'patches') 'request_invalid'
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
    $supported = @($Scope.files | Where-Object { $_.kind -cin @('csv','tsv') } | ForEach-Object { $_.id })
    foreach ($patch in $plan.patches) {
        Assert-Keys $patch @('file','id','column','before','after') 'request_invalid'
        if ($patch.file -isnot [string] -or $supported -cnotcontains $patch.file -or
            $patch.id -isnot [string] -or $patch.id -cnotmatch $idPattern -or $patch.column -cne $plan.change -or
            $patch.before -isnot [string] -or $patch.before -cnotmatch $valuePatterns[$plan.change] -or
            $patch.after -isnot [string] -or $patch.after -cnotmatch $valuePatterns[$plan.change]) {
            Stop-Change 'request_invalid'
        }
        $cell = $patch.file + ':' + $patch.id
        if ($edited.ContainsKey($cell)) { Stop-Change 'ambiguous_patch' }
        $edited[$cell] = $true
    }
    return $plan
}

function Read-Version($Record, $Scope, $Sources, [string]$PolicyHash, [string]$RoutingHash) {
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
        choices = @('1. 이 버전으로 확정한다', '2. 수정하고 다시 확인한다', '취소')
    }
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
    if ($Action -ceq 'Status' -and $state.phase -cin @('empty','cancelled','invalidated')) {
        return @{ state = $state.phase; delivery = 'not_sent' }
    }
    if ($Action -cin @('Propose','Inspect') -and $state.phase -ceq 'invalidated' -and -not $UseFreshSources) {
        Stop-Change 'fresh_sources_required'
    }

    try {
        if (-not $scopeFile) {
            $scopeFile = Read-ScopeFile
            $scope = Read-Scope $scopeFile
        }
        $routingHash = Read-RoutingBasis $scope
        $inputFolder = Get-Folder (Get-Folder (Get-Folder $work '지식') '명단변경연습') $Case
        $sources = @{}
        foreach ($entry in $scope.files) {
            if ($entry.kind -cin @('csv','tsv')) {
                $sources[$entry.id] = Read-LocalFile (Join-Path $inputFolder ($entry.id + '.' + $entry.kind)) 'approved_source_missing'
            }
        }
        $pending = $null
        if ($isPending) {
            $pending = Read-Version $state.record $scope $sources $scopeFile.hash $routingHash
            if ($pending.review.base_candidate -and $pending.review.base_candidate -cne $state.accepted.id) {
                Stop-Change 'history_invalid'
            }
        }
        $accepted = $null
        if ($state.accepted -and -not $UseFreshSources -and (-not $isPending -or $pending.review.base_candidate)) {
            $accepted = Read-Version $state.accepted $scope $sources $scopeFile.hash $routingHash
        }
    }
    catch {
        if (($isPending -or $state.phase -ceq 'confirmed') -and
            $_.Exception.Message -cmatch '\Aroster_change:(?:scope_missing|scope_invalid|invalid_json|missing_path|unsafe_path|approved_source_missing|candidate_changed|basis_changed|routing_basis_changed|file_too_large)\z') {
            $null = Write-Event 'invalidated' $state.record $state.accepted
        }
        throw
    }
    if ($Action -ceq 'Status') {
        if ($isPending) { return Get-ReviewResult 'pending' $state.record $pending.review }
        return @{ state = 'confirmed'; candidate = $state.record.id; digest = $state.record.sha256; review = $accepted.review; delivery = 'not_sent' }
    }
    if ($Action -ceq 'Confirm') {
        $null = Write-Event 'confirmed' $state.record $state.record
        return @{ state = 'confirmed'; candidate = $Candidate; digest = $Digest; delivery = 'not_sent' }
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
            if ($sources.ContainsKey($entry.id)) {
                $table = Read-Table $prior[$entry.id] $entry.kind
                $row = $table.rows[$Target]
                $position = $null
                if ($row) { $position = @{ number = $row.line + 1; group = $row.group; status = $row.status } }
                @{ id = $entry.id; found = [bool]$row; row = $position; counts = (Measure-Table $table) }
            }
            else { @{ id = $entry.id; status = $entry.kind; reason = $unavailable[$entry.kind] } }
        }
        return @{
            state = $state.phase; files = @($locations); routing_source = $scope.routing_source
            routing_sha256 = $routingHash; delivery = 'not_sent'
        }
    }

    $resultRoot = Get-Folder (Get-Folder $work '결과') '변경영향'
    $requestDir = Get-Folder (Get-Folder $resultRoot '요청') $Case
    $plan = Read-Request (Read-LocalFile (Join-Path $requestDir ($Request + '.json'))) $scope $routingHash
    if ($pending -and $plan.change -cne $pending.review.change) { Stop-Change 'request_invalid' }
    $outputs = @{}
    $files = foreach ($entry in $scope.files) {
        if (-not $sources.ContainsKey($entry.id)) {
            @{ id = $entry.id; status = $entry.kind; reason = $unavailable[$entry.kind] }
            continue
        }
        $table = Read-Table $prior[$entry.id] $entry.kind
        $patches = @($plan.patches | Where-Object { $_.file -ceq $entry.id })
        $candidateBytes = Update-Table $table $patches
        $name = $entry.id + '.' + $entry.kind
        $outputs[$name] = $candidateBytes
        $baseTable = Read-Table $baseline[$entry.id] $entry.kind
        $priorTable = Read-Table $prior[$entry.id] $entry.kind
        $baseDiff = @(Compare-Tables $baseTable $table)
        $priorDiff = @(Compare-Tables $priorTable $table)
        $status = 'unchanged'
        if ($baseDiff.Count) { $status = 'changed' }
        @{
            id = $entry.id; status = $status; name = $name; patches = $patches.Count
            source_sha256 = $sources[$entry.id].hash; base_sha256 = $baseline[$entry.id].hash
            previous_sha256 = $prior[$entry.id].hash; candidate_sha256 = (Get-Hash $candidateBytes)
            changes_from_base = $baseDiff; changes_from_previous = $priorDiff
            base_counts = (Measure-Table $baseTable); previous_counts = (Measure-Table $priorTable)
            candidate_counts = (Measure-Table $table)
        }
    }
    $id = [Guid]::NewGuid().ToString('N')
    $precedingId = $baselineId
    if ($pending) { $precedingId = $state.record.id }
    $targets = foreach ($recipient in $plan.targets) {
        @{ role = $recipient.role; kind = $recipient.kind; reason = $noticeReasons[$recipient.reason] }
    }
    $review = [ordered]@{
        schema = 'staff-roster-change/1'; case = $Case; candidate = $id; base_candidate = $baselineId
        previous_candidate = $precedingId; policy_sha256 = $scopeFile.hash; change = $plan.change
        created_utc = [DateTime]::UtcNow.ToString('o'); files = @($files)
        routing = @{
            source = $scope.routing_source; sha256 = $routingHash; targets = @($targets)
            delivery = 'not_sent'; approval = 'separate'
        }
    }
    $reviewBytes = ConvertTo-JsonBytes $review
    if ($reviewBytes.Length -gt 1MB) { Stop-Change 'review_too_large' }
    $record = @{ id = $id; sha256 = (Get-Hash $reviewBytes) }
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
    $code = 'io_or_permission_error'
    if ($_.Exception.Message -cmatch '\Aroster_change:([a-z0-9_]+)\z') { $code = $Matches[1] }
    @{ state = 'blocked'; code = $code; delivery = 'not_sent' } | ConvertTo-Json
    exit 2
}
finally {
    foreach ($stream in $streams) { $stream.Dispose() }
}
