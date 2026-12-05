# 자리배치표 도구. 명령과 설정은 docs/자리배치표_명세.md를 따릅니다.
param(
    [string]$Action,
    [string]$WorkDir,
    [string]$Round,
    [string]$Template,
    [string]$Profile,
    [string]$NoticeSession,
    [string]$Schedule,
    [string]$Manual,
    [string]$ManualSheet,
    [string]$ManualDigest,
    [string]$Columns,
    [string]$Version,
    [string]$Digest,
    [string]$Request,
    [string]$Edited,
    [string]$Lecture,
    [switch]$ScheduleChecked
)

$script:SeatOptions = @{}
foreach ($argument in $PSBoundParameters.Keys) { $script:SeatOptions[$argument] = $PSBoundParameters[$argument] }
$script:SeatIsLibrary = $MyInvocation.InvocationName -eq '.'
$ErrorActionPreference = 'Stop'
$groupTool = Join-Path (Split-Path -Parent $PSScriptRoot) 'staff-group-assign/group-assign.ps1'
if (-not [IO.File]::Exists($groupTool)) {
    Write-Output '{"state":"blocked","code":"tool_missing","message":"업무 도우미의 조 배정 스킬을 함께 설치해 주세요.","delivery":"not_sent"}'
    exit 2
}
. $groupTool
. (Join-Path $PSScriptRoot 'seat-input.ps1')
. (Join-Path $PSScriptRoot 'seat-layout.ps1')
. (Join-Path $PSScriptRoot 'seat-pptx.ps1')
. (Join-Path $PSScriptRoot 'seat-output.ps1')
$ErrorActionPreference = 'Stop'

$script:SeatSchema = 'staff-seat-chart/1'
$script:SeatMessages = @{
    group_not_confirmed = '먼저 이 회차의 조 배정을 확정해 주세요.'
    group_basis_changed = '최종 명단이나 조 배정 기준이 바뀌었습니다. 조 배정을 먼저 다시 확정해 주세요.'
    group_division_contract_missing = '현재 확정 조 배정에 분반 확인 기록이 없습니다. 새 도우미에서 조 배정을 다시 확정해 주세요.'
    division_invalid = '표시한 명단 행의 분반이 비었거나 이번 회차 분반 설정과 다릅니다. 최종 명단과 분반 설정을 확인해 주세요.'
    invalid_source_row = '표시한 행의 이름, 조, 역할 또는 행 번호를 확인해 주세요.'
    template_missing = '지난 회차 자리배치표 틀의 파일을 알려 주세요.'
    template_mismatch = '제목과 표의 짝 또는 강의장이 틀의 장 구성과 맞지 않습니다. 표시한 장과 강의장을 확인해 주세요.'
    table_unreadable = '표시한 장의 표를 읽을 수 없습니다. 합친 칸이나 그림 표가 있는지 확인해 주세요.'
    manual_not_confirmed = '직원이 이 손 조 배정 파일을 최종이라고 확인한 뒤, 방금 Plan으로 받은 확인값을 써 주세요.'
    manual_approval_changed = '손 조 배정 파일이 확인 뒤 바뀌었습니다. 새 확인값으로 다시 확인해 주세요.'
    basis_changed = '자리표를 검토한 뒤 기준이 바뀌었습니다. 조 배정이 바뀌었다면 먼저 새로 확정하고 자리표 초안을 다시 만들어 주세요.'
    config_invalid = '자리배치표 기관 설정 또는 시간·강의장 값의 모양을 확인해 주세요.'
    fixed_seat_changed = '고정한 자리나 사람을 그대로 이을 수 없습니다. 표시한 행과 위치를 확인해 주세요.'
    seat_occupied = '그 자리에 다른 참가자가 있습니다. 맞바꾸거나 빈칸을 골라 주세요.'
    edge_seat_unavailable = '끝자리 확인이 필요합니다. 자리표에서 다른 위치를 고르거나, 자리 교환 또는 기존 고정 해제를 직원이 확인해 주세요.'
    schedule_check_needed = '합반 시간과 반별 강의장을 직원이 확인한 뒤 확정해 주세요.'
    adopt_required = '기관 설정에 따라 직원이 고쳐 저장한 자리표 파일을 먼저 받아들여 주세요.'
    adopt_has_issues = '점검표에 맞지 않는 자리가 있습니다. 수정한 자리표를 다시 받아들이거나 새 후보를 만드세요.'
    ambiguous_roster_change = '같은 사람인지 확인할 수 없습니다. 표시한 앞 명단과 현재 명단의 행을 확인해 주세요.'
    too_many_people = '이 틀의 자리 범위를 넘었습니다. 칸 수가 더 많은 틀을 사용해 주세요.'
    no_confirmation = '이 회차에 확정한 자리표가 없습니다. 자리표를 먼저 확정해 주세요.'
}

function Open-SeatState($Root, $RoundName, [bool]$Write) {
    $dir = $Root
    foreach ($part in @('.상태','roster-check','seat-chart',$RoundName)) {
        $next = Join-Path $dir $part
        if (-not (Get-SafeItem $next $true $true) -and -not $Write) { return @{ count = 0; latest = $null; confirmed = $null } }
        $dir = Get-Folder $dir $part $Write
    }
    $lock = Join-Path $dir 'write.lock'
    $exists = Get-SafeItem $lock $false $true
    if ($Write -or $exists) {
        $mode = [IO.FileMode]::Open
        if ($Write) { $mode = [IO.FileMode]::OpenOrCreate }
        try { $script:Streams.Add([IO.File]::Open($lock, $mode, 'ReadWrite', 'None')) }
        catch [IO.IOException] { Stop-Group 'round_busy' }
    }
    $records = @(Get-ChildItem -LiteralPath $dir -Force | Where-Object Name -cmatch '^[0-9]{8}\.json$' | Sort-Object Name)
    $latest = $null
    $confirmed = $null
    for ($i = 0; $i -lt $records.Count; $i++) {
        if ($records[$i].Name -cne ('{0:D8}.json' -f ($i + 1))) { Stop-Group 'history_invalid' }
        $row = (Read-JsonFile $records[$i].FullName 'history_invalid').value
        if ($row.schema -cne $script:SeatSchema -or $row.round -cne $RoundName -or
            $row.version -cnotmatch '^v[0-9]{3}$' -or $row.digest -cnotmatch '^[0-9A-F]{64}$' -or
            $row.phase -cnotin @('pending','confirmed','cancelled')) { Stop-Group 'history_invalid' }
        if ($row.phase -ceq 'pending') {
            if ($latest -and [StringComparer]::Ordinal.Compare($row.version, $latest.version) -le 0) { Stop-Group 'history_invalid' }
        }
        elseif (-not $latest -or $latest.phase -cne 'pending' -or $latest.version -cne $row.version -or $latest.digest -cne $row.digest) {
            Stop-Group 'history_invalid'
        }
        if ($row.phase -ceq 'confirmed') {
            if ($row.receipt -cnotmatch '^[A-F0-9]{64}$') { Stop-Group 'history_invalid' }
            $confirmed = $row
        }
        $latest = $row
    }
    return @{ dir = $dir; count = $records.Count; latest = $latest; confirmed = $confirmed }
}

function Write-SeatEvent($State, [string]$Phase, $RoundName, $VersionName, $Hash, $Receipt = '') {
    $record = [ordered]@{ schema = $script:SeatSchema; phase = $Phase; round = $RoundName; version = $VersionName; digest = $Hash; receipt = $Receipt }
    $null = Write-RoundEvent $State $Phase $record
}

function Get-SeatResultDir($Root, $RoundName, [bool]$Create) {
    if (-not $Create) { return Find-SeatDirectory $Root @('결과','자리배치표',$RoundName) }
    $path = $Root
    foreach ($part in @('결과','자리배치표',$RoundName)) { $path = Get-Folder $path $part $true }
    return $path
}

function Find-SeatDirectory($Root, $Parts) {
    $path = $Root
    foreach ($part in $Parts) {
        $path = Join-Path $path $part
        if (-not (Get-SafeItem $path $true $true)) { return $null }
    }
    return $path
}

function Read-SeatVersion($Dir, $Record, $RoundName) {
    if (-not $Record) { return $null }
    if (-not $Dir) { Stop-Group 'version_changed' }
    $folder = Get-Folder $Dir $Record.version
    $path = Join-Path $folder 'review.json'
    $local = Read-LocalBytes $path 'version_changed' 8388608
    if ($local.hash -cne $Record.digest) { Stop-Group 'version_changed' }
    $review = $script:Utf8.GetString($local.bytes) | ConvertFrom-Json
    if ($review.schema -cne $script:SeatSchema -or $review.round -cne $RoundName -or $review.version -cne $Record.version) {
        Stop-Group 'version_changed'
    }
    $names = @(("$RoundName 자리배치표.pptx"), '자리목록.csv', '점검.md')
    if ($review.print_roster) { $names += '조별 참가자 명단.xlsx' }
    $actual = @(Get-ChildItem -LiteralPath $folder -Force | ForEach-Object Name)
    if ((Compare-Object ($names + 'review.json') $actual -CaseSensitive) -or $review.files.Count -ne $names.Count -or
        (Compare-Object $names @($review.files | ForEach-Object name) -CaseSensitive)) { Stop-Group 'version_changed' }
    foreach ($entry in $review.files) {
        if ((Get-SeatFileHash (Join-Path $folder $entry.name)) -cne $entry.sha256) { Stop-Group 'version_changed' }
    }
    if ($Record.phase -ceq 'confirmed') {
        $confirmed = Find-SeatDirectory $Dir @('확정', $Record.version)
        if (-not $confirmed) { Stop-Group 'version_changed' }
        $receipt = Read-JsonFile (Join-Path $confirmed 'confirmation.json') 'version_changed'
        if ($receipt.hash -cne $Record.receipt -or $receipt.value.version -cne $Record.version -or
            $receipt.value.digest -cne $Record.digest -or $receipt.value.round -cne $RoundName -or
            (Get-SeatFileHash (Join-Path $confirmed '알림초안_후보.md')) -cne $receipt.value.notice_sha256) { Stop-Group 'version_changed' }
    }
    return @{ folder = $folder; review = $review; digest = $Record.digest; version = $Record.version; phase = $Record.phase
        pptx = Join-Path $folder "$RoundName 자리배치표.pptx" }
}

function Select-SeatTemplate($Root, $Settings, $RoundName) {
    $currentNumber = 0
    if ($RoundName -match '^(\d{1,5})차$') { $currentNumber = [int]$Matches[1] }
    $templates = @($Settings.templates | Where-Object {
        $_ -and [string]$_.round -match '^[1-9][0-9]{0,4}$' -and (-not $currentNumber -or [int]$_.round -lt $currentNumber)
    } | Sort-Object @{Expression = { $_.profile -ceq $Settings.profile }; Descending = $true}, @{Expression = { [int]$_.round }; Descending = $true})
    foreach ($entry in $templates) {
        if (-not $entry.path -or [IO.Path]::GetExtension($entry.path) -ine '.pptx') { Stop-Group 'config_invalid' }
        try {
            $path = Assert-InputPath $entry.path
            $reason = 'latest'
            if ($entry.profile -ceq $Settings.profile) { $reason = 'same_profile_latest' }
            return @{ path = $path; reason = $reason }
        }
        catch { if ((Get-GroupCode $_.Exception) -cne 'missing_path') { throw } }
    }
    return $null
}

function Get-SeatPptxPath($Path, [switch]$AllowGenerated) {
    if ([IO.Path]::GetExtension($Path) -ine '.pptx') { Stop-Group 'invalid_arguments' }
    $full = Assert-InputPath $Path
    if (-not $AllowGenerated -and $full -match '[/\\]결과[/\\]자리배치표[/\\][^/\\]+[/\\]v[0-9]{3}[/\\]') {
        Stop-Group 'unsafe_path'
    }
    return $full
}

function Get-SeatInputs($Root, $RoundName, $Parameters, [bool]$Plan = $false) {
    $settings = Get-SeatSettings $Root $Parameters.profile
    $scheduleFile = $null
    $scheduleReason = ''
    if ($Parameters.schedule_path) {
        $schedulePath = Assert-InputPath $Parameters.schedule_path
        $scheduleFile = Read-JsonFile $schedulePath 'config_invalid'
        $scheduleReason = $scheduleFile.hash
    }
    $override = [ordered]@{}
    foreach ($obj in @($scheduleFile.value, $Parameters.schedule_overrides)) {
        foreach ($key in @('hall','time','divisions')) {
            if ($obj -and $obj.PSObject.Properties[$key]) { $override[$key] = $obj.$key }
        }
    }
    $scheduleValues = $null
    if ($override.Count) { $scheduleValues = [pscustomobject]$override }
    $session = $Parameters.notice_session
    if (-not $session) { $session = $RoundName }
    $schedule = Read-SeatSchedule $Root $settings $scheduleValues $session
    $route = Read-SeatRouting $Root $settings
    if ($Parameters.manual) {
        $path = Assert-InputPath $Parameters.manual
        $hash = Get-SeatFileHash $path
        if (-not $Plan -and $hash -cne $Parameters.manual_digest) {
            if (-not $Parameters.manual_digest) { Stop-Group 'manual_not_confirmed' }
            Stop-Group 'manual_approval_changed'
        }
        $source = [ordered]@{ kind = 'manual'; path = $path; hash = $hash; sheet = $Parameters.manual_sheet
            columns = $Parameters.columns; approved = (-not $Plan -and $hash -ceq $Parameters.manual_digest) }
    }
    else {
        if ($Parameters.manual_sheet -or $Parameters.columns -or $Parameters.manual_digest) { Stop-Group 'invalid_arguments' }
        $source = Get-SeatGroupSource $Root $RoundName
        $source['kind'] = 'group'
    }
    $template = $Parameters.template
    $reason = $Parameters.template_reason
    if (-not $template) {
        $selected = Select-SeatTemplate $Root $settings $RoundName
        if ($selected) { $template = $selected.path; $reason = $selected.reason }
    }
    if (-not $template) { Stop-Group 'template_missing' }
    $template = Get-SeatPptxPath $template
    $stamp = Get-SeatFileHash $template
    $basis = [ordered]@{ source = $source; template = $template; template_hash = $stamp; template_kind = $reason
        config_hash = $settings.hash; schedule_hash = $scheduleReason; notice_hash = $schedule.hash
        routing_hash = $route.hash; routing_path = $route.path }
    return @{ source = $source; template = $template; settings = $settings; schedule = $schedule; route = $route; basis = $basis; parameters = $Parameters }
}

function Test-SeatBasis($Root, $RoundName, $Review) {
    try {
        $now = Get-SeatInputs $Root $RoundName $Review.parameters
        return (ConvertTo-StableJson (Get-StateRecord $Review.basis)) -ceq (ConvertTo-StableJson $now.basis)
    }
    catch {
        if ((Get-GroupCode $_.Exception) -ceq 'round_busy') { throw }
        return $false
    }
}

function Assert-SeatInputs($Root, $RoundName, $Inputs, [bool]$Plan = $false) {
    $now = Get-SeatInputs $Root $RoundName $Inputs.parameters $Plan
    if ((ConvertTo-StableJson $now.basis) -cne (ConvertTo-StableJson $Inputs.basis)) { Stop-Group 'source_changed_during_run' }
}

function Get-SeatParameters($Options, $Before) {
    $parameters = [ordered]@{ profile = ''; notice_session = ''; schedule_path = ''; schedule_overrides = $null; template = ''
        template_reason = 'staff_selected'; adopted_time_override = $false; manual = ''; manual_sheet = ''; manual_digest = ''; columns = '' }
    if ($Before) { $parameters = Get-StateRecord $Before.review.parameters }
    if ($Options.Profile) { $parameters.profile = $Options.Profile }
    if ($Options.NoticeSession) { $parameters.notice_session = $Options.NoticeSession }
    if ($Options.Schedule) { $parameters.schedule_path = $Options.Schedule; $parameters.schedule_overrides = $null }
    if ($Options.Template) { $parameters.template = $Options.Template; $parameters.template_reason = 'staff_selected'; $parameters.adopted_time_override = $false }
    if ($Options.Manual) {
        $parameters.manual = $Options.Manual
        $parameters.manual_digest = $Options.ManualDigest
        $parameters.manual_sheet = $Options.ManualSheet
        $parameters.columns = $Options.Columns
    }
    elseif ($Options.ManualDigest -or $Options.ManualSheet -or $Options.Columns) { Stop-Group 'invalid_arguments' }
    return [pscustomobject]$parameters
}

function Set-SeatTemplateTime($Schedule, $Layouts, [bool]$UseTemplate) {
    if ($Schedule.time -and -not $UseTemplate) { return }
    $times = @($Layouts[0].section.tables | ForEach-Object { $_.times } | Select-Object -Unique)
    if ($times.Count -eq 1 -and $times[0] -match '^합반\s*\(([^()]+)\)$' -and (Test-SeatLabel $Matches[1] 80)) {
        $Schedule.time = $Matches[1]
        $Schedule.time_source = 'template'
    }
    elseif ($UseTemplate) { $Schedule.time = '' }
}

function Get-SeatPeopleReport($Inputs, $People) {
    return [ordered]@{
        participants = $People.people.Count; excluded_leaders = $People.excluded; gender_available = $People.gender_available
        seat_order = $Inputs.settings.order; final_file = $Inputs.settings.final_file; print_roster = $Inputs.settings.print_roster
        schedule = [ordered]@{ source = $Inputs.schedule.source; hall = $Inputs.schedule.hall; time = $Inputs.schedule.time; time_source = $Inputs.schedule.time_source; divisions = $Inputs.schedule.divisions }
        template = [ordered]@{ reason = $Inputs.basis.template_kind }
        groups = @($People.people | Group-Object group | Sort-Object { [int]$_.Name } | ForEach-Object { @{ group = [int]$_.Name; count = $_.Count } })
        divisions = @($Inputs.schedule.divisions | ForEach-Object {
            $course = $_.course
            @{ section = $course; count = @($People.people | Where-Object division -ceq $course).Count }
        })
        routing_warning = $Inputs.route.warning
    }
}

function Format-SeatCheck($Checks, $Changes, $PrintSlides, $Reprint, [bool]$ReprintRoster, $Overflow, $Warnings, $Issues, $Confirmed) {
    $lines = [Collections.Generic.List[string]]::new()
    $lines.Add('# 자리배치표 점검')
    $lines.Add('')
    $lines.Add(('- 참가자 {0}명. 조장 {1}명 제외.' -f $Checks.participants,$Checks.excluded_leaders))
    $lines.Add(('- 합반 {0}칸. 분반 {1}칸. 막힌 점 {2}건.' -f $Checks.combined_seats,$Checks.division_seats,$Issues.Count))
    $lines.Add(('- 바뀐 칸 {0}곳. 조가 바뀐 사람 {1}명. 추가 {2}명, 제외 {3}명.' -f $Changes.cells.Count,$Changes.group_moved,$Changes.added,$Changes.removed))
    if ($Changes.group_moved -gt ($Changes.added + $Changes.removed + $Changes.division_changed)) { $lines.Add('- 조 이동이 인원·분반 변동보다 많습니다. 조 배정도 다시 확인해 주세요.') }
    if ($Checks.routing_warning) { $lines.Add('- ' + $Checks.routing_warning) }
    $time = $Checks.schedule.time
    if (-not $time) { $time = '틀의 문구. 직원 확인 필요' }
    $lines.Add(('- 합반 시간과 강의장 확인. {0}, {1}.' -f $time,$Checks.schedule.hall))
    foreach ($division in $Checks.schedule.divisions) { $lines.Add(('- {0} 강의장 확인. {1}.' -f $division.course,$division.hall)) }
    $lines.Add(('- 인쇄할 장은 {0}번입니다. A4 가로에서 슬라이드 크기에 맞춰 인쇄하세요.' -f ($PrintSlides -join ', ')))
    if ($Checks.print_roster) { $lines.Add('- 조별 참가자 명단은 A3 세로입니다.') }
    if ($Confirmed -and $Reprint.Count) {
        $lines.Add(('- 다시 인쇄하거나 강의 PPT에서 바꿀 자리표 장은 {0}번입니다. 강의 자료 장 번호는 CompareLecture로 확인하세요.' -f ($Reprint -join ', ')))
    }
    elseif ($Confirmed) { $lines.Add('- 다시 인쇄하거나 강의 PPT에서 바꿀 자리표 장이 없습니다.') }
    if ($ReprintRoster) { $lines.Add('- 부착용 조별 참가자 명단도 다시 인쇄하세요.') }
    foreach ($entry in $Checks.fixed) { $lines.Add(('- 고정 자리. {0} {1}열 {2}칸, 명단 {3}행.' -f $entry.section,$entry.line,$entry.column,$entry.row)) }
    foreach ($entry in $Checks.same_names) {
        $lines.Add(('- 동명이인. 명단 {0}행.' -f ($entry.rows -join ', ')))
        foreach ($location in $entry.locations) {
            $lines.Add(('  - {0} {1}열 {2}칸, 명단 {3}행.' -f $location.section,$location.line,$location.column,$location.row))
        }
    }
    foreach ($entry in $Changes.groups) { $lines.Add(('- {0}조 인원. {1}명에서 {2}명.' -f $entry.group,$entry.before,$entry.after)) }
    foreach ($entry in $Changes.cells) {
        $lines.Add(('- 바뀐 칸. {0} {1}열 {2}칸. 앞 명단 행 {3}, 현재 명단 행 {4}.' -f $entry.section,$entry.line,$entry.column,$entry.previous_row,$entry.row))
    }
    foreach ($entry in $Overflow) {
        $lines.Add(('- 이름 폭 확인. {0}장, {1}열 {2}칸, 명단 {3}행. 글자 {4}pt.' -f $entry.slide,$entry.line,$entry.column,$entry.row,$entry.font_pt))
    }
    foreach ($entry in $Warnings) {
        if ($entry.code -ceq 'combined_mark_on_division') { $lines.Add(('- {0}장 분반 표에 합반 시간 문구나 이름표가 남아 있습니다. 틀과 같습니다.' -f $entry.slide)) }
        elseif ($entry.code -ceq 'template_dimensions_changed') { $lines.Add(('- {0}장 표 모양이 틀과 다릅니다. {1}줄 {2}칸.' -f $entry.slide,$entry.rows,$entry.columns)) }
    }
    foreach ($entry in $Issues) {
        $meaning = @{
            unassigned_cell = '명단에 없는 이름'; duplicate_cell = '중복 자리'; group_color_mismatch = '조 색이 다름'
            missing_person = '자리 누락'; duplicate_slide_mismatch = '같은 반의 표 위치가 다름'; same_hall_mismatch = '합반과 같은 강의장의 자리가 다름'
            old_round_text = '지난 회차 문구'; previous_round_name = '지난 회차 이름'; unexpected_cell = '명단과 다른 자리'
            section_label_mismatch = '분반 제목 또는 강의장 문구 확인'
        }[$entry.code]
        $lines.Add(('- 확인할 문제. {0}. {1}장 {2}열 {3}칸, 명단 {4}행.' -f $meaning,$entry.slide,$entry.line,$entry.column,$entry.row))
    }
    return ($lines -join "`n") + "`n"
}

function Read-SeatRequest($Dir, $Name) {
    if (-not $Dir -or $Name -cnotmatch '^[a-zA-Z0-9][a-zA-Z0-9-]{0,39}$') { Stop-Group 'request_invalid' }
    $path = Find-SeatFile $Dir @('요청', ($Name + '.json'))
    if (-not $path) { Stop-Group 'request_missing' }
    $file = Read-JsonFile $path 'request_invalid'
    return @{ value = $file.value; hash = $file.hash; path = $path }
}

function Get-SeatPublic($Review, $Hash, [string]$Phase) {
    return [ordered]@{ state = $Phase; round = $Review.round; version = $Review.version; digest = $Hash
        folder = "결과/자리배치표/$($Review.round)/$($Review.version)"; checks = $Review.checks; changes = $Review.changes
        issues = $Review.issues; warnings = $Review.warnings; overflow = $Review.overflow
        print_slides = $Review.print_slides; reprint_slides = $Review.reprint_slides; reprint_roster = $Review.reprint_roster; lecture_replace_from = $Review.lecture_replace_from }
}

function New-SeatCandidate($Root, $RoundName, $Dir, $State, $Inputs, $Before, $Confirmed, $RequestFile, [string]$Mode) {
    $settings = $Inputs.settings
    $read = Get-SeatPeople $Inputs.source $Inputs.schedule ($settings.order -ceq 'gender_back_age_edge' -and $Mode -cne 'adopt')
    $people = $read.people
    $previousPeople = $Before.review.people
    $previousCharts = $Before.review.charts
    $logs = @($Before.review.edits | Where-Object { $_ })
    $sameSource = $Before -and $Before.review.basis.source.hash -ceq $Inputs.source.hash -and
        $Before.review.basis.source.kind -ceq $Inputs.source.kind
    $manual = $Inputs.source.kind -ceq 'manual' -or $Before.review.basis.source.kind -ceq 'manual'
    $links = Join-SeatPeople $previousPeople $people $sameSource $manual
    $schedule = $Inputs.schedule
    $adopted = $Inputs.basis.template_kind -ceq 'adopted'
    $retention = $settings.before_confirm
    if ($Confirmed) { $retention = $settings.after_confirm }
    if ($Mode -ceq 'refresh') {
        $previousCharts = Copy-SeatReviewCharts $previousCharts
        foreach ($release in $RequestFile.value.release_fixed) {
            $chart = @($Before.review.charts | Where-Object key -ceq $release.section)[0]
            if (-not @($chart.slots | Where-Object { $_.row -eq $release.row -and $_.fixed }).Count) { Stop-Group 'request_invalid' }
            $targets = @($previousCharts | Where-Object key -ceq $chart.key)
            if ($chart.keep_seats -or $chart.key -ceq '합반') {
                $targets = @($previousCharts | Where-Object { $_.keep_seats -or $_.key -ceq '합반' })
            }
            foreach ($slot in @($targets.slots | Where-Object row -eq $release.row)) { $slot.fixed = $false }
            $logs += @{ op = 'unpin_previous'; section = $release.section; previous_row = [int]$release.row }
        }
    }
    $pins = @{}
    if ($Mode -cne 'adopt') { $pins = Get-SeatFixedPlacements $schedule $previousCharts $links }
    $templateCharts = $null
    if ($adopted) {
        $templateCharts = $Before.review.template_charts
        if ($Mode -ceq 'adopt' -or -not $templateCharts) {
            $templateCharts = @(foreach ($chart in $Before.review.charts) {
                @{ key = $chart.key; hall = $chart.hall; title_slide = $chart.title_slide; slides = $chart.slides }
            })
        }
    }
    $zip = Open-Zip $Inputs.template
    try {
        $deck = Read-SeatDeck $zip $false $templateCharts
        $layouts = Get-SeatDeckLayouts $deck $schedule $adopted $previousCharts
        Set-SeatTemplateTime $schedule $layouts ($adopted -and -not $Inputs.parameters.adopted_time_override)
        $changeTime = $Before -and $Before.review.checks.schedule.time -cne $schedule.time
        $issues = @()
        $warnings = @()
        $overflow = @()
        if ($Mode -ceq 'adopt') {
            $previousZip = Open-Zip $Before.pptx
            try { $previousDeck = Read-SeatDeck $previousZip $false $previousCharts }
            finally { $previousZip.Dispose() }
            $adoption = Read-SeatAdoption $layouts $previousCharts $previousDeck $people $settings
            $charts = $adoption.charts
            $issues = $adoption.issues
            $bytes = (Read-LocalBytes $Inputs.template).bytes
            $logs += @{ op = 'adopt'; sha256 = $Inputs.basis.template_hash }
        }
        else {
            if ($Mode -ceq 'revise' -and $Before.review.issues.Count) { Stop-Group 'adopt_has_issues' }
            $sameSchedule = $Before -and
                (ConvertTo-StableJson $Before.review.checks.schedule.divisions) -ceq (ConvertTo-StableJson $schedule.divisions) -and
                $Before.review.checks.schedule.hall -ceq $schedule.hall
            $sameWidths = (@($layouts | ForEach-Object { $_.hall_table.table.width }) -join ',') -ceq ($previousCharts.width -join ',')
            if ($Mode -ceq 'revise' -and $sameSchedule -and $sameWidths) { $charts = Copy-SeatReviewCharts $previousCharts }
            else { $charts = Get-SeatCharts $layouts $settings $people $previousCharts $links ($retention -ceq 'preserve') $pins $read.older_rows }
            if ($Mode -ceq 'revise') {
                $logs += @(Invoke-SeatEdits $charts $people $RequestFile.value.changes $layouts $settings.outer_edge)
                if ($RequestFile.value.schedule) { $logs += @{ op = 'schedule'; time_changed = [bool]$changeTime; halls_changed = (-not $sameSchedule) } }
            }
            $rendered = Render-SeatDeck $zip $deck $layouts $charts $people $schedule $settings $RoundName $adopted ([bool]$Inputs.parameters.adopted_time_override)
            $bytes = $rendered.bytes
            $warnings = $rendered.warnings
            $overflow = $rendered.overflow
        }
        $prior = @()
        if ($Before -and ($adopted -or $Before.review.basis.template_hash -ceq $Inputs.basis.template_hash)) { $prior = @($Before.review.prior) }
        else { $prior = @(Get-SeatPrior $deck) }
        $stream = [IO.MemoryStream]::new($bytes, $false)
        try {
            $resultZip = [IO.Compression.ZipArchive]::new($stream, [IO.Compression.ZipArchiveMode]::Read, $true)
            try {
                $generatedDeck = Read-SeatDeck $resultZip $false $charts
                $audit = Get-SeatDeckAudit $generatedDeck $charts $people $deck $prior $RoundName $adopted
                $issues = @($issues) + @($audit.issues)
                if ($Mode -ceq 'adopt') { $warnings = @($warnings) + @($audit.warnings) }
            }
            finally { $resultZip.Dispose() }
        }
        finally { $stream.Dispose() }
    }
    finally { $zip.Dispose() }

    $checks = Get-SeatPeopleReport $Inputs $read
    $checks['combined_seats'] = @($charts[0].slots | Where-Object row).Count
    $checks['division_seats'] = @($charts | Where-Object key -cne '합반' | ForEach-Object { $_.slots } | Where-Object row).Count
    $checks['missing_cells'] = @($issues | Where-Object code -eq 'missing_person').Count
    $checks['duplicate_cells'] = @($issues | Where-Object code -eq 'duplicate_cell').Count
    $checks['previous_round_findings'] = @($issues | Where-Object code -in @('old_round_text','previous_round_name')).Count
    if ($checks.combined_seats -ne $people.Count -or ($schedule.divisions.Count -and $checks.division_seats -ne $people.Count)) {
        if (-not $issues.Count) { Stop-Group 'write_unverified' }
    }
    $checks['fixed'] = @(foreach ($chart in $charts) {
        foreach ($slot in $chart.slots) {
            if ($slot.fixed) { @{ section = $chart.key; row = $slot.row; line = $slot.line; column = $slot.column } }
        }
    })
    $checks['same_names'] = @(foreach ($group in @($people | Group-Object name | Where-Object Count -gt 1)) {
        $rows = @($group.Group | ForEach-Object row)
        @{ rows = $rows; pairs = [int]($rows.Count * ($rows.Count - 1) / 2)
            locations = @(foreach ($chart in $charts) {
                foreach ($slot in $chart.slots) {
                    if ($slot.row -in $rows) { @{ section = $chart.key; row = $slot.row; line = $slot.line; column = $slot.column } }
                }
            }) }
    })
    $referencePeople = $previousPeople
    $referenceCharts = $Before.review.charts
    $versionCompared = $Before.version
    $differenceLinks = $links
    if ($Confirmed -and $Confirmed.version -cne $Before.version) {
        $referencePeople = $Confirmed.review.people
        $referenceCharts = $Confirmed.review.charts
        $versionCompared = $Confirmed.version
        $differenceLinks = Join-SeatPeople $referencePeople $people ($Confirmed.review.basis.source.hash -ceq $Inputs.source.hash -and
            $Confirmed.review.basis.source.kind -ceq $Inputs.source.kind) ($manual -or $Confirmed.review.basis.source.kind -ceq 'manual')
    }
    $changes = [ordered]@{ compared_to = $versionCompared; cells = @(); added = 0; removed = 0; group_moved = 0; division_changed = 0; groups = @() }
    if ($referencePeople) {
        $changes.cells = @(Get-SeatPositionDiff $referenceCharts $charts $differenceLinks)
        $changes.added = $people.Count - $differenceLinks.Count
        $changes.removed = $referencePeople.Count - $differenceLinks.Count
        $changes.group_moved = @($referencePeople | Where-Object { $differenceLinks.ContainsKey([int]$_.row) -and $differenceLinks[[int]$_.row].group -ne $_.group }).Count
        $changes.division_changed = @($referencePeople | Where-Object { $differenceLinks.ContainsKey([int]$_.row) -and $differenceLinks[[int]$_.row].division -cne $_.division }).Count
        $numbers = @($people.group + $referencePeople.group | Sort-Object -Unique)
        $changes.groups = @(foreach ($group in $numbers) {
            $was = @($referencePeople | Where-Object group -eq $group).Count
            $now = @($people | Where-Object group -eq $group).Count
            if ($was -ne $now) { @{ group = $group; before = $was; after = $now } }
        })
    }
    $print = @($charts | ForEach-Object { $_.visible_slides | Select-Object -Last 1 })
    $reprint = @()
    $replace = @()
    if ($Confirmed) {
        $affected = @($changes.cells | Where-Object visual_changed | ForEach-Object { $_.section })
        if ($Confirmed.review.checks.schedule.time -cne $schedule.time -or $Mode -ceq 'adopt' -or $Confirmed.review.basis.template_hash -cne $Inputs.basis.template_hash) { $affected += @($charts | ForEach-Object { $_.key }) }
        $previousZip = Open-Zip $Confirmed.pptx
        try { $confirmedDeck = Read-SeatDeck $previousZip $false $Confirmed.review.charts }
        finally { $previousZip.Dispose() }
        foreach ($chart in $charts) {
            $priorChart = @($referenceCharts | Where-Object key -ceq $chart.key)
            if ($priorChart.Count -ne 1 -or $priorChart[0].hall -cne $chart.hall -or $chart.key -in $affected -or
                (Get-SeatChartAppearance $confirmedDeck $priorChart[0]) -cne (Get-SeatChartAppearance $generatedDeck $chart)) {
                $reprint += @($chart.visible_slides | Select-Object -Last 1)
                $replace += @{ section = $chart.key; slides = $chart.slides }
            }
        }
    }
    $byRow = @{}
    foreach ($person in $people) { $byRow[$person.row] = $person }
    $csvRows = [Collections.Generic.List[object]]::new()
    foreach ($chart in $charts) {
        foreach ($slot in @($chart.slots | Where-Object row | Sort-Object line,column)) {
            $person = $byRow[[int]$slot.row]
            $fixed = ''
            if ($slot.fixed) { $fixed = '고정' }
            $csvRows.Add(@($chart.key, $chart.hall, $slot.line, (Get-SeatColumnLabel $slot.column), $person.group, $person.name, $person.row, $fixed))
        }
    }
    $reprintRoster = [bool]($Confirmed -and $settings.print_roster -and
        (-not $Confirmed.review.print_roster -or $changes.added -or $changes.removed -or $changes.group_moved))
    $files = [ordered]@{}
    $files["$RoundName 자리배치표.pptx"] = $bytes
    $files['자리목록.csv'] = ConvertTo-CsvBytes @('반','강의장','줄','칸','조','이름','명단 행','고정') $csvRows
    $files['점검.md'] = ConvertTo-TextBytes (Format-SeatCheck $checks $changes $print $reprint $reprintRoster $overflow $warnings $issues ([bool]$Confirmed))
    if ($settings.print_roster) { $files['조별 참가자 명단.xlsx'] = New-SeatRosterWorkbook $people $RoundName }
    $versionName = Get-NextVersionName $Dir
    $review = [ordered]@{
        schema = $script:SeatSchema; round = $RoundName; version = $versionName; previous = $Before.version
        basis = $Inputs.basis; parameters = $Inputs.parameters; print_roster = $settings.print_roster; people = $people
        charts = $charts; edits = $logs; checks = $checks; changes = $changes; issues = $issues; overflow = $overflow; warnings = $warnings
        prior = $prior; print_slides = $print; reprint_slides = $reprint; reprint_roster = $reprintRoster; lecture_replace_from = $replace
        files = @(foreach ($name in $files.Keys) { @{ name = $name; sha256 = Get-Hash $files[$name] } })
    }
    if ($templateCharts) { $review['template_charts'] = $templateCharts }
    $files['review.json'] = ConvertTo-TextBytes ((ConvertTo-StableJson $review) + "`n")
    $digest = Get-Hash $files['review.json']
    Assert-SeatInputs $Root $RoundName $Inputs
    if ($RequestFile -and (Get-SeatFileHash $RequestFile.path) -cne $RequestFile.hash) { Stop-Group 'source_changed_during_run' }
    $null = Write-VersionFolder $Dir $versionName $files
    # A version exists before the authoritative event. An interrupted publish cannot confirm an orphan.
    Assert-SeatInputs $Root $RoundName $Inputs
    Write-SeatEvent $State 'pending' $RoundName $versionName $digest
    return Get-SeatPublic $review $digest 'pending'
}

function Get-SeatReviewRequest($Dir, $Options, $Latest, [bool]$PendingOnly) {
    if (-not $Latest -or $Latest.version -cne $Options.Version -or $Latest.digest -cne $Options.Digest -or
        $Latest.phase -ceq 'cancelled' -or ($PendingOnly -and $Latest.phase -cne 'pending')) { Stop-Group 'review_not_current' }
    return Read-SeatVersion $Dir $Latest $Options.Round
}

function Invoke-SeatConfirmation($Root, $RoundName, $Dir, $State, $Current, $Options) {
    if (-not $Options.ScheduleChecked -or -not $Current.review.checks.schedule.time) { Stop-Group 'schedule_check_needed' }
    if ($Current.review.issues.Count) { Stop-Group 'adopt_has_issues' }
    if ($Current.review.checks.final_file -ceq 'adopt_required' -and $Current.review.basis.template_kind -cne 'adopted') { Stop-Group 'adopt_required' }
    if (-not (Test-SeatBasis $Root $RoundName $Current.review)) { Stop-Group 'basis_changed' }
    $inputs = Get-SeatInputs $Root $RoundName $Current.review.parameters
    if ((ConvertTo-StableJson $inputs.basis) -cne (ConvertTo-StableJson $Current.review.basis)) { Stop-Group 'basis_changed' }
    $notice = [Collections.Generic.List[string]]::new()
    $notice.Add('# 자리표 확정 알림 후보')
    $notice.Add('')
    if ($inputs.route.warning) { $notice.Add($inputs.route.warning) }
    foreach ($target in $inputs.route.targets) {
        $notice.Add(('- {0}께. {1} 자리배치표 {2}을 확인해 주세요.' -f $target,$RoundName,$Current.version))
    }
    $notice.Add(('확정한 자리표 {0}. 참가자 {1}명. 자리표 파일을 첨부해 확인해 주세요.' -f $Current.version,$Current.review.checks.participants))
    if ($Current.review.print_roster) { $notice.Add('부착용 조별 참가자 명단은 같은 버전의 A3 세로 파일을 확인해 주세요.') }
    $bytes = ConvertTo-TextBytes (($notice -join "`n") + "`n")
    $receipt = [ordered]@{ schema = 'staff-seat-chart-confirmation/1'; round = $RoundName; version = $Current.version; digest = $Current.digest
        schedule_checked = $true; notice_sha256 = Get-Hash $bytes }
    $recordBytes = ConvertTo-TextBytes ((ConvertTo-StableJson $receipt) + "`n")
    $confirmDir = Get-Folder $Dir '확정' $true
    $folder = Join-Path $confirmDir $Current.version
    if (Get-SafeItem $folder $true $true) {
        if ((Get-SeatFileHash (Join-Path $folder 'confirmation.json')) -cne (Get-Hash $recordBytes) -or
            (Get-SeatFileHash (Join-Path $folder '알림초안_후보.md')) -cne $receipt.notice_sha256) { Stop-Group 'version_changed' }
    }
    else { $null = Write-VersionFolder $confirmDir $Current.version ([ordered]@{ 'confirmation.json' = $recordBytes; '알림초안_후보.md' = $bytes }) }
    $null = Read-SeatVersion $Dir $State.latest $RoundName
    Assert-SeatInputs $Root $RoundName $inputs
    Write-SeatEvent $State 'confirmed' $RoundName $Current.version $Current.digest (Get-Hash $recordBytes)
    $result = Get-SeatPublic $Current.review $Current.digest 'confirmed'
    $result['notice_draft'] = "결과/자리배치표/$RoundName/확정/$($Current.version)/알림초안_후보.md"
    $result['notice_target_count'] = $inputs.route.targets.Count
    return $result
}

function Invoke-SeatLecture($Root, $RoundName, $Dir, $State, $Path) {
    if (-not $State.confirmed) { Stop-Group 'no_confirmation' }
    $reference = Read-SeatVersion $Dir $State.confirmed $RoundName
    if (-not (Test-SeatBasis $Root $RoundName $reference.review)) { Stop-Group 'basis_changed' }
    $lecturePath = Get-SeatPptxPath $Path -AllowGenerated
    $before = Get-SeatFileHash $lecturePath 4294967296
    $lectureZip = Open-Zip $lecturePath
    try {
        $finalZip = Open-Zip $reference.pptx
        try {
            $lectureDeck = Read-SeatDeck $lectureZip $true -ReadColors
            $finalDeck = Read-SeatDeck $finalZip $false $reference.review.charts -ReadColors
            $pages = @(Compare-SeatLectureDeck $lectureDeck $finalDeck $reference.review)
        }
        finally { $finalZip.Dispose() }
    }
    finally { $lectureZip.Dispose() }
    if ((Get-SeatFileHash $lecturePath 4294967296) -cne $before) { Stop-Group 'source_changed_during_run' }
    $null = Read-SeatVersion $Dir $State.confirmed $RoundName
    if (-not (Test-SeatBasis $Root $RoundName $reference.review)) { Stop-Group 'basis_changed' }
    return [ordered]@{ state = 'compared'; round = $RoundName; version = $reference.version; slides = $pages
        replacements = @($pages | Where-Object replacement_slide | ForEach-Object {
            @{ lecture_slide = $_.slide; seat_slide = $_.replacement_slide; section = $_.section; hidden = $_.hidden }
        }) }
}

function Invoke-SeatChart($Options) {
    $actionName = $Options.Action
    $roundName = $Options.Round
    if ($actionName -cnotin @('Plan','Draft','Status','Revise','Adopt','Confirm','Cancel','CompareLecture') -or -not (Test-RoundName $roundName)) {
        Stop-Group 'invalid_arguments'
    }
    $allowed = @('Action','WorkDir','Round')
    if ($actionName -cin @('Draft','Plan')) { $allowed += @('Template','Profile','NoticeSession','Schedule','Manual','ManualSheet','ManualDigest','Columns') }
    if ($actionName -cin @('Revise','Adopt','Confirm','Cancel') -or ($actionName -ceq 'Draft' -and $Options.Request)) { $allowed += @('Version','Digest') }
    if ($actionName -cin @('Draft','Revise')) { $allowed += 'Request' }
    if ($actionName -ceq 'Confirm') { $allowed += 'ScheduleChecked' }
    if ($actionName -ceq 'Adopt') { $allowed += 'Edited' }
    if ($actionName -ceq 'CompareLecture') { $allowed += 'Lecture' }
    foreach ($key in $Options.Keys) { if ($key -notin $allowed) { Stop-Group 'invalid_arguments' } }
    if ('Version' -in $allowed -and ($Options.Version -cnotmatch '^v[0-9]{3}$' -or $Options.Digest -cnotmatch '^[A-F0-9]{64}$')) {
        Stop-Group 'invalid_arguments'
    }
    $root = Get-LocalWorkRoot $Options.WorkDir
    $writing = $actionName -cin @('Draft','Revise','Adopt','Confirm','Cancel')
    $state = Open-SeatState $root $roundName $writing
    $dir = Get-SeatResultDir $root $roundName $false
    switch ($actionName) {
        'Plan' {
            $anchor = $state.latest
            if ($anchor.phase -ceq 'cancelled') { $anchor = $state.confirmed }
            $previous = Read-SeatVersion $dir $anchor $roundName
            $inputs = Get-SeatInputs $root $roundName (Get-SeatParameters $Options $previous) $true
            $people = Get-SeatPeople $inputs.source $inputs.schedule
            $zip = Open-Zip $inputs.template
            try {
                $known = $null
                if ($inputs.basis.template_kind -ceq 'adopted') {
                    $known = $previous.review.template_charts
                    if (-not $known) { $known = $previous.review.charts }
                }
                $deck = Read-SeatDeck $zip $false $known
                $layouts = Get-SeatDeckLayouts $deck $inputs.schedule ($inputs.basis.template_kind -ceq 'adopted') $previous.review.charts
            }
            finally { $zip.Dispose() }
            Set-SeatTemplateTime $inputs.schedule $layouts ($inputs.basis.template_kind -ceq 'adopted' -and -not $inputs.parameters.adopted_time_override)
            Assert-SeatInputs $root $roundName $inputs $true
            $result = [ordered]@{ state = 'planned'; round = $roundName; checks = Get-SeatPeopleReport $inputs $people
                sections = @($layouts | ForEach-Object { @{ section = $_.key; title_slide = $_.section.title.number; tables = @($_.section.tables | ForEach-Object { $_.number }) } }) }
            if ($inputs.source.kind -ceq 'manual') { $result['manual_digest'] = $inputs.source.hash }
            return $result
        }
        'Status' {
            if (-not $state.latest) { return [ordered]@{ state = 'empty'; round = $roundName } }
            $current = Read-SeatVersion $dir $state.latest $roundName
            $result = Get-SeatPublic $current.review $current.digest $current.phase
            $result['basis'] = 'same'
            if (-not (Test-SeatBasis $root $roundName $current.review)) {
                $result.basis = 'changed'
                $result['code'] = 'basis_changed'
                $result['message'] = $script:SeatMessages.basis_changed
            }
            $result['confirmed'] = $null
            $result['confirmed_current'] = $false
            if ($state.confirmed) {
                $previous = Read-SeatVersion $dir $state.confirmed $roundName
                $result.confirmed = @{ version = $previous.version; digest = $previous.digest }
                $result.confirmed_current = $result.basis -ceq 'same' -and $current.phase -ceq 'confirmed'
            }
            return $result
        }
        'Draft' {
            $previous = Read-SeatVersion $dir $state.latest $roundName
            $confirmed = Read-SeatVersion $dir $state.confirmed $roundName
            if ($previous.phase -ceq 'pending' -and (Test-SeatBasis $root $roundName $previous.review)) { Stop-Group 'review_pending' }
            if ($previous.phase -ceq 'cancelled') { $previous = $confirmed }
            if ($previous.review.issues.Count) { $previous = $confirmed }
            $inputs = Get-SeatInputs $root $roundName (Get-SeatParameters $Options $previous)
            $requestFile = $null
            $mode = 'draft'
            if ($Options.Request) {
                if (-not $previous -or $previous.version -cne $Options.Version -or $previous.digest -cne $Options.Digest) { Stop-Group 'review_not_current' }
                $requestFile = Read-SeatRequest $dir $Options.Request
                if (-not $requestFile.value.release_fixed.Count) { Stop-Group 'request_invalid' }
                $mode = 'refresh'
            }
            if (-not $dir) { $dir = Get-SeatResultDir $root $roundName $true }
            return New-SeatCandidate $root $roundName $dir $state $inputs $previous $confirmed $requestFile $mode
        }
        'Revise' {
            $current = Get-SeatReviewRequest $dir $Options $state.latest $false
            if (-not (Test-SeatBasis $root $roundName $current.review)) { Stop-Group 'basis_changed' }
            $confirmed = Read-SeatVersion $dir $state.confirmed $roundName
            $requestFile = Read-SeatRequest $dir $Options.Request
            $edits = $requestFile.value
            if ((-not $edits.changes.Count -and -not $edits.schedule) -or $edits.changes.Count -gt 500) { Stop-Group 'request_invalid' }
            $parameters = Get-SeatParameters @{} $current
            if ($edits.schedule) {
                $overrides = [ordered]@{}
                foreach ($obj in @($parameters.schedule_overrides, $edits.schedule)) {
                    foreach ($key in @('hall','time','divisions')) {
                        if ($obj -and $obj.PSObject.Properties[$key]) { $overrides[$key] = $obj.$key }
                    }
                }
                if (-not $overrides.Count) { Stop-Group 'request_invalid' }
                $parameters.schedule_overrides = [pscustomobject]$overrides
                if ($parameters.template_reason -ceq 'adopted' -and $edits.schedule.PSObject.Properties['time']) {
                    $parameters.adopted_time_override = $true
                }
            }
            $inputs = Get-SeatInputs $root $roundName $parameters
            return New-SeatCandidate $root $roundName $dir $state $inputs $current $confirmed $requestFile 'revise'
        }
        'Adopt' {
            $current = Get-SeatReviewRequest $dir $Options $state.latest $false
            if (-not (Test-SeatBasis $root $roundName $current.review)) { Stop-Group 'basis_changed' }
            $confirmed = Read-SeatVersion $dir $state.confirmed $roundName
            $parameters = Get-SeatParameters @{} $current
            $parameters.template = Get-SeatPptxPath $Options.Edited
            $parameters.template_reason = 'adopted'
            $parameters.adopted_time_override = $false
            $inputs = Get-SeatInputs $root $roundName $parameters
            return New-SeatCandidate $root $roundName $dir $state $inputs $current $confirmed $null 'adopt'
        }
        'Confirm' {
            $current = Get-SeatReviewRequest $dir $Options $state.latest $true
            return Invoke-SeatConfirmation $root $roundName $dir $state $current $Options
        }
        'Cancel' {
            if (-not $state.latest -or $state.latest.phase -cne 'pending' -or $state.latest.version -cne $Options.Version -or $state.latest.digest -cne $Options.Digest) {
                Stop-Group 'review_not_current'
            }
            Write-SeatEvent $state 'cancelled' $roundName $Options.Version $Options.Digest
            return [ordered]@{ state = 'cancelled'; round = $roundName; version = $Options.Version }
        }
        'CompareLecture' { return Invoke-SeatLecture $root $roundName $dir $state $Options.Lecture }
    }
}

if ($script:SeatIsLibrary) { return }
$exitCode = 0
try { $result = Invoke-SeatChart $script:SeatOptions }
catch {
    $code = Get-GroupCode $_.Exception
    $message = $script:SeatMessages[$code]
    if (-not $message) { $message = $script:CodeText[$code] }
    $result = [ordered]@{ state = 'blocked'; code = $code; message = $message }
    if ($_.Exception.Data.Contains('detail')) { $result['detail'] = $_.Exception.Data['detail'] }
    if ($code -ceq 'unexpected_error') { $result['line'] = $_.InvocationInfo.ScriptLineNumber }
    $exitCode = 2
}
finally { foreach ($stream in $script:Streams) { $stream.Dispose() } }
$result['delivery'] = 'not_sent'
Write-Output (ConvertTo-StableJson $result)
exit $exitCode
