[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$WorkDir,
    [Parameter(Mandatory)][string]$ListPath,
    [Parameter(Mandatory)][string]$ListSha256,
    [Parameter(Mandatory)][ValidateSet('Check', 'Send', 'Cancel')][string]$Mode,
    [string]$CheckId,
    [string]$PrivacySha256
)

. (Join-Path $PSScriptRoot 'common.ps1')
. (Join-Path $PSScriptRoot 'notice-common.ps1')
. (Join-Path $PSScriptRoot 'notice-journal.ps1')

function Read-KakaoNoticeList {
    param($Paths, $Output)
    $relative = $ListPath.Replace('\', '/')
    $parts = $relative.Split('/')
    if ($parts.Count -lt 3 -or -not [string]::Equals($parts[0], '결과', [StringComparison]::Ordinal) -or
        -not [string]::Equals($parts[1], '공지', [StringComparison]::Ordinal) -or
        -not [string]::Equals([IO.Path]::GetExtension($relative), '.json', [StringComparison]::Ordinal)) { throw 'list_path_invalid' }
    try {
        $file = Resolve-KakaoFile $Paths.Root $relative @('결과')
        if ((Get-Item -LiteralPath $file).Length -gt 1MB) { throw '목록이 너무 큽니다.' }
        $bytes = [IO.File]::ReadAllBytes($file)
        if ($bytes.Length -gt 1MB) { throw '목록이 너무 큽니다.' }
    } catch { throw 'list_path_invalid' }
    if ($ListSha256 -cnotmatch '\A[a-f0-9]{64}\z' -or -not [string]::Equals((Get-KakaoBytesSha256 $bytes), $ListSha256, [StringComparison]::Ordinal)) {
        throw 'list_hash_mismatch'
    }
    try { $list = ConvertFrom-KakaoJson ($script:KakaoUtf8.GetString($bytes).TrimStart([char]0xFEFF)) }
    catch { throw 'list_format_invalid' }
    $id = Get-KakaoField $list 'list_id'
    $dir = Get-KakaoField $list 'dir'
    $draftsId = Get-KakaoField $list 'drafts_id'
    $dirRelative = $relative.Substring(0, $relative.LastIndexOf([char]'/'))
    $items = Get-KakaoField $list 'items'
    if ((Get-KakaoField $list 'format') -cin @('staff-notice-list/1', 'staff-notice-list/2', 'staff-notice-list/3', 'staff-notice-list/4', 'staff-notice-list/5', 'staff-notice-list/6')) { throw 'list_review_required' }
    if ((Get-KakaoField $list 'format') -cne 'staff-notice-list/7' -or
        $id -isnot [string] -or $id -cnotmatch '\A[a-f0-9]{32}\z' -or
        -not [string]::Equals($parts[-1], "보내기목록_${id}.json", [StringComparison]::Ordinal) -or $dir -isnot [string] -or
        -not [string]::Equals($dir.Replace('\', '/'), $dirRelative, [StringComparison]::Ordinal) -or
        $draftsId -isnot [string] -or -not [string]::Equals($draftsId, $parts[-2], [StringComparison]::Ordinal) -or
        $items -isnot [array] -or $items.Count -lt 1) { throw 'list_format_invalid' }
    $basis = Get-KakaoField $list 'basis_files'
    $previousSelections = Get-KakaoField $list 'previous_selections'
    if ($previousSelections -isnot [array] -or -not (Test-KakaoNoticeBasisFormat $basis)) { throw 'list_format_invalid' }
    $reviewKey = Get-KakaoField $list 'review_key'
    $manifestHash = Get-KakaoField $list 'draft_manifest_sha256'
    $orgChain = @($basis | Where-Object path -CEQ '기관설정/연쇄순서.md')
    $localChain = @($basis | Where-Object path -CEQ '내설정/연쇄순서.md')
    if ($reviewKey -isnot [string] -or $reviewKey -cnotmatch '\A[a-f0-9]{64}\z' -or
        $manifestHash -isnot [string] -or $manifestHash -cnotmatch '\A[a-f0-9]{64}\z' -or
        $orgChain.Count -ne 1 -or (($orgChain[0].sha256 -ceq 'missing') -ne ($localChain.Count -eq 1))) { throw 'list_review_required' }
    $root = Get-KakaoField $list 'work_dir'
    if ($root -isnot [string]) { throw 'list_format_invalid' }
    if (-not [string]::Equals($root, $Paths.Root, [StringComparison]::Ordinal)) { throw 'list_work_dir_mismatch' }
    $snapshot = [ordered]@{
        list_format = $list.format; dir = $dirRelative; review_key = $reviewKey
        list_id = $id; list_sha256 = $ListSha256; basis_files = $basis; previous_selections = $previousSelections
    }
    if ($Mode -ceq 'Check' -and (Test-KakaoNoticeLatest $Paths $snapshot)) {
        # 이 목록의 재점검이 시작됐으므로, 뒤 검사에서 막혀도 이전 점검은 쓸 수 없다.
        $Output.list_id = $id
        Write-KakaoNoticeLog $Paths 'start' $Output
    }
    if (-not (Test-KakaoNoticeDraftBasis $Paths.Root $snapshot)) { throw 'draft_basis_changed' }
    try {
        $created = ConvertTo-KakaoTime (Get-KakaoField $list 'created_at')
        $expires = ConvertTo-KakaoTime (Get-KakaoField $list 'expires_at')
    } catch { throw 'list_format_invalid' }
    if ($expires -le $created -or $expires -gt $created.AddMinutes(30)) { throw 'list_format_invalid' }
    $now = [DateTimeOffset]::Now
    if ($created -gt $now) { throw 'list_not_yet_valid' }
    if ($expires -le $now) { throw 'list_expired' }
    $rooms = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::Ordinal)
    $draftPaths = [Collections.Generic.List[object]]::new()
    $draftPaths.Add([ordered]@{ path = $relative; sha256 = $ListSha256 })
    $manifestPath = "$dirRelative/초안묶음.json"
    try {
        $actual = Get-KakaoFileHash (Resolve-KakaoFile $Paths.Root $manifestPath @('결과'))
    } catch { throw 'draft_changed' }
    if ($actual -cne $manifestHash) { throw 'draft_changed' }
    $draftPaths.Add([ordered]@{ path = $manifestPath; sha256 = $manifestHash })
    for ($i = 0; $i -lt $items.Count; $i++) {
        $item = $items[$i]
        $name = Get-KakaoField $item 'room'
        $target = Get-KakaoField $item 'target'
        $draft = Get-KakaoField $item 'file'
        $draftHash = Get-KakaoField $item 'file_sha256'
        $text = Get-KakaoField $item 'text'
        $textHash = Get-KakaoField $item 'text_sha256'
        if (-not (Test-KakaoInteger (Get-KakaoField $item 'order') 1) -or $item.order -ne ($i + 1) -or
            -not (Test-KakaoInteger (Get-KakaoField $item 'no') 1 99) -or
            $name -isnot [string] -or [string]::IsNullOrWhiteSpace($name) -or
            $target -isnot [string] -or [string]::IsNullOrWhiteSpace($target) -or
            $draft -isnot [string] -or $draft -cnotmatch '\A[^/\\]+\.txt\z' -or
            $draftHash -isnot [string] -or $draftHash -cnotmatch '\A[a-f0-9]{64}\z' -or
            $text -isnot [string] -or $textHash -isnot [string] -or $textHash -cnotmatch '\A[a-f0-9]{64}\z' -or
            (Get-KakaoField $item 'resend') -isnot [bool] -or
            $null -eq $item.PSObject.Properties['display']) { throw 'list_format_invalid' }
        $manual = Get-KakaoField $item 'manual_matches'
        if ($manual -isnot [array] -or (-not $item.resend -and $manual.Count -gt 0) -or
            @($manual | Where-Object { $_ -isnot [string] -or $_ -cnotmatch '\A결과/공지/[^/]+/[^/]+/[0-9]{1,2}:[a-f0-9]{64}\z' }).Count -gt 0) { throw 'list_review_required' }
        if (-not $rooms.Add($name)) { throw 'list_duplicate_room' }
        if (-not (Test-KakaoNoticeText $text)) { throw 'text_invalid' }

        $draftRelative = "$dirRelative/$draft"
        try {
            $draftFile = Resolve-KakaoFile $Paths.Root $draftRelative @('결과')
            $draftBytes = [IO.File]::ReadAllBytes($draftFile)
        } catch { throw 'draft_changed' }
        if (-not [string]::Equals((Get-KakaoBytesSha256 $draftBytes), $draftHash, [StringComparison]::Ordinal)) { throw 'draft_changed' }
        try {
            $encoding = $script:KakaoUtf8
            if ($draftBytes.Length -ge 2 -and (($draftBytes[0] -eq 255 -and $draftBytes[1] -eq 254) -or
                ($draftBytes[0] -eq 254 -and $draftBytes[1] -eq 255))) {
                $encoding = [Text.UnicodeEncoding]::new(($draftBytes[0] -eq 254), $false, $true)
            }
            $draftText = Get-KakaoNoticeText ($encoding.GetString($draftBytes))
        }
        catch { throw 'text_invalid' }
        if (-not (Test-KakaoNoticeText $draftText)) { throw 'text_invalid' }
        if (-not [string]::Equals($draftText, $text, [StringComparison]::Ordinal) -or
            -not [string]::Equals((Get-KakaoBytesSha256 ($script:KakaoUtf8.GetBytes($text))), $textHash, [StringComparison]::Ordinal)) { throw 'list_format_invalid' }
        $draftPaths.Add([ordered]@{ path = $draftRelative; sha256 = $draftHash })
    }
    $snapshot.files = $draftPaths.ToArray()
    [pscustomobject]@{ Data = $list; Created = $created; Expires = $expires; File = $file; Snapshot = $snapshot }
}

function Get-KakaoNoticeHistoryBlock {
    param($Item, $RoomConfig, $Policy, $Rows, [DateTimeOffset]$Now, [int]$Planned)
    $roomRows = @($Rows | Where-Object { [string]::Equals($_.room, $Item.room, [StringComparison]::Ordinal) })
    if (-not $Item.resend -and @($roomRows | Where-Object { [string]::Equals($_.text_sha256, $Item.text_sha256, [StringComparison]::Ordinal) }).Count -gt 0) {
        return 'duplicate_text'
    }
    $today = @($Rows | Where-Object { $_.result -ceq 'reserved' -and (ConvertTo-KakaoTime $_.time).LocalDateTime.Date -eq $Now.Date })
    $roomToday = @($today | Where-Object { [string]::Equals($_.room, $Item.room, [StringComparison]::Ordinal) })
    if ($roomToday.Count -ge (Get-KakaoField $RoomConfig 'notice_daily_limit' 4)) { return 'daily_limit_room' }
    if (($today.Count + $Planned) -ge $Policy.DailyTotal) { return 'daily_limit_total' }
}

function Get-KakaoNoticePrecheckBlock {
    param($Entry)
    $item = $Entry.Item
    $report = $Entry.Report
    try {
        $adapterArgs = $Entry.Args
        $seen = ConvertFrom-KakaoJson (& (Join-Path $Entry.Adapter.Dir 'precheck.ps1') @adapterArgs -Text $item.text -ExpectMembers $report.members_expected)
        $report.members_seen = Get-KakaoExactRoomMembers $seen $item.room
        switch (Get-KakaoField $seen 'evidence') {
            'uia_window_missing' { return 'room_window_missing' }
            'uia_window_duplicate' { return 'room_window_duplicate' }
        }
        $proof = Get-KakaoField $seen 'evidence'
        $expectedProof = if ($Entry.AdapterId -ceq 'fake') { 'fake_room_check' } else { 'uia_exact_title_and_members' }
        if ($null -eq $report.members_seen -or $proof -cne $expectedProof) { return 'room_unverified' }
        $report.room_evidence = $proof
        if ($report.members_seen -ne $report.members_expected) { return 'members_changed' }
        if ((Get-KakaoField $seen 'input_empty') -isnot [bool] -or (Get-KakaoField $seen 'same_text_visible') -isnot [bool]) {
            return 'room_unverified'
        }
        if (-not $seen.input_empty) { return 'input_not_empty' }
        if ($seen.same_text_visible) { return 'same_text_visible' }
        if ((Get-KakaoField $seen 'send_ready') -isnot [bool] -or -not $seen.send_ready) { return 'send_button_not_ready' }
        if ($null -ne (Get-KakaoField $seen 'compose_mode')) { return 'compose_mode_active' }
    } catch { return 'room_unverified' }
}

function Get-KakaoNoticeRoomBlock {
    param($Paths, $Entry, $Settings, $Confirmations, $Policy, $Rows, [DateTimeOffset]$Now)
    $item = $Entry.Item
    $room = Find-KakaoRoom $Settings $item.room
    if ($null -eq $room) { return 'room_unregistered' }
    $Entry.RoomConfig = $room
    $confirmation = Find-KakaoMemberConfirmation $Confirmations $item.room
    $Entry.Report.members_expected = $room.members

    if (-not (Get-KakaoFlag $room 'notice' $false)) { return 'room_notice_off' }
    if (-not [string]::Equals($room.notice_name, $item.target, [StringComparison]::Ordinal)) { return 'room_unregistered' }
    try {
        $id = Get-KakaoAdapterId $room
        if ($id -cnotin @('uia', 'fake')) { return 'adapter_cannot_send' }
        $adapter = Get-KakaoAdapter $id
        if (-not $adapter.Measured -or -not $adapter.CanSend -or -not $adapter.CanPrecheck) { return 'adapter_cannot_send' }
    } catch { return 'adapter_cannot_send' }
    if ($item.text.Length -gt $Policy.MaxChars) { return 'text_too_long' }
    $reason = Get-KakaoNoticeManualBlock $Paths $item
    if ($reason) { return $reason }
    $reason = Get-KakaoNoticeHistoryBlock $item $room $Policy $Rows $Now ($item.order - 1)
    if ($reason) { return $reason }
    if ($null -ne $confirmation -and $confirmation.registered -eq $room.members -and
        [string]::Equals((Get-KakaoField $confirmation 'adapter'), $id, [StringComparison]::Ordinal)) {
        $Entry.Report.members_expected = $confirmation.members
    }
    $Entry.Adapter = $adapter
    $Entry.AdapterId = $id
    $Entry.Report.adapter = $id
    $Entry.Args = @{ Room = $item.room }
    if ($id -ceq 'fake') {
        try { $Entry.Args.InputPath = Get-KakaoInput $Paths $room $id } catch { return 'room_unverified' }
    }
    Get-KakaoNoticePrecheckBlock $Entry
}

function Send-KakaoNoticeItem {
    param($Paths, $List, [string]$ConfigHash, [string]$PrivacyHash, $Policy, $Entry, $Approved, [DateTimeOffset]$CheckExpires)
    $item = $Entry.Item
    $report = $Entry.Report
    $now = [DateTimeOffset]::Now
    $reason = Get-KakaoNoticeSnapshotBlock $Paths $List.Snapshot $ConfigHash $PrivacyHash
    if ($reason) { return $reason }
    if ($now -ge $List.Expires -or $now -lt $List.Created) { return 'list_expired' }
    if ($now -ge $CheckExpires) { return 'check_expired' }
    $history = Read-KakaoSendHistory $Paths
    if ($history.reason -cne 'ok') { return $history.reason }
    $reason = Get-KakaoNoticeGlobalBlock $Policy $now
    if ($reason) { return $reason }
    $notices = @($history.rows | Where-Object { (Get-KakaoField $_ 'kind') -ceq 'notice' })
    $reason = Get-KakaoNoticeManualBlock $Paths $item
    if ($reason) { return $reason }
    $reason = Get-KakaoNoticeHistoryBlock $item $Entry.RoomConfig $Policy $notices $now 0
    if ($reason) { return $reason }
    $reason = Get-KakaoNoticePrecheckBlock $Entry
    if ($reason) { return $reason }
    if ($report.members_seen -ne $Approved.members_used -or $report.members_expected -ne $Approved.members_used) {
        return 'members_changed'
    }

    if (-not (Test-KakaoNoticeDraftBasis $Paths.Root $List.Snapshot)) { return 'draft_basis_changed' }
    $id = [Guid]::NewGuid().ToString('N')
    $gateStarted = Get-KakaoProcessStart $PID
    $attempt = [ordered]@{
        gate_pid = $PID; gate_started_at = $gateStarted
        time = [DateTimeOffset]::Now.ToString('o'); kind = 'notice'; list_id = $List.Data.list_id
        item = $item.order; room = $item.room; members = $report.members_expected; adapter = $Entry.AdapterId
        message_hash = Get-KakaoHash $item.room '' '' $item.text ('notice:' + $List.Data.list_id + ':' + $item.order)
        text_sha256 = $item.text_sha256; text = $item.text; room_evidence = $report.room_evidence
        reservation_id = $id; result = 'reserved'
    }
    Add-KakaoSendRecord $Paths $attempt
    $reason = Get-KakaoNoticeSnapshotBlock $Paths $List.Snapshot $ConfigHash $PrivacyHash
    if ($reason) {
        $attempt.result = 'not_sent'
        $attempt.time = [DateTimeOffset]::Now.ToString('o')
        $attempt.adapter_evidence = $reason
        Add-KakaoSendRecord $Paths $attempt
        return $reason
    }
    $history = Read-KakaoSendHistory $Paths
    if ($history.reason -cne 'ok') { return $history.reason }
    $issued = [DateTimeOffset]::Now
    if ($issued -ge $List.Expires -or $issued -lt $List.Created) { return 'list_expired' }
    if ($issued -ge $CheckExpires) { return 'check_expired' }
    $reason = Get-KakaoNoticeGlobalBlock $Policy $issued
    if ($reason) { return $reason }

    $expires = $issued.AddMinutes(2)
    if ($expires -gt $List.Expires) { $expires = $List.Expires }
    if ($expires -gt $CheckExpires) { $expires = $CheckExpires }
    $permit = [ordered]@{
        gate_pid = $PID; gate_started_at = $gateStarted
        id = $id; kind = 'notice'; work_dir = $Paths.Root; adapter = $Entry.AdapterId
        room = $item.room; members = $report.members_expected
        text_sha256 = Get-KakaoHash $item.room '' '' $item.text 'send-reservation'
        list_id = $List.Data.list_id; item = $item.order
        snapshot = $List.Snapshot; config_sha256 = $ConfigHash; privacy_sha256 = $PrivacyHash
        review_item = [ordered]@{
            room = $item.room; target = $item.target; text_sha256 = $item.text_sha256; manual_matches = $item.manual_matches
        }
        created_at = $issued.ToString('o'); expires_at = $expires.ToString('o')
    }
    $permitDir = Join-Path $Paths.State 'send-reservations'
    $null = [IO.Directory]::CreateDirectory($permitDir)
    $permitPath = Join-Path $permitDir "$id.json"
    Write-KakaoAtomic $permitPath (ConvertTo-Json -InputObject $permit -Depth 8 -Compress)

    $report.status = 'send_unconfirmed'
    $report.reason = 'send_unconfirmed'
    $attempt.result = 'send_unconfirmed'
    $proof = 'send_unconfirmed'
    try {
        $adapterArgs = $Entry.Args
        $receipt = ConvertFrom-KakaoJson (& (Join-Path $Entry.Adapter.Dir 'send.ps1') @adapterArgs -WorkDir $Paths.Root -ReservationId $id -Text $item.text -ExpectMembers $report.members_expected)
        $receivedProof = Get-KakaoField $receipt 'evidence'
        if ($receivedProof -is [string] -and $receivedProof -cmatch '\A[a-z0-9_]{1,100}\z') {
            $proof = $receivedProof
            if ((Get-KakaoField $receipt 'success') -is [bool] -and -not $receipt.success -and
                (Get-KakaoField $receipt 'not_sent') -is [bool] -and $receipt.not_sent -and
                $proof -cin @('send_button_disabled', 'send_button_not_ready', 'input_value_mismatch', 'compose_mode_active',
                    'input_not_empty', 'same_text_visible', 'members_changed', 'send_preinvoke_failed', 'draft_basis_changed',
                    'configuration_changed', 'list_superseded', 'privacy_unavailable', 'privacy_changed', 'privacy_review_required',
                    'org_notice_off', 'outside_hours', 'room_notice_off', 'room_unregistered', 'manual_resend_required', 'manual_target_unverified', 'manual_record_changed', 'manual_invalid')) {
                $attempt.result = 'not_sent'
                if ($proof -ceq 'members_changed' -and
                    [string]::Equals((Get-KakaoField $receipt 'room'), $item.room, [StringComparison]::Ordinal) -and
                    (Test-KakaoInteger (Get-KakaoField $receipt 'members') 1)) {
                    $report.members_seen = $receipt.members
                }
            } elseif ((Get-KakaoExactRoomMembers $receipt $item.room) -eq $report.members_expected) {
                if ($Entry.AdapterId -ceq 'fake') { $attempt.result = 'simulated' }
                elseif ($proof -ceq 'uia_one_new_own_message_prefix') {
                    if ((Get-KakaoField $receipt 'confirm') -ceq 'prefix' -and
                        (Test-KakaoInteger (Get-KakaoField $receipt 'observed_chars') 400 ($item.text.Length - 1))) {
                        $attempt.result = 'sent'
                        $report.confirm = 'prefix'
                        $report.observed_chars = $receipt.observed_chars
                        $attempt.confirm = 'prefix'
                        $attempt.observed_chars = $receipt.observed_chars
                    }
                } else { $attempt.result = 'sent' }
            }
        }
    } catch {
        # 호출이 시작된 뒤의 오류는 보냈는지 알 수 없는 상태로 남긴다.
    } finally {
        [IO.File]::Delete($permitPath)
        $Entry.Time = [DateTimeOffset]::Now.ToString('o')
        $attempt.time = $Entry.Time
        $attempt.adapter_evidence = $proof
        Add-KakaoSendRecord $Paths $attempt
        $report.status = $attempt.result
    }
    if ($attempt.result -ceq 'not_sent') { return $proof }
    if ($proof -ceq 'members_changed') { return 'members_changed' }
    if ($attempt.result -ceq 'send_unconfirmed') { return $attempt.result }
}

function Write-KakaoNoticeLog {
    param($Paths, [string]$Phase, $Output, $Check = $null, $ClockEpoch = $null)
    $items = @(foreach ($item in $Output.items) {
        [ordered]@{ order = $item.order; room = $item.room; status = $item.status; reason = $item.reason }
    })
    $result = $Output.result
    if ($Phase -ceq 'start') { $result = $null; $items = @() }
    $record = [ordered]@{
        time = [DateTimeOffset]::Now.ToString('o'); mode = $Mode; phase = $Phase
        list_id = $Output.list_id; list_sha256 = $ListSha256; result = $result; reason = $Output.reason; items = $items
    }
    if ($null -ne $Check) {
        $record.check_id = $Check.Data.check_id
        $record.check_sha256 = $Check.Sha256
        $record.clock_epoch = $ClockEpoch
    }
    Add-KakaoNoticeJournal $Paths $record
}

function New-KakaoNoticeCheck {
    param($Paths, $List, [string]$ConfigHash, [string]$PrivacyHash, $Entries)
    $id = [Guid]::NewGuid().ToString('N')
    $now = [DateTimeOffset]::UtcNow
    $expires = $now.AddMinutes(10)
    $data = [ordered]@{
        check_id = $id; list_id = $List.Data.list_id; list_sha256 = $ListSha256; config_sha256 = $ConfigHash
        privacy_sha256 = $PrivacyHash
        created_at = $now.ToString('o'); expires_at = $expires.ToString('o')
        items = @(foreach ($entry in $Entries) {
            [ordered]@{
                order = $entry.Item.order; room = $entry.Item.room
                members_used = $entry.Report.members_seen; text_sha256 = $entry.Item.text_sha256
                adapter = $entry.AdapterId; room_evidence = $entry.Report.room_evidence
            }
        })
    }
    $file = Get-KakaoNoticeCheckPath $Paths $id
    $null = [IO.Directory]::CreateDirectory((Split-Path -Parent $file))
    $json = ConvertTo-Json -InputObject $data -Depth 6 -Compress
    Write-KakaoAtomic $file $json
    [pscustomobject]@{ Data = $data; Sha256 = Get-KakaoBytesSha256 ($script:KakaoUtf8.GetBytes($json)); Expires = $expires }
}

function Write-KakaoNoticeResult {
    param($Paths, $List, $Entries, $Output, [string]$StartedAt)
    $dir = $List.Data.dir
    $relative = "$dir/보낸결과_$($List.Data.list_id).json"
    $file = Resolve-KakaoFile $Paths.Root $relative @('결과') -AllowMissing
    $items = @(foreach ($entry in $Entries) {
        $report = $entry.Report
        $savedItem = [ordered]@{
            order = $report.order; no = $report.no; target = $report.target; room = $report.room
            status = $report.status; reason = $report.reason; time = $entry.Time
            adapter = $report.adapter; room_evidence = $report.room_evidence
        }
        if ($report.Contains('confirm') -and $report.confirm -ceq 'prefix') {
            $savedItem.confirm = $report.confirm
            $savedItem.observed_chars = $report.observed_chars
        }
        $savedItem
    })
    $saved = [ordered]@{
        format = 'staff-notice-result/1'; list_id = $List.Data.list_id; dir = $List.Data.dir
        started_at = $StartedAt; finished_at = [DateTimeOffset]::Now.ToString('o')
        result = $Output.result; items = $items
    }
    Write-KakaoAtomic $file (ConvertTo-Json -InputObject $saved -Depth 8)
    $Output.result_file = $file
}

function Invoke-KakaoNotice {
    param($Paths, $Output)
    Clear-KakaoUnusedPermits $Paths
    Initialize-KakaoSendHistory $Paths
    $history = Read-KakaoSendHistory $Paths
    if ($history.reason -cne 'ok') { $Output.reason = $history.reason; return 2 }
    try { $journal = Read-KakaoNoticeJournal $Paths }
    catch { $Output.reason = 'send_history_invalid'; return 2 }

    $check = $null
    $recovery = Get-KakaoField $journal.State 'notice_recovery'
    $epoch = Get-KakaoField $recovery 'id'
    if ($Mode -cin @('Send', 'Cancel')) {
        try { $check = Read-KakaoNoticeCheck $Paths $journal $CheckId }
        catch {
            $Output.reason = $_.Exception.Message
            if ($Output.reason -cnotin @('check_missing', 'check_expired', 'check_mismatch', 'check_superseded', 'list_cancelled')) { $Output.reason = 'check_mismatch' }
            return 2
        }
        if (-not [string]::Equals($check.Data.list_sha256, $ListSha256, [StringComparison]::Ordinal)) { $Output.reason = 'check_mismatch'; return 2 }
        if ($Mode -ceq 'Cancel') {
            # 목록 파일이나 초안이 바뀌었어도 점검된 목록을 폐기할 수 있다.
            $Output.list_id = $check.Data.list_id
            $Output.check_id = $check.Data.check_id
            $Output.result = 'cancelled'
            Write-KakaoNoticeLog $Paths 'end' $Output $check $epoch
            return 0
        }
    }

    try { $list = Read-KakaoNoticeList $Paths $Output } catch {
        $code = $_.Exception.Message
        if ($code -cin @('list_path_invalid', 'list_hash_mismatch', 'list_format_invalid', 'list_work_dir_mismatch',
            'list_not_yet_valid', 'list_expired', 'list_duplicate_room', 'draft_changed', 'draft_basis_changed', 'text_invalid',
            'list_review_required')) {
            if ($Mode -ceq 'Send' -and $code -cin @('list_path_invalid', 'list_hash_mismatch', 'draft_changed')) {
                $code = 'check_mismatch'
            }
            $Output.reason = $code
            return 2
        }
        throw
    }
    $Output.list_id = $list.Data.list_id
    if (@($journal.Rows | Where-Object { $_.mode -ceq 'Cancel' -and $_.list_id -ceq $Output.list_id }).Count -gt 0) {
        $Output.reason = 'list_cancelled'
        return 2
    }
    $Output.expires_at = $list.Expires.ToString('o')
    if ($null -ne $recovery -and ([Array]::IndexOf($recovery.lists, $list.Data.list_id) -ge 0 -or $list.Created -le (ConvertTo-KakaoTime $recovery.time))) {
        $Output.reason = 'list_expired'
        return 2
    }
    $rows = @($history.rows | Where-Object { (Get-KakaoField $_ 'kind') -ceq 'notice' })
    $used = @($journal.Rows | Where-Object { $_.mode -ceq 'Send' -and [string]::Equals($_.list_id, $Output.list_id, [StringComparison]::Ordinal) })
    $resultName = "보낸결과_$($list.Data.list_id).json"
    if ($used.Count -gt 0 -or @($rows | Where-Object { [string]::Equals($_.list_id, $Output.list_id, [StringComparison]::Ordinal) }).Count -gt 0 -or
        [IO.File]::Exists((Join-Path (Split-Path -Parent $list.File) $resultName))) { $Output.reason = 'list_already_used'; return 2 }

    if (-not (Test-KakaoNoticeLatest $Paths $list.Snapshot)) { $Output.reason = 'list_superseded'; return 2 }
    $privacyHash = $PrivacySha256
    if ($Mode -ceq 'Send') { $privacyHash = Get-KakaoField $check.Data 'privacy_sha256' }
    $reason = Get-KakaoNoticePrivacyBlock $Paths $privacyHash
    if ($reason) { $Output.reason = $reason; return 2 }
    $configHash = Get-KakaoNoticeConfigHash $Paths
    if ($Mode -ceq 'Send' -and (-not [string]::Equals($check.Data.list_id, $list.Data.list_id, [StringComparison]::Ordinal) -or
        -not [string]::Equals($check.Data.config_sha256, $configHash, [StringComparison]::Ordinal) -or $check.Data.items.Count -ne $list.Data.items.Count)) {
        $Output.reason = 'check_mismatch'
        return 2
    }
    $settings = Read-KakaoSettings $Paths
    $policy = Read-KakaoNoticeSettings $settings
    if ($list.Data.items.Count -gt $policy.MaxRooms) { $Output.reason = 'list_too_many_rooms'; return 2 }
    $confirmations = Get-KakaoNoticeMembersFile $Paths

    $entries = @(foreach ($item in $list.Data.items) {
        [pscustomobject]@{
            Item = $item; Adapter = $null; AdapterId = $null; Args = $null
            RoomConfig = $null; Time = $null
            Report = [ordered]@{
                order = $item.order; no = $item.no; target = $item.target; room = $item.room
                members_expected = $null; members_seen = $null; members_used = $null; text_chars = $item.text.Length
                status = 'not_attempted'; reason = 'stopped_before'; display = $item.display
                adapter = $null; room_evidence = $null
            }
        }
    })
    $Output.items = @($entries | ForEach-Object { $_.Report })
    $now = [DateTimeOffset]::Now
    $startedAt = $null
    try {
        $globalBlock = Get-KakaoNoticeGlobalBlock $policy $now
        $Output.reason = $globalBlock
        $notReady = $false
        foreach ($entry in $entries) {
            $reason = $globalBlock
            if (-not $reason) { $reason = Get-KakaoNoticeRoomBlock $Paths $entry $settings $confirmations $policy $rows $now }
            $entry.Report.status = 'ready'
            $entry.Report.reason = $reason
            if ($reason) { $entry.Report.status = 'not_ready'; $notReady = $true }
            else { $entry.Report.members_used = $entry.Report.members_seen }
            if ($Mode -ceq 'Send') {
                $approved = $check.Data.items[$entry.Item.order - 1]
                if ($approved.order -ne $entry.Item.order -or -not [string]::Equals($approved.room, $entry.Item.room, [StringComparison]::Ordinal) -or
                    -not [string]::Equals($approved.text_sha256, $entry.Item.text_sha256, [StringComparison]::Ordinal) -or
                    ($null -ne $entry.AdapterId -and (Get-KakaoField $approved 'adapter') -cne $entry.AdapterId) -or
                    ($null -ne $entry.Report.room_evidence -and (Get-KakaoField $approved 'room_evidence') -cne $entry.Report.room_evidence) -or
                    ($null -ne $entry.Report.members_expected -and $approved.members_used -ne $entry.Report.members_expected) -or
                    ($null -ne $entry.Report.members_seen -and $approved.members_used -ne $entry.Report.members_seen)) {
                    $Output.reason = 'check_mismatch'
                    return 2
                }
            }
        }
        $reason = Get-KakaoNoticeSnapshotBlock $Paths $list.Snapshot $configHash $privacyHash
        if ($reason) {
            if ($reason -ceq 'configuration_changed' -and $Mode -ceq 'Send') { $reason = 'check_mismatch' }
            $Output.reason = $reason
            return 2
        }

        $verifiedClock = Read-KakaoSendHistory $Paths
        if ($verifiedClock.reason -cne 'ok') { $Output.reason = $verifiedClock.reason; return 2 }
        if ($Mode -ceq 'Check') {
            $Output.result = 'not_ready'
            if (-not $notReady) {
                if ([DateTimeOffset]::UtcNow -ge $list.Expires) { $Output.result = 'rejected'; $Output.reason = 'list_expired'; return 2 }
                $check = New-KakaoNoticeCheck $Paths $list $configHash $privacyHash $entries
                $Output.result = 'ready'
                foreach ($entry in $entries) { $entry.Report.text = $entry.Item.text }
            }
            Write-KakaoNoticeLog $Paths 'end' $Output $check $epoch
            if ($null -ne $check) {
                $Output.check_id = $check.Data.check_id
                $Output.expires_at = $check.Data.expires_at
            }
            return [int]$notReady
        }
        if ([DateTimeOffset]::UtcNow -ge $check.Expires) { $Output.reason = 'check_expired'; return 2 }
        if ([DateTimeOffset]::UtcNow -ge $list.Expires) { $Output.reason = 'list_expired'; return 2 }
        # 시작 기록이 먼저 확정된다. 도중 종료로 파일이 남아도 다시 승인으로 쓰지 않는다.
        Write-KakaoNoticeLog $Paths 'start' $Output $check $epoch
        $startedAt = [DateTimeOffset]::Now.ToString('o')
        $Output.check_id = $check.Data.check_id
        $Output.expires_at = $check.Data.expires_at
        [IO.File]::Delete($check.File)
        if ($notReady) {
            $Output.result = 'not_started'
            foreach ($entry in $entries) {
                if ($entry.Report.reason) { $entry.Report.status = 'not_sent'; $entry.Time = [DateTimeOffset]::Now.ToString('o') }
                else { $entry.Report.status = 'not_attempted'; $entry.Report.reason = 'other_room_not_ready' }
            }
            return 1
        }

        $Output.result = 'stopped'
        foreach ($entry in $entries) { $entry.Report.status = 'not_attempted'; $entry.Report.reason = 'stopped_before' }
        foreach ($entry in $entries) {
            if ($entry.Item.order -gt 1) { Start-Sleep -Seconds 3 }
            $approved = $check.Data.items[$entry.Item.order - 1]
            $reason = Send-KakaoNoticeItem $Paths $list $configHash $privacyHash $policy $entry $approved $check.Expires
            $entry.Report.reason = $reason
            if ($reason) {
                if ($reason -cne 'send_unconfirmed') { $entry.Report.status = 'not_sent'; $entry.Time = [DateTimeOffset]::Now.ToString('o') }
                return 1
            }
        }
        $Output.result = 'all_sent'
        return 0
    } catch {
        $Output.reason = 'guard_error'
        if ($startedAt) {
            $Output.result = 'stopped'
            foreach ($entry in $entries) {
                if ($entry.Report.status -cin @('ready', 'not_ready')) {
                    $entry.Report.status = 'not_attempted'
                    $entry.Report.reason = 'stopped_before'
                }
            }
            return 1
        }
        throw
    } finally {
        if ($startedAt) {
            try { Write-KakaoNoticeResult $Paths $list $entries $Output $startedAt }
            finally { Write-KakaoNoticeLog $Paths 'end' $Output }
        }
    }
}

if ($PSVersionTable.PSVersion.Major -eq 5) { [Console]::OutputEncoding = $script:KakaoUtf8 }
$output = [ordered]@{
    mode = $Mode; list_id = $null; result = 'rejected'; reason = $null
    check_id = $null; expires_at = $null; items = @(); result_file = $null
}
$lock = $null
$exitCode = 2
try {
    $paths = Get-KakaoPaths $WorkDir
    try { $lock = Enter-KakaoLock $paths } catch { $output.reason = 'lock_busy' }
    if ($null -ne $lock) { $exitCode = Invoke-KakaoNotice $paths $output }
} catch {
    $output.reason = 'guard_error'
    if ($output.result -cin @('all_sent', 'stopped', 'not_started')) {
        $output.result = 'stopped'
        $exitCode = 1
    } else { $output.result = 'rejected' }
} finally {
    if ($null -ne $lock) { $lock.Dispose() }
}
ConvertTo-Json -InputObject $output -Depth 20 -Compress -WarningAction SilentlyContinue
exit $exitCode
