function Get-KakaoNoticeText {
    param([string]$Text)
    if ($Text.StartsWith([string][char]0xFEFF, [StringComparison]::Ordinal)) { $Text = $Text.Substring(1) }
    $Text = $Text.Replace("`r`n", "`n").Replace("`r", "`n")
    $Text = [regex]::Replace($Text, '\A(?:[\p{Zs}\t]*\n)+', '')
    return $Text.TrimEnd([char[]]@(' ', "`t", "`n")).Normalize([Text.NormalizationForm]::FormC)
}

function Test-KakaoNoticeText {
    param([string]$Text)
    if ($Text.Length -eq 0 -or $Text.Length -gt 2000 -or
        $Text.StartsWith('[AI가 답변드립니다]', [StringComparison]::Ordinal)) { return $false }

    for ($i = 0; $i -lt $Text.Length; $i++) {
        $codePoint = [int]$Text[$i]
        $paired = [char]::IsSurrogatePair($Text, $i)
        if ($paired) { $codePoint = [char]::ConvertToUtf32($Text, $i) }
        $category = [Globalization.CharUnicodeInfo]::GetUnicodeCategory($Text, $i)
        if ($category -in @('Surrogate', 'PrivateUse') -or
            ($category -eq 'Control' -and $codePoint -notin @(9, 10)) -or
            ($category -eq 'Format' -and $codePoint -notin @(0x200C, 0x200D) -and
                ($codePoint -lt 0xE0020 -or $codePoint -gt 0xE007F))) { return $false }
        if ($paired) { $i++ }
    }
    return $true
}

function Test-KakaoSendText {
    param($Permit, [string]$Text)
    if ($Permit.kind -ceq 'auto_reply') {
        $lf = $Text.Replace("`r`n", "`n").Replace("`r", "`n")
        return $lf.StartsWith("[AI가 답변드립니다]`n", [StringComparison]::Ordinal)
    }
    return ((Test-KakaoNoticeText $Text) -and
        [string]::Equals($Text, (Get-KakaoNoticeText $Text), [StringComparison]::Ordinal))
}

function Get-KakaoBytesSha256 {
    param([byte[]]$Bytes)
    $sha = [Security.Cryptography.SHA256]::Create()
    try { return [BitConverter]::ToString($sha.ComputeHash($Bytes)).Replace('-', '').ToLowerInvariant() }
    finally { $sha.Dispose() }
}

# 보내기 목록과 허가의 기준은 업무 폴더 안의 파일 바이트 SHA-256이다.
function Test-KakaoNoticeBasisFormat {
    param($Basis)
    if ($Basis -isnot [array]) { return $false }
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    foreach ($row in $Basis) {
        $path = Get-KakaoField $row 'path'
        $sha = Get-KakaoField $row 'sha256'
        $confirmedPath = $path -cmatch '\A지식/공지/회차확정/[0-9A-Za-z가-힣][0-9A-Za-z가-힣_-]{0,39}\.json\z'
        if ($path -isnot [string] -or $sha -isnot [string] -or
            ($sha -cnotmatch '\A[a-f0-9]{64}\z' -and -not ($sha -ceq 'missing' -and ($confirmedPath -or $path -ceq '기관설정/연쇄순서.md'))) -or
            (-not $confirmedPath -and $path -cnotmatch '\A(?:지식/공지/회차/[^/\\]+\.json|(?:지식|기관설정)/공지/(?:템플릿/[^/\\]+/(?:묶음\.json|[0-9]{2}\.txt)|원본/[^/\\]+/[0-9]{8}-[0-9]{6}\.txt)|(?:기관설정|내설정)/연쇄순서\.md)\z') -or
            -not $seen.Add($path)) { return $false }
    }
    return $true
}

function Test-KakaoNoticeBasis {
    param([string]$Root, $Basis)
    if (-not (Test-KakaoNoticeBasisFormat $Basis)) { return $false }
    try {
        $paths = @($Basis | ForEach-Object path)
        foreach ($row in $Basis) {
            $file = Resolve-KakaoFile $Root $row.path @('지식','기관설정','내설정') -AllowMissing
            if ([IO.Directory]::Exists($file) -or
                -not [string]::Equals((Get-KakaoOptionalHash $file), $row.sha256, [StringComparison]::Ordinal)) { return $false }
            if ($row.path -cmatch '\A지식/공지/회차/([0-9A-Za-z가-힣][0-9A-Za-z가-힣_-]{0,39}\.json)\z') {
                $confirmedPath = "지식/공지/회차확정/$($Matches[1])"
                # 확정 이력이 생긴 뒤에는 그 이력을 고정하지 않은 이전 목록도 다시 검토한다.
                if ($confirmedPath -cnotin $paths) {
                    $confirmed = Resolve-KakaoFile $Root $confirmedPath @('지식') -AllowMissing
                    if ([IO.File]::Exists($confirmed) -or [IO.Directory]::Exists($confirmed)) { return $false }
                }
            }
        }
        return $true
    } catch { return $false }
}

function Test-KakaoNoticeDraftBasis {
    param([string]$Root, $Snapshot)
    if ($Snapshot.previous_selections -isnot [array] -or -not (Test-KakaoNoticeBasis $Root $Snapshot.basis_files)) { return $false }
    if ($Snapshot.previous_selections.Count -eq 0) { return $true }
    try {
        # 배포된 키트와 저장소 모두 같은 모듈 상대 경로를 쓴다.
        . (Join-Path $PSScriptRoot '../../notice/skills/staff-notice-send/notice-common.ps1')
        foreach ($selection in $Snapshot.previous_selections) {
            if (-not (Test-NoticePreviousSelection $selection $Snapshot.basis_files -Root $Root)) { return $false }
        }
        return $true
    } catch { return $false }
}

function Get-KakaoNoticeMembersFile {
    param($Paths)
    $file = Resolve-KakaoFile $Paths.Root '내설정/카톡/인원확인.json' @('내설정') -AllowMissing
    if (-not [IO.File]::Exists($file)) { return [pscustomobject]@{ Rooms = @(); Invalid = $false } }
    try {
        $saved = Read-KakaoJson $file
        if ($saved.format -cne 'staff-kakao-members/1' -or $saved.rooms -isnot [array]) { throw '인원 확인 형식 오류' }
        $names = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::Ordinal)
        foreach ($row in $saved.rooms) {
            if ($row.room -isnot [string] -or [string]::IsNullOrWhiteSpace($row.room) -or -not $names.Add($row.room) -or
                -not (Test-KakaoInteger $row.registered 1) -or -not (Test-KakaoInteger $row.members 1) -or
                -not (Test-KakaoMemberChange $row.registered $row.members) -or
                $row.evidence -cnotin @('uia_exact_title_and_members', 'fake_simulated_confirmation')) { throw '인원 확인 형식 오류' }
            $adapter = Get-KakaoField $row 'adapter'
            if (($null -ne $adapter -and $adapter -cnotin @('uia', 'fake')) -or
                ($row.evidence -ceq 'fake_simulated_confirmation' -and $adapter -cne 'fake') -or
                ($row.evidence -ceq 'uia_exact_title_and_members' -and $adapter -ceq 'fake')) { throw '인원 확인 출처 오류' }
            $null = ConvertTo-KakaoTime $row.confirmed_at
        }
        return [pscustomobject]@{ Rooms = $saved.rooms; Invalid = $false }
    } catch { return [pscustomobject]@{ Rooms = @(); Invalid = $true } }
}

function Test-KakaoMemberChange {
    param([int]$Registered, [int]$Members)
    return ([Math]::Abs($Members - $Registered) -le [Math]::Min(20, [Math]::Ceiling($Registered / 2)))
}

function Find-KakaoRoom {
    param($Settings, [string]$Name)
    $Settings.rooms | Where-Object { [string]::Equals($_.name, $Name, [StringComparison]::Ordinal) }
}

function Find-KakaoMemberConfirmation {
    param($Confirmations, [string]$Room)
    $Confirmations.Rooms | Where-Object { [string]::Equals($_.room, $Room, [StringComparison]::Ordinal) }
}

function Get-KakaoExactRoomMembers {
    param($Receipt, [string]$Room)
    $name = Get-KakaoField $Receipt 'room'
    $members = Get-KakaoField $Receipt 'members'
    if ((Get-KakaoField $Receipt 'success') -is [bool] -and $Receipt.success -and $name -is [string] -and
        [string]::Equals($name, $Room, [StringComparison]::Ordinal) -and (Test-KakaoInteger $members 1)) { return $members }
}

function Get-KakaoOptionalHash {
    param([string]$File)
    if ([IO.File]::Exists($File)) { return Get-KakaoFileHash $File }
    return 'missing'
}

function Get-KakaoNoticePrivacyHash {
    param($Paths)
    $path = Resolve-KakaoFile $Paths.Root '기관설정/개인정보_규칙.md' @('기관설정')
    $bytes = [IO.File]::ReadAllBytes($path)
    if ([string]::IsNullOrWhiteSpace($script:KakaoUtf8.GetString($bytes).TrimStart([char]0xFEFF))) {
        throw 'privacy_unavailable'
    }
    Get-KakaoBytesSha256 $bytes
}

function Get-KakaoNoticePrivacyBlock {
    param($Paths, [string]$ApprovedHash)
    try { $hash = Get-KakaoNoticePrivacyHash $Paths }
    catch { return 'privacy_unavailable' }
    if ($ApprovedHash -cnotmatch '\A[a-f0-9]{64}\z') { return 'privacy_review_required' }
    if ($hash -cne $ApprovedHash) { return 'privacy_changed' }
}

function Get-KakaoNoticeConfigHash {
    param($Paths)
    $hashes = @(
        Get-KakaoOptionalHash (Resolve-KakaoFile $Paths.Root '기관설정/카톡/방목록.json' @('기관설정') -AllowMissing)
        Get-KakaoOptionalHash (Resolve-KakaoFile $Paths.Root '내설정/카톡/인원확인.json' @('내설정') -AllowMissing)
        Get-KakaoOptionalHash (Resolve-KakaoFile $Paths.Root '내설정/카톡/실행설정.json' @('내설정') -AllowMissing)
    )
    Get-KakaoBytesSha256 ($script:KakaoUtf8.GetBytes(($hashes -join ':')))
}

function Test-KakaoNoticeLatest {
    param($Paths, $Snapshot)
    try {
        if ($Snapshot.list_format -cne 'staff-notice-list/7' -or $Snapshot.review_key -cnotmatch '\A[a-f0-9]{64}\z') { return $false }
        $file = Resolve-KakaoFile $Paths.Root ".상태/notice/latest/$($Snapshot.review_key).json" @('.상태')
        $current = Read-KakaoJson $file
        return ($current.dir -is [string] -and $current.dir -ceq $Snapshot.dir -and
            $current.list_id -is [string] -and $current.list_sha256 -is [string] -and
            $current.list_id -ceq $Snapshot.list_id -and $current.list_sha256 -ceq $Snapshot.list_sha256)
    } catch { return $false }
}

function Get-KakaoNoticeSnapshotBlock {
    param($Paths, $Snapshot, [string]$ConfigHash, [string]$PrivacyHash)
    if (-not (Test-KakaoNoticeLatest $Paths $Snapshot)) { return 'list_superseded' }
    if (-not (Test-KakaoNoticeDraftBasis $Paths.Root $Snapshot)) { return 'draft_basis_changed' }
    try {
        if ((Get-KakaoNoticeConfigHash $Paths) -cne $ConfigHash) { return 'configuration_changed' }
        foreach ($row in $Snapshot.files) {
            $path = Resolve-KakaoFile $Paths.Root $row.path @('결과')
            if ((Get-KakaoFileHash $path) -cne $row.sha256) { return 'configuration_changed' }
        }
    } catch { return 'configuration_changed' }
    Get-KakaoNoticePrivacyBlock $Paths $PrivacyHash
}

function Get-KakaoNoticeGlobalBlock {
    param($Policy, [DateTimeOffset]$Now, [bool]$RealClockOnly = $false)
    if (-not $Policy.Enabled) { return 'org_notice_off' }
    # 시험 전용 시각은 시험 조건이 맞을 때만 값이 있습니다(common.ps1 Get-KakaoNoticeTestClock). 없으면 실제 시각입니다.
    $time = $Now.TimeOfDay
    if (-not $RealClockOnly -and $null -ne $Policy.TestClock) { $time = $Policy.TestClock }
    if ($time -lt $Policy.Start -or $time -ge $Policy.End) { return 'outside_hours' }
}

# 공지 모듈의 Get-NoticeManualProof와 같은 형식이다.
function Get-KakaoNoticeManualProof {
    param([string]$Directory, $Row, $Time)
    $room = Get-KakaoField $Row 'room'
    $type = Get-KakaoField $Row 'target_type'
    $hash = Get-KakaoHash $Row.no $Row.target $room $Row.sha256 ($Time.UtcDateTime.ToString('o', $script:KakaoCulture)) $type
    "$Directory/$($Row.no):$hash"
}

function Get-KakaoNoticeManualBlock {
    param($Paths, $Item)
    try {
        $reviewed = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
        $newExact = $false
        $newUnknown = $false
        $base = Resolve-KakaoFile $Paths.Root '결과/공지' @('결과') -AllowMissing
        foreach ($container in [IO.Directory]::EnumerateDirectories($base)) {
            $name = [IO.Path]::GetFileName($container)
            if ($name -cnotmatch '\A[0-9A-Za-z가-힣][0-9A-Za-z가-힣_-]{0,39}\z') { continue }
            $parent = Resolve-KakaoFile $Paths.Root "결과/공지/$name" @('결과') -AllowMissing
            foreach ($dir in [IO.Directory]::EnumerateDirectories($parent)) {
                $id = [IO.Path]::GetFileName($dir)
                if ($id -cnotmatch '\A[0-9]{8}-[0-9]{6}(?:_[0-9A-Za-z가-힣_-]{1,30})?(?:-[0-9]+)?\z') { continue }
                $relative = "결과/공지/$name/$id"
                $file = Resolve-KakaoFile $Paths.Root "$relative/직접보냄.json" @('결과') -AllowMissing
                if ([IO.Directory]::Exists($file)) { return 'manual_invalid' }
                if (-not [IO.File]::Exists($file)) { continue }
                $manual = Read-KakaoJson $file
                if ($manual.format -cne 'staff-notice-manual/1' -or $manual.items -isnot [array] -or $manual.items.Count -eq 0) { return 'manual_invalid' }
                $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
                foreach ($row in $manual.items) {
                    $room = Get-KakaoField $row 'room'
                    $type = Get-KakaoField $row 'target_type'
                    if (-not (Test-KakaoInteger $row.no 1 99) -or $row.target -isnot [string] -or
                        ($row.target.Length -lt 1 -or $row.target.Length -gt 30) -or $row.target -cnotmatch '\A[^\p{Cc}|,→{}]+\z' -or
                        -not [string]::Equals($row.target, $row.target.Trim(), [StringComparison]::Ordinal) -or
                        $row.sha256 -isnot [string] -or $row.sha256 -cnotmatch '\A[a-f0-9]{64}\z' -or
                        ($null -ne $room -and ($room -isnot [string] -or [string]::IsNullOrWhiteSpace($room))) -or
                        ($null -ne $type -and ($type -isnot [string] -or $type -cnotin @('room','person','unknown') -or ($room -and $type -cne 'room'))) -or
                        -not $seen.Add("$($row.no):$($row.sha256)")) { return 'manual_invalid' }
                    $time = ConvertTo-KakaoTime $row.marked_at
                    if ($row.sha256 -cne $Item.text_sha256 -or $type -ceq 'person' -or
                        ($room -and -not [string]::Equals($room, $Item.room, [StringComparison]::Ordinal))) { continue }
                    $proof = Get-KakaoNoticeManualProof $relative $row $time
                    if ([Array]::IndexOf($Item.manual_matches, $proof) -ge 0) { $null = $reviewed.Add($proof) }
                    elseif ($room) { $newExact = $true }
                    else { $newUnknown = $true }
                }
            }
        }
        if ($reviewed.Count -ne $Item.manual_matches.Count) { return 'manual_record_changed' }
        if ($newUnknown) { return 'manual_target_unverified' }
        if ($newExact) { return 'manual_resend_required' }
    } catch { return 'manual_invalid' }
}

# 잠금이 유지된 일회용 허가 안에 들어 있는 점검 증명으로 버튼 직전에 다시 막는다.
function Get-KakaoNoticePreinvokeBlock {
    param($Permit)
    try {
        if (-not (Test-KakaoPermitActive $Permit)) { return 'send_preinvoke_failed' }
        $paths = Get-KakaoPaths $Permit.work_dir
        $item = $Permit.review_item
        if ($Permit.snapshot.list_id -cne $Permit.list_id -or $item.room -cne $Permit.room -or
            $Permit.snapshot.files -isnot [array] -or $Permit.snapshot.files.Count -lt 3 -or
            $item.manual_matches -isnot [array]) { return 'send_preinvoke_failed' }
        $reason = Get-KakaoNoticeManualBlock $paths $item
        if ($reason) { return $reason }
        $null = Resolve-KakaoFile $paths.Root '기관설정/카톡/방목록.json' @('기관설정') -AllowMissing
        $settings = Read-KakaoSettings $paths
        $policy = Read-KakaoNoticeSettings $settings
        if (-not $policy.Enabled) { return 'org_notice_off' }
        $room = Find-KakaoRoom $settings $Permit.room
        if ($null -eq $room) { return 'room_unregistered' }
        if (-not (Get-KakaoFlag $room 'notice' $false)) { return 'room_notice_off' }
        if ($room.notice_name -cne $item.target) { return 'room_unregistered' }
        $reason = Get-KakaoNoticeSnapshotBlock $paths $Permit.snapshot $Permit.config_sha256 $Permit.privacy_sha256
        if ($reason) { return $reason }
        if (-not (Test-KakaoPermitActive $Permit)) { return 'send_preinvoke_failed' }
        # 모의 어댑터가 아니면 버튼 직전에는 언제나 실제 시각으로 공지 시간을 봅니다.
        Get-KakaoNoticeGlobalBlock $policy ([DateTimeOffset]::Now) (-not [string]::Equals([string]$Permit.adapter, 'fake', [StringComparison]::Ordinal))
    } catch { return 'send_preinvoke_failed' }
}
