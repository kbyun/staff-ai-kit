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
