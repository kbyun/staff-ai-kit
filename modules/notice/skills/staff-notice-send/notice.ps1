[CmdletBinding()]
param(
    [string]$Action,
    [string]$WorkDir,
    [string]$Bundle,
    [string]$From,
    [string]$Column,
    [switch]$Org,
    [string]$Session,
    [string]$Work,
    [string]$BaseDate,
    [string]$Only,
    [string]$Change,
    [string]$Values,
    [string]$Edits,
    [switch]$RefreshBasis,
    [string]$Dir,
    [string[]]$Keep,
    [string]$Items,
    [string]$Resend,
    [string]$PrivacySha256,
    [string]$ReviewSha256,
    [string]$ContentSha256,
    [int]$Days = 14
)

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
. (Join-Path $PSScriptRoot 'notice-common.ps1')

function Get-NoticeNumberList {
    param([string]$Selection, $Available, [switch]$Required)
    if (-not $Selection.Trim() -and -not $Required) { return }
    $seen = [Collections.Generic.HashSet[int]]::new()
    foreach ($part in ($Selection.Trim() -split '[,·\s]+')) {
        if ($part -cnotmatch '^[0-9]{1,2}\z' -or [int]$part -notin $Available) {
            Stop-Notice 'item_missing' '초안에 있는 번호를 골라 주세요.'
        }
        $number = [int]$part
        if ($seen.Add($number)) { $number }
    }
}

function Invoke-NoticeLocked {
    param([string]$Path, [scriptblock]$Run)
    $key = $Path
    if ([IO.Path]::DirectorySeparatorChar -eq '\') { $key = $key.ToUpperInvariant() }
    $mutex = [Threading.Mutex]::new($false, ('staff-notice-' + (Get-NoticeTextHash $key)))
    $entered = $false
    try {
        try { $entered = $mutex.WaitOne([TimeSpan]::FromSeconds(10)) }
        catch [Threading.AbandonedMutexException] { $entered = $true }
        if (-not $entered) { Stop-Notice 'notice_busy' '다른 공지 작업이 끝난 뒤 다시 실행해 주세요.' }
        & $Run
    } finally {
        if ($entered) { $mutex.ReleaseMutex() }
        $mutex.Dispose()
    }
}

# 목록 공개와 직접 보냄 기록은 카톡 관문의 점검·발신과 같은 잠금에서 확정한다.
function Invoke-NoticeSendLocked {
    param([scriptblock]$Run)
    $path = Resolve-NoticePath '.상태/kakao-intake/lock' @('.상태')
    $null = [IO.Directory]::CreateDirectory((Split-Path -Parent $path))
    try {
        $lock = [IO.File]::Open($path, [IO.FileMode]::OpenOrCreate, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
    } catch [IO.IOException] {
        Stop-Notice 'notice_busy' '다른 카톡 작업이 끝난 뒤 다시 실행해 주세요.'
    }
    try { & $Run } finally { $lock.Dispose() }
}

function Get-NoticeReviewKey {
    param($Data)
    $parts = @($Data.kind, $Data.work, $Data.session)
    if ($Data.kind -ceq 'session') { $parts += @($Data.bundle.id) }
    else { $parts += @($Data.change) }
    $framed = foreach ($part in $parts) {
        $text = [string]$part
        "$($text.Length):$text"
    }
    Get-NoticeTextHash ($framed -join '')
}

function Get-NoticeLatestPath {
    param($Data)
    Resolve-NoticePath ".상태/notice/latest/$(Get-NoticeReviewKey $Data).json" @('.상태')
}

function Assert-NoticeCurrentDraft {
    param($Data, [string]$Relative)
    $latest = Get-NoticeLatestPath $Data
    if ([IO.File]::Exists($latest)) {
        $record = Read-NoticeJson $latest
        if ($null -ne $record.PSObject.Properties['dir'] -and
            -not [string]::Equals($record.dir, $Relative, [StringComparison]::Ordinal)) {
            Stop-Notice 'draft_superseded' '이 초안 뒤에 새 초안이 생겼습니다. 가장 최근 초안에서 다시 검토해 주세요.'
        }
    }
}

function Read-NoticeDelimited {
    param([string]$Text, [char]$Delimiter, [string]$Heading)
    $separator = [regex]::Escape($Delimiter)
    $pattern = '\G(?:"(?<quoted>(?:[^"]|"")*)"|(?<plain>[^"' + $separator + '\n]*))(?<end>' + $separator + '|\n|\z)'
    $parser = [regex]::new($pattern)
    $cells = [Collections.Generic.List[string]]::new()
    $blocks = [Collections.Generic.List[string]]::new()
    $header = $false
    $columnIndex = -1
    $offset = 0
    $endOfRow = $true
    while ($offset -lt $Text.Length -or -not $endOfRow) {
        $cell = $parser.Match($Text, $offset)
        if (-not $cell.Success) { Stop-Notice 'source_invalid' '따옴표나 줄바꿈이 맞지 않는 칸이 있습니다. 시트에서 다시 내려받아 주세요.' }
        $value = $cell.Groups['plain'].Value
        if ($cell.Groups['quoted'].Success) { $value = $cell.Groups['quoted'].Value.Replace('""','"') }
        $cells.Add($value)
        $offset += $cell.Length
        $endOfRow = -not [string]::Equals($cell.Groups['end'].Value, [string]$Delimiter, [StringComparison]::Ordinal)
        if (-not $endOfRow) { continue }
        if (-not $header) {
            for ($index = 0; $index -lt $cells.Count; $index++) {
                if (-not [string]::Equals($cells[$index], $Heading, [StringComparison]::Ordinal)) { continue }
                if ($columnIndex -ge 0) { Stop-Notice 'source_invalid' '같은 열 이름이 여러 개 있습니다. 열 제목을 서로 다르게 적어 주세요.' }
                $columnIndex = $index
            }
            if ($columnIndex -lt 0) { Stop-Notice 'source_invalid' '시트 파일에서 해당 열 이름을 찾지 못했습니다.' }
            $header = $true
        } elseif ($cells.Count -gt $columnIndex -and $cells[$columnIndex].Length -gt 0) {
            $block = $cells[$columnIndex]
            if ($block -cmatch '(?m)^=====$') {
                Stop-Notice 'source_separator_conflict' '시트 칸 안에 등호 다섯 개만 있는 줄이 있습니다. TXT 파일로 등록해 주세요.'
            }
            $blocks.Add($block)
        }
        $cells.Clear()
    }
    return $blocks.ToArray()
}

function Save-NoticeSource {
    if ($Bundle -cnotmatch $script:NoticeId) { Stop-Notice 'bundle_invalid' '공지 묶음 이름을 확인해 주세요.' }
    $relative = $From -creplace '\\','/'
    $extension = [IO.Path]::GetExtension($relative).ToLowerInvariant()
    if ($relative -cnotmatch '^지식/받은자료/.' -or [Array]::IndexOf(@('.txt','.csv','.tsv'), $extension) -lt 0) {
        Stop-Notice 'path_invalid' '받은자료 폴더에 있는 TXT, CSV, TSV 파일을 골라 주세요.'
    }
    $path = Resolve-NoticePath $relative @('지식')
    if (-not [IO.File]::Exists($path)) { Stop-Notice 'source_missing' '받은자료 폴더에서 원본 파일을 찾지 못했습니다.' }
    if (([IO.FileInfo]::new($path)).Length -gt 10MB) { Stop-Notice 'source_too_large' '원본을 10MB 이하로 나눠 등록해 주세요.' }
    try { $text = Read-NoticeText $path -AllowCp949 }
    catch { Stop-Notice 'source_invalid' '원본 글자를 읽지 못했습니다. UTF-8 TXT 파일로 다시 저장해 주세요.' }
    $ranges = [Collections.Generic.List[object]]::new()
    if (-not [string]::Equals($extension, '.txt', [StringComparison]::Ordinal)) {
        if (-not $Column) { Stop-Notice 'source_invalid' '시트에서 공지가 들어 있는 열 이름을 알려 주세요.' }
        $delimiter = if ([string]::Equals($extension, '.tsv', [StringComparison]::Ordinal)) { [char]9 } else { [char]',' }
        $blocks = @(Read-NoticeDelimited $text $delimiter $Column)
        $lineNo = 1
        foreach ($block in $blocks) {
            $last = $lineNo + $block.Split([char]10).Length - 1
            $ranges.Add([ordered]@{ from = $lineNo; to = $last })
            $lineNo = $last + 2
        }
        $text = $blocks -join "`n=====`n"
    }
    if ($script:NoticePrivateShape.IsMatch($text)) {
        Stop-Notice 'source_private_shape' '원본에 연락처나 주민번호처럼 보이는 내용이 있습니다. 해당 글자를 지운 원본을 등록해 주세요.'
    }
    $sha = Get-NoticeTextHash $text
    $base = "지식/공지/원본/$Bundle"
    $parent = Resolve-NoticePath $base
    $sourcePath = Invoke-NoticeLocked $parent {
        $null = [IO.Directory]::CreateDirectory($parent)
        foreach ($name in (Get-NoticeSorted @((Get-ChildItem -LiteralPath $parent -File -Filter '*.txt').Name))) {
            if ($name -cnotmatch '^[0-9]{8}-[0-9]{6}\.txt\z') { continue }
            $item = Resolve-NoticePath "$base/$name"
            if ([string]::Equals((Get-NoticeHash ([IO.File]::ReadAllBytes($item))), $sha, [StringComparison]::Ordinal)) { return "$base/$name" }
        }
        $now = [datetime]::Now
        do {
            $name = $now.ToString('yyyyMMdd-HHmmss', $script:NoticeInvariant) + '.txt'
            $outputPath = Resolve-NoticePath "$base/$name"
            $now = $now.AddSeconds(1)
        } while ([IO.File]::Exists($outputPath))
        Write-NoticeFile $outputPath $text -CreateOnly
        return "$base/$name"
    }
    $lines = $text.Split([char]10)
    $preview = @(for ($index = 0; $index -lt [Math]::Min(300, $lines.Length); $index++) {
        [ordered]@{ line = $index + 1; text = $lines[$index] }
    })
    return [ordered]@{ path = $sourcePath; lines = $lines.Length; chars = $text.Length; sha256 = $sha; preview = $preview; blocks = $ranges.ToArray() }
}

function New-NoticeSession {
    if ($Session -cnotmatch $script:NoticeId) { Stop-Notice 'session_invalid' '회차 이름을 확인해 주세요.' }
    $relative = "지식/공지/회차/$Session.json"
    $path = Resolve-NoticePath $relative
    if ([IO.File]::Exists($path)) { Stop-Notice 'session_exists' '이미 있는 회차입니다. 그 회차 파일을 열어 주세요.' }
    $locations = @(Get-NoticeWorkBundles $Work)
    $types = Get-NoticeWorkBlanks $locations
    $values = [Collections.Specialized.OrderedDictionary]::new([StringComparer]::Ordinal)
    $blanks = @(foreach ($name in (Get-NoticeSorted @($types.Keys))) {
        $values.Add($name, '')
        [ordered]@{ name = $name; type = $types[$name] }
    })
    $previous = $null
    $original = $null
    $before = ConvertTo-NoticeDate $BaseDate
    if ($BaseDate -and $null -eq $before) {
        Stop-Notice 'session_invalid' '이번 회차의 기준 날짜를 연도-월-일로 알려 주세요.'
    }
    foreach ($location in $locations) {
        if ($null -eq $before) { break }
        $definition = Read-NoticeBundleDefinition $location ([Collections.Generic.List[object]]::new())
        $sourceDate = ConvertTo-NoticeDate (Get-NoticeField $definition.data.source_values $definition.data.base_date)
        if ($null -ne $sourceDate -and $sourceDate -lt $before -and ($null -eq $original -or $sourceDate -gt $original.date)) {
            $original = @{ date = $sourceDate; values = $definition.data.source_values }
        }
        $candidate = Find-NoticePrevious $Work $definition.data.base_date $before $Session
        if ($candidate -and (-not $previous -or $candidate.date -gt $previous.date)) { $previous = $candidate }
    }
    $null = [IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($path))
    try {
        Write-NoticeJson $path ([ordered]@{
            format = 'staff-notice-session/1'; id = $Session; work = $Work; values = $values
            updated = [datetimeoffset]::Now.ToString('o')
        }) -CreateOnly
    } catch [IO.IOException] {
        if ([IO.File]::Exists($path)) { Stop-Notice 'session_exists' '이미 있는 회차입니다. 그 회차 파일을 열어 주세요.' }
        throw
    }
    if ($previous) { $previous = [ordered]@{ id = $previous.id; values = $previous.values } }
    elseif ($original) { $previous = [ordered]@{ id = $null; values = $original.values } }
    return [ordered]@{ path = $relative; blanks = $blanks; previous = $previous }
}

function Get-NoticeBundleRef {
    param($BundleData)
    return [ordered]@{
        id = $BundleData.location.id; place = $BundleData.location.place; source_sha256 = $BundleData.definition.data.source_sha256
        bundle_sha256 = $BundleData.sha256
    }
}

function New-NoticeDraftItem {
    param([int]$Number, [string]$Target, [string]$Title, $Template, $FillValues)
    $text = ''
    $templateNo = $null
    $hash = $null
    $when = $null
    if ($Template) {
        $templateNo = $Template.entry.no
        $when = $Template.entry.when
        $text = Get-NoticeSendText (Expand-NoticeTemplate $Template.text $FillValues $Template.entry.fills)
        $hash = Get-NoticeTextHash $text
    }
    return @{
        text = $text
        item = [ordered]@{
            no = $Number; file = ('{0:00}_{1}.txt' -f $Number, (Get-NoticeFileNamePart $Target)); title = $Title
            target = $Target; when = $when; template = $templateNo; expected_sha256 = $hash
        }
    }
}

function Save-NoticeDrafts {
    param($Drafts, $DraftItems, [string]$Parent, [string]$BaseId, $PreviousCheck)
    $parentPath = Resolve-NoticePath $Parent @('결과')
    return (Invoke-NoticeLocked $parentPath {
        $Drafts.items = @($DraftItems | ForEach-Object { $_.item })
        $suffix = 1
        do {
            $id = if ($suffix -eq 1) { $BaseId } else { "$BaseId-$suffix" }
            $relative = "$Parent/$id"
            $path = Resolve-NoticePath $relative @('결과')
            $suffix++
        } while ([IO.Directory]::Exists($path))
        if ([IO.File]::Exists($path)) {
            Stop-Notice 'path_invalid' '초안 묶음을 저장할 자리에 같은 이름의 파일이 있습니다.'
        }
        $Drafts.id = $id
        $snapshots = @{}
        foreach ($draft in $DraftItems) {
            $bytes = if ($draft.ContainsKey('bytes')) { ,$draft.bytes }
            else { ,($script:NoticeUtf8.GetBytes($draft.text + "`n")) }
            $snapshots[[int]$draft.item.no] = $bytes
        }
        $result = Get-NoticeCheck $relative -Pending @{ data = $Drafts; bytes = $snapshots; previous_check = $PreviousCheck }

        $existingParent = $parentPath
        while (-not [IO.Directory]::Exists($existingParent)) { $existingParent = [IO.Path]::GetDirectoryName($existingParent) }
        $stage = Join-Path $existingParent ('.notice-' + [Guid]::NewGuid().ToString('N'))
        $published = $false
        try {
            $null = [IO.Directory]::CreateDirectory($stage)
            foreach ($draft in $DraftItems) {
                [IO.File]::WriteAllBytes((Join-Path $stage $draft.item.file), $snapshots[[int]$draft.item.no])
            }
            Write-NoticeJson (Join-Path $stage '초안묶음.json') $Drafts
            Write-NoticeCheck $result -Stage $stage
            $null = [IO.Directory]::CreateDirectory($parentPath)
            $latest = Get-NoticeLatestPath $Drafts
            $null = [IO.Directory]::CreateDirectory((Split-Path -Parent $latest))
            # 관문 잠금 안에서 예전 승인을 먼저 끊는다. 공개 직전 중단돼도 옛 승인은 되살아나지 않는다.
            Write-NoticeJson $latest ([ordered]@{ dir = $relative; list_id = $null; list_sha256 = $null })
            [IO.Directory]::Move($stage, $path)
            $published = $true
            return $result
        } finally {
            if ([IO.Directory]::Exists($stage)) { [IO.Directory]::Delete($stage, $true) }
            if (-not $published) {
                $unused = $parentPath
                while (-not [string]::Equals($unused, $existingParent, [StringComparison]::Ordinal)) {
                    try { [IO.Directory]::Delete($unused) } catch [IO.IOException] { }
                    $unused = [IO.Path]::GetDirectoryName($unused)
                }
            }
        }
    })
}

function Merge-NoticeValues {
    param($SessionValues, $ChangeValues)
    $merged = [Collections.Specialized.OrderedDictionary]::new([StringComparer]::Ordinal)
    $spellings = [Collections.Generic.Dictionary[string,string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($source in @($SessionValues, $ChangeValues)) {
        if ($null -eq $source) { continue }
        foreach ($name in $source.PSObject.Properties.Name) {
            if ($spellings.ContainsKey($name) -and -not [string]::Equals($spellings[$name], $name, [StringComparison]::Ordinal)) {
                Stop-Notice 'blank_name_conflict' "회차 값과 변경 값에서 「$name」의 대소문자를 다르게 적었습니다. 같은 이름으로 맞춰 주세요."
            }
            $spellings[$name] = $name
            $merged[$name] = Get-NoticeField $source $name
        }
    }
    return ,$merged
}

function New-NoticeDrafts {
    param([switch]$IsChange, $Prior, $Revision)
    $now = [datetimeoffset]::Now
    $workName = $Work
    $sessionId = $Session
    $bundleId = $Bundle
    $orgBundle = [bool]$Org
    $changeName = $Change
    $sessionOverrides = $null
    if ($Prior) {
        $workName = $Prior.work
        $sessionId = $Prior.session
        $bundleId = $Prior.bundle.id
        $orgBundle = $Prior.bundle.place -ceq '기관설정'
        $changeName = $Prior.change
        $sessionOverrides = Get-NoticeField $Prior 'session_overrides'
    }
    $sessionData = $null
    $sessionSha = $null
    $confirmed = $null
    $reference = $null
    $changeValues = $null
    $baseId = $now.ToString('yyyyMMdd-HHmmss', $script:NoticeInvariant)
    if ($IsChange) {
        if (-not ([string]$changeName).Trim()) { Stop-Notice 'change_missing' '어떤 변경을 알릴지 골라 주세요.' }
        $targets = Get-NoticeTargets $workName $changeName
        if ($targets.targets.Count -eq 0) {
            if ($Prior) { Stop-Notice 'draft_basis_changed' $targets.message }
            return [ordered]@{ result = 'no_targets'; change = $changeName; targets = @(); message = $targets.message }
        }
        if ($targets.targets.Count -gt 99) {
            Stop-Notice 'table_invalid' '한 변경에서 알릴 곳은 99곳까지 적어 주세요.'
        }
        $locations = @(Get-NoticeWorkBundles $workName)
        $types = Get-NoticeWorkBlanks $locations
        if ($sessionId) {
            $sessionData = Read-NoticeSession $sessionId $types ([ref]$sessionSha)
            if (-not [string]::Equals($sessionData.work, $workName, [StringComparison]::Ordinal)) { Stop-Notice 'session_work_mismatch' '이 업무에 해당하는 회차를 골라 주세요.' }
            $confirmed = Read-NoticeConfirmedSession $sessionData
        }
        if ($Prior) {
            $changeValues = $Prior.change_values
            if ($Revision.values) { $changeValues = Merge-NoticeRevisionValues $changeValues $Revision.values $types }
        } elseif ($Values) {
            $path = Resolve-NoticePath $Values @('지식','결과')
            if (-not [string]::Equals([IO.Path]::GetExtension($path), '.json', [StringComparison]::OrdinalIgnoreCase)) { Stop-Notice 'values_invalid' '변경 값은 JSON 파일에 적어 주세요.' }
            try { $inputValues = Read-NoticeJson $path }
            catch { Stop-Notice 'values_invalid' '변경 값 파일을 읽지 못했습니다.' }
            $changeValues = Get-NoticeField $inputValues 'values'
            if (-not (Test-NoticeObject $changeValues)) { Stop-Notice 'values_invalid' '변경 값 파일 안에 values 항목이 필요합니다.' }
            Update-NoticeValueText $changeValues
            foreach ($name in $changeValues.PSObject.Properties.Name) {
                if (-not (Test-NoticeValue (Get-NoticeField $changeValues $name) 'text')) {
                    Stop-Notice 'values_invalid' "변경 값 파일의 「$name」을 확인해 주세요."
                }
            }
        }
        $sessionValues = Get-NoticeSessionValues $sessionData $confirmed $sessionOverrides
        $fillValues = Merge-NoticeValues $sessionValues $changeValues
        $matchesByTarget = New-NoticeMap
        foreach ($location in $locations) {
            $verified = Get-NoticeBundle $location
            if ($verified.blocked) { continue }
            foreach ($message in $verified.messages) {
                if ([string]::Equals($message.change, $changeName, [StringComparison]::Ordinal) -and -not $matchesByTarget.ContainsKey($message.target)) {
                    $matchesByTarget.Add($message.target, @{ ref = Get-NoticeBundleRef $verified; template = $verified.templates[$message.no] })
                }
            }
        }
        $draftItems = @(foreach ($target in $targets.targets) {
            $found = $matchesByTarget[$target.name]
            if ($found) {
                $draft = New-NoticeDraftItem $target.order $target.name $found.template.entry.title $found.template $fillValues
                # 변동 한 묶음에서 서로 다른 공지 묶음의 글을 찾을 수 있다.
                $draft.item.bundle = $found.ref
            } else {
                $draft = New-NoticeDraftItem $target.order $target.name $changeName $null $null
            }
            $draft
        })
        $parent = '결과/공지/변동'
        $baseId += '_' + (Get-NoticeFileNamePart $changeName)
    } else {
        $verified = Get-NoticeBundle (Get-NoticeBundlePaths $bundleId -Org:$orgBundle)
        if ($verified.blocked) { Stop-Notice 'bundle_blocked' '공지 묶음에 고칠 곳이 있습니다. 묶음 점검을 먼저 보여 드립니다.' }
        $data = $verified.definition.data
        $workName = $data.work
        $types = Get-NoticeWorkBlanks @(Get-NoticeWorkBundles $workName)
        $sessionData = Read-NoticeSession $sessionId $types ([ref]$sessionSha)
        if (-not [string]::Equals($sessionData.work, $workName, [StringComparison]::Ordinal)) { Stop-Notice 'session_work_mismatch' '공지 묶음과 회차의 업무 이름이 다릅니다.' }
        $confirmed = Read-NoticeConfirmedSession $sessionData
        $eligible = @($verified.messages | Where-Object { -not $_.change })
        $numbers = @($eligible.no)
        if ($Prior) {
            $numbers = @(Get-NoticeNumberList ($Prior.items.no -join ',') $numbers -Required)
            if ($Revision.values) {
                $sessionOverrides = Merge-NoticeRevisionValues $sessionOverrides $Revision.values $types -Session
            }
        } elseif ($Only) { $numbers = @(Get-NoticeNumberList $Only $numbers -Required) }
        $sessionValues = Get-NoticeSessionValues $sessionData $confirmed $sessionOverrides
        if ($numbers.Count -eq 0) { Stop-Notice 'item_missing' '이 묶음에서 회차 공지 글을 찾지 못했습니다.' }
        $draftItems = @(foreach ($message in $eligible) {
            if ($message.no -in $numbers) {
                New-NoticeDraftItem $message.no $message.target $message.title $verified.templates[$message.no] $sessionValues
            }
        })
        $parent = "결과/공지/$sessionId"
        $reference = Get-NoticeBundleRef $verified
    }
    $drafts = [ordered]@{
        format = 'staff-notice-drafts/1'; id = ''; kind = $(if ($IsChange) { 'change' } else { 'session' })
        work = $workName; bundle = $reference; session = $sessionData.id; change = $(if ($IsChange) { $changeName } else { $null })
        session_sha256 = $sessionSha; session_confirmed_sha256 = $confirmed.sha256; change_values = $changeValues; created_at = $now.ToString('o'); items = @()
    }
    if ($sessionOverrides) { $drafts.session_overrides = $sessionOverrides }
    if ($Prior -and (Get-NoticeReviewKey $Prior) -cne (Get-NoticeReviewKey $drafts)) {
        Stop-Notice 'draft_basis_changed' '초안의 업무가 바뀌었습니다. 올바른 업무의 초안을 새로 만들어 주세요.'
    }
    return (Save-NoticeDrafts $drafts $draftItems $parent $baseId)
}

function Get-NoticeSessionValues {
    param($SessionData, $Confirmed, $Overrides)
    $baseValues = if ($Confirmed.latest) { $Confirmed.latest.values } else { $SessionData.values }
    if (-not $Overrides) { return $baseValues }
    return [pscustomobject](Merge-NoticeValues $baseValues $Overrides)
}

function Merge-NoticeRevisionValues {
    param($Original, $Patch, $Types, [switch]$Session)
    $names = @(if ($Original) { $Original.PSObject.Properties.Name })
    foreach ($field in $Patch.PSObject.Properties) {
        $name = $field.Name
        $type = if ($Types.ContainsKey($name)) { $Types[$name] } else { 'text' }
        if (($Session -and -not $Types.ContainsKey($name)) -or -not (Test-NoticeValue $field.Value $type) -or
            ($name -in $names -and $name -cnotin $names)) {
            Stop-Notice 'edits_invalid' '회차 또는 변경 값의 이름과 형식을 확인해 주세요.'
        }
    }
    return [pscustomobject](Merge-NoticeValues $Original $Patch)
}

function Read-NoticeRevision {
    param($Prior)
    if (-not $Edits) {
        if ($RefreshBasis) { return $null }
        Stop-Notice 'edits_invalid' '고칠 본문이나 값을 적은 JSON 파일을 골라 주세요.'
    }
    $path = Resolve-NoticePath $Edits @('결과','지식')
    try {
        if ([IO.Path]::GetExtension($path) -ine '.json' -or (Get-Item -LiteralPath $path).Length -gt 2MB) { throw '수정 파일 형식' }
        $pending = Read-NoticeJson $path
    } catch { Stop-Notice 'edits_invalid' '수정 내용을 적은 JSON 파일을 읽지 못했습니다.' }
    $fields = @($pending.PSObject.Properties.Name)
    if ($fields.Count -ne 1 -or $fields[0] -cnotin @('texts','values') -or
        -not (Test-NoticeObject (Get-NoticeField $pending $fields[0]))) {
        Stop-Notice 'edits_invalid' '수정 파일에 texts 또는 values 중 하나를 적어 주세요.'
    }
    $values = Get-NoticeField $pending 'values'
    if ($values) {
        if (@($values.PSObject.Properties).Count -eq 0) { Stop-Notice 'edits_invalid' '고칠 값을 적어 주세요.' }
        Update-NoticeValueText $values
        return [pscustomobject]@{ values = $values }
    }
    $texts = @{}
    foreach ($field in $pending.texts.PSObject.Properties) {
        if ($field.Name -cnotmatch '^[1-9][0-9]?\z' -or [int]$field.Name -notin $Prior.items.no -or $field.Value -isnot [string]) {
            Stop-Notice 'edits_invalid' '수정할 글의 번호와 전체 글을 확인해 주세요.'
        }
        $texts[[int]$field.Name] = ConvertTo-NoticeNormalizedText $field.Value
    }
    if ($texts.Count -eq 0 -or $RefreshBasis) {
        Stop-Notice 'edits_invalid' '본문을 고칠 때는 글 번호를 적고 기준 새로 읽기는 따로 실행해 주세요.'
    }
    return [pscustomobject]@{ texts = $texts }
}

function New-NoticeRevision {
    $draft = Read-NoticeDrafts $Dir
    $prior = $draft.data
    Assert-NoticeCurrentDraft $prior $draft.relative
    $revision = Read-NoticeRevision $prior
    if ($RefreshBasis -or $revision.values) {
        return (New-NoticeDrafts -IsChange:($prior.kind -ceq 'change') -Prior $prior -Revision $revision)
    }

    $previous = Get-NoticeCheck $draft.relative
    if ('draft_basis_changed' -cin @($previous.check.items.findings.code)) {
        Stop-Notice 'draft_basis_changed' '초안 기준이 바뀌었습니다. 기준을 새로 읽어 초안을 다시 만들어 주세요.'
    }
    $drafts = [ordered]@{}
    foreach ($field in $prior.PSObject.Properties) { $drafts.Add($field.Name, $field.Value) }
    $now = [datetimeoffset]::Now
    $drafts.created_at = $now.ToString('o')
    $drafts['session_confirmed_sha256'] = $previous.confirmed.sha256
    $draftItems = @(foreach ($item in $prior.items) {
        $number = [int]$item.no
        if ($revision.texts.ContainsKey($number)) {
            @{ item = $item; text = $revision.texts[$number] }
        } else {
            @{ item = $item; bytes = $previous.snapshots[$number].bytes }
        }
    })
    $parent = $draft.relative.Substring(0, $draft.relative.LastIndexOf('/'))
    $baseId = $now.ToString('yyyyMMdd-HHmmss', $script:NoticeInvariant)
    if ($prior.kind -ceq 'change') { $baseId += '_' + (Get-NoticeFileNamePart $prior.change) }
    return (Save-NoticeDrafts $drafts $draftItems $parent $baseId $previous.check)
}

function Get-NoticeOptionalChain {
    param([string]$WorkName)
    try { return (Get-NoticeChain $WorkName -TargetsOnly) }
    catch {
        if ($_.Exception.Data['notice_code'] -cnotin @('chain_missing','work_missing','table_missing')) { throw }
        return @{ targets = New-NoticeMap }
    }
}

function Read-NoticeDrafts {
    param([string]$Relative)
    $Relative = $Relative -creplace '\\','/'
    if ($Relative -cnotmatch '^결과/공지/([0-9A-Za-z가-힣][0-9A-Za-z가-힣_-]{0,39})/([0-9]{8}-[0-9]{6}(?:_[0-9A-Za-z가-힣_-]{1,30})?(?:-[0-9]+)?)\z') {
        Stop-Notice 'path_invalid' '결과의 공지 초안 묶음 폴더를 골라 주세요.'
    }
    $container = $Matches[1]
    $id = $Matches[2]
    $path = Resolve-NoticePath "$Relative/초안묶음.json" @('결과')
    try {
        $bytes = [IO.File]::ReadAllBytes($path)
        $data = ConvertFrom-NoticeJson (ConvertFrom-NoticeBytes $bytes)
    }
    catch { Stop-Notice 'draft_invalid' '초안 묶음 설명 파일을 읽지 못했습니다.' }
    if ($data.format -cne 'staff-notice-drafts/1' -or -not [string]::Equals($data.id, $id, [StringComparison]::Ordinal) -or $data.kind -cnotin @('change','session') -or
        $data.work -isnot [string] -or -not $data.work.Trim() -or -not (Test-NoticeTimestamp $data.created_at) -or
        $data.items -isnot [array] -or $data.items.Count -eq 0 -or
        ($data.kind -ceq 'session' -and -not [string]::Equals($data.session, $container, [StringComparison]::Ordinal)) -or
        ($data.kind -ceq 'change' -and -not [string]::Equals($container, '변동', [StringComparison]::Ordinal))) {
        Stop-Notice 'draft_invalid' '초안 묶음의 이름, 업무와 형식을 확인해 주세요.'
    }
    $numbers = [Collections.Generic.HashSet[int]]::new()
    foreach ($item in $data.items) {
        if (-not (Test-NoticeInt $item.no 1 99) -or -not $numbers.Add($item.no) -or
            -not (Test-NoticeTarget $item.target) -or
            -not [string]::Equals($item.file, ('{0:00}_{1}.txt' -f $item.no, (Get-NoticeFileNamePart $item.target)), [StringComparison]::Ordinal)) {
            Stop-Notice 'draft_invalid' '초안 묶음의 파일 이름과 번호가 맞지 않습니다.'
        }
    }
    return @{ relative = $Relative; data = $data; sha256 = Get-NoticeHash $bytes }
}

function Get-NoticeEntryContext {
    param($BundleRef, $Item, $FillValues, $SessionData, $Cache, [datetime]$Today)
    $context = @{ template = $null; basis_files = @(); data = $null; previous = $null; previous_selection = $null; base = $Today; expected = $null; expanded = $null; spans = $null }
    if ($null -eq $BundleRef -or $BundleRef.id -cnotmatch $script:NoticeId -or
        [Array]::IndexOf(@('지식','기관설정'), $BundleRef.place) -lt 0 -or
        -not (Test-NoticeInt $Item.template 1 99)) { return $context }
    $key = "$($BundleRef.place)/$($BundleRef.id)"
    if (-not $Cache.ContainsKey($key)) {
        $location = @{ id = $BundleRef.id; place = $BundleRef.place; rel = "$($BundleRef.place)/공지/템플릿/$($BundleRef.id)" }
        $verified = Get-NoticeBundle $location
        $data = $verified.definition.data
        $base = ConvertTo-NoticeDate (Get-NoticeField $SessionData.values $data.base_date)
        $previous = $null
        $selection = $null
        if ($null -ne $base) {
            $previous = Find-NoticePrevious $data.work $data.base_date $base $SessionData.id
            $selection = [ordered]@{
                work = $data.work; date_key = $data.base_date; before = $base.ToString('yyyy-MM-dd', $script:NoticeInvariant)
                exclude = $SessionData.id; selected = $previous.id
            }
        } else { $base = $Today }
        $Cache.Add($key, @{ verified = $verified; data = $data; previous = $previous; previous_selection = $selection; base = $base })
    }
    $cached = $Cache[$key]
    if ($cached.verified.blocked -or -not $BundleRef.bundle_sha256 -or
        -not [string]::Equals($cached.verified.sha256, $BundleRef.bundle_sha256, [StringComparison]::Ordinal) -or
        -not [string]::Equals($cached.data.source_sha256, $BundleRef.source_sha256, [StringComparison]::Ordinal)) { return $context }
    $template = $cached.verified.templates[[int]$Item.template]
    if (-not $template) { return $context }
    $context.template = $template
    # 검증에서 이미 확인한 바이트 해시를 그대로 보관한다. 나중에 읽은 값으로 기준을 바꾸지 않는다.
    $verified = $cached.verified
    $location = $verified.location
    $context.basis_files = @(
        [ordered]@{ path = "$($location.rel)/묶음.json"; sha256 = $verified.definition.sha256 }
        [ordered]@{ path = ("$($location.place)/공지/$($cached.data.source)".Replace('\','/')); sha256 = $cached.data.source_sha256 }
        foreach ($no in ($verified.templates.Keys | Sort-Object)) {
            [ordered]@{ path = ('{0}/{1:00}.txt' -f $location.rel, $no); sha256 = Get-NoticeTextHash $verified.templates[$no].text }
        }
    )
    $context.spans = [Collections.Generic.List[object]]::new()
    $context.expanded = Expand-NoticeTemplate $template.text $FillValues $template.entry.fills -Spans $context.spans
    $context.expected = Get-NoticeSendText $context.expanded
    $context.data = $cached.data
    $context.previous = $cached.previous
    $context.previous_selection = $cached.previous_selection
    if ($cached.previous) { $context.basis_files += $cached.previous.basis_files }
    $context.base = $cached.base
    return $context
}

function Get-NoticeLine {
    param([string]$Text, [int]$Index)
    return (1 + [regex]::Matches($Text.Substring(0, $Index), '\n').Count)
}

function Get-NoticeSlotMatches {
    param([string]$Text, $Context)
    $expanded = $Context.expanded
    foreach ($span in $Context.spans) {
        $before = $expanded.Substring(0, $span.index)
        $after = $expanded.Substring($span.index + $span.text.Length)
        $prefix = ($before -split '\n')[-1]
        $suffix = ($after -split '\n', 2)[0]
        $shape = [regex]::Escape($span.text)
        if ($span.fill.format -and $null -ne $span.date) {
            $format = $span.fill.format
            $shape = [Text.StringBuilder]::new()
            $cursor = 0
            foreach ($token in $script:NoticeDateTokens.Matches($format)) {
                $null = $shape.Append([regex]::Escape($format.Substring($cursor, $token.Index - $cursor)))
                $part = switch -CaseSensitive ($token.Value) {
                    'yyyy' { '(?<year>\d{4})' }
                    'yy' { '(?<shortYear>\d{2})' }
                    { $_ -cin @('MM','M') } { '(?<month>\d{1,2})' }
                    { $_ -cin @('dd','d') } { '(?<day>\d{1,2})' }
                    '요일명' { '(?<weekday>[일월화수목금토])요일' }
                    '요일' { '(?<weekday>[일월화수목금토])' }
                }
                $null = $shape.Append($part)
                $cursor = $token.Index + $token.Length
            }
            $null = $shape.Append([regex]::Escape($format.Substring($cursor)))
            $shape = $shape.ToString()
        }
        $pattern = '(?m)^' + [regex]::Escape($prefix) + '(?<slot>' + $shape + ')' + [regex]::Escape($suffix) + '$'
        foreach ($found in [regex]::Matches($Text, $pattern)) {
            $slot = $found.Groups['slot']
            [pscustomobject]@{
                index = $slot.Index; text = $slot.Value; name = $span.fill.blank
                expected = $span.text; date = $span.date; groups = $found.Groups
            }
        }
    }
}

function Get-NoticeDateFindings {
    param([string]$Text, [datetime]$Base, [datetime]$Today, $Context, $FillValues, $Slots)
    $dateValues = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $covered = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    foreach ($slot in $Slots) {
        if ($null -eq $slot.date) { continue }
        if (-not $covered.Add("$($slot.index):$($slot.text.Length)")) { continue }
        $groups = $slot.groups
        $line = Get-NoticeLine $Text $slot.index
        $year = $slot.date.Year
        $month = $slot.date.Month
        $day = $slot.date.Day
        if ($groups['year'].Success) { $year = ConvertTo-NoticeDateNumber $groups['year'].Value }
        if ($groups['shortYear'].Success -and (ConvertTo-NoticeDateNumber $groups['shortYear'].Value) -ne ($year % 100)) {
            Get-NoticeFinding 'year_mismatch' 'block' '두 자리 연도가 기준 날짜의 연도와 다릅니다.' $slot.text $line
        }
        if ($groups['month'].Success) { $month = ConvertTo-NoticeDateNumber $groups['month'].Value }
        if ($groups['day'].Success) { $day = ConvertTo-NoticeDateNumber $groups['day'].Value }
        $date = ConvertTo-NoticeDate ('{0:0000}-{1:00}-{2:00}' -f $year, $month, $day)
        if ($null -eq $date) {
            Get-NoticeFinding 'bad_date' 'block' "「$($slot.text)」은 달력에 없는 날짜입니다." $slot.text $line
            continue
        }
        $weekday = Format-NoticeDate $date '요일'
        if (@($groups['weekday'].Captures | Where-Object { -not [string]::Equals($_.Value, $weekday, [StringComparison]::Ordinal) }).Count) {
            Get-NoticeFinding 'weekday_mismatch' 'block' "「$($slot.text)」에 적힌 요일이 달력과 다릅니다." $slot.text $line
        }
        if ($date.Date -lt $Today) {
            $null = $dateValues.Add($slot.text)
            Get-NoticeFinding 'past_date' 'block' "「$($slot.text)」은 이미 지난 날짜입니다." $slot.text $line
        }
    }
    foreach ($match in (Get-NoticeDateMatches $Text)) {
        if ($covered.Contains("$($match.index):$($match.text.Length)")) { continue }
        $date = Resolve-NoticeDateMatch $match $Base
        $line = Get-NoticeLine $Text $match.index
        if ($match.short_year -and $match.year -ne ($Base.Year % 100)) {
            Get-NoticeFinding 'year_mismatch' 'block' '두 자리 연도가 기준 날짜의 연도와 다릅니다.' $match.text $line
        }
        if ($null -eq $date) {
            Get-NoticeFinding 'bad_date' 'block' "「$($match.text)」은 달력에 없는 날짜입니다." $match.text $line
            continue
        }
        $weekday = Format-NoticeDate $date '요일명'
        if ($match.weekday -and -not [string]::Equals($match.weekday, $weekday.Substring(0,1), [StringComparison]::Ordinal)) {
            $dateLabel = Format-NoticeDate $date 'M월 d일'
            Get-NoticeFinding 'weekday_mismatch' 'block' ("${dateLabel}은 ${weekday}인데 ($($match.weekday))로 적혀 있습니다.") $match.text $line
        }
        if ($date.Date -lt $Today) {
            $null = $dateValues.Add($match.text)
            Get-NoticeFinding 'past_date' 'block' "「$($match.text)」은 이미 지난 날짜입니다." $match.text $line
        }
    }
    foreach ($fill in $Context.template.entry.fills) {
        if (-not $fill.format) { continue }
        $date = ConvertTo-NoticeDate (Get-NoticeField $FillValues $fill.blank)
        if ($null -eq $date -or $date.Date -ge $Today) { continue }
        $literal = Format-NoticeDate $date $fill.format
        if ($dateValues.Add($literal)) {
            $index = $Text.IndexOf($literal, [StringComparison]::Ordinal)
            $line = if ($index -ge 0) { Get-NoticeLine $Text $index } else { 0 }
            Get-NoticeFinding 'past_date' 'block' "회차 값의 「$literal」은 이미 지난 날짜입니다." $literal $line
        }
    }
}

function Get-NoticeStaleFindings {
    param([string]$Text, $Context, $FillValues, $Slots)
    if (-not $Context.template) { return }
    $oldValues = if ($Context.previous) { $Context.previous.values } else { $Context.data.source_values }
    $current = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $candidates = New-NoticeMap
    foreach ($fill in $Context.template.entry.fills) {
        $now = Get-NoticeField $FillValues $fill.blank
        $old = Get-NoticeField $oldValues $fill.blank
        $currentText = $now
        $values = @(if ($fill.format) {
            $nowDate = ConvertTo-NoticeDate $now
            $oldDate = ConvertTo-NoticeDate $old
            if ($null -ne $nowDate) {
                $currentText = Format-NoticeDate $nowDate $fill.format
            } else { $currentText = '' }
            if ($null -ne $oldDate -and $oldDate -ne $nowDate) {
                Format-NoticeDate $oldDate 'M월 d일'
                foreach ($entry in $Context.data.messages) {
                    foreach ($variant in $entry.fills) {
                        if ([string]::Equals($variant.blank, $fill.blank, [StringComparison]::Ordinal)) {
                            Format-NoticeDate $oldDate $variant.format
                        }
                    }
                }
            }
        } elseif ($old -and -not [string]::Equals($old, $now, [StringComparison]::Ordinal)) {
            $old
        })
        if ($currentText -and $currentText.Length -ge 2) { $null = $current.Add($currentText) }
        if (-not [string]::Equals($fill.original, $currentText, [StringComparison]::Ordinal)) {
            $values += $fill.original
        }
        foreach ($value in $values) {
            if ($value.Length -lt 2 -or $value -cmatch '^\d{1,3}\z') { continue }
            if (-not $candidates.ContainsKey($value)) { $candidates.Add($value, [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)) }
            $null = $candidates[$value].Add($fill.blank)
        }
    }
    $currentRanges = @(foreach ($value in $current) {
        foreach ($index in (Get-NoticeMatches $Text $value -Bounded)) {
            @{ first = $index; end = ($index + $value.Length); length = $value.Length }
        }
    })
    foreach ($value in (Get-NoticeSorted @($candidates.Keys))) {
        $positions = @(foreach ($index in (Get-NoticeMatches $Text $value -Bounded)) {
            $end = $index + $value.Length
            $slot = $Slots | Where-Object { $_.index -le $index -and ($_.index + $_.text.Length) -ge $end } | Select-Object -First 1
            if ($slot) {
                if (-not [string]::Equals($slot.text, $slot.expected, [StringComparison]::Ordinal) -and $candidates[$value].Contains($slot.name)) { $index }
            } elseif (-not ($currentRanges | Where-Object { $_.length -gt $value.Length -and $_.first -le $index -and $_.end -ge $end } | Select-Object -First 1)) {
                $index
            }
        })
        if ($positions.Count -gt 0) {
            $finding = Get-NoticeFinding 'stale_value' 'block' "지난 회차 값 「$value」이 남아 있습니다." $value (Get-NoticeLine $Text $positions[0])
            $finding.count = $positions.Count
            $finding
        }
    }
}

function Get-NoticeLineDiff {
    param([string]$Before, [string]$After)
    $oldLines = $Before.Split([char]10)
    $newLines = $After.Split([char]10)
    $oldLength = $oldLines.Length
    $newLength = $newLines.Length
    $start = 0
    while ($start -lt $oldLength -and $start -lt $newLength -and
        [string]::Equals($oldLines[$start], $newLines[$start], [StringComparison]::Ordinal)) { $start++ }
    while ($oldLength -gt $start -and $newLength -gt $start -and
        [string]::Equals($oldLines[$oldLength - 1], $newLines[$newLength - 1], [StringComparison]::Ordinal)) {
        $oldLength--
        $newLength--
    }
    $oldLength -= $start
    $newLength -= $start
    # 전송 상한을 크게 넘긴 파일도 점검은 끝낼 수 있도록 비교에 쓰는 메모리를 제한한다.
    if ([long]($oldLength + 1) * ($newLength + 1) -gt 5000000) { return }
    $lcs = [int[,]]::new($oldLength + 1, $newLength + 1)
    for ($a = $oldLength - 1; $a -ge 0; $a--) {
        for ($b = $newLength - 1; $b -ge 0; $b--) {
            if ([string]::Equals($oldLines[$start + $a], $newLines[$start + $b], [StringComparison]::Ordinal)) {
                $lcs[$a,$b] = 1 + $lcs[($a + 1),($b + 1)]
            } else {
                # Windows PowerShell 5.1은 메서드 인수 안의 2차원 인덱스를 해석하지 못한다.
                $skipOld = $lcs[($a + 1),$b]
                $skipNew = $lcs[$a,($b + 1)]
                $lcs[$a,$b] = [Math]::Max($skipOld, $skipNew)
            }
        }
    }
    $a = 0
    $b = 0
    $count = 0
    while (($a -lt $oldLength -or $b -lt $newLength) -and $count -lt 20) {
        if ($a -lt $oldLength -and $b -lt $newLength -and
            [string]::Equals($oldLines[$start + $a], $newLines[$start + $b], [StringComparison]::Ordinal)) {
            $a++
            $b++
            continue
        }
        if ($a -lt $oldLength -and ($b -eq $newLength -or $lcs[($a + 1),$b] -ge $lcs[$a,($b + 1)])) {
            '- ' + $oldLines[$start + $a]
            $a++
        } else {
            '+ ' + $newLines[$start + $b]
            $b++
        }
        $count++
    }
}

function Get-NoticeFirstLine {
    param([string]$Text)
    $first = ($Text -split '\n', 2)[0]
    $elements = [Globalization.StringInfo]::GetTextElementEnumerator($first)
    $count = 0
    $joinsNext = $false
    $regionalCount = 0
    while ($elements.MoveNext()) {
        $element = $elements.GetTextElement()
        $code = [char]::ConvertToUtf32($element, 0)
        $regional = $code -ge 0x1F1E6 -and $code -le 0x1F1FF
        # Windows PowerShell 5.1의 StringInfo가 따로 읽는 결합 이모지도 붙인다.
        if (-not ($joinsNext -or $code -eq 0x200D -or ($code -ge 0x1F3FB -and $code -le 0x1F3FF) -or
            ($code -ge 0xE0020 -and $code -le 0xE007F) -or ($regional -and $regionalCount % 2 -eq 1))) {
            if ($count -eq 40) { return ($first.Substring(0, $elements.ElementIndex) + '…') }
            $count++
        }
        $joinsNext = $element.EndsWith([string][char]0x200D, [StringComparison]::Ordinal)
        $regionalCount = if ($regional) { $regionalCount + $element.Length / 2 } else { 0 }
    }
    return $first
}

function Read-NoticeManual {
    param([string]$Relative)
    $path = Resolve-NoticePath "$Relative/직접보냄.json" @('결과')
    if ([IO.Directory]::Exists($path)) { Stop-Notice 'manual_invalid' '직접 보낸 기록의 위치를 확인해 주세요.' }
    if (-not [IO.File]::Exists($path)) { return }
    try {
        $data = Read-NoticeJson $path
        if ($data.format -cne 'staff-notice-manual/1' -or $data.items -isnot [array] -or $data.items.Count -eq 0) { throw '형식 불일치' }
        $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
        foreach ($row in $data.items) {
            $room = Get-NoticeField $row 'room'
            $type = Get-NoticeField $row 'target_type'
            if (-not (Test-NoticeInt $row.no 1 99) -or -not (Test-NoticeTarget $row.target) -or
                $row.sha256 -isnot [string] -or $row.sha256 -cnotmatch '\A[a-f0-9]{64}\z' -or
                ($null -ne $room -and ($room -isnot [string] -or [string]::IsNullOrWhiteSpace($room))) -or
                ($null -ne $type -and ($type -isnot [string] -or $type -cnotin @('room','person','unknown') -or ($room -and $type -cne 'room'))) -or
                -not $seen.Add("$($row.no):$($row.sha256)")) { throw '항목 불일치' }
            $null = Get-NoticeManualTime $row.marked_at
        }
        return $data.items
    } catch { Stop-Notice 'manual_invalid' '직접 보낸 기록이 손상됐거나 형식이 맞지 않습니다. 관리자에게 확인해 주세요.' }
}

function Get-NoticeCheck {
    param([string]$Relative, [string[]]$KeepValues, $Pending)
    $draft = if ($Pending) { @{ relative = $Relative; data = $Pending.data } } else { Read-NoticeDrafts $Relative }
    $relative = $draft.relative
    $data = $draft.data
    $settings = Get-NoticeRoomSettings
    $changeBasisInvalid = $false
    if ($data.kind -ceq 'change') {
        try {
            $chain = Get-NoticeChain $data.work
            $expectedTargets = $chain.changes[$data.change]
            $actualTargets = @($data.items | Sort-Object no | ForEach-Object { $_.target })
            $changeBasisInvalid = -not $expectedTargets -or
                -not [string]::Equals(($expectedTargets -join '|'), ($actualTargets -join '|'), [StringComparison]::Ordinal)
        } catch {
            if ($_.Exception.Data['notice_code'] -cnotin @('chain_missing','work_missing','work_duplicate','table_missing','table_invalid','target_unknown')) { throw }
            $chain = Get-NoticeOptionalChain $data.work
            $changeBasisInvalid = $true
        }
    } else {
        $chain = Get-NoticeOptionalChain $data.work
    }
    $targets = $chain.targets
    $now = [datetimeoffset]::Now
    $today = $now.Date
    $sessionData = $null
    $confirmed = $null
    $sessionChanged = $false
    if ($data.session) {
        $sessionSha = $null
        try { $sessionData = Read-NoticeSession $data.session $null ([ref]$sessionSha) }
        catch {
            if ($_.Exception.Data['notice_code'] -cnotin @('session_missing','session_invalid','path_invalid')) { throw }
        }
        $sessionChanged = -not $sessionData -or
            -not [string]::Equals($sessionData.work, $data.work, [StringComparison]::Ordinal) -or
            -not [string]::Equals($sessionSha, $data.session_sha256, [StringComparison]::Ordinal)
        if ($sessionData -and -not $sessionChanged) {
            $confirmed = Read-NoticeConfirmedSession $sessionData
            $expected = Get-NoticeField $data 'session_confirmed_sha256' 'missing'
            $isConfirmedDraft = $draft.sha256 -and $confirmed.latest.dir -ceq $relative -and
                $confirmed.latest.manifest_sha256 -ceq $draft.sha256
            if ($confirmed.sha256 -cne $expected -and -not $isConfirmedDraft) { $sessionChanged = $true }
        }
    }
    $overrides = Get-NoticeField $data 'session_overrides'
    if ($null -ne $overrides -and (-not $data.session -or -not (Test-NoticeObject $overrides))) {
        Stop-Notice 'draft_invalid' '새 초안의 회차 값을 확인해 주세요.'
    }
    $sessionValues = Get-NoticeSessionValues $sessionData $confirmed $overrides
    if ($sessionData) { $sessionData.values = $sessionValues }
    $fillValues = Merge-NoticeValues $sessionValues $data.change_values
    $cache = New-NoticeMap
    $previousId = $null
    $previousCheck = $Pending.previous_check
    $checkPath = Resolve-NoticePath "$relative/점검.json" @('결과')
    if (-not $Pending -and [IO.File]::Exists($checkPath)) {
        try { $previousCheck = Read-NoticeJson $checkPath } catch { $previousCheck = $null }
    }
    if ($previousCheck.format -cne 'staff-notice-check/1' -or
        (-not $Pending -and -not [string]::Equals($previousCheck.drafts_id, $data.id, [StringComparison]::Ordinal))) { $previousCheck = $null }
    $requestedKeeps = @{}
    foreach ($instruction in $KeepValues) {
        if ($instruction -cnotmatch '^(?<n>[0-9]{1,2})=(?<v>[\s\S]+)\z' -or [int]$Matches.n -notin $data.items.no) {
            Stop-Notice 'keep_invalid' '그대로 둘 글 번호와 값을 함께 알려 주세요.'
        }
        $number = [int]$Matches.n
        if (-not $requestedKeeps.ContainsKey($number)) { $requestedKeeps[$number] = [Collections.Generic.List[string]]::new() }
        $requestedKeeps[$number].Add($Matches.v)
    }

    $snapshots = @{}
    $manual = @(if (-not $Pending) { Read-NoticeManual $relative })
    $items = @(foreach ($item in $data.items) {
        $decodeFailed = $false
        $bytes = if ($Pending) { ,$Pending.bytes[[int]$item.no] } else {
            $filePath = Resolve-NoticePath "$relative/$($item.file)" @('결과')
            if (-not [IO.File]::Exists($filePath)) { Stop-Notice 'draft_missing' "$($item.no)번 초안 파일을 찾지 못했습니다." }
            ,([IO.File]::ReadAllBytes($filePath))
        }
        try { $text = Get-NoticeSendText (ConvertFrom-NoticeBytes $bytes) }
        catch [Text.DecoderFallbackException] { $text = ''; $decodeFailed = $true }
        $fileSha = Get-NoticeHash $bytes
        $hash = if (-not $decodeFailed) { Get-NoticeTextHash $text } else { $null }
        $snapshots[[int]$item.no] = @{ text = $text; file_sha256 = $fileSha; bytes = $bytes }
        $context = Get-NoticeEntryContext $(if ($item.bundle) { $item.bundle } else { $data.bundle }) $item $fillValues $sessionData $cache $today
        $snapshots[[int]$item.no].basis_files = $context.basis_files
        $snapshots[[int]$item.no].previous_values = $context.previous.values
        $snapshots[[int]$item.no].previous_selection = $context.previous_selection
        $slots = @(Get-NoticeSlotMatches $text $context)
        if (-not $previousId -and $context.previous) { $previousId = $context.previous.id }
        $targetType = 'unknown'
        if ($targets.ContainsKey($item.target)) { $targetType = $targets[$item.target].type }
        $state = Get-NoticeTargetState $targetType $item.target $settings
        $sendDay = $null
        if ($item.when -cmatch $script:NoticeWhen) {
            $dateKey = if ($Matches.base -ceq 'D') { $context.data.base_date } else { $context.data.end_date }
            $offset = [int]$Matches.offset
            $date = ConvertTo-NoticeDate (Get-NoticeField $fillValues $dateKey)
            if ($null -ne $date) {
                try { $sendDay = $date.AddDays($offset) }
                catch { Stop-Notice 'bundle_invalid' '보낼 때에 적힌 날짜 간격을 확인해 주세요.' }
            }
        }
        $findings = @(
            if ($sessionChanged -or $changeBasisInvalid -or ($null -ne $item.template -and -not $context.template)) {
                Get-NoticeFinding 'draft_basis_changed' 'block' '회차 값, 기준 템플릿 또는 변경을 알릴 곳을 확인할 수 없습니다. 초안을 다시 만들어 주세요.'
            }
            if (-not $text -and -not $decodeFailed) { Get-NoticeFinding 'empty' 'block' '아직 글이 비어 있습니다.' }
            if ($decodeFailed -or (Test-NoticeBadChar $text)) { Get-NoticeFinding 'bad_char' 'block' '읽을 수 없거나 보낼 수 없는 글자가 있습니다.' }
            if ($text.Length -gt $settings.max_chars -or $text.Length -gt 2000) {
                Get-NoticeFinding 'too_long' 'block' "글자 수가 $($settings.max_chars)자를 넘습니다."
            }
            if ($text.StartsWith('[AI가 답변드립니다]', [StringComparison]::Ordinal)) { Get-NoticeFinding 'ai_prefix' 'block' '자동 답장 표시가 들어 있습니다.' }
            if ($text.Contains('{{') -or $text.Contains('}}')) { Get-NoticeFinding 'blank_left' 'block' '회차 값이 채워지지 않은 빈칸이 있습니다.' }
            if ($text.Contains('[직접 입력')) { Get-NoticeFinding 'manual_left' 'block' '직원이 넣어야 할 내용이 남아 있습니다.' }
            if ($text.Contains('[확인 필요')) { Get-NoticeFinding 'check_needed_left' 'block' '확인이 필요한 내용이 남아 있습니다.' }
            Get-NoticeDateFindings $text $context.base $today $context $fillValues $slots
            Get-NoticeStaleFindings $text $context $fillValues $slots
            foreach ($match in $script:NoticePrivateShape.Matches($text)) {
                Get-NoticeFinding 'private_shape' 'block' '연락처나 주민번호처럼 보이는 글자가 있습니다. 해당 글자를 지우고 다시 점검해 주세요.' '' (Get-NoticeLine $text $match.Index)
            }
            if ($null -eq $item.template) {
                Get-NoticeFinding 'ai_written' 'alert' 'AI가 쓴 글입니다. 말투를 확인해 주세요.'
            } elseif ($null -ne $context.expected) {
                if (-not [string]::Equals($context.expected, $text, [StringComparison]::Ordinal)) {
                    $finding = Get-NoticeFinding 'changed_from_template' 'alert' '템플릿을 채운 글과 다른 줄이 있습니다.'
                    $finding.diff = @(Get-NoticeLineDiff $context.expected $text)
                    $finding
                }
            } elseif (-not [string]::Equals($item.expected_sha256, $hash, [StringComparison]::Ordinal)) {
                Get-NoticeFinding 'changed_from_template' 'alert' '글이 처음 만든 초안과 다릅니다. 기준 템플릿을 열 수 없어 바뀐 줄은 표시하지 못했습니다.'
            }
            if ($null -ne $sendDay -and $sendDay -lt $today) { Get-NoticeFinding 'send_day_passed' 'alert' '원래 공지를 보낼 날이 지났습니다.' }
            if ($state.status -cne 'room_ready') {
                $description = switch ($state.status) {
                    'room_unregistered' { '방이 등록되지 않았습니다. 방과 실제 수신 여부, 기관 규칙을 확인해 주세요.' }
                    'room_not_allowed' { '이 방에 공지 보내기가 꺼져 있습니다. 기관의 발송 범위를 확인해 주세요.' }
                    default { '이 글은 직접 전달용입니다.' }
                }
                Get-NoticeFinding 'target_not_sendable' 'alert' $description
            }
            if ($state.conflict) {
                $description = if ($state.type -ceq 'person') { '사람으로 적혀 있는데 같은 이름의 방이 있습니다.' }
                else { '사람에게 직접 전달하는 항목인데 같은 이름의 방이 있습니다. 알릴 곳의 종류를 확인해 주세요.' }
                Get-NoticeFinding 'target_kind_conflict' 'alert' $description
            }
        )
        $keepSet = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
        foreach ($old in $previousCheck.items) {
            if ($old.no -ne $item.no) { continue }
            foreach ($entry in $old.keeps) {
                if ($hash -and [string]::Equals($entry.sha256, $hash, [StringComparison]::Ordinal) -and $entry.value -is [string]) { $null = $keepSet.Add($entry.value) }
            }
        }
        foreach ($value in $requestedKeeps[[int]$item.no]) { $null = $keepSet.Add($value) }
        $blocked = $false
        $kept = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
        foreach ($finding in $findings) {
            if ($finding.level -cne 'block') { continue }
            if ($hash -and $finding.code -cin @('past_date','stale_value') -and $keepSet.Contains($finding.text)) {
                $finding.kept = $true
                $null = $kept.Add($finding.text)
            } else { $blocked = $true }
        }
        $keeps = @(foreach ($value in (Get-NoticeSorted @($kept))) { [ordered]@{ value = $value; sha256 = $hash } })
        $marked = @(foreach ($entry in $manual) { if ($entry.no -eq $item.no -and $hash -and [string]::Equals($entry.sha256, $hash, [StringComparison]::Ordinal)) { $entry.marked_at } })
        [ordered]@{
            no = $item.no; file = $item.file; title = $item.title; target = $item.target
            target_type = $state.type; target_status = $state.status; room = $state.room; registered_members = $state.members
            when = $item.when; send_day = $(if ($null -ne $sendDay) { $sendDay.ToString('yyyy-MM-dd', $script:NoticeInvariant) })
            sha256 = $hash; chars = $text.Length; first_line = Get-NoticeFirstLine $text
            blocked = $blocked; findings = $findings; keeps = $keeps; manual = $marked
        }
    })
    return @{
        dir = $relative; snapshots = $snapshots; settings = $settings; data = $data
        chain = $chain; manifest_sha256 = $draft.sha256; session_values = $sessionValues; confirmed = $confirmed
        check = [ordered]@{
            format = 'staff-notice-check/1'; drafts_id = $data.id; checked_at = $now.ToString('o')
            today = $today.ToString('yyyy-MM-dd', $script:NoticeInvariant); previous_session = $previousId; items = $items
        }
    }
}

function Format-NoticeCell {
    param([string]$Text)
    return ($Text.Replace('|','\|').Replace("`n", ' ↵ '))
}

function Write-NoticeCheck {
    param($Result, [string]$Stage, [string]$ListPath, [string]$ListText)
    $relative = $Result.dir
    $report = $Result.check
    $data = $Result.data
    $header = if ($data.kind -ceq 'change') { $data.change } else { $data.session }
    $created = ([datetimeoffset]$data.created_at).ToLocalTime()
    $today = ConvertTo-NoticeDate $report.today
    $lines = [Collections.Generic.List[string]]::new()
    $lines.Add("# 공지 초안 점검표 — $header ($($data.work))")
    $lines.Add('')
    $details = "만든 때 $($created.ToString('yyyy-MM-dd HH:mm')) · 오늘 $(Format-NoticeDate $today 'yyyy-MM-dd(요일)')"
    if ($data.session) { $details += " · 회차 값 지식/공지/회차/$($data.session).json" }
    if ($report.previous_session) { $details += " · 지난 회차 $($report.previous_session)" }
    $lines.Add($details)
    $lines.Add('')
    $lines.Add('| 번호 | 알릴 곳 → 카톡 방 | 보낼 때 | 글자 수 | 막음 — 보내기 전에 고칠 것 | 살펴볼 것 — 확인하면 됩니다 | 보내기 |')
    $lines.Add('|---|---|---|---|---|---|---|')
    foreach ($item in $report.items) {
        $target = $item.target
        if ($item.room) { $target += " → 「$($item.room)」(등록 $($item.registered_members)명)" }
        elseif ($item.target_type -ceq 'person') { $target += '(사람)' }
        $when = [string]$item.when
        if ($item.send_day) { $when += ' (' + (Format-NoticeDate (ConvertTo-NoticeDate $item.send_day) 'M월 d일(요일)') + ')' }
        $blocks = @($item.findings | Where-Object { $_.level -ceq 'block' -and -not $_.kept }).Count
        $alerts = @($item.findings | Where-Object { $_.level -ceq 'alert' }).Count
        $blockLabel = if ($blocks) { "${blocks}건" } else { '없음' }
        $delivery = if ($item.manual.Count) { '직접 보냄 기록 있음' }
        elseif ($item.blocked) { '고친 뒤 다시 점검' }
        elseif ($item.target_status -ceq 'room_ready') { '보내기 전 점검 가능' }
        else { '직접 전달' }
        $lines.Add("| $($item.no) | $(Format-NoticeCell $target) | $when | $($item.chars) | $blockLabel | $alerts | $delivery |")
    }
    foreach ($level in @('block','alert')) {
        $lines.Add('')
        $lines.Add($(if ($level -ceq 'block') { '## 막음 — 보내기 전에 고칠 것' } else { '## 살펴볼 것 — 확인하면 됩니다' }))
        $lines.Add('')
        $hasEntries = $false
        foreach ($item in $report.items) {
            foreach ($finding in $item.findings) {
                if (($level -ceq 'block' -and ($finding.level -cne 'block' -or $finding.kept)) -or
                    ($level -ceq 'alert' -and $finding.level -cne 'alert' -and -not $finding.kept)) { continue }
                $label = "$($item.no)번"
                if ($finding.line) { $label += " $($finding.line)줄" }
                if ($finding.kept) { $label += ' 그대로 둠(직원 확인)' }
                $lines.Add("- $label — $($finding.message.Replace("`n", ' ↵ '))")
                foreach ($row in $finding.diff) { $lines.Add("    $row") }
                $hasEntries = $true
            }
        }
        if (-not $hasEntries) { $lines.Add('없음') }
    }
    $lines.Add('')
    $lines.Add('## 초안')
    foreach ($item in $report.items) {
        $lines.Add('')
        $lines.Add("### $($item.no). $($item.target) — $($item.title)")
        $text = $Result.snapshots[[int]$item.no].text
        $fenceLength = 4
        foreach ($match in [regex]::Matches($text, '~{4,}')) { $fenceLength = [Math]::Max($fenceLength, $match.Length + 1) }
        $fence = '~' * $fenceLength
        $lines.Add("${fence}text")
        $lines.Add($text)
        $lines.Add($fence)
    }
    $json = if ($Stage) { Join-Path $Stage '점검.json' } else { Resolve-NoticePath "$relative/점검.json" @('결과') }
    $markdown = if ($Stage) { Join-Path $Stage '점검표.md' } else { Resolve-NoticePath "$relative/점검표.md" @('결과') }
    $files = [ordered]@{
        $json = (ConvertTo-Json -InputObject $report -Depth 24) + "`n"
        $markdown = ($lines -join "`n") + "`n"
    }
    if ($ListPath) { $files.Add($ListPath, $ListText) }
    Write-NoticeFiles $files -CreateOnly $ListPath
}

function Get-NoticeCheckOutput {
    param($Result)
    $output = [ordered]@{ dir = $Result.dir; check_path = "$($Result.dir)/점검.json"; report_path = "$($Result.dir)/점검표.md" }
    foreach ($key in $Result.check.Keys) { $output[$key] = $Result.check[$key] }
    return $output
}

function Copy-NoticeDraft {
    $draft = Read-NoticeDrafts $Dir
    $path = Resolve-NoticePath $draft.relative @('결과')
    return (Invoke-NoticeLocked $path {
        $numbers = @(Get-NoticeNumberList $Items @($draft.data.items.no) -Required)
        if ($numbers.Count -ne 1) { Stop-Notice 'copy_one_item' '복사할 초안 번호를 하나만 골라 주세요.' }
        $result = Get-NoticeCheck $draft.relative
        $number = $numbers[0]
        $item = $result.check.items | Where-Object no -eq $number
        if ($item.blocked) { return @{ result = 'blocked'; reason = 'item_blocked'; chars = 0 } }
        $text = (ConvertFrom-NoticeBytes $result.snapshots[$number].bytes -PreserveText) -replace '\r\n?|\n', "`r`n"
        try { Set-Clipboard -Value $text }
        catch { Stop-Notice 'clipboard_unavailable' '클립보드에 넣지 못했습니다. 이 컴퓨터에서 초안을 다시 복사해 주세요.' }
        return @{ result = 'copied'; reason = $null; chars = $text.Length }
    })
}

function Get-NoticeDraftDirectories {
    $base = '결과/공지'
    $path = Resolve-NoticePath $base @('결과')
    if (-not [IO.Directory]::Exists($path)) { return }
    foreach ($container in (Get-NoticeSorted @((Get-ChildItem -LiteralPath $path -Directory).Name))) {
        if ($container -cnotmatch $script:NoticeId) { continue }
        $parent = Resolve-NoticePath "$base/$container" @('결과')
        foreach ($id in (Get-NoticeSorted @((Get-ChildItem -LiteralPath $parent -Directory).Name))) {
            if ($id -cmatch '^[0-9]{8}-[0-9]{6}(?:_[0-9A-Za-z가-힣_-]{1,30})?(?:-[0-9]+)?\z') { "$base/$container/$id" }
        }
    }
}

function Get-NoticeManualTime {
    param($Value)
    if ($Value -is [datetimeoffset] -or ($Value -is [datetime] -and $Value.Kind -ne [DateTimeKind]::Unspecified)) {
        return [datetimeoffset]$Value
    }
    $time = [datetimeoffset]::MinValue
    if ($Value -isnot [string] -or $Value -cnotmatch '\A[0-9]{4}-[0-9]{2}-[0-9]{2}T[0-9]{2}:[0-9]{2}:[0-9]{2}(?:\.[0-9]{1,7})?(?:Z|[+-][0-9]{2}:[0-9]{2})\z' -or
        -not [datetimeoffset]::TryParse($Value, $script:NoticeInvariant, [Globalization.DateTimeStyles]::None, [ref]$time)) {
        throw '기록 시각 불일치'
    }
    return $time
}

# 카톡 관문의 Get-KakaoNoticeManualProof와 같은 순서와 형식으로 기록 내용을 묶는다.
function Get-NoticeManualProof {
    param([string]$Directory, $Row)
    $parts = @([string]$Row.no, $Row.target, [string]$Row.room, $Row.sha256,
        (Get-NoticeManualTime $Row.marked_at).UtcDateTime.ToString('o', $script:NoticeInvariant), [string]$Row.target_type)
    $framed = foreach ($part in $parts) { "$($part.Length):$part" }
    "$Directory/$($Row.no):$(Get-NoticeTextHash ($framed -join ''))"
}

function New-NoticeList {
    param($Result, [int[]]$Numbers)
    Assert-NoticeCurrentDraft $Result.data $Result.dir
    $report = $Result.check
    $resends = @(Get-NoticeNumberList $Resend $numbers)
    $byNumber = @{}
    foreach ($entry in $report.items) { $byNumber[[int]$entry.no] = $entry }
    $manualTexts = New-NoticeMap
    foreach ($directory in (Get-NoticeDraftDirectories)) {
        foreach ($entry in (Read-NoticeManual $directory)) {
            if ($entry.target_type -ceq 'person') { continue }
            $key = $entry.sha256
            if (-not $manualTexts.ContainsKey($key)) { $manualTexts[$key] = [Collections.Generic.List[object]]::new() }
            $manualTexts[$key].Add(@{ room = $entry.room; proof = Get-NoticeManualProof $directory $entry })
        }
    }
    $rooms = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $order = 0
    $listItems = @(foreach ($number in $numbers) {
        $item = $byNumber[$number]
        if ($item.blocked) { Stop-Notice 'item_blocked' "$number 번 글에 고칠 곳이 있습니다. 다시 점검해 주세요." }
        if ($item.target_status -cne 'room_ready') { Stop-Notice 'item_not_sendable' "$number 번 글은 복사해 직접 전달해 주세요." }
        $manualMatches = @(if ($manualTexts.ContainsKey($item.sha256)) {
            $manualTexts[$item.sha256] | Where-Object { -not $_.room -or [string]::Equals($_.room, $item.room, [StringComparison]::Ordinal) }
        })
        $unknown = @($manualMatches | Where-Object { -not $_.room }).Count -gt 0
        if ($number -notin $resends -and $unknown) {
            Stop-Notice 'manual_target_unverified' "$number 번 글과 같은 내용을 직접 보낸 기록에 방 이름이 없습니다. 카톡에서 보낸 방을 확인하고 다시 보낼지 정해 주세요."
        }
        if ($number -notin $resends -and $manualMatches.Count -gt 0) {
            Stop-Notice 'manual_resend_required' "$number 번 글과 같은 내용이 이 방에 직접 보낸 기록에 있습니다. 다시 보낼지 확인해 주세요."
        }
        if (-not $rooms.Add($item.room)) { Stop-Notice 'list_duplicate_room' '같은 카톡 방에 보내는 글은 한 목록에 하나만 골라 주세요.' }
        $order++
        $display = [ordered]@{
            first_line = $item.first_line; chars = $item.chars; kept = @($item.keeps | ForEach-Object { $_.value })
            alerts = @($item.findings | Where-Object { $_.level -ceq 'alert' } | ForEach-Object { $_.message })
        }
        $snapshot = $result.snapshots[$number]
        [ordered]@{
            order = $order; no = $number; target = $item.target; room = $item.room; file = $item.file
            file_sha256 = $snapshot.file_sha256; text = $snapshot.text; text_sha256 = $item.sha256
            resend = ($number -in $resends); manual_matches = @($manualMatches | ForEach-Object { $_.proof }); display = $display
        }
    })
    if ($rooms.Count -gt $result.settings.max_rooms) { Stop-Notice 'list_too_many_rooms' "한 번에 $($result.settings.max_rooms)개 방까지 골라 주세요." }
    $id = [Guid]::NewGuid().ToString('N')
    $now = [datetimeoffset]::Now
    $expires = $now.AddMinutes(30).ToString('o')
    $relative = "$($result.dir)/보내기목록_$id.json"
    $path = Resolve-NoticePath $relative @('결과')
    $basis = New-NoticeMap
    $basis.Add($Result.chain.source, $Result.chain.sha256)
    if ($Result.chain.source -ceq '내설정/연쇄순서.md') {
        $basis.Add('기관설정/연쇄순서.md', 'missing')
    }
    if ($result.data.session) {
        $basis.Add("지식/공지/회차/$($result.data.session).json", $result.data.session_sha256)
        $basis.Add($result.confirmed.relative, $result.confirmed.sha256)
    }
    $previousSelections = [Collections.Generic.List[object]]::new()
    foreach ($number in $numbers) {
        $snapshot = $result.snapshots[$number]
        # 같은 묶음의 문안은 점검에서 읽은 검색 조건을 함께 쓴다.
        if ($snapshot.previous_selection -and -not $previousSelections.Contains($snapshot.previous_selection)) {
            $previousSelections.Add($snapshot.previous_selection)
        }
        foreach ($row in $snapshot.basis_files) {
            if ($basis.ContainsKey($row.path) -and -not [string]::Equals($basis[$row.path], $row.sha256, [StringComparison]::Ordinal)) {
                Stop-Notice 'draft_basis_changed' '기준 자료가 달라졌습니다. 초안을 다시 만들어 주세요.'
            }
            $basis[$row.path] = $row.sha256
        }
    }
    $basisFiles = @(foreach ($key in (Get-NoticeSorted @($basis.Keys))) {
        try {
            $basisPath = Resolve-NoticePath $key @('지식','기관설정','내설정')
            $actual = if ([IO.File]::Exists($basisPath) -or [IO.Directory]::Exists($basisPath)) {
                Get-NoticeHash ([IO.File]::ReadAllBytes($basisPath))
            } else { 'missing' }
            if (-not [string]::Equals($actual, $basis[$key], [StringComparison]::Ordinal)) { throw '기준 변경' }
        } catch { Stop-Notice 'draft_basis_changed' '기준 자료가 달라졌습니다. 초안을 다시 만들어 주세요.' }
        [ordered]@{ path = $key; sha256 = $basis[$key] }
    })
    try {
        foreach ($selection in $previousSelections) {
            if (-not (Test-NoticePreviousSelection $selection $basisFiles)) { throw '지난 회차 기준 변경' }
        }
    } catch { Stop-Notice 'draft_basis_changed' '지난 회차 기준이 달라졌습니다. 초안을 다시 점검해 주세요.' }
    $reviewKey = Get-NoticeReviewKey $Result.data
    $list = [ordered]@{
        format = 'staff-notice-list/7'; list_id = $id; work_dir = $script:NoticeRoot; dir = $result.dir
        review_key = $reviewKey
        drafts_id = $report.drafts_id; draft_manifest_sha256 = $Result.manifest_sha256
        created_at = $now.ToString('o'); expires_at = $expires; basis_files = $basisFiles
        previous_selections = $previousSelections.ToArray(); items = $listItems
    }
    $listText = (ConvertTo-Json -InputObject $list -Depth 24) + "`n"
    $listHash = Get-NoticeTextHash $listText
    $latest = Get-NoticeLatestPath $Result.data
    $null = [IO.Directory]::CreateDirectory((Split-Path -Parent $latest))
    Write-NoticeCheck $result -ListPath $path -ListText $listText
    Write-NoticeJson $latest ([ordered]@{ dir = $result.dir; list_id = $id; list_sha256 = $listHash })
    return [ordered]@{
        list_path = $relative; list_id = $id; list_sha256 = $listHash; expires_at = $expires
        items = @($listItems | ForEach-Object { [ordered]@{ order = $_.order; no = $_.no; target = $_.target; room = $_.room; display = $_.display } })
    }
}

function Get-NoticePrivacyHash {
    try {
        $path = Resolve-NoticePath '기관설정/개인정보_규칙.md'
        $bytes = [IO.File]::ReadAllBytes($path)
        if ([string]::IsNullOrWhiteSpace($script:NoticeUtf8.GetString($bytes).TrimStart([char]0xFEFF))) {
            throw '개인정보 규칙 없음'
        }
    } catch { Stop-Notice 'privacy_unavailable' '기관의 개인정보 규칙을 읽을 수 없습니다.' }
    if ($PrivacySha256 -cnotmatch '\A[a-f0-9]{64}\z') {
        Stop-Notice 'privacy_review_required' '내용을 확인하기 전에 현재 개인정보 규칙을 읽어 주세요.'
    }
    $hash = Get-NoticeHash $bytes
    if ($PrivacySha256 -cne $hash) { Stop-Notice 'privacy_changed' '개인정보 규칙이 바뀌었습니다. 다시 읽고 검토해 주세요.' }
    return $hash
}

function Get-NoticeContentBasis {
    param($Result)
    $privacy = Get-NoticePrivacyHash
    $routes = @(foreach ($relative in @('기관설정/연쇄순서.md','내설정/연쇄순서.md')) {
        $path = Resolve-NoticePath $relative
        if ([IO.File]::Exists($path)) { Get-NoticeHash ([IO.File]::ReadAllBytes($path)) } else { 'missing' }
    })
    return [ordered]@{
        dir = $Result.dir; manifest_sha256 = $Result.manifest_sha256; privacy_sha256 = $privacy
        routes = $routes; route_source = $Result.chain.source; route_sha256 = $Result.chain.sha256
        rooms_sha256 = $Result.settings.sha256; today = $Result.check.today
        confirmed_session_sha256 = $Result.confirmed.sha256
        items = @(foreach ($item in $Result.check.items) {
            $snapshot = $Result.snapshots[[int]$item.no]
            [ordered]@{
                check = $item; file_sha256 = $snapshot.file_sha256; basis_files = $snapshot.basis_files
                previous_selection = $snapshot.previous_selection; previous_values = $snapshot.previous_values
            }
        })
    }
}

function Get-NoticeContentProof {
    param($Basis)
    return (Get-NoticeTextHash (ConvertTo-Json -InputObject $Basis -Depth 24 -Compress))
}

function Test-NoticeContentBlocked {
    param($Item)
    # 글자 수 상한은 자동 전송의 제약이다. 점검표와 발신의 막음은 그대로 둔다.
    return (@($Item.findings | Where-Object { $_.level -ceq 'block' -and -not $_.kept -and $_.code -cne 'too_long' }).Count -gt 0)
}

function New-NoticeContentReview {
    param($Result)
    Assert-NoticeCurrentDraft $Result.data $Result.dir
    $proof = Get-NoticeContentProof (Get-NoticeContentBasis $Result)
    Write-NoticeCheck $Result
    $review = Get-NoticeCheckOutput $Result
    $review.session_values = $Result.session_values
    $review.content_blocked = $false
    foreach ($item in $review.items) {
        $item.content_blocked = Test-NoticeContentBlocked $item
        $item.text = $Result.snapshots[[int]$item.no].text
        if ($item.content_blocked) { $review.content_blocked = $true }
    }
    $latest = Get-NoticeLatestPath $Result.data
    $null = [IO.Directory]::CreateDirectory((Split-Path -Parent $latest))
    $record = [ordered]@{ dir = $Result.dir; list_id = $null; list_sha256 = $null }
    if (-not $review.content_blocked) {
        $record.review_id = [guid]::NewGuid().ToString('N')
        $record.review_sha256 = Get-NoticeTextHash ($record.review_id + $proof)
        $review.review_sha256 = $record.review_sha256
    }
    Write-NoticeJson $latest $record
    return $review
}

function Complete-NoticeContentReview {
    param($Draft)
    Assert-NoticeCurrentDraft $Draft.data $Draft.relative
    $latest = Get-NoticeLatestPath $Draft.data
    $record = if ([IO.File]::Exists($latest)) { Read-NoticeJson $latest }
    if ($ReviewSha256 -cnotmatch '\A[a-f0-9]{64}\z' -or $record.dir -cne $Draft.relative -or
        $record.review_id -cnotmatch '\A[a-f0-9]{32}\z' -or $record.review_sha256 -cne $ReviewSha256) {
        Stop-Notice 'content_review_changed' '현재 초안 전체를 다시 보여 주고 새로 확인해 주세요.'
    }

    # 승인 지문을 먼저 소비한다. 검증이나 저장 실패 뒤에도 이전 승인은 다시 실행할 수 없다.
    Write-NoticeJson $latest ([ordered]@{ dir = $Draft.relative; list_id = $null; list_sha256 = $null })
    if ($Action -ceq 'cancel-review') { return [ordered]@{ result = 'content_cancelled'; dir = $Draft.relative } }

    $result = Get-NoticeCheck $Draft.relative
    $basis = Get-NoticeContentBasis $result
    $proof = Get-NoticeContentProof $basis
    if ((Get-NoticeTextHash ($record.review_id + $proof)) -cne $ReviewSha256 -or
        @($result.check.items | Where-Object { Test-NoticeContentBlocked $_ }).Count -gt 0) {
        Stop-Notice 'content_review_changed' '초안이나 검토 기준이 바뀌었습니다. 전체를 다시 확인해 주세요.'
    }

    $entry = [ordered]@{
        dir = $result.dir; manifest_sha256 = $result.manifest_sha256; review_sha256 = $ReviewSha256
        content_sha256 = $proof; confirmed_at = [datetimeoffset]::Now.ToString('o')
    }
    if ($result.data.kind -ceq 'session') {
        $entry.values = $result.session_values
        $confirmed = $result.confirmed
        $history = [ordered]@{
            format = 'staff-notice-confirmed-session/1'; session = $result.data.session; work = $result.data.work
            revisions = @($confirmed.revisions) + @($entry)
        }
        $null = [IO.Directory]::CreateDirectory((Split-Path -Parent $confirmed.path))
        $historyText = (ConvertTo-Json -InputObject $history -Depth 24) + "`n"
        Write-NoticeFile $confirmed.path $historyText
        $basis.confirmed_session_sha256 = Get-NoticeTextHash $historyText
        $receipt = $confirmed.relative
    } else {
        $receipt = "$($result.dir)/내용확정_$($record.review_id).json"
        Write-NoticeJson (Resolve-NoticePath $receipt @('결과')) $entry -CreateOnly
    }
    return [ordered]@{
        result = 'content_confirmed'; dir = $result.dir; confirmed_path = $receipt
        content_sha256 = Get-NoticeContentProof $basis
    }
}

function New-NoticeReview {
    param($Result)
    if ($ContentSha256 -and $ContentSha256 -cne (Get-NoticeContentProof (Get-NoticeContentBasis $Result))) {
        Stop-Notice 'content_review_changed' '확정한 내용이나 검토 기준이 달라졌습니다. 다시 검토해 주세요.'
    }
    $review = Get-NoticeCheckOutput $Result
    $numbers = @()
    try {
        $numbers = @(
            if ($Items.Trim()) { Get-NoticeNumberList $Items @($review.items.no) -Required }
            else { $review.items | Where-Object target_type -CNE 'person' | ForEach-Object { $_.no } }
        )
        if ($numbers.Count -eq 0) {
            Stop-Notice 'review_no_rooms' '이 묶음에는 카카오톡 단체방 발송 대상이 없습니다.'
        }
        $list = New-NoticeList $Result $numbers
        foreach ($key in $list.Keys) {
            if ($key -cne 'items') { $review[$key] = $list[$key] }
        }
    } catch {
        $code = $_.Exception.Data['notice_code']
        if ($code -cnotin @('review_no_rooms','item_missing','item_blocked','item_not_sendable','manual_resend_required','manual_target_unverified',
                'list_duplicate_room','list_too_many_rooms','draft_basis_changed','draft_superseded')) { throw }
        if ($code -cne 'draft_superseded') { Write-NoticeCheck $Result }
        $review.list_error = $code
        $review.list_message = $_.Exception.Message
    }
    # 대화에 보여 줄 내용은 목록을 만든 것과 같은 점검 시점의 본문이다.
    foreach ($item in $review.items) {
        $item.selected = $item.no -in $numbers
        $item.text = $Result.snapshots[[int]$item.no].text
    }
    return $review
}

function Add-NoticeManualMark {
    $draft = Read-NoticeDrafts $Dir
    $relative = $draft.relative
    $numbers = @(Get-NoticeNumberList $Items @($draft.data.items.no) -Required)
    $manualPath = Resolve-NoticePath "$relative/직접보냄.json" @('결과')
    $settings = Get-NoticeRoomSettings
    $targets = (Get-NoticeOptionalChain $draft.data.work).targets
    return (Invoke-NoticeLocked (Resolve-NoticePath $relative @('결과')) {
        $existing = @(Read-NoticeManual $relative)
        $byNumber = @{}
        foreach ($item in $draft.data.items) { $byNumber[[int]$item.no] = $item }
        $marked = @(foreach ($number in $numbers) {
            $item = $byNumber[$number]
            $source = Resolve-NoticePath "$relative/$($item.file)" @('결과')
            if (-not [IO.File]::Exists($source)) { Stop-Notice 'draft_missing' "$number 번 초안 파일을 찾지 못했습니다." }
            try { $hash = Get-NoticeTextHash (Get-NoticeSendText (Read-NoticeText $source)) }
            catch [Text.DecoderFallbackException] { Stop-Notice 'draft_invalid' "$number 번 초안의 글자를 읽지 못했습니다." }
            if (@($existing | Where-Object { $_.no -eq $number -and [string]::Equals($_.sha256, $hash, [StringComparison]::Ordinal) }).Count -eq 0) {
                $type = if ($targets.ContainsKey($item.target)) { $targets[$item.target].type } else { 'unknown' }
                $state = Get-NoticeTargetState $type $item.target $settings
                [ordered]@{
                    no = $number; target = $item.target; room = $state.room; target_type = $type
                    sha256 = $hash; marked_at = [datetimeoffset]::Now.ToString('o')
                }
            }
        })
        if ($marked.Count -gt 0) {
            Write-NoticeJson $manualPath ([ordered]@{ format = 'staff-notice-manual/1'; items = @($existing + $marked) })
        }
        return [ordered]@{ marked = $marked }
    })
}

function Read-NoticeHistoryLedger {
    $file = Resolve-NoticePath '.상태/kakao-intake/sent.jsonl' @('.상태')
    $marker = Resolve-NoticePath '.상태/kakao-intake/send-initialized.json' @('.상태')
    $groups = New-NoticeMap
    $valid = $false
    $lines = @()
    if ([IO.File]::Exists($file)) {
        try {
            $bytes = [IO.File]::ReadAllBytes($file)
            $lines = @((ConvertFrom-NoticeBytes $bytes) -split '\n' | Where-Object { $_.Trim() })
            $state = if ([IO.File]::Exists($marker)) { Read-NoticeJson $marker }
            $valid = $state.version -eq 1 -and $state.count -eq $lines.Count -and [string]::Equals($state.sha256, (Get-NoticeHash $bytes), [StringComparison]::Ordinal)
        } catch { $valid = $false }
        foreach ($line in $lines) {
            try { $row = ConvertFrom-NoticeJson $line } catch { $valid = $false; continue }
            if ($row.kind -cne 'notice') { continue }
            if ($row.list_id -cnotmatch '^[a-f0-9]{32}\z' -or -not (Test-NoticeInt $row.item 1 99) -or
                $row.room -isnot [string] -or -not $row.room -or -not (Test-NoticeTimestamp $row.time)) {
                $valid = $false
                continue
            }
            $key = "$($row.list_id):$($row.item)"
            if (-not $groups.ContainsKey($key)) { $groups.Add($key, [Collections.Generic.List[object]]::new()) }
            $groups[$key].Add($row)
        }
    }
    return @{ valid = $valid; groups = $groups }
}

function Get-NoticeHistory {
    if ($Days -lt 1 -or $Days -gt 90) { Stop-Notice 'days_invalid' '보낸 기록은 최근 1일부터 90일까지 볼 수 있습니다.' }
    $since = [datetime]::Today.AddDays(1 - $Days)
    $ledger = Read-NoticeHistoryLedger
    $lists = New-NoticeMap
    $matched = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $rows = @(
        foreach ($draftDir in (Get-NoticeDraftDirectories)) {
            $full = Resolve-NoticePath $draftDir @('결과')
            foreach ($name in (Get-NoticeSorted @((Get-ChildItem -LiteralPath $full -File -Filter '*.json').Name))) {
                if ($name -cnotmatch '^(보낸결과|보내기목록)_([a-f0-9]{32})\.json\z') { continue }
                $kind = $Matches[1]
                $id = $Matches[2]
                $recordPath = Resolve-NoticePath "$draftDir/$name" @('결과')
                try { $record = Read-NoticeJson $recordPath } catch { continue }
                if (-not [string]::Equals($record.dir, $draftDir, [StringComparison]::Ordinal) -or -not [string]::Equals($record.list_id, $id, [StringComparison]::Ordinal) -or $record.items -isnot [array]) { continue }
                if ([string]::Equals($kind, '보내기목록', [StringComparison]::Ordinal)) {
                    if ($record.format -cin @('staff-notice-list/1', 'staff-notice-list/2', 'staff-notice-list/3', 'staff-notice-list/4', 'staff-notice-list/5', 'staff-notice-list/6', 'staff-notice-list/7')) { $lists[$id] = $record }
                    continue
                }
                if ($record.format -cne 'staff-notice-result/1') { continue }
                foreach ($item in $record.items) {
                    $stamp = $item.time
                    if (-not $stamp) { $stamp = $record.finished_at }
                    if (-not (Test-NoticeTimestamp $stamp) -or ([datetimeoffset]$stamp).LocalDateTime -lt $since) { continue }
                    $key = "${id}:$($item.order)"
                    $attempts = $ledger.groups[$key]
                    $reservations = @($attempts | Where-Object result -ceq 'reserved')
                    $finals = @($attempts | Where-Object result -cne 'reserved')
                    $paired = $ledger.valid -and $reservations.Count -eq 1 -and $finals.Count -eq 1 -and
                        $reservations[0].reservation_id -cmatch '^[a-f0-9]{32}\z' -and
                        [string]::Equals($finals[0].reservation_id, $reservations[0].reservation_id, [StringComparison]::Ordinal) -and
                        [string]::Equals($finals[0].room, $item.room, [StringComparison]::Ordinal) -and
                        [string]::Equals($reservations[0].room, $item.room, [StringComparison]::Ordinal) -and
                        [string]::Equals($finals[0].result, $item.status, [StringComparison]::Ordinal) -and $finals[0].text_sha256 -cmatch '^[a-f0-9]{64}\z' -and
                        [string]::Equals($finals[0].text_sha256, $reservations[0].text_sha256, [StringComparison]::Ordinal)
                    $status = switch -CaseSensitive ($item.status) {
                        'sent' { if ($paired) { 'sent' } else { 'send_unconfirmed' } }
                        'send_unconfirmed' { 'send_unconfirmed' }
                        'simulated' { if ($paired) { 'not_sent' } else { 'send_unconfirmed' } }
                        { $_ -cin @('not_sent','not_attempted') } {
                            if ($attempts -and -not $paired) { 'send_unconfirmed' } else { 'not_sent' }
                        }
                    }
                    if (-not $status) { continue }
                    if ($attempts -and [Array]::IndexOf(@($attempts.room), $item.room) -ge 0) { $null = $matched.Add($key) }
                    [ordered]@{ date = ([datetimeoffset]$stamp).ToString('o'); dir = $draftDir; no = $item.no; target = $item.target; room = $item.room; status = $status }
                }
            }
            foreach ($item in (Read-NoticeManual $draftDir)) {
                if ((Test-NoticeTimestamp $item.marked_at) -and ([datetimeoffset]$item.marked_at).LocalDateTime -ge $since) {
                    [ordered]@{ date = ([datetimeoffset]$item.marked_at).ToString('o'); dir = $draftDir; no = $item.no; target = $item.target; room = $item.room; status = 'manual' }
                }
            }
        }
        foreach ($key in $ledger.groups.Keys) {
            if ($matched.Contains($key)) { continue }
            $attempt = $ledger.groups[$key] | Sort-Object { ([datetimeoffset]$_.time).UtcDateTime } | Select-Object -Last 1
            if (([datetimeoffset]$attempt.time).LocalDateTime -lt $since) { continue }
            $list = $lists[$attempt.list_id]
            $item = $list.items | Where-Object { $_.order -eq $attempt.item -and [string]::Equals($_.room, $attempt.room, [StringComparison]::Ordinal) } | Select-Object -First 1
            [ordered]@{
                date = ([datetimeoffset]$attempt.time).ToString('o'); dir = $list.dir; no = $item.no
                target = $item.target; room = $attempt.room; status = 'send_unconfirmed'
            }
        }
    )
    $byTime = $rows | Group-Object { ([datetimeoffset]$_.date).UtcDateTime.Ticks } | Sort-Object -Property { [long]$_.Name } -Descending
    return [ordered]@{ rows = @($byTime | ForEach-Object { $_.Group }) }
}

$reply = [ordered]@{ ok = $true; action = $Action; error = $null; message = '공지 작업을 마쳤습니다.' }
$exitCode = 0
try {
    if (-not $WorkDir.Trim()) { Stop-Notice 'work_dir_invalid' '업무 폴더를 골라 주세요.' }
    $script:NoticeRoot = [IO.Path]::GetFullPath($WorkDir)
    if (-not [IO.Directory]::Exists($script:NoticeRoot)) { Stop-Notice 'work_dir_invalid' '업무 폴더를 찾지 못했습니다.' }
    if ($Action -cin @('targets','change-start','new-session') -and -not $Work.Trim()) {
        Stop-Notice 'work_missing' '공지에 쓰는 업무 이름을 알려 주세요.'
    }
    $output = switch -CaseSensitive ($Action) {
        'save-source' { Save-NoticeSource }
        { $_ -cin @('build','verify') } {
            $location = Get-NoticeBundlePaths $Bundle -Org:$Org
            if ($Action -ceq 'build' -and [string]::Equals($location.place, '기관설정', [StringComparison]::Ordinal)) { Stop-Notice 'org_bundle_readonly' '기관에서 등록한 공지는 관리자에게 수정을 요청해 주세요.' }
            $result = Get-NoticeBundle $location -Build:($Action -ceq 'build')
            if ($result.blocked) { $exitCode = 1 }
            [ordered]@{ bundle = [ordered]@{ id = $Bundle; place = $location.place }; findings = $result.findings; messages = $result.messages }
        }
        'list-bundles' {
            $list = @(foreach ($location in (Get-NoticeBundleLocations)) {
                $result = Get-NoticeBundle $location
                [ordered]@{
                    id = $location.id; name = $result.definition.data.name; work = $result.definition.data.work
                    place = $location.place; messages = @($result.definition.data.messages | Where-Object { $_ }).Count; blocked = $result.blocked
                }
            })
            [ordered]@{ bundles = $list }
        }
        'new-session' { Invoke-NoticeSendLocked { New-NoticeSession } }
        'targets' { Get-NoticeTargets $Work $Change }
        'copy' {
            $copied = Copy-NoticeDraft
            if ($copied.result -ceq 'blocked') { $exitCode = 1 }
            $copied
        }
        { $_ -cin @('draft','change-start','check','revise') } {
            if ($Action -ceq 'check') {
                $draft = Read-NoticeDrafts $Dir
                $path = Resolve-NoticePath $draft.relative @('결과')
                $result = Invoke-NoticeLocked $path {
                    $checked = Get-NoticeCheck $draft.relative $Keep
                    Write-NoticeCheck $checked
                    $checked
                }
            } else {
                $result = Invoke-NoticeSendLocked {
                    if ($Action -ceq 'revise') { New-NoticeRevision }
                    else { New-NoticeDrafts -IsChange:($Action -ceq 'change-start') }
                }
            }
            if ($result.result -ceq 'no_targets') { $result }
            else {
                if ($true -in $result.check.items.blocked) { $exitCode = 1 }
                Get-NoticeCheckOutput $result
            }
        }
        { $_ -cin @('review-content','confirm','cancel-review') } {
            $content = Invoke-NoticeSendLocked {
                $draft = Read-NoticeDrafts $Dir
                Invoke-NoticeLocked (Resolve-NoticePath $draft.relative @('결과')) {
                    if ($Action -ceq 'review-content') { New-NoticeContentReview (Get-NoticeCheck $draft.relative) }
                    else { Complete-NoticeContentReview $draft }
                }
            }
            if ($content.content_blocked) { $exitCode = 1 }
            $content
        }
        { $_ -cin @('make-list','review-list') } {
            $draft = Read-NoticeDrafts $Dir
            $listOutput = Invoke-NoticeSendLocked {
                Invoke-NoticeLocked (Resolve-NoticePath $draft.relative @('결과')) {
                    $result = Get-NoticeCheck $draft.relative
                    if ($Action -ceq 'review-list') { New-NoticeReview $result }
                    else { New-NoticeList $result @(Get-NoticeNumberList $Items @($result.check.items.no) -Required) }
                }
            }
            if ($listOutput.list_error) { $exitCode = 1 }
            $listOutput
        }
        'mark-sent' { Invoke-NoticeSendLocked { Add-NoticeManualMark } }
        'history' { Get-NoticeHistory }
        default { Stop-Notice 'action_invalid' '하려는 공지 작업 이름을 확인해 주세요.' }
    }
    foreach ($key in $output.Keys) { $reply[$key] = $output[$key] }
    if ($exitCode -eq 1) {
        $reply.ok = $false
        $reply.message = '공지 점검에서 고칠 곳을 찾았습니다. 점검 결과를 읽어 주세요.'
    }
} catch {
    $exitCode = 2
    $reply.ok = $false
    $code = $_.Exception.Data['notice_code']
    if ($code) {
        $reply.error = $code
        $reply.message = $_.Exception.Message
    } else {
        $reply.error = 'notice_error'
        $reply.message = '공지 작업을 마치지 못했습니다. 업무 폴더와 입력 파일을 확인해 주세요.'
        Write-Verbose "공지 처리 오류 $($_.Exception.GetType().Name), 줄 $($_.InvocationInfo.ScriptLineNumber)"
    }
    if ($Action -ceq 'copy') {
        $reply.result = 'rejected'
        $reply.reason = $reply.error
        $reply.chars = 0
    }
}
Write-Output (ConvertTo-Json -InputObject $reply -Depth 24)
exit $exitCode
