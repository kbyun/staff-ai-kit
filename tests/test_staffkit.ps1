$ErrorActionPreference = 'Stop'
$engine = (Get-Process -Id $PID).Path
$installer = Join-Path (Split-Path -Parent $PSScriptRoot) 'install/staffkit.ps1'
$tempBase = [IO.Path]::GetTempPath()
if ($IsMacOS -and ($tempBase.StartsWith('/var/') -or $tempBase.StartsWith('/tmp/'))) {
    $tempBase = '/private' + $tempBase
}
$temp = Join-Path $tempBase ('직원 키트 점검-' + [Guid]::NewGuid().ToString('N'))
$testHome = Join-Path $temp '가짜 홈'
$work = Join-Path $temp '업무 [시험]'
$org = Join-Path $temp '기관 원본'
$kit = Join-Path $testHome '.staff-ai-kit/kit'
$record = Join-Path $testHome '.staff-ai-kit/installed.json'
$utf8 = New-Object System.Text.UTF8Encoding($false)

function Assert-True($Condition, $Message) {
    if (!$Condition) { throw $Message }
}

function Write-TestFile($Path, $Content) {
    [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($Path))
    [IO.File]::WriteAllText($Path, $Content, $utf8)
}

function Read-TestFile($Path) {
    return [IO.File]::ReadAllText($Path, $utf8).Trim()
}

function Invoke-StaffKit($Expected, [string[]]$Arguments, $Entry = $installer) {
    $options = @{}
    for ($index = 0; $index -lt $Arguments.Count; $index++) {
        $name = $Arguments[$index].Substring(1)
        if ($name -in @('NoDownload', 'DryRun')) {
            $options[$name] = $true
        } else {
            $index++
            $options[$name] = $Arguments[$index]
        }
    }
    $output = & $Entry -HomeDir $testHome -KitRoot $kit @options *>&1
    if ($LASTEXITCODE -ne $Expected) {
        throw "실행 결과가 예상과 다릅니다. ($($Arguments -join ' '), 종료 코드 $LASTEXITCODE)`n$($output -join "`n")"
    }
    return $output -join "`n"
}

function New-SimulatedInstaller($Name, $Anchor, $Replacement) {
    $source = [IO.File]::ReadAllText($installer)
    Assert-True ($source.Contains($Anchor)) '합성 중단 위치를 찾을 수 없습니다.'
    $path = Join-Path $temp "$Name.ps1"
    [IO.File]::WriteAllText($path, $source.Replace($Anchor, $Replacement), (New-Object Text.UTF8Encoding($true)))
    return $path
}

function Invoke-InterruptedInstall($Entry, [string[]]$Arguments) {
    $null = & $engine -NoLogo -NoProfile -NonInteractive -ExecutionPolicy Bypass -File $Entry `
        -HomeDir $testHome -KitRoot $kit @Arguments 2>&1
    Assert-True ($LASTEXITCODE -ne 0 -and (Test-Path -LiteralPath (Join-Path $testHome '.staff-ai-kit/journal.json'))) `
        '강제 종료 뒤 복구 기록이 남지 않았습니다.'
}

function Test-FirstInstallRules {
    $testHome = Join-Path $temp '동명 스킬 시험'
    $work = Join-Path $testHome '업무'
    $skillRoot = Join-Path $testHome '.claude/skills/staff-sample-addon'
    $skill = Join-Path $skillRoot 'SKILL.md'
    $personal = Join-Path $work '내설정/내소개.md'
    Write-TestFile $skill '이미 쓰고 있던 스킬'
    Write-TestFile (Join-Path $skillRoot '직원참고.md') '기존 스킬의 직원 자료'
    Write-TestFile $personal '처음부터 있던 내 설정'
    $argsForInstall = @('-Action', 'install', '-Bundle', 'sample', '-WorkDir', $work)
    $output = Invoke-StaffKit 0 $argsForInstall
    Assert-True ($output -match '이름이 같은 기존 스킬' -and $output -match '다른 이름' -and $output -match '일부 미적용') '동명 스킬 안내가 빠졌습니다.'
    Assert-True ((Read-TestFile $skill) -eq '이미 쓰고 있던 스킬' -and
        @(Get-ChildItem -LiteralPath $skillRoot).Count -eq 2) '이미 있던 스킬 폴더에 변경이 생겼습니다.'
    Assert-True ((Read-TestFile $personal) -eq '처음부터 있던 내 설정' -and
        @(Get-ChildItem -LiteralPath (Split-Path -Parent $personal)).Count -eq 1) '처음 있던 내 설정을 바꿨습니다.'
    Move-Item -LiteralPath $skillRoot -Destination (Join-Path $testHome '다른 이름으로 보관')
    [IO.File]::Delete($personal)
    [IO.Directory]::Delete((Split-Path -Parent $personal))
    $null = Invoke-StaffKit 0 @('-Action', 'update', '-NoDownload')
    Assert-True ((Test-Path -LiteralPath $skill) -and !(Test-Path -LiteralPath (Split-Path -Parent $personal))) '스킬 재적용 또는 내 설정 폴더 보존 규칙이 잘못됐습니다.'
    $null = Invoke-StaffKit 0 $argsForInstall
    Assert-True (!(Test-Path -LiteralPath $personal)) '재설치가 삭제한 내 설정을 다시 만들었습니다.'
    $modulePath = Join-Path $kit 'modules/sample-addon/module.json'
    $beforeRetire = Read-TestFile $modulePath
    $retiredModule = $beforeRetire | ConvertFrom-Json
    $retiredModule.skills = @()
    $retiredModule.version = '0.2.0'
    Write-TestFile $skill '직원이 고친 뒤 배포에서 빠진 스킬'
    try {
        Write-TestFile $modulePath (ConvertTo-Json $retiredModule -Depth 8)
        $retired = Invoke-StaffKit 0 @('-Action', 'update', '-NoDownload')
        Assert-True ($retired -match '일부 미적용' -and (Read-TestFile $skill) -eq '직원이 고친 뒤 배포에서 빠진 스킬') '배포에서 빠진 직원 스킬을 보존하고 일부 미적용으로 기록하지 않았습니다.'
    } finally { Write-TestFile $modulePath $beforeRetire }
    Write-TestFile $personal '직원이 다시 만든 내 설정'
    $null = Invoke-StaffKit 0 @('-Action', 'remove', '-Modules', 'sample-base,sample-addon')
    Assert-True ((Read-TestFile $personal) -eq '직원이 다시 만든 내 설정') '개별 모듈 제거에서 내 설정이 바뀌었습니다.'
}

function Test-InterruptedFirstInstall {
    $testHome = Join-Path $temp '중단 설치 시험'
    $work = Join-Path $testHome '업무'
    $skillRoot = Join-Path $testHome '.claude/skills/staff-sample-addon'
    $anchor = '    if (!$applied) {'
    $kill = @'
    if ($applied -and [IO.Path]::GetFileName($Change.Target) -eq 'SKILL.md') { Stop-Process -Id $PID -Force }
'@
    $broken = New-SimulatedInstaller '중단설치' $anchor ($kill + "`n" + $anchor)
    $selection = @('-Bundle', 'sample', '-WorkDir', $work)
    Invoke-InterruptedInstall $broken (@('-Action', 'install') + $selection)
    $null = Invoke-StaffKit 1 (@('-Action', 'plan') + $selection)
    $output = Invoke-StaffKit 0 @('-Action', 'status', '-WorkDir', $work)
    Assert-True ($output -match '중단된 작업을 되돌렸습니다' -and
        !(Test-Path -LiteralPath $skillRoot) -and !(Test-Path -LiteralPath (Join-Path $work 'CLAUDE.md')) -and
        !(Test-Path -LiteralPath (Join-Path $testHome '.staff-ai-kit/journal.json'))) '중단한 설치가 되돌아가지 않았습니다.'
    $null = Invoke-StaffKit 0 (@('-Action', 'install') + $selection)
    Assert-True (Test-Path -LiteralPath (Join-Path $skillRoot 'SKILL.md') -PathType Leaf) '복구 뒤 처음 설치를 이어갈 수 없습니다.'
}

try {
    [void][IO.Directory]::CreateDirectory($kit)
    foreach ($entry in Get-ChildItem -LiteralPath (Join-Path $PSScriptRoot 'fixtures')) {
        Copy-Item -LiteralPath $entry.FullName -Destination $kit -Recurse
    }
    $installedScript = Join-Path $kit 'install/staffkit.ps1'
    [void][IO.Directory]::CreateDirectory((Split-Path -Parent $installedScript))
    [IO.File]::Copy($installer, $installedScript)
    $versionFile = Join-Path $kit 'VERSION'
    $historyFile = Join-Path $kit 'CHANGELOG.md'
    Write-TestFile $versionFile '0.1.0'
    Write-TestFile $historyFile "# 변경 기록`n`n## 0.1.0`n- 처음 배포한 도우미"
    Test-FirstInstallRules
    Test-InterruptedFirstInstall
    $orgSettings = Join-Path $org '기관.json'

    $orgNotice = Join-Path $org '업무지침.md'
    Write-TestFile $orgSettings '{"org_name":"○○센터","bundle":"sample","modules":["sample-addon"]}'
    Write-TestFile $orgNotice '첫 기관 지침'
    Write-TestFile (Join-Path $org '이전안.md') '이전 기관 안내'
    $excludedOrgFiles = @('README.md', '내설정_예시/안내.md', '_관리자.md', '_내부/설정.md',
        '업무/_메모.md', '업무/_임시/안내.md', '업무/README.md', '업무/내설정_예시/안내.md')
    foreach ($relative in $excludedOrgFiles) { Write-TestFile (Join-Path $org $relative) '관리자만 볼 자료' }
    Write-TestFile (Join-Path $org '업무/공통.md') '직원이 읽는 업무 안내'
    $orgCopy = Join-Path $work '기관설정'
    $skill = Join-Path $testHome '.claude/skills/staff-sample-addon/SKILL.md'
    $reference = Join-Path $testHome '.claude/skills/staff-sample-addon/참고.md'
    $retired = Join-Path (Split-Path -Parent $skill) '이전참고.md'
    $retiredEdited = Join-Path (Split-Path -Parent $skill) '이전양식.md'
    $sources = Join-Path $kit 'modules/sample-addon/skills/staff-sample-addon'
    $retiredSource = Join-Path $sources '이전참고.md'
    $retiredEditedSource = Join-Path $sources '이전양식.md'
    Write-TestFile $retiredSource '이전 참고'
    Write-TestFile $retiredEditedSource '이전 양식'
    $newSkill = Join-Path $testHome '.claude/skills/staff-sample-addon/SKILL.새버전.md'
    $workFile = Join-Path $work '임시표/기본표.md'
    $workExisting = Join-Path $work '임시표/별도양식.md'
    $workSuggestion = Join-Path $work '임시표/별도양식.새버전.md'
    $personal = Join-Path $work '내설정/내소개.md'
    $knowledge = Join-Path $work '지식/기록.md'
    $result = Join-Path $work '결과/유지.md'

    $guideline = Join-Path $work 'CLAUDE.md'
    $newGuideline = Join-Path $work 'CLAUDE.새버전.md'
    $defaultPlan = Invoke-StaffKit 0 @('-Action', 'plan', '-Bundle', 'sample')
    $defaultWork = Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'AI업무'
    Assert-True ($defaultPlan.Contains($defaultWork)) '실제 내 문서 폴더를 기본 업무 자리로 쓰지 않았습니다.'
    $listed = Invoke-StaffKit 0 @('-Action', 'list')
    Assert-True ($listed -match '시험용 묶음' -and $listed -match '필요 조건') '목록에 묶음과 필요 조건이 없습니다.'
    $planned = Invoke-StaffKit 0 @('-Action', 'plan', '-Bundle', 'sample', '-WorkDir', $work, '-OrgDir', $org)
    Assert-True ($planned -match 'sample-base' -and $planned -match '기관 설정 복사') '미리 보기에 의존 모듈이나 기관 설정이 없습니다.'
    Assert-True (!(Test-Path -LiteralPath $work) -and !(Test-Path -LiteralPath $record)) '미리 보기에서 파일이 생겼습니다.'

    Write-TestFile $workExisting '직원이 먼저 만든 양식'
    Write-TestFile $workFile '덮어쓰기 전 양식'
    $null = Invoke-StaffKit 0 @('-Action', 'install', '-Bundle', 'sample', '-WorkDir', $work, '-OrgDir', $org)
    foreach ($folder in @('지식', '결과', '내설정', '.상태', '기관설정')) {
        Assert-True (Test-Path -LiteralPath (Join-Path $work $folder) -PathType Container) "업무 폴더에 $folder 폴더가 없습니다."
    }
    Assert-True ((Read-TestFile $workExisting) -eq '직원이 먼저 만든 양식') '덮어쓰기 금지 파일이 바뀌었습니다.'
    Assert-True ((Read-TestFile $workSuggestion) -eq '# 시험용 별도 양식') '양식의 새 버전이 없습니다.'
    Assert-True ((Read-TestFile $workFile) -eq '# 시험용 기본표') '덮어쓰기 지정 파일이 적용되지 않았습니다.'
    Assert-True ((Read-TestFile $personal) -match '시험용') '처음 비어 있던 내 설정에 파일이 놓이지 않았습니다.'
    $backupRoot = Join-Path $testHome '.staff-ai-kit/backup'
    $backupFile = Get-ChildItem -LiteralPath $backupRoot -Recurse -Filter '기본표.md'
    Assert-True ((Read-TestFile $backupFile.FullName) -eq '덮어쓰기 전 양식') '이전 파일을 보관하지 않았습니다.'
    $backupIndex = Get-ChildItem -LiteralPath $backupRoot -Recurse -Filter '목록.json'
    $backupEntry = Get-Content -LiteralPath $backupIndex.FullName -Raw -Encoding UTF8 | ConvertFrom-Json
    Assert-True (@($backupEntry | Where-Object { $_.path -eq $workFile -and $_.backup }).Count -eq 1) '보관한 파일의 원래 경로를 기록하지 않았습니다.'
    Assert-True ((Read-TestFile (Join-Path $orgCopy '업무지침.md')) -eq '첫 기관 지침') '처음 기관 사본을 만들지 않았습니다.'
    $manifest = Get-Content -LiteralPath $record -Raw -Encoding UTF8 | ConvertFrom-Json
    $bytes = [IO.File]::ReadAllBytes($record)
    Assert-True ($bytes[0] -eq 123) '설치 기록이 BOM 없는 JSON으로 저장되지 않았습니다.'
    Assert-True ($manifest.kit_version -eq '0.1.0' -and $manifest.installed_at -and $manifest.org_dir -eq $org) '설치 기록의 공통 정보가 빠졌습니다.'
    $skillRecord = $manifest.modules.'sample-addon'.files | Where-Object { $_.path -eq $skill }
    Assert-True ($skillRecord.sha256 -eq (Get-FileHash -LiteralPath $skill -Algorithm SHA256).Hash) '스킬의 파일 해시가 다릅니다.'

    foreach ($relative in $excludedOrgFiles) {
        Assert-True (!(Test-Path -LiteralPath (Join-Path $orgCopy $relative))) "관리자용 기관 파일이 복사됐습니다: $relative"
    }
    Assert-True ((Read-TestFile (Join-Path $orgCopy '업무/공통.md')) -eq '직원이 읽는 업무 안내') '일반 기관 파일이 빠졌습니다.'
    $templateRecord = $manifest.modules.'sample-base'.templates | Where-Object { $_.path -eq $guideline }
    Assert-True ($templateRecord.sha256 -eq (Get-FileHash -LiteralPath $guideline -Algorithm SHA256).Hash) '설치 기록에 틀 해시가 없습니다.'
    $validRecord = Read-TestFile $record
    $wrongFiles = $validRecord | ConvertFrom-Json
    $wrongFiles.modules.'sample-addon'.files = [pscustomobject]@{}
    $relativeFile = $validRecord | ConvertFrom-Json
    $relativeFile.modules.'sample-addon'.files[0].path = '상대경로.md'
    $missingModule = $validRecord | ConvertFrom-Json
    $missingModule.modules.PSObject.Properties.Remove('sample-addon')
    $corruptStates = @('{', "[$validRecord]", (ConvertTo-Json $wrongFiles -Depth 8),
        (ConvertTo-Json $relativeFile -Depth 8), (ConvertTo-Json $missingModule -Depth 8))
    foreach ($corrupt in $corruptStates) {
        Write-TestFile $record $corrupt
        $before = Get-FileHash -LiteralPath $record
        $diagnosis = Invoke-StaffKit 1 @('-Action', 'status')
        Assert-True ($diagnosis -match '설치 흔적' -and $diagnosis -match 'restore -DryRun' -and
            $before.Hash -eq (Get-FileHash -LiteralPath $record).Hash) '손상된 설치 기록을 바꾸었거나 복구 방법을 안내하지 않았습니다.'
    }
    [IO.File]::Delete($record)
    $status = Invoke-StaffKit 1 @('-Action', 'status')
    Assert-True ($status -match '설치 흔적') '설치 기록 유실을 처음 설치로 판단했습니다.'
    $preview = Invoke-StaffKit 0 @('-Action', 'restore', '-DryRun')
    Assert-True ($preview -match '설치 흔적 대조' -and !(Test-Path -LiteralPath $record)) '기록 복구 미리 보기가 기록을 바꾸었거나 대조를 건너뛰었습니다.'
    $null = Invoke-StaffKit 0 @('-Action', 'restore')
    Assert-True ((Read-TestFile $record) -eq $validRecord) '보관본에서 설치 기록을 되살리지 못했습니다.'
    Write-TestFile $guideline '직원이 바꾼 업무 지침'
    Write-TestFile $knowledge '직원이 바꾼 지식'
    $unchanged = Invoke-StaffKit 0 @('-Action', 'update', '-NoDownload')
    Assert-True (!(Test-Path -LiteralPath $newGuideline)) '직원만 고치고 틀은 같은데 새버전이 생겼습니다.'
    Assert-True (!(Test-Path -LiteralPath (Join-Path $work '지식/기록.새버전.md'))) '지식도 틀이 같은데 새버전이 생겼습니다.'
    Assert-True ($unchanged -notmatch '버전 변경') '같은 버전에 변경 기록을 다시 표시했습니다.'
    # 이전 형식의 기록도 복사 해시를 이용해 불필요한 새버전을 만들지 않습니다.
    $legacy = Get-Content -LiteralPath $record -Raw -Encoding UTF8 | ConvertFrom-Json
    foreach ($property in $legacy.modules.PSObject.Properties) { $property.Value.PSObject.Properties.Remove('templates') }
    Write-TestFile $record (ConvertTo-Json -InputObject $legacy -Depth 8)
    $null = Invoke-StaffKit 0 @('-Action', 'update', '-NoDownload')
    Assert-True (!(Test-Path -LiteralPath $newGuideline)) '이전 형식의 설치 기록에서 같은 틀을 새버전으로 만들었습니다.'
    $beforeUpdateRecord = Read-TestFile $record
    Write-TestFile $skill '직원이 바꾼 스킬'
    Write-TestFile $retiredEdited '직원이 고친 이전 양식'
    [IO.File]::Delete($retiredSource)
    [IO.File]::Delete($retiredEditedSource)
    Write-TestFile $personal '직원이 바꾼 내 설정'
    Write-TestFile $result '직원이 보관한 결과'
    Write-TestFile (Join-Path $kit 'modules/sample-addon/skills/staff-sample-addon/SKILL.md') '새 배포 스킬'
    Write-TestFile (Join-Path $kit 'modules/sample-addon/templates/기본표.md') '새 기본표'
    Write-TestFile (Join-Path $kit 'modules/sample-base/templates/내소개.md') '새 내 설정 양식'
    Write-TestFile (Join-Path $kit 'modules/sample-base/templates/업무지침.md') '새 업무 지침 틀'
    Write-TestFile $versionFile '0.2.0'
    Write-TestFile $historyFile "# 변경 기록`n`n## 0.3.0`n- 나중 버전 설명`n`n## 0.2.0`n- 이번에 바뀐 기능`n`n## 0.1.0`n- 처음 배포한 도우미"
    # 예전 설치가 잘못 복사한 관리자 자료도 업데이트 때 보관 후 정리합니다.
    Write-TestFile (Join-Path $orgCopy 'README.md') '예전에 복사한 관리자 자료'
    $addonManifest = Join-Path $kit 'modules/sample-addon/module.json'
    Write-TestFile $addonManifest ((Read-TestFile $addonManifest).Replace('0.1.0', '0.2.0'))
    Write-TestFile $orgSettings '{"org_name":"○○센터","bundle":"sample","modules":["sample-addon","sample-next"]}'
    Write-TestFile $orgNotice '둘째 기관 지침'
    [IO.File]::Delete((Join-Path $org '이전안.md'))

    $updated = Invoke-StaffKit 0 @('-Action', 'update', '-NoDownload')
    Assert-True ($updated -match '이번에 바뀐 기능' -and $updated -notmatch '나중 버전 설명|처음 배포한 도우미') '설치 버전 사이의 변경 기록만 표시하지 않았습니다.'
    Assert-True ((Read-TestFile $guideline) -eq '직원이 바꾼 업무 지침' -and (Read-TestFile $newGuideline) -eq '새 업무 지침 틀') '틀이 바뀐 경우의 지침 보존과 새버전이 잘못됐습니다.'
    Assert-True (!(Test-Path -LiteralPath (Join-Path $orgCopy 'README.md'))) '예전에 잘못 복사한 관리자 자료가 남았습니다.'
    Assert-True ($updated -match 'sample-next' -and $updated -match '기존 파일 보존') '새 기관 모듈이나 보존 목록을 알리지 않았습니다.'
    Assert-True ((Read-TestFile $skill) -eq '직원이 바꾼 스킬') '직원이 고친 스킬을 덮었습니다.'
    Assert-True ((Read-TestFile $newSkill) -eq '새 배포 스킬') '스킬의 새 버전을 옆에 두지 않았습니다.'
    $partial = (Read-TestFile $record | ConvertFrom-Json).modules.'sample-addon'
    Assert-True ($partial.version -eq '0.1.0' -and $partial.pending_version -eq '0.2.0') '일부 미적용 모듈을 새 버전으로 기록했습니다.'
    Assert-True (!(Test-Path -LiteralPath $retired) -and (Read-TestFile $retiredEdited) -eq '직원이 고친 이전 양식' -and
        $updated -match '배포본에서 빠진 파일 정리' -and $updated -match '직원이 고친 파일 보존' -and
        !($retired -in $partial.files.path) -and $retiredEdited -in $partial.files.path) '배포에서 빠진 파일을 해시로 구분하여 정리하지 않았습니다.'

    Assert-True ((Read-TestFile $personal) -eq '직원이 바꾼 내 설정') '직원이 고친 내 설정을 덮었습니다.'
    Assert-True (!(Test-Path -LiteralPath (Join-Path $work '내설정/내소개.새버전.md'))) '업데이트가 내 설정 폴더에 파일을 만들었습니다.'
    Assert-True ((Read-TestFile $workFile) -eq '새 기본표') '고치지 않은 업무 파일을 갱신하지 않았습니다.'
    Assert-True ((Read-TestFile (Join-Path $orgCopy '업무지침.md')) -eq '둘째 기관 지침') '기관 설정 사본을 갱신하지 않았습니다.'
    Assert-True (!(Test-Path -LiteralPath (Join-Path $orgCopy '이전안.md'))) '원본에서 없어진 기관 안내가 사본에 남았습니다.'
    $updateBackup = Get-ChildItem -LiteralPath $backupRoot -Directory | Sort-Object Name -Descending | Select-Object -First 1
    $updatedRecord = Read-TestFile $record
    $restorePlan = Invoke-StaffKit 0 @('-Action', 'restore', '-DryRun')
    Assert-True ($restorePlan -match '되돌리기 미리 보기' -and (Read-TestFile $record) -eq $updatedRecord) '복원 미리 보기가 파일을 바꿨습니다.'
    # 사본 훼손을 감지하면 아직 어떤 대상 파일도 바꾸면 안 됩니다.
    $updateIndex = Join-Path $updateBackup.FullName '목록.json'
    $savedIndex = [IO.File]::ReadAllText($updateIndex)
    $retiredEntry = ($savedIndex | ConvertFrom-Json) | Where-Object { $_.path -eq $retired }
    Assert-True ($retiredEntry.backup -and (Read-TestFile (Join-Path $updateBackup.FullName $retiredEntry.backup)) -eq '이전 참고') '배포에서 빠진 파일을 보관 목록에 기록하지 않았습니다.'

    $badEntries = @((ConvertFrom-Json -InputObject $savedIndex))
    ($badEntries | Where-Object { $_.backup } | Select-Object -Last 1).sha256 = '0' * 64
    Write-TestFile $updateIndex (ConvertTo-Json -InputObject $badEntries -Depth 4)
    $null = Invoke-StaffKit 1 @('-Action', 'restore', '-Backup', $updateBackup.Name)
    Assert-True ((Read-TestFile $record) -eq $updatedRecord -and (Read-TestFile $workFile) -eq '새 기본표') '잘못된 보관본을 검사하다 일부 파일을 바꿨습니다.'
    Write-TestFile $updateIndex $savedIndex
    $null = Invoke-StaffKit 1 @('-Action', 'restore', '-Backup', '../밖')
    $restored = Invoke-StaffKit 0 @('-Action', 'restore')
    Assert-True ($restored.Contains($updateBackup.Name)) '이름을 생략했을 때 가장 최근 보관본을 고르지 않았습니다.'
    Assert-True ((Read-TestFile $workFile) -eq '# 시험용 기본표' -and (Read-TestFile $record) -eq $beforeUpdateRecord) '이전 파일이나 설치 기록을 되돌리지 못했습니다.'
    Assert-True ((Read-TestFile (Join-Path $orgCopy '업무지침.md')) -eq '첫 기관 지침' -and (Test-Path -LiteralPath (Join-Path $orgCopy '이전안.md'))) '기관 설정을 되돌리지 못했습니다.'
    Assert-True (!(Test-Path -LiteralPath $newSkill) -and !(Test-Path -LiteralPath $newGuideline)) '업데이트에서 새로 만든 파일이 복원 뒤에도 남았습니다.'
    Assert-True ((Read-TestFile $skill) -eq '직원이 바꾼 스킬' -and (Read-TestFile $knowledge) -eq '직원이 바꾼 지식') '복원이 목록 밖의 직원 파일을 바꿨습니다.'
    $null = Invoke-StaffKit 0 @('-Action', 'update', '-NoDownload')
    $null = Invoke-StaffKit 0 @('-Action', 'restore', '-Backup', $updateBackup.Name)
    Assert-True ((Read-TestFile $record) -eq $beforeUpdateRecord) '이름을 지정한 보관본을 되돌리지 못했습니다.'
    $null = Invoke-StaffKit 0 @('-Action', 'update', '-NoDownload')
    Write-TestFile $newGuideline '직원이 고친 새버전'
    $null = Invoke-StaffKit 0 @('-Action', 'update', '-NoDownload')
    Assert-True (!(Test-Path -LiteralPath (Join-Path $work 'CLAUDE.새버전-2.md'))) '같은 틀인데 직원이 새버전을 고쳤다고 또 새버전이 생겼습니다.'
    Assert-True ((Read-TestFile $newGuideline) -eq '직원이 고친 새버전') '직원이 고친 새버전 파일을 덮었습니다.'
    $status = Invoke-StaffKit 0 @('-Action', 'status')
    Assert-True ($status -match '0.2.0' -and $status -match '고친 파일' -and $status -match '사본이 최신') '상태에 버전, 수정 파일, 기관 사본 최신 여부가 없습니다.'
    Assert-True ($status -notmatch 'sample-next') '기관 설정의 새 모듈을 자동 설치했습니다.'
    $repeat = Invoke-StaffKit 0 @('-Action', 'update', '-NoDownload', '-DryRun')
    Assert-True ($repeat -notmatch 'sample-next') '기관에 이미 반영된 모듈을 새 항목으로 다시 알렸습니다.'

    Move-Item -LiteralPath $org -Destination (Join-Path $temp '기관 원본 오프라인')
    $offline = Invoke-StaffKit 0 @('-Action', 'update', '-NoDownload')
    Assert-True ($offline -match '마지막 사본' -and (Read-TestFile (Join-Path $orgCopy '업무지침.md')) -eq '둘째 기관 지침') '원본이 없을 때 기관 사본을 보존하지 않았습니다.'

    # 네트워크 요청만 가짜로 바꾸고, 실제 압축 해제와 키트 교체를 시험합니다.
    $package = Join-Path $temp 'staff-ai-kit-main'
    Copy-Item -LiteralPath $kit -Destination $package -Recurse
    $referenceBeforeDownload = Read-TestFile $reference
    Write-TestFile (Join-Path $package 'VERSION') '0.3.0'
    Write-TestFile (Join-Path $package '새파일.txt') '이번 키트에만 있는 파일'
    $newReference = Join-Path $package 'modules/sample-addon/skills/staff-sample-addon/참고.md'
    Write-TestFile $newReference '압축에서 받은 참고 파일'
    $zip = Join-Path $temp '시험.zip'
    # GitHub ZIP entries always use "/" separators. Windows PowerShell 5.1's
    # Compress-Archive can write backslash entries, unlike the real download.
    # Build the same package with canonical ZIP member names on both engines.
    Add-Type -AssemblyName System.IO.Compression
    $packageFiles = @(Get-ChildItem -LiteralPath $package -Recurse -File -Force | Sort-Object FullName)
    $zipStream = [IO.File]::Open($zip, [IO.FileMode]::CreateNew)
    try {
        $archive = New-Object IO.Compression.ZipArchive($zipStream, [IO.Compression.ZipArchiveMode]::Create, $true)
        try {
            foreach ($file in $packageFiles) {
                $relative = $file.FullName.Substring($package.Length + 1).Replace([char]92, [char]47)
                $member = $archive.CreateEntry('staff-ai-kit-main/' + $relative)
                $entryStream = $member.Open()
                try {
                    $sourceStream = [IO.File]::OpenRead($file.FullName)
                    try { $sourceStream.CopyTo($entryStream) } finally { $sourceStream.Dispose() }
                } finally { $entryStream.Dispose() }
            }
        } finally { $archive.Dispose() }
    } finally { $zipStream.Dispose() }
    $checkStream = [IO.File]::OpenRead($zip)
    try {
        $checkZip = New-Object IO.Compression.ZipArchive($checkStream, [IO.Compression.ZipArchiveMode]::Read, $true)
        try {
            $memberNames = @($checkZip.Entries | ForEach-Object { $_.FullName })
            Assert-True ($memberNames.Count -eq $packageFiles.Count -and
                'staff-ai-kit-main/bundles/sample.json' -in $memberNames -and
                @($memberNames | Where-Object { $_.Contains([char]92) }).Count -eq 0) '목록과 다른 합성 ZIP 항목입니다.'
        } finally { $checkZip.Dispose() }
    } finally { $checkStream.Dispose() }
    function Invoke-WebRequest { throw '시험용 내려받기 실패' }
    $recordBeforeDownloadFailure = Read-TestFile $record
    $downloadFailure = Invoke-StaffKit 1 @('-Action', 'update')
    Assert-True ($downloadFailure -match '새 버전 파일을 내려받지 못했습니다' -and
        $downloadFailure -match '인터넷 연결' -and $downloadFailure -match '관리 담당자' -and
        $downloadFailure -match '그대로 보관') '내려받기 실패 때 직원이 할 일과 자료 보존을 안내하지 않았습니다.'
    Assert-True ((Read-TestFile $record) -ceq $recordBeforeDownloadFailure -and
        (Read-TestFile $reference) -ceq $referenceBeforeDownload -and
        (Read-TestFile $versionFile) -eq '0.2.0') '내려받기 실패가 기존 설치 기록이나 스킬, 키트를 바꿨습니다.'
    function Invoke-WebRequest {
        param($Uri, [switch]$UseBasicParsing, $OutFile)
        Assert-True ($Uri -eq 'https://github.com/kbyun/staff-ai-kit/archive/refs/heads/main.zip') '업데이트 주소가 다릅니다.'
        Assert-True ([Net.ServicePointManager]::SecurityProtocol -eq [Net.SecurityProtocolType]::Tls12) 'TLS 1.2를 지정하지 않았습니다.'
        [IO.File]::Copy($zip, $OutFile)
    }
    $anchor = '            if ($Swap.had_kit) { [IO.Directory]::Move($KitRoot, $Swap.old) }'
    $kill = '            Stop-Process -Id $PID -Force'
    $broken = New-SimulatedInstaller '중단업데이트' $anchor ($anchor + "`n" + $kill)
    $source = [IO.File]::ReadAllText($broken)
    $fakeDownload = @'
function Invoke-WebRequest {
    param($Uri, [switch]$UseBasicParsing, $OutFile)
    [IO.File]::Copy($env:STAFF_KIT_TEST_ARCHIVE, $OutFile)
}
'@
    [IO.File]::WriteAllText($broken, $source.Replace('function Receive-Kit', $fakeDownload + "`nfunction Receive-Kit"), (New-Object Text.UTF8Encoding($true)))
    $env:STAFF_KIT_TEST_ARCHIVE = $zip
    $beforeCrashRecord = Read-TestFile $record
    try {
        Invoke-InterruptedInstall $broken @('-Action', 'update')
    } finally { Remove-Item Env:STAFF_KIT_TEST_ARCHIVE }
    $recovery = Join-Path $testHome '.staff-ai-kit/recovery.ps1'
    Assert-True (!(Test-Path -LiteralPath $kit) -and (Test-Path -LiteralPath $recovery)) '키트 교체 중단 시 복구 스크립트가 없습니다.'
    $recovered = Invoke-StaffKit 0 @('-Action', 'status') $recovery
    Assert-True ($recovered -match '중단된 작업을 되돌렸습니다' -and (Read-TestFile $record) -eq $beforeCrashRecord -and
        (Read-TestFile $reference) -eq $referenceBeforeDownload -and (Read-TestFile $versionFile) -eq '0.2.0' -and
        !(Test-Path -LiteralPath $recovery)) '키트 교체 중단 뒤 스킬, 키트 또는 설치 기록을 되살리지 못했습니다.'
    & $installedScript -Action update -HomeDir $testHome -KitRoot $kit
    Assert-True ($LASTEXITCODE -eq 0) '새 키트로 교체하지 못했습니다.'
    Assert-True ((Read-TestFile $reference) -eq '압축에서 받은 참고 파일') '압축의 새 파일을 앱 스킬 폴더에 적용하지 않았습니다.'
    Assert-True ((Read-TestFile $skill) -eq '직원이 바꾼 스킬') '키트 교체 중 직원이 고친 스킬을 덮었습니다.'

    $null = Invoke-StaffKit 0 @('-Action', 'restore')
    Assert-True ((Read-TestFile $reference) -eq $referenceBeforeDownload -and (Read-TestFile $versionFile) -eq '0.2.0') '다운로드 업데이트의 스킬 또는 키트 버전을 되돌리지 못했습니다.'
    Assert-True (!(Test-Path -LiteralPath (Join-Path $kit '새파일.txt'))) '키트에 새로 생긴 파일이 복원 뒤 남았습니다.'
    Assert-True ((Read-TestFile (Join-Path $kit 'modules/sample-addon/skills/staff-sample-addon/참고.md')) -eq $referenceBeforeDownload) '키트 사본의 파일을 되돌리지 못했습니다.'

    $workSource = Join-Path $kit 'modules/sample-addon/templates/기본표.md'
    $beforeRaceHash = (Get-FileHash -LiteralPath $workFile).Hash
    $beforeRaceSource = Read-TestFile $workSource
    Write-TestFile $workSource '동시 저장 중 배포한 기본표'
    Write-TestFile (Join-Path $sources '참고.md') '동시 저장과 무관한 참고 파일'
    $anchor = '        if ($Guard -and (Get-Hash $Target) -ne $Before) { return $false }'
    $race = @'
        if ($Guard -and [IO.Path]::GetFileName($Target) -eq '기본표.md') {
            [IO.File]::WriteAllText($Target, '보관 직후 직원이 저장한 기본표', $Utf8)
        }
'@
    $raceInstaller = New-SimulatedInstaller '동시저장' $anchor ($race + "`n" + $anchor)
    $raced = Invoke-StaffKit 0 @('-Action', 'update', '-NoDownload') $raceInstaller
    $recordAfterRace = (Read-TestFile $record | ConvertFrom-Json).modules.'sample-addon'.files | Where-Object { $_.path -eq $workFile }
    Assert-True ($raced -match '파일이 바뀌어 건너뜁니다' -and (Read-TestFile $workFile) -eq '보관 직후 직원이 저장한 기본표' -and
        (Read-TestFile $reference) -eq '동시 저장과 무관한 참고 파일' -and $recordAfterRace.sha256 -eq $beforeRaceHash) '동시 저장한 파일을 덮었거나 다른 파일까지 건너뛰었습니다.'
    $raceBackup = Get-ChildItem -LiteralPath $backupRoot -Directory | Sort-Object Name -Descending | Select-Object -First 1
    $raceIndex = Read-TestFile (Join-Path $raceBackup.FullName '목록.json') | ConvertFrom-Json
    Assert-True (!($workFile -in $raceIndex.path)) '건너뛴 파일을 복구 목록에 넣었습니다.'
    Write-TestFile $workSource $beforeRaceSource
    Write-TestFile $workFile $beforeRaceSource

    $null = Invoke-StaffKit 1 @('-Action', 'remove', '-Modules', 'sample-base')
    $removePlan = Invoke-StaffKit 0 @('-Action', 'remove', '-Modules', 'sample-addon', '-DryRun')
    Assert-True ($removePlan -match '고친 파일 보존' -and (Test-Path -LiteralPath $newSkill)) '제거 미리 보기에서 파일을 지웠거나 보존 파일을 보여 주지 않았습니다.'
    $null = Invoke-StaffKit 0 @('-Action', 'remove', '-Modules', 'sample-addon')
    foreach ($path in @($reference, $newSkill, $workFile, $workSuggestion)) {
        Assert-True (!(Test-Path -LiteralPath $path)) "고치지 않은 설치 파일을 지우지 않았습니다: $path"
    }
    Assert-True ((Read-TestFile $skill) -eq '직원이 바꾼 스킬') '제거 때 고친 스킬을 지웠습니다.'
    Assert-True ((Read-TestFile $workExisting) -eq '직원이 먼저 만든 양식') '기존 양식을 제거했습니다.'

    $null = Invoke-StaffKit 0 @('-Action', 'remove', '-Modules', 'all') $installedScript
    foreach ($path in @($kit, $record)) {
        Assert-True (!(Test-Path -LiteralPath $path)) "전체 제거 후 키트 파일이 남았습니다: $path"
    }
    foreach ($path in @($skill, $workExisting, $knowledge, $result, $personal, $orgCopy, $backupRoot, (Join-Path $work 'CLAUDE.md'))) {
        Assert-True (Test-Path -LiteralPath $path) "전체 제거 후 보존할 파일이 사라졌습니다: $path"
    }
    $status = Invoke-StaffKit 0 @('-Action', 'status')
    Assert-True ($status -match '설치된 모듈이 없습니다') '제거 뒤 상태를 확인하지 못했습니다.'
    Write-Host '가짜 폴더에서 설치, 동명 스킬, 내 설정, 기록 복구, 강제 종료, 동시 저장, 삭제 파일, 틀 해시, 기관 설정, 되돌리기, 제거 시험을 마쳤습니다.'
} catch {
    Write-Host "시험 실패: $($_.Exception.Message)"
    exit 1
} finally {
    if (Test-Path -LiteralPath $temp) { Remove-Item -LiteralPath $temp -Recurse -Force }
}
exit 0
