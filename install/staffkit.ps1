[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [ValidateSet('list', 'plan', 'install', 'update', 'remove', 'restore', 'status')]
    [string]$Action,
    [string]$Modules,
    [string]$Bundle,
    [string]$WorkDir,
    [string]$OrgDir,
    [string]$KitRoot,
    [string]$HomeDir,
    [string]$Backup,
    [switch]$NoDownload,
    [switch]$DryRun
)

$ErrorActionPreference = 'Stop'
$ZipUrl = 'https://github.com/kbyun/staff-ai-kit/archive/refs/heads/main.zip'
$Utf8 = New-Object System.Text.UTF8Encoding($false)

function Read-Json($Path) {
    # PowerShell 5.1에서도 JSON 배열의 항목을 하나씩 내보냅니다.
    return (Get-Content -LiteralPath $Path -Raw -Encoding UTF8 | ConvertFrom-Json)
}

function Get-FullPath($Path) {
    $full = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
    $root = [IO.Path]::GetPathRoot($full)
    if ($full.Length -eq $root.Length) { return $full }
    return $full.TrimEnd([IO.Path]::DirectorySeparatorChar, [IO.Path]::AltDirectorySeparatorChar)
}

function Test-Inside($Path, $Root) {
    $prefix = $Root.TrimEnd([IO.Path]::DirectorySeparatorChar, [IO.Path]::AltDirectorySeparatorChar)
    $prefix += [IO.Path]::DirectorySeparatorChar
    return $Path.StartsWith($prefix, [StringComparison]::OrdinalIgnoreCase)
}

function Test-SamePath($Left, $Right) {
    return [string]::Equals($Left, $Right, [StringComparison]::OrdinalIgnoreCase)
}

function Test-Overlap($Left, $Right) {
    return (Test-SamePath $Left $Right) -or (Test-Inside $Left $Right) -or (Test-Inside $Right $Left)
}

function Get-ChildPath($Root, $Relative) {
    $parts = $Relative -split '[/\\]'
    $invalid = '[<>:"|?*\x00-\x1f]|[. ]$|^$'
    $reserved = '^(?:CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9]|CONIN\$|CONOUT\$)(?:\..*)?$'
    if (!$Relative -or $parts -match $invalid -or $parts -match $reserved) {
        throw "키트에 사용할 수 없는 상대 경로가 있습니다: $Relative"
    }
    return [IO.Path]::Combine($Root, [string]::Join([IO.Path]::DirectorySeparatorChar, [string[]]$parts))
}

function Assert-NoLink($Path) {
    $current = $Path
    while ($current) {
        $attributes = $null
        try { $attributes = [IO.File]::GetAttributes($current) }
        catch [IO.FileNotFoundException] {}
        catch [IO.DirectoryNotFoundException] {}
        if ($null -ne $attributes -and ($attributes -band [IO.FileAttributes]::ReparsePoint)) {
            throw "연결된 경로 대신 실제 폴더를 선택해 주세요: $current"
        }
        $parent = [IO.Path]::GetDirectoryName($current)
        if ($parent -eq $current) { break }
        $current = $parent
    }
}

function Get-Files($Root, [switch]$OrgOnly) {
    Assert-NoLink $Root
    if (!(Test-Path -LiteralPath $Root -PathType Container)) { return }
    foreach ($item in Get-ChildItem -LiteralPath $Root -Force) {
        if ($item.Name -eq '.DS_Store') { continue }
        if ($OrgOnly -and ($item.Name -eq 'README.md' -or $item.Name.StartsWith('_') -or
            ($item.PSIsContainer -and $item.Name -eq '내설정_예시'))) { continue }
        if ($item.Attributes -band [IO.FileAttributes]::ReparsePoint) {
            throw "연결된 경로를 복사할 수 없습니다: $($item.FullName)"
        }
        if ($item.PSIsContainer) {
            Get-Files $item.FullName -OrgOnly:$OrgOnly
        } else {
            $item.FullName
        }
    }
}

function Get-Hash($Path) {
    Assert-NoLink $Path
    if ([IO.Directory]::Exists($Path)) {
        throw "파일을 둘 자리에 폴더가 있습니다: $Path"
    }
    if (![IO.File]::Exists($Path)) { return $null }
    $stream = [IO.File]::OpenRead($Path)
    $sha = [Security.Cryptography.SHA256]::Create()
    try {
        return [BitConverter]::ToString($sha.ComputeHash($stream)).Replace('-', '').ToLowerInvariant()
    } finally {
        $sha.Dispose()
        $stream.Dispose()
    }
}

function Read-Catalog($Root) {
    $catalog = @{ Modules = @{}; Bundles = @{} }
    $modulesRoot = Join-Path $Root 'modules'
    if (!(Test-Path -LiteralPath $modulesRoot -PathType Container)) {
        throw "키트 모듈 폴더를 찾을 수 없습니다: $modulesRoot"
    }
    foreach ($folder in Get-ChildItem -LiteralPath $modulesRoot -Directory) {
        $path = Join-Path $folder.FullName 'module.json'
        if (!(Test-Path -LiteralPath $path -PathType Leaf)) { continue }
        Assert-NoLink $path
        $module = Read-Json $path
        if ($module.id -cnotmatch '^[a-z0-9-]+$' -or $module.id -cne $folder.Name) {
            throw "모듈 이름과 폴더가 맞지 않습니다: $path"
        }
        $catalog.Modules.Add($module.id, $module)
    }
    $bundlesRoot = Join-Path $Root 'bundles'
    if (Test-Path -LiteralPath $bundlesRoot -PathType Container) {
        foreach ($file in Get-ChildItem -LiteralPath $bundlesRoot -File -Filter '*.json') {
            Assert-NoLink $file.FullName
            $bundleData = Read-Json $file.FullName
            if ($bundleData.id -cnotmatch '^[a-z0-9-]+$' -or $bundleData.id -cne $file.BaseName) {
                throw "묶음 이름과 파일이 맞지 않습니다: $($file.FullName)"
            }
            $catalog.Bundles.Add($bundleData.id, $bundleData)
        }
    }
    return $catalog
}

function Resolve-Module($Id, $Catalog, $Pending, $Resolved) {
    if ($Resolved.Contains($Id)) { return }
    if ($Pending.Contains($Id)) { throw "모듈이 서로 필요로 합니다: $Id" }
    if (!$Catalog.Modules.ContainsKey($Id)) { throw "키트에 모듈이 없습니다: $Id" }
    [void]$Pending.Add($Id)
    foreach ($dependency in $Catalog.Modules[$Id].requires) {
        Resolve-Module $dependency $Catalog $Pending $Resolved
    }
    [void]$Pending.Remove($Id)
    $Resolved.Add($Id)
}

function Get-ModuleIds($Catalog, $Requested, $BundleId) {
    if ($BundleId) {
        if (!$Catalog.Bundles.ContainsKey($BundleId)) { throw "묶음을 찾을 수 없습니다: $BundleId" }
        $Requested = @($Catalog.Bundles[$BundleId].modules) + @($Requested)
    }
    $pending = New-Object 'System.Collections.Generic.HashSet[string]'
    $resolved = New-Object 'System.Collections.Generic.List[string]'
    foreach ($id in $Requested) {
        Resolve-Module $id $Catalog $pending $resolved
    }
    return $resolved.ToArray()
}

function Get-RequestedModules {
    foreach ($id in $Modules -split ',') {
        $trimmed = $id.Trim()
        if ($trimmed) { $trimmed.ToLowerInvariant() }
    }
}

function Test-SkillPath($Path) {
    if (!(Test-Inside $Path $SkillsRoot)) { return $false }
    $relative = $Path.Substring($SkillsRoot.Length + 1)
    return $relative -match '^staff-[a-z0-9-]+[/\\]'
}

function Test-ProtectedWorkPath($Path, $Root, $IncludeKnowledge, [switch]$IgnorePersonal) {
    $folders = @('결과', '.상태', '기관설정')
    if (!$IgnorePersonal -and $Action -in @('update', 'remove')) { $folders += '내설정' }
    if ($IncludeKnowledge) { $folders += '지식' }
    foreach ($folder in $folders) {
        $area = Join-Path $Root $folder
        if ((Test-SamePath $Path $area) -or (Test-Inside $Path $area)) { return $true }
    }
    return $false
}

function Get-RecordedPath($Value) {
    if ($Value -isnot [string] -or ![IO.Path]::IsPathRooted($Value) -or $Value -match '^[A-Za-z]:(?:[^/\\]|$)|^\\(?:[^\\]|$)') {
        throw '설치 기록에는 전체 경로가 필요합니다.'
    }
    return Get-FullPath $Value
}

function Assert-WorkRoot($Root) {
    if ((Test-Overlap $Root $KitRoot) -or (Test-Overlap $Root $StateRoot) -or (Test-Overlap $Root $SkillsRoot)) {
        throw '업무 폴더는 키트 사본과 설치 기록, 스킬 폴더에서 떨어진 곳을 골라 주세요.'
    }
}

function Read-InstalledFile($Path) {
    Assert-NoLink $Path
    $text = Get-Content -LiteralPath $Path -Raw -Encoding UTF8
    if (!$text -or !$text.TrimStart().StartsWith('{')) { throw '설치 기록은 JSON 객체여야 합니다.' }
    $data = ConvertFrom-Json -InputObject $text
    if ($data -isnot [pscustomobject] -or $data.modules -isnot [pscustomobject] -or
        $data.kit_version -isnot [string] -or $data.kit_version -cnotmatch '^\d+\.\d+\.\d+$' -or
        ($data.installed_at -isnot [string] -and $data.installed_at -isnot [datetime]) -or
        $data.org_dir -isnot [string]) {
        throw '설치 기록의 기본 항목이 빠졌거나 형식이 맞지 않습니다.'
    }
    $timestamp = [DateTimeOffset]::MinValue
    if (![DateTimeOffset]::TryParse([string]$data.installed_at, [ref]$timestamp)) {
        throw '설치 기록의 날짜를 읽을 수 없습니다.'
    }
    $workRoot = Get-RecordedPath $data.work_dir
    Assert-WorkRoot $workRoot
    $orgRoot = ''
    if ($data.org_dir) {
        $orgRoot = Get-RecordedPath $data.org_dir
        if ((Test-Overlap $orgRoot $workRoot) -or (Test-Overlap $orgRoot $StateRoot) -or
            (Test-Overlap $orgRoot $KitRoot) -or (Test-Overlap $orgRoot $SkillsRoot)) {
            throw '설치 기록의 기관 설정 원본이 업무 폴더나 키트와 겹칩니다.'
        }
    }
    $installed = [ordered]@{
        kit_version = $data.kit_version
        installed_at = $data.installed_at
        work_dir = $workRoot
        org_dir = $orgRoot
        modules = [ordered]@{}
    }
    $claimed = @{}
    foreach ($property in $data.modules.PSObject.Properties) {
        $id = $property.Name
        $module = $property.Value
        if ($id -cnotmatch '^[a-z0-9-]+$' -or $module -isnot [pscustomobject] -or
            $module.version -isnot [string] -or $module.files -isnot [array] -or
            ($module.PSObject.Properties['templates'] -and $module.templates -isnot [array]) -or
            ($module.PSObject.Properties['pending_version'] -and
                ($module.pending_version -isnot [string] -or $module.pending_version -cnotmatch '^\d+\.\d+\.\d+$')) -or
            ($module.version -cnotmatch '^\d+\.\d+\.\d+$' -and !($module.version -eq '' -and $module.pending_version))) {
            throw "설치 기록의 모듈 정보를 확인해 주세요: $id"
        }
        $record = @{ version = $module.version; pending_version = $module.pending_version }
        foreach ($kind in @('files', 'templates')) {
            $record[$kind] = [ordered]@{}
            foreach ($entry in $module.$kind) {
                if ($entry -isnot [pscustomobject] -or $entry.sha256 -isnot [string] -or
                    $entry.sha256 -cnotmatch '^[a-fA-F0-9]{64}$') {
                    throw "설치 기록의 파일 정보를 확인해 주세요: $id"
                }
                $target = Get-RecordedPath $entry.path
                if (!(Test-SkillPath $target) -and (!(Test-Inside $target $workRoot) -or
                    (Test-ProtectedWorkPath $target $workRoot $false -IgnorePersonal))) {
                    throw "설치 기록의 파일이 설치 위치 밖에 있습니다: $id"
                }
                if ($record[$kind].Contains($target) -or ($kind -eq 'files' -and $claimed.ContainsKey($target))) {
                    throw "설치 기록에 같은 파일이 여러 번 있습니다: $id"
                }
                if ($kind -eq 'files') { $claimed.Add($target, $true) }
                $record[$kind].Add($target, $entry.sha256)
            }
        }
        $installed.modules.Add($id, $record)
    }
    return $installed
}

function Get-BackupFolders {
    Assert-NoLink $BackupRoot
    if (Test-Path -LiteralPath $BackupRoot -PathType Container) {
        Get-ChildItem -LiteralPath $BackupRoot -Directory | Where-Object {
            Test-Path -LiteralPath (Join-Path $_.FullName '목록.json') -PathType Leaf
        } | Sort-Object Name -Descending
    }
}

function Read-Installed($ExpectedHash) {
    $latest = Get-BackupFolders | Select-Object -First 1
    $checkpoint = $null
    if ($latest) {
        $info = Join-Path $latest.FullName '상태정보.json'
        Assert-NoLink $info
        if (Test-Path -LiteralPath $info -PathType Leaf) { $checkpoint = Read-Json $info }
    }
    if (!$ExpectedHash) {
        if (($checkpoint -and $checkpoint.sha256) -or
            ($latest -and !$checkpoint -and (Test-Path -LiteralPath $KitRoot) -and (Test-Path -LiteralPath $SkillsRoot))) {
            throw '설치 기록은 없지만 보관본 또는 스킬에 설치 흔적이 남아 있습니다.'
        }
        return [ordered]@{ kit_version = ''; installed_at = ''; work_dir = ''; org_dir = ''; modules = [ordered]@{} }
    }
    $installed = Read-InstalledFile $StateFile
    if ((Get-Hash $StateFile) -ne $ExpectedHash) { throw '읽는 동안 설치 기록이 바뀌었습니다.' }
    if ($checkpoint -and $checkpoint.sha256 -ne $ExpectedHash) {
        foreach ($id in $checkpoint.modules) {
            if (!$installed.modules.Contains($id)) { throw "설치 기록에서 이전에 설치한 모듈이 빠졌습니다: $id" }
        }
    } elseif ($installed.modules.Count -eq 0 -and $latest -and !$checkpoint) {
        $index = @(Read-Json (Join-Path $latest.FullName '목록.json'))
        $stateEntry = $index | Where-Object { Test-SamePath $_.path $StateFile }
        if ($stateEntry.backup) {
            $prior = Read-InstalledFile (Get-ChildPath $latest.FullName $stateEntry.backup)
            foreach ($module in $prior.modules.Values) {
                foreach ($path in $module.files.Keys) {
                    if ((Test-SkillPath $path) -and (Get-Hash $path) -eq $module.files[$path]) {
                        throw '모듈 목록은 비어 있지만 보관본과 같은 스킬 파일이 남아 있습니다.'
                    }
                }
            }
        }
    }
    return $installed
}

function Convert-InstalledToJson($Installed) {
    $records = [ordered]@{}
    foreach ($id in $Installed.modules.Keys) {
        $module = $Installed.modules[$id]
        $files = @($module.files.Keys | ForEach-Object {
            [ordered]@{ path = $_; sha256 = $module.files[$_] }
        })
        $templates = @($module.templates.Keys | ForEach-Object {
            [ordered]@{ path = $_; sha256 = $module.templates[$_] }
        })
        $records[$id] = [ordered]@{ version = $module.version; files = $files; templates = $templates }
        if ($module.pending_version) { $records[$id].pending_version = $module.pending_version }
    }
    $output = [ordered]@{
        kit_version = $Installed.kit_version
        installed_at = $Installed.installed_at
        work_dir = $Installed.work_dir
        org_dir = $Installed.org_dir
        modules = $records
    }
    return (ConvertTo-Json -InputObject $output -Depth 8) + [Environment]::NewLine
}

function Get-KitVersion($Root) {
    $path = Join-Path $Root 'VERSION'
    Assert-NoLink $path
    $version = (Get-Content -LiteralPath $path -Raw -Encoding UTF8).Trim()
    if ($version -cnotmatch '^[0-9]+\.[0-9]+\.[0-9]+$') {
        throw 'VERSION 파일의 버전을 확인해 주세요. 예: 0.1.0'
    }
    return $version
}

function Show-VersionChanges($Root, $Previous, $Current) {
    if ($Previous -eq $Current) { return }
    Write-Host "업무 도우미 버전 변경: $Previous → $Current"
    $path = Join-Path $Root 'CHANGELOG.md'
    Assert-NoLink $path
    $knownPrevious = $Previous -match '^[0-9]+\.[0-9]+\.[0-9]+$'
    $show = $false
    $found = $false
    foreach ($line in Get-Content -LiteralPath $path -Encoding UTF8) {
        if ($line -match '^## ([0-9]+\.[0-9]+\.[0-9]+)(?:\s|$)') {
            $version = [version]$Matches[1]
            $show = $version -le [version]$Current
            if ($knownPrevious) { $show = $show -and $version -gt [version]$Previous }
            if ($show) { $found = $true }
        }
        if ($show) { Write-Host $line }
    }
    if (!$found) { Write-Host '이 사이의 변경 기록이 없습니다. CHANGELOG.md를 확인해 주세요.' }
}

function Get-ModuleAssets($Ids, $Catalog, $Root, $WorkRoot, $FirstInstall, $Installed) {
    foreach ($id in $Ids) {
        $module = $Catalog.Modules[$id]
        $record = $Installed.modules[$id]
        $moduleRoot = Get-ChildPath $Root "modules/$id"
        foreach ($skill in $module.skills) {
            if ($skill -cnotmatch '^staff-[a-z0-9-]+$') { throw "스킬 이름을 확인해 주세요: $skill" }
            $sourceRoot = Get-ChildPath $moduleRoot "skills/$skill"
            if (!(Test-Path -LiteralPath (Join-Path $sourceRoot 'SKILL.md') -PathType Leaf)) {
                throw "스킬 안내 파일이 없습니다: $skill"
            }
            $skillRoot = Join-Path $SkillsRoot $skill
            Assert-NoLink $skillRoot
            $known = @($record.files.Keys | Where-Object { Test-Inside $_ $skillRoot }).Count -gt 0
            $occupied = (Test-Path -LiteralPath $skillRoot -PathType Leaf) -or
                ((Test-Path -LiteralPath $skillRoot -PathType Container) -and
                    @(Get-ChildItem -LiteralPath $skillRoot -Force | Select-Object -First 1).Count -gt 0)
            if ($occupied -and !$known) {
                $record.partial = $true
                Write-Host "이름이 같은 기존 스킬을 건너뜁니다: $skill"
                Write-Host '새 스킬을 쓰려면 기존 스킬을 다른 이름으로 바꾸어 보관한 뒤 다시 실행해 주세요.'
                continue
            }
            foreach ($source in Get-Files $sourceRoot) {
                $relative = $source.Substring($sourceRoot.Length + 1)
                [pscustomobject]@{
                    Module = $id; Source = $source
                    Target = Get-ChildPath $skillRoot $relative; Overwrite = $true; Personal = $false
                    SkillEntry = $relative -ceq 'SKILL.md'
                }
            }
        }
        foreach ($file in $module.work_files) {
            $target = Get-ChildPath $WorkRoot $file.to
            $personalRoot = Join-Path $WorkRoot '내설정'
            $personal = Test-Inside $target $personalRoot
            if ($file.overwrite -isnot [bool]) { throw "파일의 덮어쓰기 설정을 확인해 주세요: $($file.to)" }
            if ((Test-SamePath $target $personalRoot) -or ($personal -and $file.overwrite)) {
                throw "내설정에는 처음 설치할 때만 놓는 파일을 지정해 주세요: $($file.to)"
            }
            if ($personal -and $id -notin $FirstInstall) { continue }
            if (Test-ProtectedWorkPath $target $WorkRoot $false) {
                throw "모듈이 직원용 폴더나 기관 설정에 파일을 둘 수 없습니다: $($file.to)"
            }
            [pscustomobject]@{
                Module = $id; Source = Get-ChildPath $moduleRoot $file.from
                Target = $target; Overwrite = $file.overwrite; Personal = $personal; SkillEntry = $false
            }
        }
    }
}

function Add-Change($Changes, $Target, $Before, $Source, $After, $Module = $null) {
    $change = [pscustomobject]@{
        Target = $Target; Before = $Before; Source = $Source; After = $After
        Module = $Module; Template = $null
    }
    $Changes.Add($change)
}

function Get-NewVersionPath($Target, $ModuleFiles, $Reserved, $Owners) {
    $folder = [IO.Path]::GetDirectoryName($Target)
    $stem = [IO.Path]::GetFileNameWithoutExtension($Target)
    $extension = [IO.Path]::GetExtension($Target)
    for ($index = 1; ; $index++) {
        $suffix = '.새버전'
        if ($index -gt 1) { $suffix += "-$index" }
        $candidate = Join-Path $folder "$stem$suffix$extension"
        if ($Reserved.ContainsKey($candidate)) { continue }
        if ($Owners.ContainsKey($candidate) -and !$ModuleFiles.Contains($candidate)) { continue }
        if (Test-Path -LiteralPath $candidate -PathType Container) { continue }
        $hash = Get-Hash $candidate
        if (!$hash -or ($ModuleFiles.Contains($candidate) -and $ModuleFiles[$candidate] -eq $hash)) {
            return $candidate
        }
    }
}

function Add-ModuleChanges($Changes, $Assets, $Installed, $Ids) {
    $owners = @{}
    foreach ($id in $Installed.modules.Keys) {
        foreach ($path in $Installed.modules[$id].files.Keys) { $owners.Add($path, $id) }
    }
    $reserved = @{}
    foreach ($asset in $Assets) {
        $path = $asset.Target
        if ($reserved.ContainsKey($path) -or ($owners.ContainsKey($path) -and $owners[$path] -ne $asset.Module)) {
            throw "둘 이상의 모듈이 같은 파일을 설치합니다: $path"
        }
        $reserved.Add($path, $asset.Module)
    }

    foreach ($id in $Ids) {
        $record = $Installed.modules[$id]
        $personalRoot = Join-Path $WorkDir '내설정'
        foreach ($path in @($record.templates.Keys)) {
            if (!$reserved.ContainsKey($path) -and !(Test-Inside $path $personalRoot)) {
                $record.templates.Remove($path)
            }
        }
        foreach ($path in @($record.files.Keys)) {
            if (Test-Inside $path $personalRoot) { continue }
            $basePath = $path -replace '\.새버전(?:-[0-9]+)?(?=(?:\.[^./\\]+)?$)', ''
            if ($reserved[$path] -eq $id -or $reserved[$basePath] -eq $id) { continue }
            $current = Get-Hash $path
            if (!$current) {
                $record.files.Remove($path)
            } elseif ($current -eq $record.files[$path]) {
                Add-Change $Changes $path $current $null $null $record
                Write-Host "배포본에서 빠진 파일 정리: $path"
            } else {
                if ((Test-SkillPath $path) -and [IO.Path]::GetFileName($path) -ceq 'SKILL.md') {
                    $record.partial = $true
                }
                Write-Host "배포본에서 빠졌지만 직원이 고친 파일 보존: $path"
            }
        }
    }

    foreach ($asset in $Assets) {
        $hash = Get-Hash $asset.Source
        if (!$hash) { throw "복사할 키트 파일이 없습니다: $($asset.Source)" }
        $path = $asset.Target
        if ($asset.Personal) {
            Assert-NoLink $path
            if (Test-Path -LiteralPath $path) {
                Write-Host "직원의 내 설정 보존: $path"
            } else {
                Add-Change $Changes $path $null $asset.Source $hash
                Write-Host "처음 쓰는 내 설정 복사: $path"
            }
            continue
        }
        $before = Get-Hash $path
        $record = $Installed.modules[$asset.Module]
        $files = $record.files
        $templates = $record.templates

        $previousTemplate = $templates[$path]
        # 이전 설치 기록에는 틀 해시가 없을 수 있어 복사 기록을 참고합니다.
        if (!$previousTemplate -and $files.Contains($path)) { $previousTemplate = $files[$path] }
        if (!$asset.Overwrite -and $previousTemplate -eq $hash) {
            $templates[$path] = $hash
            Write-Host "틀이 같아 기존 파일을 유지합니다: $path"
            continue
        }
        if ($before -eq $hash) {
            if ($asset.Overwrite -or $files.Contains($path)) { $files[$path] = $hash }
            $templates[$path] = $hash
            Write-Host "이미 같은 파일: $path"
            continue
        }
        if ($Action -eq 'update' -and !$before -and $files.Contains($path)) {
            if ($asset.SkillEntry) { $record.partial = $true }
            Write-Host "없어진 파일은 다시 만들지 않습니다: $path"
            continue
        }
        $edited = $files.Contains($path) -and $files[$path] -ne $before
        $untrackedSkill = (Test-SkillPath $path) -and !$files.Contains($path)
        if ($before -and ($edited -or !$asset.Overwrite -or $untrackedSkill)) {
            Write-Host "기존 파일 보존: $path"
            if ($asset.SkillEntry) { $record.partial = $true }
            if ($previousTemplate -eq $hash) { continue }
            $side = Get-NewVersionPath $path $files $reserved $owners
            Write-Host "새 버전 파일: $side"
            $path = $side
            $before = Get-Hash $path
            $reserved.Add($path, $asset.Module)
        }
        if ($before -ne $hash) {
            Add-Change $Changes $path $before $asset.Source $hash $record
            $Changes[$Changes.Count - 1].Template = $asset.Target
            Write-Host "복사: $path"
            if ($before) { Write-Host "복사 전 보관: $path" }
        } else {
            $files[$path] = $hash
            $templates[$asset.Target] = $hash
        }
    }
}

function Read-OrgSource($Root, $Copy) {
    if (!$Root) { return $null }
    try {
        if (!(Test-Path -LiteralPath $Root -PathType Container)) { throw '폴더 없음' }
        $hashes = Get-OrgCopy $Root -OrgOnly
        if (!$hashes.ContainsKey('기관.json')) { throw '기관.json 없음' }
        $settings = Read-Json (Join-Path $Root '기관.json')
        if ($settings -isnot [pscustomobject]) { throw '기관.json 형식 오류' }
        return @{ Files = $hashes; Settings = $settings }
    } catch {
        if (Test-Path -LiteralPath (Join-Path $Copy '기관.json') -PathType Leaf) {
            Write-Host '기관 설정 원본을 읽을 수 없습니다. 마지막 사본을 사용합니다.'
        } else {
            Write-Host '기관 설정 원본을 읽을 수 없습니다. 사용할 사본이 없습니다.'
        }
        return $null
    }
}

function Get-OrgCopy($Root, [switch]$OrgOnly) {
    $hashes = @{}
    foreach ($path in Get-Files $Root -OrgOnly:$OrgOnly) {
        $relative = $path.Substring($Root.Length + 1)
        $hashes.Add($relative, (Get-Hash $path))
    }
    return $hashes
}

function Add-OrgChanges($Changes, $Source, $Original, $Copy) {
    $existing = Get-OrgCopy $Copy
    foreach ($relative in ($Source.Files.Keys | Sort-Object)) {
        $target = Get-ChildPath $Copy $relative
        if ($existing[$relative] -ne $Source.Files[$relative]) {
            $sourcePath = Get-ChildPath $Original $relative
            Add-Change $Changes $target $existing[$relative] $sourcePath $Source.Files[$relative]
            Write-Host "기관 설정 복사: $target"
        }
    }
    foreach ($relative in ($existing.Keys | Sort-Object)) {
        if (!$Source.Files.ContainsKey($relative)) {
            $target = Get-ChildPath $Copy $relative
            Add-Change $Changes $target $existing[$relative] $null $null
            Write-Host "기관 설정 보관 후 정리: $target"
        }
    }
}

function Get-OrgStatus($Original, $Copy) {
    if (!$Original) {
        Write-Host '기관 설정 원본을 등록하지 않았습니다.'
        return
    }
    $source = Read-OrgSource $Original $Copy
    if (!$source) { return }
    $existing = Get-OrgCopy $Copy
    $differences = @($source.Files.Keys | Where-Object { $source.Files[$_] -ne $existing[$_] })
    if ($differences.Count -eq 0 -and $existing.Count -eq $source.Files.Count) {
        Write-Host '기관 설정 사본이 최신입니다.'
    } else {
        Write-Host '기관 설정 원본과 사본이 다릅니다. 업데이트하면 맞출 수 있습니다.'
    }
}

function New-SiblingPath($Path, $Purpose) {
    $folder = [IO.Path]::GetDirectoryName($Path)
    return Join-Path $folder ('.staffkit-' + $Purpose + '-' + [Guid]::NewGuid().ToString('N'))
}

function Copy-VerifiedFile($Source, $Target, $ExpectedHash, $Replace, [switch]$Guard, $Before, $Temp) {
    if (!$Temp) { $Temp = New-SiblingPath $Target 'file' }
    [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($Target))
    try {
        $sourceStream = [IO.File]::OpenRead($Source)
        try {
            $output = New-Object IO.FileStream($Temp, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::None)
            try {
                $sourceStream.CopyTo($output)
                $output.Flush($true)
            } finally { $output.Dispose() }
        } finally { $sourceStream.Dispose() }
        if ((Get-Hash $Temp) -ne $ExpectedHash) {
            throw "복사 중 원본이 바뀌었습니다: $Source"
        }
        if ($Guard -and (Get-Hash $Target) -ne $Before) { return $false }
        try {
            if ($Replace) {
                [IO.File]::Replace($Temp, $Target, [NullString]::Value)
            } else {
                [IO.File]::Move($Temp, $Target)
            }
        } catch {
            if ($Guard -and (Get-Hash $Target) -ne $Before) { return $false }
            throw
        }
        if ($Guard) { return $true }
    } finally {
        if ([IO.File]::Exists($Temp)) { [IO.File]::Delete($Temp) }
    }
}

function Write-AtomicText($Path, $Text) {
    Assert-NoLink $Path
    $temp = New-SiblingPath $Path 'record'
    try {
        $stream = New-Object IO.FileStream($temp, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::None)
        try {
            $bytes = $Utf8.GetBytes($Text)
            $stream.Write($bytes, 0, $bytes.Length)
            $stream.Flush($true)
        } finally { $stream.Dispose() }
        if ([IO.File]::Exists($Path)) {
            [IO.File]::Replace($temp, $Path, [NullString]::Value)
        } else {
            [IO.File]::Move($temp, $Path)
        }
    } finally {
        if ([IO.File]::Exists($temp)) { [IO.File]::Delete($temp) }
    }
}

function Save-BackupEntry($Entries, $BackupRoot, $Target, $Source, $Hash) {
    $relative = $null
    if ($Hash) {
        $slot = Join-Path $BackupRoot ([string]($Entries.Count + 1))
        Assert-NoLink $slot
        [void][IO.Directory]::CreateDirectory($slot)
        $copy = Join-Path $slot ([IO.Path]::GetFileName($Target))
        Copy-VerifiedFile $Source $copy $Hash $false
        $relative = $copy.Substring($BackupRoot.Length + 1)
    }
    $Entries.Add([ordered]@{ path = $Target; backup = $relative; sha256 = $Hash })
    if ($relative) { return Get-ChildPath $BackupRoot $relative }
    return $null
}

function Get-KitChanges($OldRoot, $NewRoot) {
    $old = Get-OrgCopy $OldRoot
    $new = Get-OrgCopy $NewRoot
    foreach ($relative in (@($old.Keys) + @($new.Keys) | Sort-Object -Unique)) {
        if ($old[$relative] -ne $new[$relative]) {
            [pscustomobject]@{
                Target = Get-ChildPath $OldRoot $relative
                Relative = $relative; Before = $old[$relative]; After = $new[$relative]
            }
        }
    }
}

function Save-Journal($Journal) {
    Write-AtomicText $JournalFile (ConvertTo-Json -InputObject $Journal -Depth 8)
}

function Test-OperationTarget($Path, $WorkRoot) {
    return (Test-SamePath $Path $StateFile) -or (Test-SkillPath $Path) -or
        (Test-Inside $Path $WorkRoot) -or (Test-Inside $Path $KitRoot)
}

function Assert-KitSibling($Path, $Purpose) {
    if (!(Test-SamePath ([IO.Path]::GetDirectoryName($Path)) ([IO.Path]::GetDirectoryName($KitRoot))) -or
        [IO.Path]::GetFileName($Path) -cnotmatch "^\.staffkit-$Purpose-[0-9a-f]{32}$") {
        throw '중단 기록에서 키트 사본의 위치를 확인할 수 없습니다.'
    }
    Assert-NoLink $Path
}

function Repair-Journal {
    Assert-NoLink $JournalFile
    if (!(Test-Path -LiteralPath $JournalFile)) { return }
    $journal = Read-Json $JournalFile
    if ($journal.format -ne 1 -or $journal.committed -isnot [bool] -or $journal.entries -isnot [array] -or
        $journal.directories -isnot [array] -or $journal.backup -cnotmatch '^[0-9]{8}-[0-9]{6}-[0-9]{3}-[a-f0-9]{8}$' -or
        !(Test-SamePath $journal.kit_root $KitRoot)) {
        throw '중단 기록을 읽을 수 없습니다. 파일을 변경하기 전에 작업 기록과 보관 폴더를 확인해 주세요.'
    }
    $workRoot = Get-RecordedPath $journal.work_dir
    Assert-WorkRoot $workRoot
    $backup = Get-ChildPath $BackupRoot $journal.backup
    Assert-NoLink $backup
    $swap = $journal.swap
    if ($swap) {
        Assert-KitSibling $swap.old 'previous-kit'
        if ($swap.staging) { Assert-KitSibling $swap.staging 'download' }
        if ($swap.had_kit -isnot [bool]) { throw '중단 기록의 키트 사본 정보를 확인해 주세요.' }
        Assert-NoLink $KitRoot
    }

    if (!$journal.committed) {
        Write-Host '중단된 작업을 찾았습니다. 이전 상태로 되돌립니다.'
        if ($swap) {
            $source = $null
            if ($swap.staging) { $source = Join-Path $swap.staging 'staff-ai-kit-main' }
            $oldExists = [IO.Directory]::Exists($swap.old)
            if ([IO.Directory]::Exists($KitRoot) -and ($oldExists -or !$swap.had_kit)) {
                if (!$source -or [IO.Directory]::Exists($source)) { throw '중단된 키트 교체 위치에 다른 폴더가 있습니다.' }
                [IO.Directory]::Move($KitRoot, $source)
            }
            if ($oldExists) { [IO.Directory]::Move($swap.old, $KitRoot) }
        }
        for ($i = $journal.entries.Count - 1; $i -ge 0; $i--) {
            $entry = $journal.entries[$i]
            $target = Get-RecordedPath $entry.path
            if (!(Test-OperationTarget $target $workRoot)) { throw '중단 기록의 파일 위치를 확인해 주세요.' }
            if ($entry.temp) {
                $temp = Get-RecordedPath $entry.temp
                if (!(Test-SamePath ([IO.Path]::GetDirectoryName($temp)) ([IO.Path]::GetDirectoryName($target))) -or
                    [IO.Path]::GetFileName($temp) -cnotmatch '^\.staffkit-file-[0-9a-f]{32}$') {
                    throw '중단 기록의 임시 파일 위치를 확인해 주세요.'
                }
                Assert-NoLink $temp
                if ([IO.File]::Exists($temp)) { [IO.File]::Delete($temp) }
            }
            if ($entry.skipped) { continue }
            $current = Get-Hash $target
            if ($current -eq $entry.sha256) { continue }
            if ($current -ne $entry.after) {
                Write-Host "중단 뒤 바뀐 파일은 그대로 둡니다: $target"
                continue
            }
            if ($entry.backup) {
                $source = Get-ChildPath $backup $entry.backup
                if ((Get-Hash $source) -ne $entry.sha256) { throw '중단 작업을 되돌릴 보관본이 바뀌었습니다.' }
                if (!(Copy-VerifiedFile $source $target $entry.sha256 ([bool]$current) -Guard -Before $current)) {
                    Write-Host "복구 중 바뀐 파일은 그대로 둡니다: $target"
                }
            } elseif (!$entry.sha256 -and (Get-Hash $target) -eq $current) {
                [IO.File]::Delete($target)
            }
        }
        foreach ($folder in ($journal.directories | Sort-Object Length -Descending)) {
            $path = Get-RecordedPath $folder
            if (!(Test-Overlap $path $workRoot) -and !(Test-Overlap $path $SkillsRoot) -and
                !(Test-Inside $path $KitRoot)) { throw '중단 기록의 폴더 위치를 확인해 주세요.' }
            if (Test-Path -LiteralPath $path -PathType Container) {
                Assert-NoLink $path
                if (![IO.Directory]::EnumerateFileSystemEntries($path).GetEnumerator().MoveNext()) {
                    [IO.Directory]::Delete($path)
                }
            }
        }
        # 실패한 작업의 백업은 남기되 완료한 보관본으로 표시하지 않습니다.
        foreach ($name in @('목록.json', '설치기록.json', '상태정보.json', '다음기록.json')) {
            $path = Join-Path $backup $name
            if ([IO.File]::Exists($path)) { [IO.File]::Delete($path) }
        }
        Write-Host '중단된 작업을 되돌렸습니다.'
    }
    if ($swap) {
        foreach ($folder in @($swap.old, $swap.staging)) {
            if ($folder -and [IO.Directory]::Exists($folder)) { Remove-Item -LiteralPath $folder -Recurse -Force }
        }
    }
    [IO.File]::Delete($JournalFile)
    if ($swap) { [IO.File]::Delete($RecoveryScript) }
}

function Invoke-OneChange($Change, $Journal, $Entries, $BackupFolder) {
    if ((Get-Hash $Change.Target) -ne $Change.Before) { return $false }
    try {
        $null = Save-BackupEntry $Entries $BackupFolder $Change.Target $Change.Target $Change.Before
    } catch {
        if ((Get-Hash $Change.Target) -ne $Change.Before) { return $false }
        throw
    }
    $entry = $Entries[$Entries.Count - 1]
    $intent = [ordered]@{
        path = $entry.path; backup = $entry.backup; sha256 = $entry.sha256
        after = $Change.After; temp = $null; skipped = $false
    }
    if ($Change.Source) { $intent.temp = New-SiblingPath $Change.Target 'file' }
    $Journal.entries.Add($intent)
    Save-Journal $Journal
    $applied = $false
    if ($Change.Source) {
        $applied = Copy-VerifiedFile $Change.Source $Change.Target $Change.After ([bool]$Change.Before) `
            -Guard -Before $Change.Before -Temp $intent.temp
    } elseif ((Get-Hash $Change.Target) -eq $Change.Before) {
        [IO.File]::Delete($Change.Target)
        $applied = $true
    }
    if (!$applied) {
        $intent.skipped = $true
        Save-Journal $Journal
        # 사본 번호는 재사용하지 않아 다음 파일과 경로가 겹치지 않습니다.
        $entry.skipped = $true
    }
    return $applied
}

function Invoke-FileChanges($Changes, $Directories, $Installed = $null, $Ids = @(),
    $Catalog = $null, $Swap = $null, $KitChanges = @()) {
    $entries = New-Object 'System.Collections.Generic.List[object]'
    $backupName = (Get-Date -Format 'yyyyMMdd-HHmmss-fff') + '-' + [Guid]::NewGuid().ToString('N').Substring(0, 8)
    $backup = Join-Path $BackupRoot $backupName
    $missing = @{}
    foreach ($directory in @($Directories) + @($Changes | ForEach-Object { [IO.Path]::GetDirectoryName($_.Target) })) {
        Assert-NoLink $directory
        while ($directory -and ![IO.Directory]::Exists($directory)) {
            if ([IO.File]::Exists($directory)) { throw "폴더를 둘 자리에 파일이 있습니다: $directory" }
            $missing[$directory] = $true
            $directory = [IO.Path]::GetDirectoryName($directory)
        }
    }
    $journal = [ordered]@{
        format = 1; committed = $false; backup = $backupName; work_dir = $WorkDir; kit_root = $KitRoot
        swap = $Swap; directories = @($missing.Keys); entries = (New-Object 'System.Collections.Generic.List[object]')
    }
    Assert-NoLink $StateRoot
    [void][IO.Directory]::CreateDirectory($StateRoot)
    if ($Swap) {
        $scriptHash = Get-Hash $PSCommandPath
        Copy-VerifiedFile $PSCommandPath $RecoveryScript $scriptHash ([bool](Get-Hash $RecoveryScript))
    }
    Save-Journal $journal
    try {
        foreach ($directory in $Directories) { [void][IO.Directory]::CreateDirectory($directory) }
        foreach ($change in $Changes) {
            if (!(Invoke-OneChange $change $journal $entries $backup)) {
                if (Test-SamePath $change.Target $StateFile) { throw '작업 중 설치 기록이 바뀌었습니다.' }
                Write-Host "처리 중 파일이 바뀌어 건너뜁니다: $($change.Target)"
                if ($change.Module) { $change.Module.partial = $true }
                continue
            }
            if ($change.Module) {
                if ($change.Source) {
                    $change.Module.files[$change.Target] = $change.After
                    $change.Module.templates[$change.Template] = $change.After
                } else {
                    $change.Module.files.Remove($change.Target)
                }
            }
        }
        if ($Installed) {
            foreach ($id in $Ids) {
                $module = $Installed.modules[$id]
                if ($module.partial) {
                    $module.pending_version = $Catalog.Modules[$id].version
                    Write-Host "모듈 일부 미적용: $id, 대상 버전 $($module.pending_version)"
                } else {
                    $module.version = $Catalog.Modules[$id].version
                    $module.pending_version = $null
                }
            }
            [void][IO.Directory]::CreateDirectory($backup)
            $stateTemp = Join-Path $backup '다음기록.json'
            Write-AtomicText $stateTemp (Convert-InstalledToJson $Installed)
            $stateChange = @{ Target = $StateFile; Before = $StateBefore; Source = $stateTemp; After = (Get-Hash $stateTemp) }
            if (!(Invoke-OneChange $stateChange $journal $entries $backup)) { throw '작업 중 설치 기록이 바뀌었습니다.' }
            [IO.File]::Delete($stateTemp)
        }
        if ($Swap) {
            foreach ($entry in $KitChanges) {
                $source = $null
                if ($entry.Before) { $source = $entry.Target }
                $null = Save-BackupEntry $entries $backup $entry.Target $source $entry.Before
            }
            foreach ($entry in $KitChanges) {
                if ((Get-Hash $entry.Target) -ne $entry.Before) { throw "교체 전 키트 사본이 바뀌었습니다: $($entry.Target)" }
            }
            if ($Swap.had_kit) { [IO.Directory]::Move($KitRoot, $Swap.old) }
            if ($Swap.staging) { [IO.Directory]::Move((Join-Path $Swap.staging 'staff-ai-kit-main'), $KitRoot) }
        }
        $index = @($entries.ToArray() | Where-Object { !$_.skipped })
        if ($index.Count -gt 0) {
            [void][IO.Directory]::CreateDirectory($backup)
            $stateHash = Get-Hash $StateFile
            $moduleIds = @()
            if ($stateHash) {
                Copy-VerifiedFile $StateFile (Join-Path $backup '설치기록.json') $stateHash $false
                $moduleIds = @((Read-InstalledFile (Join-Path $backup '설치기록.json')).modules.Keys)
            }
            $info = @{ sha256 = $stateHash; modules = $moduleIds }
            Write-AtomicText (Join-Path $backup '목록.json') (ConvertTo-Json -InputObject $index -Depth 4)
            Write-AtomicText (Join-Path $backup '상태정보.json') (ConvertTo-Json -InputObject $info -Depth 4)
        }
        $journal.committed = $true
        Save-Journal $journal
    } catch {
        Repair-Journal
        throw
    }
    Repair-Journal
    if (Test-Path -LiteralPath $backup) { Write-Host "보관한 파일: $backup" }
}

function Invoke-Restore($Preview) {
    $folder = Get-SelectedBackup
    $indexPath = Join-Path $folder '목록.json'
    Assert-NoLink $indexPath
    $entries = @(Read-Json $indexPath)
    if ($entries.Count -eq 0) { throw '보관본의 목록이 비어 있습니다.' }
    $changes = New-Object 'System.Collections.Generic.List[object]'
    $seen = @{}
    # 목록 전체와 사본 해시를 확인한 뒤에만 원래 파일을 바꿉니다.
    foreach ($entry in $entries) {
        if (!$entry.path -or ![IO.Path]::IsPathRooted($entry.path)) { throw '보관 목록의 원래 경로를 확인해 주세요.' }
        $target = Get-RecordedPath $entry.path
        if (!(Test-SamePath $target $StateFile) -and !(Test-SkillPath $target) -and
            !(Test-Inside $target $WorkDir) -and !(Test-Inside $target $KitRoot)) {
            throw "복원할 수 없는 경로가 보관 목록에 있습니다: $target"
        }
        if ($seen.ContainsKey($target)) { throw '보관 목록에 같은 경로가 두 번 있습니다.' }
        $seen.Add($target, $true)
        $source = $null
        $hash = $null
        if ($entry.backup) {
            if ($entry.sha256 -cnotmatch '^[a-f0-9A-F]{64}$') { throw '보관 목록의 해시를 확인해 주세요.' }
            $source = Get-ChildPath $folder $entry.backup
            $hash = Get-Hash $source
            if (!$hash -or $hash -ne $entry.sha256) { throw "보관 파일이 없거나 바뀌었습니다: $source" }
            if (Test-SamePath $target $StateFile) { $null = Read-InstalledFile $source }
        } elseif ($entry.sha256) {
            throw '보관 목록에 사본의 위치가 없습니다.'
        }
        $before = Get-Hash $target
        if ($before -ne $hash) {
            Add-Change $changes $target $before $source $hash
            if ($source) { Write-Host "원래 자리로 되돌리기: $target" }
            else { Write-Host "이때 새로 만든 파일 정리: $target" }
        }
    }
    Write-Host "되돌릴 보관 폴더: $([IO.Path]::GetFileName($folder))"
    if ($Preview) { Write-Host '되돌리기 미리 보기를 마쳤습니다.'; return }
    Invoke-FileChanges $changes @()
    Write-Host '되돌리기를 마쳤습니다. Claude 앱을 완전히 종료한 뒤 다시 열어 주세요.'
}

function Get-SelectedBackup {
    if (!$Backup) {
        $latest = Get-BackupFolders | Select-Object -First 1
        if (!$latest) { throw '되돌릴 보관본이 없습니다.' }
        return $latest.FullName
    }
    if ($Backup -match '[/\\]' -or $Backup -in @('.', '..')) { throw '보관 폴더의 이름만 적어 주세요.' }
    return Get-ChildPath $BackupRoot $Backup
}

function Restore-InstalledRecord($Preview) {
    $folder = Get-SelectedBackup
    $source = Join-Path $folder '설치기록.json'
    $infoPath = Join-Path $folder '상태정보.json'
    if (!(Test-Path -LiteralPath $source -PathType Leaf) -and !(Test-Path -LiteralPath $infoPath)) {
        # 새 방식의 보관 기록이 없으면 기존 보관 목록의 설치 기록 사본을 확인합니다.
        $indexPath = Join-Path $folder '목록.json'
        Assert-NoLink $indexPath
        $entry = @(Read-Json $indexPath | Where-Object { Test-SamePath $_.path $StateFile })
        if ($entry.Count -ne 1 -or !$entry[0].backup) { throw '이 보관본에 되살릴 설치 기록이 없습니다.' }
        $source = Get-ChildPath $folder $entry[0].backup
        $expected = $entry[0].sha256
    } else {
        Assert-NoLink $infoPath
        $expected = (Read-Json $infoPath).sha256
    }
    $hash = Get-Hash $source
    if (!$hash -or $hash -ne $expected) { throw '보관한 설치 기록이 없거나 바뀌었습니다.' }
    $record = Read-InstalledFile $source
    $WorkDir = $record.work_dir
    $OrgDir = $record.org_dir
    Write-Host "설치 흔적 대조: $WorkDir"
    Show-Status $record
    Write-Host "설치 기록을 되살릴 보관 폴더: $([IO.Path]::GetFileName($folder))"
    if ($Preview) { Write-Host '설치 기록 복구 미리 보기를 마쳤습니다.'; return }
    $changes = New-Object 'System.Collections.Generic.List[object]'
    Add-Change $changes $StateFile $StateBefore $source $hash
    Invoke-FileChanges $changes @()
    Write-Host '보관본에서 설치 기록을 되살렸습니다.'
}

function Assert-KitCopy($Root) {
    $entry = Get-ChildPath $Root 'install/staffkit.ps1'
    Assert-NoLink $entry
    if ((Test-Path -LiteralPath (Join-Path $Root '.git')) -or
        !(Test-Path -LiteralPath $entry -PathType Leaf) -or
        !(Test-Path -LiteralPath (Join-Path $Root 'modules') -PathType Container)) {
        throw "키트 폴더인지 확인할 수 없습니다: $Root"
    }
}

function Receive-Kit($Staging) {
    [void][IO.Directory]::CreateDirectory($Staging)
    $archive = Join-Path $Staging 'kit.zip'
    $previousProtocol = [Net.ServicePointManager]::SecurityProtocol
    try {
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
        Invoke-WebRequest -Uri $ZipUrl -UseBasicParsing -OutFile $archive
    } catch {
        throw ("새 버전 파일을 내려받지 못했습니다. 인터넷 연결을 확인한 뒤 다시 시도해 주세요. " +
            "계속 안 되면 관리 담당자에게 내려받기 주소를 확인해 달라고 요청해 주세요. " +
            "지금 설치된 도우미와 업무 자료는 그대로 보관되어 있습니다. 원인: $($_.Exception.Message)")
    } finally {
        [Net.ServicePointManager]::SecurityProtocol = $previousProtocol
    }
    Expand-Archive -LiteralPath $archive -DestinationPath $Staging
    $newKit = Join-Path $Staging 'staff-ai-kit-main'
    Assert-KitCopy $newKit
    return $newKit
}

function Invoke-Apply($Installed, $Requested, $Preview) {
    $isUpdate = $Action -eq 'update'
    if ($isUpdate -and $Installed.modules.Count -eq 0) { throw '업데이트할 설치 모듈이 없습니다.' }
    if (!$isUpdate -and $Requested.Count -eq 0 -and !$Bundle) {
        throw '설치할 묶음(-Bundle) 또는 모듈(-Modules)을 골라 주세요.'
    }

    $staging = $null
    try {
        $sourceRoot = $KitRoot
        if ($isUpdate -and !$NoDownload) {
            if ($Preview) {
                Write-Host '실제 업데이트에서 새 키트를 받습니다. 미리 보기는 현재 키트로 확인합니다.'
            } else {
                Assert-NoLink $KitRoot
                if ([IO.Directory]::Exists($KitRoot)) { Assert-KitCopy $KitRoot }
                $staging = New-SiblingPath $KitRoot 'download'
                $sourceRoot = Receive-Kit $staging
            }
        }
        $catalog = Read-Catalog $sourceRoot
        $bundleId = $Bundle
        if ($isUpdate) {
            $Requested = @($Installed.modules.Keys)
            $bundleId = ''
        }
        $ids = @(Get-ModuleIds $catalog $Requested $bundleId)
        if ($isUpdate) {
            foreach ($id in $ids) {
                if (!$Installed.modules.Contains($id)) {
                    throw "새 버전에 설치하지 않은 필수 모듈이 있습니다. 업데이트 안내를 확인해 주세요: $id"
                }
            }
        }

        $changes = New-Object 'System.Collections.Generic.List[object]'
        $directories = @($WorkDir)
        $firstInstall = @($ids | Where-Object { !$Installed.modules.Contains($_) })
        $folders = @('지식', '결과', '.상태')
        if ($firstInstall.Count -gt 0) { $folders += '내설정' }
        foreach ($folder in $folders) { $directories += Join-Path $WorkDir $folder }
        foreach ($directory in $directories) { Write-Host "업무 폴더 확인: $directory" }
        foreach ($id in $ids) {
            if ($id -in $firstInstall) {
                $Installed.modules[$id] = @{ version = ''; files = [ordered]@{}; templates = [ordered]@{} }
            }
            $module = $catalog.Modules[$id]
            Write-Host "모듈: $($module.name) ($id), 버전 $($module.version)"
        }
        $assets = @(Get-ModuleAssets $ids $catalog $sourceRoot $WorkDir $firstInstall $Installed)
        Add-ModuleChanges $changes $assets $Installed $ids
        $orgCopy = Join-Path $WorkDir '기관설정'
        $orgSource = Read-OrgSource $OrgDir $orgCopy
        if ($orgSource) {
            Add-OrgChanges $changes $orgSource $OrgDir $orgCopy
            if ($isUpdate) {
                $previousModules = @()
                $previousSettings = Join-Path $orgCopy '기관.json'
                if (Test-Path -LiteralPath $previousSettings -PathType Leaf) {
                    try {
                        $previousModules = @((Read-Json $previousSettings).modules)
                    } catch {
                        Write-Host '이전 기관 설정의 모듈 목록을 읽을 수 없습니다.'
                    }
                }
                $newModules = @($orgSource.Settings.modules | Where-Object {
                    $_ -and $_ -notin $previousModules -and !$Installed.modules.Contains([string]$_)
                })
                if ($newModules.Count -gt 0) {
                    Write-Host "기관 설정에 새로 추가된 모듈: $($newModules -join ', ')"
                }
            }
        }

        $kitVersion = Get-KitVersion $sourceRoot
        if ($isUpdate) { Show-VersionChanges $sourceRoot $Installed.kit_version $kitVersion }
        if ($Preview) {
            Write-Host '미리 보기를 마쳤습니다.'
            return
        }
        $Installed.kit_version = $kitVersion
        $Installed.installed_at = (Get-Date).ToString('o')
        $Installed.work_dir = $WorkDir
        $Installed.org_dir = [string]$OrgDir
        $kitChanges = @()
        $swap = $null
        if ($staging) {
            $kitChanges = @(Get-KitChanges $KitRoot $sourceRoot)
            $swap = @{
                staging = $staging; old = (New-SiblingPath $KitRoot 'previous-kit')
                had_kit = [IO.Directory]::Exists($KitRoot)
            }
        }
        Invoke-FileChanges $changes $directories $Installed $ids $catalog $swap $kitChanges
        if ($isUpdate) { Write-Host '업데이트를 마쳤습니다.' } else { Write-Host '설치를 마쳤습니다.' }
    } finally {
        if ($staging -and ![IO.File]::Exists($JournalFile) -and [IO.Directory]::Exists($staging)) {
            Remove-Item -LiteralPath $staging -Recurse -Force
        }
    }
}

function Invoke-Remove($Installed, $Requested, $Preview) {
    if ($Requested.Count -eq 0) { throw '제거할 모듈(-Modules)을 골라 주세요.' }
    $all = $Requested.Count -eq 1 -and $Requested[0] -eq 'all'
    if ($all) {
        $Requested = @($Installed.modules.Keys)
    } else {
        foreach ($id in $Requested) {
            if (!$Installed.modules.Contains($id)) { throw "설치하지 않은 모듈입니다: $id" }
        }
        if (Test-Path -LiteralPath (Join-Path $KitRoot 'modules') -PathType Container) {
            $catalog = Read-Catalog $KitRoot
            foreach ($id in $Installed.modules.Keys) {
                if ($id -in $Requested -or !$catalog.Modules.ContainsKey($id)) { continue }
                $needed = @($catalog.Modules[$id].requires | Where-Object { $_ -in $Requested })
                if ($needed.Count -gt 0) {
                    throw "$id 모듈에 필요한 모듈입니다. 함께 제거해 주세요: $($needed -join ', ')"
                }
            }
        }
    }
    $changes = New-Object 'System.Collections.Generic.List[object]'
    foreach ($id in ($Requested | Select-Object -Unique)) {
        $files = $Installed.modules[$id].files
        foreach ($path in $files.Keys) {
            if (!(Test-SkillPath $path) -and ($all -or (Test-ProtectedWorkPath $path $WorkDir $true))) {
                Write-Host "업무 파일 보존: $path"
                continue
            }
            $current = Get-Hash $path
            if (!$current) { continue }
            if ($current -ne $files[$path]) {
                Write-Host "고친 파일 보존: $path"
                continue
            }
            Write-Host "제거: $path"
            Add-Change $changes $path $current $null $null
        }
        $Installed.modules.Remove($id)
    }
    if ($all) {
        Write-Host "키트 사본과 설치 기록 제거: $KitRoot"
        Write-Host "업무 폴더와 보관 파일 보존: $WorkDir"
    }
    if ($Preview) {
        Write-Host '제거 미리 보기를 마쳤습니다.'
        return
    }

    if ($all) {
        $swap = $null
        if ([IO.Directory]::Exists($KitRoot)) {
            Assert-KitCopy $KitRoot
            $swap = @{ old = (New-SiblingPath $KitRoot 'previous-kit'); had_kit = $true; staging = $null }
        }
        if ($StateBefore) { Add-Change $changes $StateFile $StateBefore $null $null }
        Invoke-FileChanges $changes @() -Swap $swap
    } else {
        Invoke-FileChanges $changes @() $Installed
    }
    Write-Host '제거를 마쳤습니다.'
}

function Show-Status($Installed) {
    if ($Installed.modules.Count -eq 0) {
        Write-Host '설치된 모듈이 없습니다.'
    } else {
        Write-Host "키트 버전: $($Installed.kit_version)"
        Write-Host "업무 폴더: $WorkDir"
        foreach ($id in $Installed.modules.Keys) {
            $module = $Installed.modules[$id]
            if ($module.pending_version) {
                $version = $module.version
                if (!$version) { $version = '설치된 버전 없음' }
                Write-Host "설치된 모듈: $id, 기존 버전 $version, 대상 버전 $($module.pending_version) 일부 미적용"
            } else {
                Write-Host "설치된 모듈: $id, 버전 $($module.version)"
            }
            foreach ($path in $module.files.Keys) {
                $hash = Get-Hash $path
                if (!$hash) {
                    Write-Host "없어진 파일: $path"
                } elseif ($hash -ne $module.files[$path]) {
                    Write-Host "고친 파일: $path"
                }
            }
        }
    }
    Get-OrgStatus $OrgDir (Join-Path $WorkDir '기관설정')
}

$mutex = $null
$locked = $false
try {
    if (!$HomeDir) { $HomeDir = $env:USERPROFILE }
    if (!$HomeDir) { $HomeDir = $HOME }
    $HomeDir = Get-FullPath $HomeDir
    $StateRoot = Join-Path $HomeDir '.staff-ai-kit'
    $StateFile = Join-Path $StateRoot 'installed.json'
    $BackupRoot = Join-Path $StateRoot 'backup'
    $JournalFile = Join-Path $StateRoot 'journal.json'
    $RecoveryScript = Join-Path $StateRoot 'recovery.ps1'
    $SkillsRoot = Get-ChildPath $HomeDir '.claude/skills'
    if (!$KitRoot) { $KitRoot = Join-Path $StateRoot 'kit' }
    $KitRoot = Get-FullPath $KitRoot

    if ((Test-SamePath $KitRoot $StateRoot) -or (Test-Inside $StateRoot $KitRoot) -or
        (Test-Overlap $KitRoot $StateFile) -or (Test-Overlap $KitRoot $BackupRoot) -or
        (Test-Overlap $KitRoot $JournalFile) -or (Test-Overlap $KitRoot $RecoveryScript) -or
        (Test-Overlap $KitRoot $SkillsRoot)) {
        throw '키트 사본은 설치 기록과 스킬 폴더에서 떨어진 곳에 두어 주세요.'
    }
    $preview = $DryRun -or $Action -eq 'plan'
    $sha = [Security.Cryptography.SHA256]::Create()
    try {
        $digest = $sha.ComputeHash($Utf8.GetBytes($StateRoot.ToLowerInvariant()))
        $lockName = 'staffkit-' + [BitConverter]::ToString($digest).Replace('-', '')
    } finally {
        $sha.Dispose()
    }
    $mutex = New-Object System.Threading.Mutex($false, $lockName)
    try { $locked = $mutex.WaitOne(0) } catch [Threading.AbandonedMutexException] { $locked = $true }
    if (!$locked) { throw '다른 설치 작업이 진행 중입니다. 끝난 뒤 다시 시도해 주세요.' }

    if (Test-Path -LiteralPath $JournalFile) {
        if ($preview -or $Action -eq 'list') { throw '중단된 작업이 있습니다. 먼저 status로 복구한 뒤 다시 시도해 주세요.' }
        Repair-Journal
    }

    if ($Action -eq 'list') {
        $catalog = Read-Catalog $KitRoot
        Write-Host '모듈 목록'
        foreach ($id in ($catalog.Modules.Keys | Sort-Object)) {
            $module = $catalog.Modules[$id]
            Write-Host "$id | $($module.name) | $($module.summary)"
            if ($module.needs) { Write-Host "  필요 조건: $($module.needs -join ', ')" }
            if ($module.requires) { Write-Host "  함께 설치: $($module.requires -join ', ')" }
        }
        Write-Host '묶음 목록'
        foreach ($id in ($catalog.Bundles.Keys | Sort-Object)) {
            $entry = $catalog.Bundles[$id]
            Write-Host "$id | $($entry.name) | $($entry.summary)"
            Write-Host "  포함 모듈: $($entry.modules -join ', ')"
            $bundleNeeds = foreach ($moduleId in $entry.modules) { $catalog.Modules[$moduleId].needs }
            if ($bundleNeeds) {
                Write-Host "  필요 조건: $(($bundleNeeds | Sort-Object -Unique) -join ', ')"
            }
        }
        exit 0
    }

    try {
        $StateBefore = Get-Hash $StateFile
        $installed = Read-Installed $StateBefore
    } catch {
        Write-Host '설치 기록이 없거나 손상되었습니다. 보관한 설치 기록과 Claude 스킬 폴더 및 업무 폴더의 설치 흔적을 대조해 주세요.'
        if ($Action -ne 'restore') {
            throw "$($_.Exception.Message) restore -DryRun으로 보관본의 설치 기록을 확인한 뒤 restore로 되살릴 수 있습니다."
        }
        Restore-InstalledRecord $preview
        exit 0
    }
    if ($WorkDir) {
        $WorkDir = Get-FullPath $WorkDir
        if ($installed.work_dir -and !(Test-SamePath $WorkDir $installed.work_dir)) {
            throw "이미 등록한 업무 폴더를 선택해 주세요: $($installed.work_dir)"
        }
    } elseif ($installed.work_dir) {
        $WorkDir = $installed.work_dir
    } else {
        $documents = [Environment]::GetFolderPath('MyDocuments')
        if (!$documents) { throw '내 문서 폴더를 찾지 못했습니다. -WorkDir에 업무 폴더를 정해 주세요.' }
        $WorkDir = Get-ChildPath (Get-FullPath $documents) 'AI업무'
    }
    if ($OrgDir) { $OrgDir = Get-FullPath $OrgDir } else { $OrgDir = $installed.org_dir }
    Assert-WorkRoot $WorkDir
    if ($OrgDir -and ((Test-Overlap $OrgDir $WorkDir) -or (Test-Overlap $OrgDir $StateRoot) -or
        (Test-Overlap $OrgDir $KitRoot) -or (Test-Overlap $OrgDir $SkillsRoot))) {
        throw '기관 설정 원본은 업무 폴더와 키트 폴더 밖에 두어 주세요.'
    }

    $requested = @(Get-RequestedModules)
    if ($Action -in @('update', 'restore', 'status') -and ($requested.Count -gt 0 -or $Bundle)) {
        throw '설치 기록에 있는 모듈을 기준으로 확인합니다. 모듈이나 묶음 선택을 빼 주세요.'
    }
    if ($Backup -and $Action -ne 'restore') { throw '-Backup은 되돌리기(-Action restore)에만 쓸 수 있습니다.' }
    if ($Action -eq 'remove' -and $Bundle) { throw '제거할 모듈을 -Modules에 적어 주세요.' }
    switch ($Action) {
        'status' { Show-Status $installed }
        'remove' { Invoke-Remove $installed $requested $preview }
        'restore' { Invoke-Restore $preview }
        default { Invoke-Apply $installed $requested $preview }
    }
} catch {
    Write-Host "작업을 마치지 못했습니다: $($_.Exception.Message)"
    exit 1
} finally {
    if ($locked) { $mutex.ReleaseMutex() }
    if ($mutex) { $mutex.Dispose() }
}
exit 0
