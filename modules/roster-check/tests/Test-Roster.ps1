$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false) } catch { }
$engine = (Get-Process -Id $PID).Path
$tool = Join-Path (Split-Path $PSScriptRoot) 'skills/staff-roster-check/roster.ps1'
$root = Join-Path ([IO.Path]::GetTempPath()) ('staff-roster-' + [Guid]::NewGuid().ToString('N'))
$utf8 = New-Object System.Text.UTF8Encoding($true)
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

function Assert-True($Condition, $Message) { if (!$Condition) { throw $Message } }
function Invoke-Roster($Expected, [string[]]$Arguments) {
    $output = & $engine -NoLogo -NoProfile -NonInteractive -ExecutionPolicy Bypass -File $tool @Arguments 2>&1
    if ($LASTEXITCODE -ne $Expected) { throw "명단 시험 종료 코드가 다릅니다: $LASTEXITCODE`n$($output -join "`n")" }
    return $output -join "`n"
}

function Write-TestWorkbook([string]$File) {
    $archive = [IO.Compression.ZipFile]::Open($File, [IO.Compression.ZipArchiveMode]::Create)
    $content = @{
        'xl/workbook.xml' = @'
<workbook xmlns:r="urn:relationships">
  <sheets>
    <sheet name="공개" r:id="r1"/>
    <sheet name="빠진 시트" r:id="r2"/>
    <sheet name="과거" state="hidden" r:id="r3"/>
    <sheet name="보관" state="veryHidden" r:id="r4"/>
    <sheet name="형식 오류" r:id="r5"/>
    <sheet name="연결 없음" r:id="r6"/>
  </sheets>
</workbook>
'@
        'xl/_rels/workbook.xml.rels' = @'
<Relationships>
  <Relationship Id="r1" Target="worksheets/public.xml"/>
  <Relationship Id="r2" Target="worksheets/missing.xml"/>
  <Relationship Id="r3" Target="worksheets/old.xml"/>
  <Relationship Id="r4" Target="worksheets/old.xml"/>
  <Relationship Id="r5" Target="worksheets/broken.xml"/>
</Relationships>
'@
        'xl/worksheets/public.xml' = '<worksheet><sheetData><row r="1"><c t="inlineStr"><is><t>이름</t></is></c></row><row r="2"><c t="inlineStr"><is><t>홍길동</t></is></c></row></sheetData></worksheet>'
        'xl/worksheets/old.xml' = '<worksheet><sheetData><row r="1"><c t="inlineStr"><is><t>이름</t></is></c></row><row r="2"><c t="inlineStr"><is><t>가상나</t></is></c></row></sheetData></worksheet>'
        'xl/worksheets/broken.xml' = '<worksheet><sheetData>가상의 비밀 메모'
    }
    try {
        foreach ($entry in $content.GetEnumerator()) {
            $writer = New-Object IO.StreamWriter($archive.CreateEntry($entry.Key).Open())
            try { $writer.Write($entry.Value) }
            finally { $writer.Dispose() }
        }
    }
    finally { $archive.Dispose() }
}

function Start-RosterProcess([string[]]$Arguments) {
    $starter = New-Object Diagnostics.ProcessStartInfo
    $starter.FileName = $engine
    $starter.UseShellExecute = $false
    $starter.RedirectStandardOutput = $true
    $starter.RedirectStandardError = $true
    $parts = @('-NoLogo', '-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', $tool) + $Arguments
    $starter.Arguments = ($parts | ForEach-Object { '"' + $_ + '"' }) -join ' '
    return [Diagnostics.Process]::Start($starter)
}

function Invoke-TwoRosterProcesses([string[]]$Arguments) {
    $first = Start-RosterProcess $Arguments
    $second = Start-RosterProcess $Arguments
    try {
        $firstOutput = $first.StandardOutput.ReadToEndAsync()
        $secondOutput = $second.StandardOutput.ReadToEndAsync()
        if (-not $first.WaitForExit(30000) -or -not $second.WaitForExit(30000)) { throw '동시 실행 시험이 시간 안에 끝나지 않았습니다.' }
        return @{ Codes = @($first.ExitCode, $second.ExitCode); Reports = @($firstOutput.Result, $secondOutput.Result) }
    }
    finally {
        foreach ($process in @($first, $second)) {
            if (-not $process.HasExited) { $process.Kill() }
            $process.Dispose()
        }
    }
}

function Test-AliasWorkflow([string]$WorkFolder, [string]$LeftFile, [string]$RightFile, [string[]]$PrivateValues) {
    . $tool
    . (Join-Path (Split-Path $tool) 'roster-alias.ps1')
    $leftTable = Read-People (Read-Blocks $LeftFile)[0] '' '' '' '기준'
    $rightTable = Read-People (Read-Blocks $RightFile)[0] '' '' '' '대상'
    $bundle = New-AliasCopies $WorkFolder $leftTable $rightTable
    $inputs = (Read-TextFile $bundle.Base) + (Read-TextFile $bundle.Target)
    foreach ($value in ($PrivateValues + @('홍길동', '가상다'))) {
        Assert-True (-not $inputs.Contains($value)) '가명 사본에 원래 사람 정보가 남았습니다.'
    }
    Assert-True ($inputs -match '가명-[a-f0-9]{32},' -and $inputs -match '끝자리대조코드') '가명과 대조코드가 만들어지지 않았습니다.'
    $aliasResult = Invoke-Roster 0 @('-Action', 'compare', '-Mode', 'table', '-Aliases', '-Base', $bundle.Base,
        '-Target', $bundle.Target, '-WorkDir', $WorkFolder, '-Out', $bundle.Report)
    Assert-True ($aliasResult -match '대상에서 지워야 할 사람[^\r\n]*1건' -and
        $aliasResult -match '대상에 빠진 사람[^\r\n]*1건' -and
        $aliasResult -match '대상에만 있는 사람[^\r\n]*1건' -and $aliasResult -notmatch '가상다|홍길동') '가명으로 대조한 결과가 다릅니다.'
    $saved = Read-TextFile $bundle.Report
    $restored = Restore-AliasReport $saved $bundle.Names
    Assert-True ($restored -match '\| 홍길동 \| 기준 4행' -and $restored -match '\| 가상다 \| 기준 9행, 대상 9행') '원래 이름과 행을 로컬 화면용으로 복원하지 못했습니다.'
    Assert-True ($saved -notmatch '가상다|홍길동' -and $saved -ceq (Read-TextFile $bundle.Report)) '원래 이름이 결과 파일에 기록되었습니다.'
    $rejected = $false
    $anotherAlias = '가명-' + [guid]::NewGuid().ToString('N')
    try { $null = Restore-AliasReport ($saved + "`n" + $anotherAlias) $bundle.Names }
    catch { $rejected = $true }
    Assert-True $rejected '다른 대조에서 발급한 가명으로 복원을 시도했습니다.'
    Assert-True (@(Get-ChildItem -LiteralPath (Split-Path $bundle.Base) -File).Count -eq 3) '가명 사본 폴더에 대응표 같은 별도 파일이 남았습니다.'
}

try {
    [void][IO.Directory]::CreateDirectory($root)
    $base = Join-Path $root '기준.csv'
    $target = Join-Path $root '조편성.csv'
    $scan = Join-Path $root '자리.txt'
    $out = Join-Path $root '결과/명단대조/대조.md'
    # 실제 참가자 자료를 쓰지 않는 합성 CSV입니다.
    [IO.File]::WriteAllText($base, "이름,조,상태`n홍길동,1조,참가`n가상가,2조,참가`n가상나,2조,취소`n가상다,1조,참가`n", $utf8)
    [IO.File]::WriteAllText($target, "이름,조,상태`n홍길동,3조,참가`n홍길동,3조,참가`n가상나,2조,취소`n가상다,4조,참가`n", $utf8)
    [IO.File]::WriteAllText($scan, "앞자리 홍길동`n뒷자리 가상나`n옆자리 가상다`n", $utf8)
    $baseHash = (Get-FileHash -LiteralPath $base -Algorithm SHA256).Hash
    $targetHash = (Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash
    $info = Invoke-Roster 0 @('-Action', 'info', '-Path', $base)
    Assert-True ($info -match '이름' -and $info -match '홍길동') 'CSV 제목과 내용을 읽지 못했습니다.'
    $report = Invoke-Roster 0 @('-Action', 'compare', '-Base', $base, '-Target', $target,
        '-Mode', 'table', '-Exclude', '상태=취소', '-WorkDir', $root, '-Out', $out)
    Assert-True ($report -match '대상에 빠진 사람[^\r\n]*1건' -and $report -match '가상가') '빠진 합성 참가자를 찾지 못했습니다.'
    Assert-True ($report -match '대상에서 지워야 할 사람[^\r\n]*1건') '취소자가 대상에 남은 경우를 찾지 못했습니다.'
    Assert-True ($report -match '대상 안에서 같은 이름이 두 번 이상[^\r\n]*1건') '대상의 중복을 찾지 못했습니다.'
    Assert-True ($report -match '같은 이름의 열인데 값이 다름' -and $report -match '4조') '조 변경 내용을 표시하지 못했습니다.'
    Assert-True (Test-Path -LiteralPath $out -PathType Leaf) '대조 결과 파일이 없습니다.'
    $outHash = (Get-FileHash -LiteralPath $out -Algorithm SHA256).Hash
    $null = Invoke-Roster 2 @('-Action', 'compare', '-Base', $base, '-Target', $target, '-WorkDir', $root, '-Out', $out)
    Assert-True ((Get-FileHash -LiteralPath $out -Algorithm SHA256).Hash -eq $outHash) '기존 결과 파일을 덮었습니다.'
    $scanReport = Invoke-Roster 0 @('-Action', 'compare', '-Base', $base, '-Target', $scan,
        '-Mode', 'scan', '-Exclude', '상태=취소')
    Assert-True ($scanReport -match '대상에서 한 번도 안 보이는 사람[^\r\n]*1건' -and $scanReport -match '가상가') '자리 파일의 빠진 이름을 찾지 못했습니다.'
    Assert-True ($scanReport -match '대상에서 지워야 할 사람[^\r\n]*1건') '자리 파일에 남은 취소자를 찾지 못했습니다.'
    $found = Invoke-Roster 0 @('-Action', 'find', '-Name', '홍길동', '-Path', "$base|$target")
    Assert-True ($found -match '이름이 나온 곳[^\r\n]*3건') '여러 CSV에서 이름이 있는 곳을 찾지 못했습니다.'
    $null = Invoke-Roster 0 @('-Action', 'backup', '-Path', "$base|$target", '-WorkDir', $root)
    $copies = @(Get-ChildItem -LiteralPath (Join-Path $root '결과/원본사본') -Recurse -File)
    Assert-True ($copies.Count -eq 2) '고치기 전 사본 두 개를 만들지 못했습니다.'
    Assert-True ((Get-FileHash -LiteralPath ($copies | Where-Object { $_.Name -eq '기준.csv' }).FullName -Algorithm SHA256).Hash -eq $baseHash) '기준 사본의 내용이 다릅니다.'
    Assert-True ((Get-FileHash -LiteralPath $base -Algorithm SHA256).Hash -eq $baseHash -and
        (Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash -eq $targetHash) '시험 중 원본을 고쳤습니다.'

    # 알려진 번호와 겹치지 않는 숫자 조합을 시험할 때만 만듭니다.
    $landline = '02' + '0000' + '7381'
    $firstContact = '010' + '0000' + '7401'
    $oldContact = '010' + '0000' + '7402'
    $newContact = '010' + '0000' + '7403'
    $cancelContact = '010' + '0000' + '7404'
    $baseDetails = Join-Path $root '자세한기준.csv'
    $targetDetails = Join-Path $root '자세한대상.csv'
    $privacyText = Join-Path $root ($landline + '.txt')
    $header = '이름,조,상태,연락처,주소,메모'
    [IO.File]::WriteAllLines($baseDetails, @($header,
        "홍길동,1조,참가,$firstContact,,", '',
        "홍길동,2조,참가,$oldContact,,",
        '가상가,1조,참가,,,',
        '가상가,2조,참가,,,',
        "가상나,3조,참가,$landline,가상주소A,가상메모A",
        '',
        "가상다,3조,취소,$cancelContact,,"), $utf8)
    [IO.File]::WriteAllLines($targetDetails, @($header,
        '홍길동,4조,참가,7401,,', '',
        "홍길동,2조,참가,$newContact,,",
        '가상가,1조,참가,,,',
        '가상가,2조,참가,,,',
        "가상나,3조,참가,$newContact,가상주소B,가상메모B",
        '',
        "가상다,3조,취소,$cancelContact,,"), $utf8)
    [IO.File]::WriteAllText($privacyText,
        "홍길동님이 참석합니다. $landline 가상메모A`n홍길동 님은 참석합니다.`n홍길동선생님께서 오십니다.`n홍길동과 함께`n김홍길동님은 다른 사람", $utf8)
    $result = Invoke-Roster 0 @('-Action', 'compare', '-Base', $baseDetails, '-Target', $targetDetails, '-Mode', 'table')
    Assert-True ($result -match '대상에 빠진 사람[^\r\n]*1건' -and $result -match '\| 홍길동 \| 기준 4행 \|') '동명이인 중 빠진 한 명을 찾지 못했습니다.'
    Assert-True ($result -match '대상에만 있는 사람[^\r\n]*1건' -and $result -match '\| 홍길동 \| 대상 4행 \|') '동명이인 중 다른 사람으로 바뀐 행을 찾지 못했습니다.'
    Assert-True ($result -match '확인 필요 \(4건\)' -and $result -match '\| 가상가 \| 기준 5행') '식별 정보 없는 동명이인을 확인 대상으로 남기지 않았습니다.'
    Assert-True ($result -match '대상에서 지워야 할 사람[^\r\n]*1건' -and $result -match '\| 가상다 \| 기준 9행, 대상 9행') '양쪽 모두 취소로 적힌 행을 대상에서 찾아내지 못했습니다.'
    Assert-True ($result -match '\| 홍길동 \| 조 \| 1조 \| 4조 \| 기준 B2, 대상 B2') '연락처 끝자리를 사용해 조 변경을 연결하지 못했습니다.'
    Assert-True ($result -match '기준 E7, 대상 E7 \| 변경' -and $result -match '기준 F7, 대상 F7 \| 변경' -and
        $result -match '기준 D7 \| 대상 D7 \| 변경') '민감한 열의 바뀐 위치를 확인할 수 없습니다.'
    $infoDetails = Invoke-Roster 0 @('-Action', 'info', '-Path', $baseDetails)
    $findDetails = Invoke-Roster 0 @('-Action', 'find', '-Name', '홍길동', '-Path', $privacyText)
    $scanDetails = Invoke-Roster 0 @('-Action', 'compare', '-Base', $baseDetails, '-Target', $privacyText, '-Mode', 'scan')
    Assert-True ($findDetails -match '이름이 나온 곳[^\r\n]*4건' -and $findDetails -match '본문 3번째 문단') '이름과 호칭·조사가 붙은 곳을 읽지 못했습니다.'
    Assert-True ($scanDetails -match '확인 필요 \(같은 이름의 사람을 글자만으로 가를 수 없음\) \(1건\)') '글자 검색에서 동명이인을 확인 대상으로 남기지 않았습니다.'
    $privateValues = @($landline, $firstContact, $oldContact, $newContact, $cancelContact, '가상주소A', '가상주소B', '가상메모A', '가상메모B')
    foreach ($value in $privateValues) {
        Assert-True (-not ($result + $infoDetails + $findDetails + $scanDetails).Contains($value)) '민감한 원래 값이 출력되었습니다.'
    }
    Assert-True ($findDetails -match '\*\*\*-\*\*\*\*-\*\*\*\*\.txt') '이름에 하이픈 없는 유선전화가 든 파일의 번호를 가리지 못했습니다.'

    $workbook = Join-Path $root '시트시험.xlsx'
    Write-TestWorkbook $workbook
    $sheetInfo = Invoke-Roster 0 @('-Action', 'info', '-Path', $workbook)
    Assert-True ($sheetInfo -match '읽지 못한 시트: 빠진 시트, 형식 오류, 연결 없음' -and
        $sheetInfo -match '건너뛴 숨긴 시트: 과거, 보관' -and $sheetInfo -notmatch '가상나|가상의 비밀 메모') '미리보기에서 숨긴 시트와 못 읽은 시트를 가르지 못했습니다.'
    $sheetFind = Invoke-Roster 0 @('-Action', 'find', '-Name', '가상나', '-Path', $workbook)
    Assert-True ($sheetFind -match '이름이 나온 곳[^\r\n]*0건' -and $sheetFind -match '읽지 못한 시트') '이름 찾기에 숨긴 시트가 섞였거나 못 읽은 시트를 알리지 않았습니다.'
    $sheetScan = Invoke-Roster 0 @('-Action', 'compare', '-Base', $base, '-Target', $workbook, '-Mode', 'scan')
    Assert-True ($sheetScan -match '대상에서 지워야 할 사람[^\r\n]*0건' -and $sheetScan -match '읽지 못한 시트' -and
        $sheetScan -match '건너뛴 숨긴 시트') '전체 검색에 과거 시트가 섞였거나 읽지 못한 시트를 놓쳤습니다.'
    $hiddenScan = Invoke-Roster 0 @('-Action', 'compare', '-Base', $base, '-Target', $workbook, '-Mode', 'scan', '-TargetSheet', '과거')
    Assert-True ($hiddenScan -match '지정한 숨긴 시트' -and $hiddenScan -match '대상에서 지워야 할 사람[^\r\n]*1건') '직원이 명시한 숨긴 시트를 정확히 읽지 못했습니다.'
    $unreadSheet = Invoke-Roster 2 @('-Action', 'compare', '-Base', $base, '-Target', $workbook, '-TargetSheet', '빠진 시트')
    Assert-True ($unreadSheet -match '읽지 못한 시트: 빠진 시트, 형식 오류, 연결 없음') '지정한 시트를 읽지 못한 이유를 알리지 않았습니다.'

    $outside = Join-Path $root '결과밖/대조.md'
    $compareArgs = @('-Action', 'compare', '-Base', $base, '-Target', $target, '-WorkDir', $root)
    $outsideResult = Invoke-Roster 2 ($compareArgs + @('-Out', $outside))
    Assert-True (($outsideResult -match '결과 폴더 안') -and -not (Test-Path -LiteralPath $outside)) '업무 폴더의 결과 밖에 저장했습니다.'
    $traversal = Join-Path $root '결과/../밖.md'
    $null = Invoke-Roster 2 ($compareArgs + @('-Out', $traversal))
    Assert-True (-not (Test-Path -LiteralPath (Join-Path $root '밖.md'))) '상위 경로를 올려 쓰는 결과를 막지 못했습니다.'
    $linkTarget = Join-Path $root '연결대상'
    [void][IO.Directory]::CreateDirectory($linkTarget)
    $linkPath = Join-Path $root '결과/연결'
    $linkType = 'SymbolicLink'
    if ($env:OS -eq 'Windows_NT') { $linkType = 'Junction' }
    [void](New-Item -ItemType $linkType -Path $linkPath -Value $linkTarget)
    try {
        $null = Invoke-Roster 2 ($compareArgs + @('-Out', (Join-Path $linkPath '대조.md')))
        Assert-True (-not (Test-Path -LiteralPath (Join-Path $linkTarget '대조.md'))) '연결된 결과 폴더를 통해 다른 폴더에 저장했습니다.'
    }
    finally { [IO.Directory]::Delete($linkPath) }
    $concurrentFile = Join-Path $root '결과/명단대조/동시저장.md'
    $race = Invoke-TwoRosterProcesses ($compareArgs + @('-Out', $concurrentFile))
    Assert-True ((($race.Codes | Sort-Object) -join ',') -eq '0,2' -and
        (Get-Content -Raw -LiteralPath $concurrentFile -Encoding UTF8) -match '명단 대조 결과') '같은 이름으로 동시 저장하는 작업을 막지 못했습니다.'
    $secondSource = Join-Path $root '다른파일'
    [void][IO.Directory]::CreateDirectory($secondSource)
    $sameLeaf = Join-Path $secondSource '기준.csv'
    [IO.File]::Copy($target, $sameLeaf)
    $raceBackups = Invoke-TwoRosterProcesses @('-Action', 'backup', '-Path', "$base|$sameLeaf", '-WorkDir', $root)
    Assert-True (($raceBackups.Codes -join ',') -eq '0,0') '동시 백업 시험 중 실패했습니다.'
    $backupFolders = @(Get-ChildItem -LiteralPath (Join-Path $root '결과/원본사본') -Directory)
    Assert-True ($backupFolders.Count -eq 3) '동시 백업이 앞의 폴더를 사용했습니다.'
    foreach ($folder in $backupFolders) {
        $secondCopy = Join-Path $folder.FullName '기준_2.csv'
        if (-not (Test-Path -LiteralPath $secondCopy)) { continue }
        Assert-True ((Get-FileHash -LiteralPath (Join-Path $folder.FullName '기준.csv')).Hash -eq $baseHash -and
            (Get-FileHash -LiteralPath $secondCopy).Hash -eq $targetHash) '동시 실행 사본의 내용이 원본과 다릅니다.'
    }
    Assert-True (@(Get-ChildItem -LiteralPath (Join-Path $root '결과/원본사본') -Recurse -Filter '기준_2.csv').Count -eq 2) '같은 이름의 원본 두 개를 각각 보관하지 못했습니다.'
    Test-AliasWorkflow $root $baseDetails $targetDetails $privateValues
    Write-Host '명단 도구: 동명이인, 민감한 값 가리기, 취소, 호칭·조사, 시트 상태, 결과 위치·동시 저장, 원본 해시, 가명 왕복 시험 통과.'

} finally {
    if (Test-Path -LiteralPath $root) { Remove-Item -LiteralPath $root -Recurse -Force }
}
