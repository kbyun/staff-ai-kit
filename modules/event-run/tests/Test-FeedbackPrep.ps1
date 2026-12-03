$ErrorActionPreference = 'Stop'
$utf8 = [Text.UTF8Encoding]::new($false, $true)
[Console]::OutputEncoding = $utf8
$engine = (Get-Process -Id $PID).Path
$windows = [IO.Path]::DirectorySeparatorChar -eq [char]92
$tool = Join-Path (Split-Path $PSScriptRoot) 'skills/staff-event-review/feedback-prep.ps1'
$root = Join-Path ([Environment]::GetFolderPath('UserProfile')) ('피드백 시험 ' + [Guid]::NewGuid().ToString('N'))
$session = '2027-01_○○캠프_1차'
$phone = '010' + '-2468' + '-1357'
$email = 'sample' + '@' + 'example.com'
$rrn = '980321' + '-2' + '123456'
$emoji = '👨‍👩‍👧'
$failed = [Collections.Generic.List[string]]::new()

function Assert-True($Condition, [string]$Message) {
    if (-not $Condition) { throw $Message }
}

function Assert-Equal($Actual, $Expected, [string]$Message) {
    if (-not [string]::Equals([string]$Actual, [string]$Expected, [StringComparison]::Ordinal)) {
        throw "$Message (기대: $Expected / 실제: $Actual)"
    }
}

function Assert-Contains([string]$Text, [string]$Value, [string]$Message) {
    Assert-True ($Text.IndexOf($Value, [StringComparison]::Ordinal) -ge 0) $Message
}

function Test-Case([string]$Number, [scriptblock]$Body) {
    $work = Join-Path $root "$Number 업무"
    $inbox = Join-Path $root "$Number 받은 파일"
    [void][IO.Directory]::CreateDirectory($work)
    [void][IO.Directory]::CreateDirectory($inbox)
    $feedback = [IO.Path]::Combine($work, '지식', '행사', $session)
    $feedback = Join-Path $feedback '피드백'
    $originals = Join-Path $feedback '원본'
    try {
        & $Body
        Write-Host "$Number 통과"
    } catch {
        $failed.Add($Number)
        Write-Host "$Number 실패 — $($_.Exception.Message)"
        Write-Host $_.ScriptStackTrace
    }
}

function Get-FileSnapshot([string]$Directory) {
    $items = @([IO.Directory]::GetFileSystemEntries($Directory, '*', [IO.SearchOption]::AllDirectories))
    [Array]::Sort($items, [StringComparer]::Ordinal)
    return ($(foreach ($item in $items) {
        $relative = $item.Substring($Directory.Length)
        if ([IO.Directory]::Exists($item)) { "폴더 $relative" }
        else { "$relative $((Get-FileHash -LiteralPath $item).Hash)" }
    }) -join "`n")
}

function Write-Sample([string]$Path, [string]$Text, [Text.Encoding]$Encoding = $utf8) {
    [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($Path))
    [IO.File]::WriteAllText($Path, $Text, $Encoding)
    return $Path
}

function Get-Copy($File) {
    $path = Join-Path $work $File.copy
    $bytes = [IO.File]::ReadAllBytes($path)
    Assert-True (-not ($bytes.Length -ge 3 -and $bytes[0] -eq 239 -and $bytes[1] -eq 187 -and $bytes[2] -eq 191)) '정리용 사본에 BOM이 있습니다.'
    $body = $utf8.GetString($bytes)
    Assert-True ($body.IndexOf([char]13) -lt 0) '정리용 사본에 CR이 있습니다.'
    return $body
}

function Invoke-Feedback([int]$ExitCode, [string[]]$Options, [string]$RunWork = $work, [string]$RunSession = $session) {
    $lines = & $engine -NoProfile -NonInteractive -ExecutionPolicy Bypass -File $tool -WorkDir $RunWork -Session $RunSession @Options 2>&1
    $exit = $LASTEXITCODE
    $raw = $lines -join "`n"
    Assert-Equal $exit $ExitCode "종료 코드가 다릅니다. $raw"
    Assert-True ($raw.StartsWith('{', [StringComparison]::Ordinal) -and $raw.EndsWith('}', [StringComparison]::Ordinal)) 'stdout에 JSON 밖의 글이 있습니다.'
    $json = ConvertFrom-Json -InputObject $raw
    Assert-Equal $json.ok ($ExitCode -lt 2) 'ok 값이 종료 코드와 다릅니다.'
    return @{ json = $json; raw = $raw }
}

function Assert-NoPrivateOutput($Outcome, [string[]]$Secrets) {
    $public = $Outcome.raw
    $manifest = Join-Path $feedback '자료목록.json'
    if ([IO.File]::Exists($manifest)) { $public += [IO.File]::ReadAllText($manifest, $utf8) }
    foreach ($item in @($Outcome.json.files) + @($Outcome.json.tabs)) {
        if ($item.copy) { $public += Get-Copy $item }
    }
    foreach ($secret in $Secrets) {
        Assert-True ($public.IndexOf($secret, [StringComparison]::Ordinal) -lt 0) "AI용 결과에 가려야 할 시험 값이 있습니다. ($secret)"
    }
}

function Assert-CleanFailure([string]$Code, [string[]]$Options, [string]$RunWork = $work, [string]$RunSession = $session) {
    $before = Get-FileSnapshot $work
    $outcome = Invoke-Feedback 2 $Options $RunWork $RunSession
    Assert-Equal $outcome.json.error $Code '실패 코드가 다릅니다.'
    Assert-Equal (Get-FileSnapshot $work) $before '실패한 뒤 업무 폴더 내용이 바뀌었습니다.'
    return $outcome.json
}

try {
    [void][IO.Directory]::CreateDirectory($root)
    Test-Case F1 {
        if ('System.Text.CodePagesEncodingProvider' -as [type]) {
            [Text.Encoding]::RegisterProvider([Text.CodePagesEncodingProvider]::Instance)
        }
        $encodings = [ordered]@{
            'utf-8' = $utf8; 'utf-8-bom' = [Text.UTF8Encoding]::new($true, $true)
            'utf-16le' = [Text.UnicodeEncoding]::new($false, $true, $true)
            'utf-16be' = [Text.UnicodeEncoding]::new($true, $true, $true)
            'cp949' = [Text.Encoding]::GetEncoding(949)
        }
        $texts = [ordered]@{ csv = "의견,횟수`r`n한글 의견,2`r`n"; txt = "한글 의견`r한 줄 더`r`n" }
        foreach ($extension in $texts.Keys) {
            $baseline = $null
            foreach ($encoding in $encodings.Keys) {
                $inputFolder = Join-Path $inbox $encoding
                $file = Write-Sample (Join-Path $inputFolder "같은 자료.$extension") $texts[$extension] $encodings[$encoding]
                $isolated = Join-Path $work "$extension $encoding"
                [void][IO.Directory]::CreateDirectory($isolated)
                $outcome = Invoke-Feedback 0 @('-Kind', '기타', '-From', $file) $isolated
                $item = $outcome.json.files[0]
                Assert-Equal $item.encoding $encoding '인코딩 표시가 다릅니다.'
                $copyHash = (Get-FileHash -LiteralPath (Join-Path $isolated $item.copy)).Hash
                if ($null -eq $baseline) { $baseline = $copyHash }
                Assert-Equal $copyHash $baseline '인코딩만 다른 파일의 사본이 다릅니다.'
            }
        }
    }

    Test-Case F2 {
        $bad = Join-Path $inbox '깨진 파일.csv'
        [IO.File]::WriteAllBytes($bad, [byte[]]@(239, 187, 191, 195, 40))
        $result = (Invoke-Feedback 1 @('-Kind', '설문', '-From', $bad)).json
        Assert-Equal $result.skipped[0].reason 'encoding_unknown' '인코딩 오류를 건너뛰지 않았습니다.'
        Assert-Equal @(Get-ChildItem -LiteralPath $originals -File -Recurse -Filter '*.csv').Count 0 '깨진 원본이 복사됐습니다.'
    }

    Test-Case F3 {
        $csv = Write-Sample (Join-Path $inbox '01 표.csv') @'
의견,평가,마지막,
"쉼표, ""따옴표""
둘째 줄
셋째 줄",좋음,,
,,,
다음 의견,보통,,끝
'@
        $tsv = Write-Sample (Join-Path $inbox '02 표.tsv') "의견`t평가`n`"탭`t안`"`t좋음`n"
        $result = (Invoke-Feedback 0 @('-Kind', '설문', '-From', "$csv|$tsv")).json
        $copy = Get-Copy $result.files[0]
        Assert-Equal $result.files[0].rows 4 '인용 칸의 줄바꿈이 행으로 세어졌습니다.'
        Assert-Equal $result.files[0].records 2 '본문 기록 수가 다릅니다.'
        Assert-Equal $result.files[0].empty_rows 1 '빈 기록 수가 다릅니다.'
        Assert-Contains $copy "쉼표, `"따옴표`"`n  둘째 줄`n  셋째 줄" '인용 칸 내용 또는 들여쓰기가 다릅니다.'
        Assert-Contains $copy "## 4행`n" '빈 기록 뒤의 행 번호가 다릅니다.'
        Assert-Equal $result.files[0].columns[3].letter 'D' '비어 있는 머리글의 열 번호를 잃었습니다.'
        Assert-Equal $result.files[0].columns[3].filled 1 '머리글 없는 열에서 채운 수를 잃었습니다.'
        Assert-True (-not $copy.Contains('[D] 열 D: 끝')) '머리글 없는 열의 값이 남았습니다.'
        Assert-Contains (Get-Copy $result.files[1]) "탭`t안" 'TSV 인용 칸의 탭이 다릅니다.'
    }

    Test-Case F4 {
        $file = Write-Sample (Join-Path $inbox '머리글.csv') @'
제목 하나,,,
제목 둘,,,
"좋았던
점",의견,,의견
진행,순서,연습,안내
'@
        $single = Write-Sample (Join-Path $inbox '한 열.csv') "의견`n설명이 필요해요.`n"
        $result = (Invoke-Feedback 0 @('-Kind', '설문', '-From', "$file|$single")).json
        $copy = Get-Copy $result.files[0]
        Assert-Equal $result.files[0].header_row 3 '머리글 행이 다릅니다.'
        Assert-Contains $copy '## 1행 (머리글 위)' '머리글 위 기록이 빠졌습니다.'
        Assert-Contains $copy '[A] 좋았던 점:' '머리글 줄바꿈이 공백으로 바뀌지 않았습니다.'
        Assert-Equal $result.files[0].columns[2].letter 'C' '빈 머리글의 열 글자가 없습니다.'
        Assert-Equal $result.files[0].dropped[0].why 'no_header' '머리글 없는 열의 지운 이유가 다릅니다.'
        Assert-True (-not $copy.Contains('연습')) '빈 머리글 열의 값을 내보냈습니다.'
        Assert-Contains $copy '[D] 의견 (2):' '같은 머리글에 번호가 없습니다.'
        Assert-Equal $result.files[1].header_row 1 '한 열 표의 첫 기록을 머리글로 잡지 못했습니다.'
    }

    Test-Case F5 {
        $file = Write-Sample (Join-Path $inbox '개인정보 열.csv') @'
이름,성명,휴대전화 번호,이메일 주소,Email Address,생년월일,카톡 아이디,주소,프로그램 이름,성별,연령대,조,좋았던 점,과정을 체크해주세요
가,나,다,라,마,바,사,아,자,응답,범위,분류,안내,연습 과정
'@
        $result = (Invoke-Feedback 0 @('-Kind', '설문', '-From', $file)).json.files[0]
        Assert-Equal ($result.dropped.letter -join ',') 'A,B,C,D,E,F,G,H,I' '개인정보 열 판정이 다릅니다.'
        Assert-Equal ($result.dropped.why -join ',') 'core,core,core,core,core,core,core,core,keyword:이름' '열을 지운 이유가 다릅니다.'
        Assert-Equal ($result.watch.name -join ',') '성별,연령대,조,과정을 체크해주세요' '인용 주의 열이 다릅니다.'
        Assert-Contains (Get-Copy $result) '[M] 좋았던 점: 안내' '일반 의견 열을 잃었습니다.'
        Assert-Contains (Get-Copy $result) '[N] 과정을 체크해주세요: 연습 과정' '과정 열이 가려졌습니다.'
    }

    Test-Case F6 {
        $file = Write-Sample (Join-Path $inbox '추가 열.csv') "이름,프로그램 이름,조장,의견`n가나다,산책,가나다,안내`n"
        $first = (Invoke-Feedback 0 @('-Kind', '설문', '-From', $file, '-KeepColumns', '프로그램 이름')).json
        Assert-Contains (Get-Copy $first.files[0]) '프로그램 이름: 산책' '기관이 허용한 열이 지워졌습니다.'
        [void](Assert-CleanFailure 'keep_refused' @('-KeepColumns', '이름'))
        $updated = (Invoke-Feedback 0 @('-DropColumns', '조장')).json
        Assert-Equal $updated.files[0].dropped[1].why 'org' '기관 지정 열이 지워지지 않았습니다.'
        $again = (Invoke-Feedback 0 @()).json
        $registry = ConvertFrom-Json ([IO.File]::ReadAllText((Join-Path $originals '_기록.json'), $utf8))
        Assert-Equal ($registry.drop_columns -join '|') '조장' '지울 열 설정을 잃었습니다.'
        Assert-Equal ($registry.keep_columns -join '|') '프로그램 이름' '남길 열 설정을 잃었습니다.'
        Assert-Equal ($again.files[0].dropped.letter -join ',') 'A,C' '이전 실행의 지울 열을 적용하지 않았습니다.'
    }

    Test-Case F7 {
        $csv = Write-Sample (Join-Path $inbox '칸.csv') "의견,추가`n참고: $phone,참고 자료 $email`n참고: $rrn,안내`n"
        $txt = Write-Sample (Join-Path $inbox '줄.txt') "이름: 가상인`n질문 $phone $email $rrn`n이메일:$email`n"
        $result = (Invoke-Feedback 0 @('-Kind', '기타', '-From', "$csv|$txt")).json
        $output = Invoke-Feedback 0 @('-Action', 'list')
        Assert-NoPrivateOutput $output @($phone, $email, $rrn, '가상인', '칸.csv', '줄.txt')
        foreach ($file in $result.files) {
            $copy = Get-Copy $file
            foreach ($token in @('[연락처 지움]', '[메일 지움]', '[주민번호 지움]')) {
                Assert-Contains $copy $token '개인정보 꼴 가리기 표시가 빠졌습니다.'
            }
            foreach ($secret in @($phone, $email, $rrn, '가상인')) {
                Assert-True ($copy.IndexOf($secret, [StringComparison]::Ordinal) -lt 0) '사본에 가려야 할 값이 남았습니다.'
            }
            foreach ($key in @('phone', 'rrn')) { Assert-Equal $file.masked.$key 1 '꼴을 가린 횟수가 다릅니다.' }
            if ($file.type -ceq 'text') {
                Assert-Contains $copy '이름: [지움]' '이름표 줄이 가려지지 않았습니다.'
                Assert-Contains $copy '이메일: [지움]' '공백 없는 이메일 이름표를 잃었습니다.'
                Assert-Equal $file.masked.label 2 '이름표를 가린 횟수가 다릅니다.'
                Assert-Equal $file.masked.email 1 '이름표로 이미 가린 메일을 또 셌습니다.'
            } else { Assert-Equal $file.masked.email 1 '표에서 메일을 가린 횟수가 다릅니다.' }
        }
    }

    Test-Case F8 {
        $essayNames = @('가상인_소감.txt', '나상인_소감.txt', '다상인_소감.txt')
        $paths = @(for ($index = 0; $index -lt $essayNames.Length; $index++) {
            Write-Sample (Join-Path $inbox $essayNames[$index]) "3조 가상인`r`n`r`n$($index + 1)번째 안내 순서를 설명해 주어 좋았습니다.`r`n`r`n— (라상인 드림). —`r`n"
        })
        $first = Invoke-Feedback 0 @('-Kind', '소감문', '-From', ($paths -join '|'))
        Assert-Equal ($first.json.files.name -join ',') '소감문-01,소감문-02,소감문-03' '소감문 자료 이름이 다릅니다.'
        $team = Write-Sample (Join-Path $inbox '진행팀.txt') "좋았음`n"
        $result = Invoke-Feedback 0 @('-Kind', '진행팀', '-From', $team)
        $combined = $first.raw + $result.raw + [IO.File]::ReadAllText((Join-Path $feedback '자료목록.json'), $utf8)
        $staffList = [IO.File]::ReadAllText((Join-Path $feedback '자료목록.md'), $utf8)
        foreach ($name in $essayNames) { Assert-Contains $staffList $name '직원용 목록에 원래 파일 이름이 없습니다.' }
        foreach ($file in $result.json.files) {
            $copy = Get-Copy $file
            $combined += $copy
            if ($file.kind -ceq '소감문') {
                Assert-True ($null -eq $file.source) '소감문의 source는 null이어야 합니다.'
                Assert-Equal $file.masked.signature 2 '소감문 서명 줄 수가 다릅니다.'
                Assert-Equal $file.lines 5 '글의 원래 줄 수가 바뀌었습니다.'
                Assert-True ($copy -cmatch '\A\[이름 줄 지움\]\n\n[1-3]번째 안내 순서를 설명해 주어 좋았습니다\.\n\n\[이름 줄 지움\]\n\z') '서명 줄을 가리면서 줄 배치가 바뀌었습니다.'
            } else { Assert-Equal $copy "좋았음`n" '진행팀의 짧은 줄이 지워졌습니다.' }
        }
        foreach ($name in ($essayNames + @('가상인', '라상인'))) {
            Assert-True ($combined.IndexOf($name, [StringComparison]::Ordinal) -lt 0) '출력, 목록 또는 사본에 소감문 이름이 남았습니다.'
        }
    }

    Test-Case F9 {
        $file = Write-Sample (Join-Path $inbox '같은 파일.txt') '다음에는 순서를 바꿔요.'
        [void](Invoke-Feedback 0 @('-Kind', '기타', '-From', $file))
        $before = Get-FileSnapshot $work
        $second = (Invoke-Feedback 0 @('-Kind', '회의록', '-From', $file)).json
        Assert-Equal (Get-FileSnapshot $work) $before '중복 파일 때문에 이미 저장한 사본이나 목록이 달라졌습니다.'
        Assert-Equal $second.added[0].result 'duplicate' '다른 종류와의 중복을 잡지 못했습니다.'
        Assert-Equal $second.added[0].name '기타' '중복된 기존 자료 이름이 다릅니다.'
        Assert-Equal $second.files.Count 1 '중복 자료의 사본이 추가됐습니다.'
    }

    Test-Case F10 {
        $oldText = "의견,답`n기존,반영`n"
        $old = Write-Sample (Join-Path $inbox '처음/같은 이름.csv') $oldText
        $new = Write-Sample (Join-Path $inbox '다음/같은 이름.csv') "의견,답`n새것,반영`n추가,검토`n"
        $other = Write-Sample (Join-Path $feedback '가 먼저.txt') '함께 받은 다른 자료입니다.'
        [void](Invoke-Feedback 0 @('-Kind', '설문', '-From', $old))
        $conflict = Assert-CleanFailure 'same_name_changed' @('-Kind', '설문', '-From', "$other|$new")
        Assert-Equal $conflict.conflicts[0].old_rows 2 '기존 행 수가 다릅니다.'
        Assert-Equal $conflict.conflicts[0].new_rows 3 '새 행 수가 다릅니다.'
        Assert-True ([IO.File]::Exists($other)) '충돌 소지가 없는 파일도 함께 보존해야 합니다.'
        $replaced = (Invoke-Feedback 0 @('-Kind', '설문', '-From', $new, '-OnSameName', 'replace')).json
        Assert-Equal $replaced.added[0].result 'replaced' '바꾸기 결과가 다릅니다.'
        Assert-Equal $replaced.files[0].name '설문' '바꾸면서 자료 이름이 달라졌습니다.'
        $archive = @(Get-ChildItem -LiteralPath (Join-Path $originals '_이전') -File -Recurse)
        Assert-Equal $archive.Count 1 '교체 전 원본이 한 개 있어야 합니다.'
        Assert-Equal ([IO.File]::ReadAllText($archive[0].FullName, $utf8)) $oldText '이전 원본의 글이 달라졌습니다.'
        $both = (Invoke-Feedback 0 @('-Kind', '설문', '-From', $old, '-OnSameName', 'keep-both')).json
        Assert-Equal $both.added[0].result 'kept_both' '따로 두기 결과가 다릅니다.'
        Assert-Equal $both.added[0].name '설문-2' '따로 둔 자료에 새 이름이 없습니다.'
    }

    Test-Case F11 {
        $one = Write-Sample (Join-Path $inbox '중간.txt') '첫 번째 원본.'
        [void](Invoke-Feedback 0 @('-Kind', '설문', '-From', $one))
        $upper = Write-Sample (Join-Path $inbox 'Z 문서.txt') '두 번째 원본.'
        $lower = Write-Sample (Join-Path $inbox 'a 문서.txt') '세 번째 원본.'
        $result = (Invoke-Feedback 0 @('-Kind', '설문', '-From', "$lower|$upper")).json
        foreach ($leaf in @('설문__중간.txt', '설문-2__Z 문서.txt', '설문-3__a 문서.txt')) {
            Assert-True ([IO.File]::Exists((Join-Path $originals "설문/$leaf"))) '기존 이름 보존 또는 원래 이름의 서수 정렬이 다릅니다.'
        }
        Assert-Equal ($result.files.name -join ',') '설문,설문-2,설문-3' '자료 번호가 다릅니다.'
        [IO.File]::Delete((Join-Path $originals '설문/설문-3__a 문서.txt'))
        $next = Write-Sample (Join-Path $inbox '그 다음.txt') '네 번째 원본.'
        $result = (Invoke-Feedback 0 @('-Kind', '설문', '-From', $next)).json
        Assert-Equal $result.added[0].name '설문-4' '이미 쓴 번호를 다시 썼습니다.'
    }

    Test-Case F12 {
        [void](Write-Sample (Join-Path $inbox '엑셀.xlsx') '읽지 않는 파일')
        [void](Write-Sample (Join-Path $inbox '편집.pdf') '읽지 않는 파일')
        [void](Write-Sample (Join-Path $inbox '빈.txt') '')
        [void](Write-Sample (Join-Path $inbox '따옴표.csv') "의견,답`n`"닫지 않은 인용")
        [void](Write-Sample (Join-Path $inbox '정상.txt') '정상인 자료입니다.')
        [void](Write-Sample (Join-Path $inbox '.임시.txt') '기록하지 않는 자료')
        $big = [IO.File]::Create((Join-Path $inbox '큰.txt'))
        try { $big.SetLength(11MB) } finally { $big.Dispose() }
        $target = Join-Path $root '연결 대상'
        [void](Write-Sample (Join-Path $target '연결 안.txt') '연결을 따라 읽으면 안 됩니다.')
        $link = Join-Path $inbox '연결 폴더'
        $linkType = if ($windows) { 'Junction' } else { 'SymbolicLink' }
        [void](New-Item -ItemType $linkType -Path $link -Value $target)
        try {
            $result = (Invoke-Feedback 1 @('-Kind', '기타', '-From', $inbox)).json
            Assert-Equal ($result.skipped.reason -join ',') 'csv_broken,empty,xlsx_not_supported,link_refused,too_large,unsupported_type' '각각의 건너뜀 사유가 다릅니다.'
            Assert-Equal ($result.files.name -join ',') '기타' '못 읽은 파일이 섞였거나 정상 파일을 놓쳤습니다.'
            Assert-Contains (Get-Copy $result.files[0]) '정상인 자료입니다.' '정상 파일을 놓쳤습니다.'
            Assert-Equal @(Get-ChildItem -LiteralPath (Join-Path $originals '기타') -File).Count 1 '못 읽은 파일이 원본 폴더에 들어갔습니다.'
            $linkedFile = (Invoke-Feedback 1 @('-Kind', '기타', '-From', (Join-Path $link '연결 안.txt'))).json
            Assert-Equal $linkedFile.skipped[0].reason 'link_refused' '연결 폴더 아래 경로를 직접 넘겼을 때 따라갔습니다.'
        } finally {
            if ($windows) { [IO.Directory]::Delete($link) }
            else { [IO.File]::Delete($link) }
        }
    }

    Test-Case F13 {
        $legacy = Write-Sample (Join-Path $feedback '지난 파일.txt') '예전 자리에 받은 파일입니다.'
        $outside = Write-Sample (Join-Path $inbox '바깥 파일.txt') '업무 폴더 밖에서 받은 파일입니다.'
        $before = (Get-FileHash -LiteralPath $outside).Hash
        $first = (Invoke-Feedback 0 @('-Kind', '진행팀')).json
        Assert-Equal $first.added[0].result 'moved' '예전 자리의 파일을 옮기지 않았습니다.'
        Assert-True (-not [IO.File]::Exists($legacy)) '옮긴 뒤 예전 자리에 원래 파일이 남았습니다.'
        $result = (Invoke-Feedback 0 @('-Kind', '진행팀', '-From', $outside)).json
        Assert-Equal $result.added[0].result 'copied' '바깥 파일을 복사하지 않았습니다.'
        Assert-Equal (Get-FileHash -LiteralPath $outside).Hash $before '바깥 원래 파일이 달라졌습니다.'
        Assert-Equal (Get-FileHash -LiteralPath (Join-Path $originals '진행팀/진행팀-2__바깥 파일.txt')).Hash $before '사본의 원본 바이트가 다릅니다.'
    }

    Test-Case F14 {
        $file = Write-Sample (Join-Path $inbox '자료.txt') '시험 파일입니다.'
        [void](Assert-CleanFailure 'workdir_missing' @() (Join-Path $root '없는 업무 폴더'))
        [void](Assert-CleanFailure 'session_name_invalid' @() $work '잘못된 회차')
        [void](Assert-CleanFailure 'session_missing' @('-Action', 'list'))
        [void](Assert-CleanFailure 'from_missing' @('-From', (Join-Path $inbox '없음.txt'), '-Kind', '기타'))
        [void](Assert-CleanFailure 'no_files' @())
        [void](Assert-CleanFailure 'kind_needed' @('-From', $file))
        [void](Assert-CleanFailure 'kind_invalid' @('-From', $file, '-Kind', '그 밖'))
        $lockFile = Join-Path $originals '_작업중.lock'
        [void](Write-Sample $lockFile '다른 실행에서 잡은 파일')
        $before = Get-FileSnapshot $work
        $handle = [IO.File]::Open($lockFile, [IO.FileMode]::Open, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
        try {
            $result = (Invoke-Feedback 2 @('-Kind', '기타', '-From', $file)).json
            Assert-Equal $result.error 'busy' '다른 프로세스가 잡은 잠금을 존중하지 않았습니다.'
        } finally { $handle.Dispose() }
        Assert-Equal (Get-FileSnapshot $work) $before '잠금 충돌 뒤 업무 폴더가 바뀌었습니다.'
        for ($i = 0; $i -le 300; $i++) {
            [void](Write-Sample (Join-Path $inbox ("$i.txt")) '작은 파일')
        }
        [void](Assert-CleanFailure 'too_many_files' @('-Kind', '기타', '-From', $inbox))

        # 결과 교체가 실패해도 예전 자리에서 옮긴 원본을 돌려놓는다.
        [void](Write-Sample (Join-Path $feedback '되돌릴 파일.txt') '제자리 그대로여야 합니다.')
        [void](Write-Sample (Join-Path $feedback '정리용') '결과 폴더 자리를 막은 파일')
        $failedWrite = Assert-CleanFailure 'prep_error' @('-Kind', '기타')
        Assert-Equal $failedWrite.left.Count 0 '되돌린 뒤 남는 파일이 있습니다.'
    }

    Test-Case F15 {
        $file = Write-Sample (Join-Path $inbox '다시 만들기.csv') "질문,응답`n순서,좋음`n"
        $first = (Invoke-Feedback 0 @('-Kind', '설문', '-From', $file)).json
        Assert-True $first.created_session '새 회차를 만들었는지 표시하지 않았습니다.'
        $copy = Join-Path $work $first.files[0].copy
        $hash = (Get-FileHash -LiteralPath $copy).Hash
        $list = Join-Path $feedback '자료목록.json'
        $a = [regex]::Replace([IO.File]::ReadAllText($list, $utf8), '"made_at":"[^"]+"', '"made_at":null')
        $next = (Invoke-Feedback 0 @()).json
        $b = [regex]::Replace([IO.File]::ReadAllText($list, $utf8), '"made_at":"[^"]+"', '"made_at":null')
        Assert-Equal (Get-FileHash -LiteralPath $copy).Hash $hash '반복 실행에서 정리용 사본의 바이트가 달라졌습니다.'
        Assert-Equal $a $b '시각 외에도 자료 목록이 달라졌습니다.'
        Assert-True (-not $next.created_session) '있는 회차를 새로 만들었다고 표시했습니다.'
    }

    Test-Case F16 {
        $rows = @(for ($i = 0; $i -lt 41; $i++) {
            $score = 1 + ($i % 5)
            $answer = if ($i % 2 -eq 0) { '예' } else { '아니요' }
            $choice = if ($i % 2 -eq 0) { 'A, B' } else { 'A, C' }
            "시각$i,$score,$answer,`"$choice`",$($i + 10),의견 $i"
        })
        $csv = "제출시각,점수,선택,복수 선택,걸린 시간,기타 의견`n" + ($rows -join "`n")
        $file = Write-Sample (Join-Path $inbox '칸 요약.csv') $csv
        $columns = (Invoke-Feedback 0 @('-Kind', '설문', '-From', $file)).json.files[0].columns
        Assert-Equal ($columns.type -join '|') 'time|choice|choice|choice|number|text' '열 유형 판정이 다릅니다.'
        Assert-Equal "$($columns[0].first)|$($columns[0].last)" '시각0|시각40' '시각 칸 앞뒤 값이 다릅니다.'
        Assert-Equal ($columns[1].counts.value -join ',') '1,2,3,4,5' '같은 수인 값의 서수 정렬이 다릅니다.'
        Assert-Equal ($columns[1].counts.n -join ',') '9,8,8,8,8' '점수 수가 다릅니다.'
        Assert-Equal ($columns[2].counts.n -join ',') '21,20' '선택 수가 다릅니다.'
        Assert-Equal ($columns[3].counts.value -join '|') 'A, B|A, C' '복수 선택을 한 값으로 보지 않았습니다.'
        Assert-Equal ($columns[3].counts.n -join '|') '21|20' '복수 선택 수가 다릅니다.'
        Assert-Equal "$($columns[4].min)|$($columns[4].max)|$($columns[4].mean)" '10|50|30' '숫자 칸 요약이 다릅니다.'
        Assert-Equal $columns[5].filled 41 '글이 들어 있는 칸 수가 다릅니다.'
    }

    Test-Case F17 {
        $bidi = [char]0x202E
        $file = Write-Sample (Join-Path $inbox '행 번호.csv') "의견,응답`n`"둘째 줄을 보세요.`n## 9행`n$bidi$emoji`",좋음`n"
        $result = (Invoke-Feedback 0 @('-Kind', '설문', '-From', $file)).json
        $copy = Get-Copy $result.files[0]
        Assert-Contains $copy "`n  ## 9행`n  $emoji" '칸 안의 머리글 꼴이나 연결 이모지를 보존하지 못했습니다.'
        Assert-True ($copy.IndexOf($bidi) -lt 0) '방향 제어 문자가 남았습니다.'
        Assert-Equal ([regex]::Matches($copy, '(?m)^## [0-9]+행').Count) 1 '칸 안의 글이 새 행 머리가 됐습니다.'
    }

    Test-Case F18 {
        $file = Write-Sample (Join-Path $inbox '자료.txt') '기존 원본입니다.'
        [void](Invoke-Feedback 0 @('-Kind', '기타', '-From', $file))
        $before = Get-FileSnapshot $work
        $same = (Invoke-Feedback 0 @('-Action', 'list')).json
        Assert-True (-not $same.stale) '원본이 그대로인데 목록이 달라졌다는 표시가 붙었습니다.'
        Assert-Equal (Get-FileSnapshot $work) $before 'list가 파일을 바꿨습니다.'
        [void](Write-Sample (Join-Path $originals '기타/기타-2__손으로 더함.txt') '직접 더한 원본입니다.')
        $before = Get-FileSnapshot $work
        $changed = (Invoke-Feedback 0 @('-Action', 'list')).json
        Assert-True $changed.stale '목록에 빠진 새 원본을 알아채지 못했습니다.'
        Assert-Equal (Get-FileSnapshot $work) $before '목록이 오래됐을 때 list가 파일을 바꿨습니다.'
        [IO.File]::Delete((Join-Path $originals '기타/기타-2__손으로 더함.txt'))
        [void](Write-Sample (Join-Path $originals '기타/기타__자료.txt') '같은 이름에 새 내용')
        Assert-True (Invoke-Feedback 0 @('-Action', 'list')).json.stale '이름이 같은 원본의 변경을 알아채지 못했습니다.'
    }

    Test-Case F19 {
        $manualName = '○○ 운영 매뉴얼'
        $name = "$manualName - 시설 점검.csv"
        $original = "○○ 점검,`n항목,설명`n조명,끄기`n"
        $file = Write-Sample (Join-Path $inbox $name) $original
        $options = @('-Action', 'manual', '-Manual', $manualName, '-From', $file)
        $first = (Invoke-Feedback 0 $options).json
        Assert-Equal $first.tabs[0].tab '시설 점검' '다운로드 파일에서 탭 이름을 찾지 못했습니다.'
        Assert-Contains (Get-Copy $first.tabs[0]) "## 1행 (머리글 위, 구역 제목 후보)`n- [A] ○○ 점검" '매뉴얼 제목 줄의 행·열을 보존하지 못했습니다.'
        Assert-Contains (Get-Copy $first.tabs[0]) "## 3행`n- [A] 항목: 조명" '매뉴얼의 행과 열을 찾을 수 없습니다.'
        [void](Write-Sample $file "○○ 점검,`n항목,설명`n조명,켜기`n")
        $second = (Invoke-Feedback 0 $options).json
        Assert-Contains (Get-Copy $second.tabs[0]) '[B] 설명: 켜기' '새 매뉴얼 사본을 쓰지 않았습니다.'
        $manualRoot = Join-Path ([IO.Path]::Combine($work, '지식', '매뉴얼')) $manualName
        $archives = @(Get-ChildItem -LiteralPath (Join-Path $manualRoot '원본/_이전') -Recurse -File)
        Assert-Equal $archives.Count 1 '이전 탭의 원본 파일이 없습니다.'
        Assert-Equal ([IO.File]::ReadAllText($archives[0].FullName, $utf8)) $original '이전 탭의 원본이 달라졌습니다.'
        $receipt = ConvertFrom-Json ([IO.File]::ReadAllText((Join-Path $manualRoot '읽은때.json'), $utf8))
        Assert-Equal $receipt.tabs[0].tab '시설 점검' '읽은때 기록의 탭 이름이 다릅니다.'
        Assert-Equal $receipt.tabs[0].rows 3 '읽은때 기록의 행 수가 다릅니다.'
        Assert-True ($receipt.tabs[0].copied_at -and $receipt.tabs[0].source_modified) '읽은때 기록에 시각이 빠졌습니다.'
        Assert-Equal $receipt.tabs[0].sha256 (Get-FileHash -LiteralPath $file).Hash.ToLowerInvariant() '읽은때 기록의 원본 해시가 다릅니다.'
    }

    Test-Case F20 {
        $file = Write-Sample (Join-Path $inbox "한글 $emoji.csv") "의견,응답`n$emoji,좋음`n$emoji,보통`n"
        $start = [Diagnostics.ProcessStartInfo]::new()
        $start.FileName = $engine
        $start.Arguments = '-NoProfile -NonInteractive -ExecutionPolicy Bypass -File "' + $tool +
            '" -WorkDir "' + $work + '" -Session "' + $session + '" -Kind 설문 -From "' + $file + '"'
        $start.UseShellExecute = $false
        $start.RedirectStandardOutput = $true
        $start.RedirectStandardError = $true
        $process = [Diagnostics.Process]::Start($start)
        $bytes = [IO.MemoryStream]::new()
        try {
            $process.StandardOutput.BaseStream.CopyTo($bytes)
            $stderr = $process.StandardError.ReadToEnd()
            $process.WaitForExit()
            Assert-Equal $process.ExitCode 0 '출력 확인용 프로세스가 실패했습니다.'
            Assert-Equal $stderr '' '출력 확인용 프로세스에서 오류 메시지가 나왔습니다.'
            $raw = $utf8.GetString($bytes.ToArray())
        } finally {
            $bytes.Dispose()
            $process.Dispose()
        }
        Assert-True ($raw -cmatch '\A\{[^\r\n]*\}\n\z') 'stdout에 UTF-8 JSON 객체 하나만 나와야 합니다.'
        $result = ConvertFrom-Json $raw
        Assert-Contains $result.message '자료를 정리했습니다.' 'UTF-8 stdout의 한글이 깨졌습니다.'
        Assert-Equal $result.files[0].columns[0].counts[0].value $emoji 'UTF-8 stdout의 이모지가 깨졌습니다.'
        Assert-Contains (Get-Copy $result.files[0]) $emoji '사본의 이모지가 깨졌습니다.'
        Assert-NoPrivateOutput @{ raw = $raw; json = $result } @("한글 $emoji.csv")
    }

    Test-Case F21 {
        $file = Write-Sample (Join-Path $inbox '구역이 있는 표.csv') @'
○○ 의견 모음,,,
반영 완료,반영하지 않음,검토 중,
지난 회차 의견,,,
여기부터 아래를 읽으세요,,,
주제,의견,조치,언제
안내,순서를 바꿔 주세요,검토,다음 회차
시설 전달 의견,,,
주제,의견,조치,언제
시설,표시를 더해 주세요,다음에 반영,다음 회차
'@
        $default = (Invoke-Feedback 0 @('-Kind', '진행팀', '-From', $file)).json
        Assert-Equal $default.files[0].header_row 2 '기본 머리글이 첫 다중 칸 기록을 잡지 못했습니다.'
        $anotherSession = '2027-01_○○캠프_2차'
        $nfd = '주제'.Normalize([Text.NormalizationForm]::FormD)
        $exact = (Invoke-Feedback 0 @('-Kind', '진행팀', '-From', $file, '-HeaderHas', " $nfd ") $work $anotherSession).json
        $item = $exact.files[0]
        Assert-Equal $item.header_row 5 '공백과 NFC를 맞춘 -HeaderHas가 5행을 찾지 못했습니다.'
        $registryPath = Join-Path ([IO.Path]::Combine($work, '지식', '행사', $anotherSession, '피드백', '원본')) '_기록.json'
        $registry = ConvertFrom-Json ([IO.File]::ReadAllText($registryPath, $utf8))
        Assert-Equal $registry.files[0].header_has " $nfd " '받은 HeaderHas 값이 기록되지 않았습니다.'
        Assert-True ($null -eq $item.header_has) 'AI용 목록에 머리글 찾을 글이 남았습니다.'
        Assert-Equal ($item.section_rows -join ',') '8' '구역 머리글의 행 번호가 다릅니다.'
        Assert-Equal $item.records 3 '구역 머리글을 본문 의견 수에 넣었거나 칸 하나 기록을 뺐습니다.'
        $copy = Get-Copy $item
        Assert-Contains $copy "## 8행 (구역 머리글)`n- [A] 주제" '구역 머리글 사본 표시가 빠졌습니다.'
        Assert-Contains $copy "## 7행 (칸 하나)`n- [A] 주제: 시설 전달 의견" '칸 하나 구역 제목을 보존하지 않았습니다.'
        $again = (Invoke-Feedback 0 @() $work $anotherSession).json
        Assert-Equal $again.files[0].header_row 5 '기존 원본의 머리글 기준이 다음 실행에서 사라졌습니다.'
        $miss = (Invoke-Feedback 1 @('-Kind', '설문', '-From', $file, '-HeaderHas', '주제는') $work '2027-01_○○캠프_3차').json
        Assert-Equal $miss.skipped[0].reason 'no_header' '일부만 같은 머리글을 받아들였습니다.'
        $manual = (Invoke-Feedback 0 @('-Action', 'manual', '-Manual', '○○ 매뉴얼', '-From', $file, '-HeaderHas', '주제')).json
        Assert-Contains (Get-Copy $manual.tabs[0]) '머리글이 5행' 'manual에서 -HeaderHas를 쓰지 않았습니다.'
    }
    Test-Case F22 {
        $file = Write-Sample (Join-Path $inbox '세로 회의록.csv') @'
담당자,가상인,
항목,값,제출시각
안건,첫 회의,
날짜,2027-01-10,
참석자,나상인,다상인
내용,안내 순서 검토,
안건,둘째 회의,
날짜,2027-01-11,
참석자,나상인,다상인
내용,시설 점검 검토,
, 이름 ,라상인
 NAME ,마상인,
피드백,의견 유지,
모듈,항목 유지,
'@
        $result = Invoke-Feedback 0 @('-Kind', '회의록', '-From', $file, '-HeaderHas', '항목')
        $item = $result.json.files[0]
        Assert-Equal $item.header_row 2 '세로 회의록의 머리글이 다릅니다.'
        Assert-Equal $item.masked.row_label 5 '세로 머리글을 가린 행 수가 다릅니다.'
        $copy = Get-Copy $item
        $md = [IO.File]::ReadAllText((Join-Path $feedback '자료목록.md'), $utf8)
        $json = [IO.File]::ReadAllText((Join-Path $feedback '자료목록.json'), $utf8)
        $combined = $copy + $md + $json + $result.raw
        foreach ($name in @('가상인', '나상인', '다상인', '라상인', '마상인')) {
            Assert-True ($combined.IndexOf($name, [StringComparison]::Ordinal) -lt 0) '사본이나 목록에 세로 머리글의 개인정보가 남았습니다.'
        }
        foreach ($value in @('첫 회의', '둘째 회의', '2027-01-10', '2027-01-11', '안내 순서 검토', '시설 점검 검토', '의견 유지', '항목 유지')) {
            Assert-Contains $copy $value '일반 회의록 값이 지워졌습니다.'
        }
        Assert-Contains $copy "## 1행 (머리글 위)`n- [A] 담당자`n- [B] [지움]" '머리글 위 세로 머리글의 값이 가려지지 않았습니다.'
        Assert-Contains $copy "## 5행`n- [A] 항목: 참석자`n- [B] 값: [지움]`n- [C] 제출시각: [지움]" '세로 머리글 뒤의 여러 칸이 가려지지 않았습니다.'
        Assert-Contains $copy '[C] 제출시각: [지움]' '처음 빈칸 아닌 칸 뒤의 값이 가려지지 않았습니다.'
        Assert-Contains $md '세로 머리글 5행' '자료 목록에 가린 행 수가 없습니다.'
        Assert-Equal (ConvertFrom-Json $json).files[0].masked.row_label 5 '저장한 목록의 가린 행 수가 다릅니다.'
        Assert-Equal $item.columns[2].last '[지움]' '세로 머리글의 값이 열 통계에 남았습니다.'
        $manual = Invoke-Feedback 0 @('-Action', 'manual', '-Manual', '○○ 매뉴얼', '-From', $file, '-HeaderHas', '항목')
        $manualCopy = Get-Copy $manual.json.tabs[0]
        Assert-Equal $manual.json.tabs[0].masked.row_label 5 '매뉴얼에서 가린 세로 머리글 수가 다릅니다.'
        foreach ($name in @('가상인', '나상인', '다상인', '라상인', '마상인')) {
            Assert-True (($manualCopy + $manual.raw).IndexOf($name, [StringComparison]::Ordinal) -lt 0) '매뉴얼의 세로 머리글 값이 남았습니다.'
        }
        Assert-Contains $manualCopy '시설 점검 검토' '매뉴얼의 일반 기록이 지워졌습니다.'
    }

    Test-Case F23 {
        $secrets = @('가상응답값', '가상담당값', '가상참석값', '가상작성값', '가상대표값', '가상신청값',
            '가상보호값', '가상영문갑', '가상영문을', '가상영문병', '가상영문정', '빈열비공개값')
        $header = '응답자,담당자,참석자,작성자,대표자,신청자,보호자,Full_Name,FirstName,user_email,last-name,의견,'
        $row = (($secrets[0..10] + @('공개 의견', $secrets[11])) -join ',')
        $name = '응답자 비공개 파일.csv'
        $file = Write-Sample (Join-Path $inbox $name) "$header`n$row`n$row`n"
        $result = Invoke-Feedback 0 @('-Kind', '설문', '-From', $file)
        Assert-NoPrivateOutput $result ($secrets + $name)
        $item = $result.json.files[0]
        Assert-Equal ($item.dropped.why -join ',') 'core,core,core,core,core,core,core,word:name,word:name,word:email,word:name,no_header' '기본 개인정보 판정이 다릅니다.'
        Assert-Equal ($item.columns[1].PSObject.Properties.Name -join ',') 'letter,filled' '빈 머리글에는 글자와 채운 수만 있어야 합니다.'
        Assert-Equal $item.columns[1].filled 2 '빈 머리글의 채운 수가 다릅니다.'
        Assert-Equal $item.columns[0].counts[0].value '공개 의견' '공개로 남긴 통계가 달라졌습니다.'
        [void](Assert-CleanFailure 'keep_refused' @('-KeepColumns', '보호자'))
        $kept = Invoke-Feedback 0 @('-KeepColumns', '열 M')
        Assert-Contains (Get-Copy $kept.json.files[0]) '[M] 열 M: 빈열비공개값' '기관이 지정한 빈 머리글 열을 남기지 않았습니다.'
        Assert-Equal $kept.json.files[0].columns[1].counts[0].value '빈열비공개값' '남긴 열이 통계와 다릅니다.'
        Assert-NoPrivateOutput $kept ($secrets[0..10] + $name)
    }

    Test-Case F24 {
        $file = Write-Sample (Join-Path $inbox '구역별 정보.csv') @'
개요,머리글전비공개,,
1,담당자,머리글전담당값,
의견,이름,비고,상태
기록,첫구역비공개,검토,진행
의견,점수,이름(구역비공개제목),상태
내용,5,다음구역비공개,진행
내용,5,다음구역비공개,진행
의견,점수,비고,상태
공개 내용,4,다시 공개,완료
'@
        $result = Invoke-Feedback 0 @('-Kind', '진행팀', '-From', $file, '-HeaderHas', '의견')
        $item = $result.json.files[0]
        Assert-Equal ($item.section_rows -join ',') '5,8' '바뀐 구역의 반복 머리글을 찾지 못했습니다.'
        Assert-Equal $item.records 4 '구역 머리글을 기록에 포함했습니다.'
        Assert-NoPrivateOutput $result @('머리글전비공개', '머리글전담당값', '첫구역비공개', '다음구역비공개', '구역비공개제목')
        $copy = Get-Copy $item
        Assert-Contains $copy "## 1행 (머리글 위)`n- [A] 개요`n- [B] [지움]" '머리글 위 지운 열의 값을 가리지 않았습니다.'
        Assert-Contains $copy '## 5행 (구역 머리글)' '구역 머리글 표시가 없습니다.'
        Assert-Contains $copy '- [C] [지움]' '구역 머리글의 개인정보 열 칸을 가리지 않았습니다.'
        Assert-Contains $copy '[B] 점수: 5' '바뀐 구역에 새 열 판정을 적용하지 않았습니다.'
        Assert-Contains $copy '[C] 비고: 다시 공개' '다음 구역의 열 판정을 적용하지 않았습니다.'
    }

    Test-Case F25 {
        $file = Write-Sample (Join-Path $inbox '익명 세로.csv') @'
항목,값,비고
1,담당자,번호뒤가상값
담당자: 붙은가상값,,
성명／슬래시가상값,같이숨길값,
연락처：전각가상값,,
보호자/반각가상값,,
2,의견,정상 내용
'@
        $result = Invoke-Feedback 0 @('-Kind', '회의록', '-From', $file)
        $item = $result.json.files[0]
        Assert-Equal $item.masked.row_label 5 '번호나 구분자가 든 세로 머리글을 모두 가리지 않았습니다.'
        Assert-NoPrivateOutput $result @('번호뒤가상값', '붙은가상값', '슬래시가상값', '같이숨길값', '전각가상값', '반각가상값')
        $copy = Get-Copy $item
        foreach ($prefix in @('담당자:', '성명／', '연락처：', '보호자/')) { Assert-Contains $copy "$prefix [지움]" '값을 가리면서 이름표와 구분자를 보존하지 않았습니다.' }
        Assert-Contains $copy '정상 내용' '번호로 시작하는 일반 기록을 가렸습니다.'
    }

    Test-Case F26 {
        $leaf = '가상원본명.csv'
        $file = Write-Sample (Join-Path $inbox $leaf) "이름(숨길머리글),숨길설정값,의견`n가상응답,가상추가,좋아요`n"
        $options = @('-Kind', '설문', '-From', $file, '-DropColumns', '숨길설정값', '-HeaderHas', '숨길설정값')
        $first = Invoke-Feedback 0 $options
        $secrets = @($leaf, '숨길머리글', '숨길설정값', '가상응답', '가상추가')
        Assert-NoPrivateOutput $first $secrets
        $staff = [IO.File]::ReadAllText((Join-Path $feedback '자료목록.md'), $utf8)
        foreach ($value in $secrets[0..2]) { Assert-Contains $staff $value '직원용 목록에 원래 파일·머리글이 없습니다.' }
        Assert-NoPrivateOutput (Invoke-Feedback 0 $options) $secrets
        Assert-NoPrivateOutput (Invoke-Feedback 0 @('-Action', 'list')) $secrets
        [void](Write-Sample $file "이름(숨길머리글),숨길설정값,의견`n가상응답,가상추가,반대`n")
        Assert-NoPrivateOutput (Invoke-Feedback 2 $options) $secrets
        $skip = Write-Sample (Join-Path $inbox '가상건너뜀.pdf') '읽지 않을 합성 파일'
        Assert-NoPrivateOutput (Invoke-Feedback 1 @('-Kind', '회의록', '-From', $skip)) @('가상건너뜀.pdf')
        $manual = Invoke-Feedback 0 @('-Action', 'manual', '-Manual', '시험 매뉴얼', '-Tab', '시설', '-From', $file, '-DropColumns', '숨길설정값')
        Assert-NoPrivateOutput $manual $secrets
    }

    Test-Case F27 {
        $file = Write-Sample (Join-Path $inbox '다시 잡을 머리글.csv') "범례,설명`n이름,의견`n가상머리글수정값,좋음`n"
        [void](Invoke-Feedback 0 @('-Kind', '설문', '-From', $file))
        $fixed = Invoke-Feedback 0 @('-Kind', '설문', '-From', $file, '-HeaderHas', '의견')
        Assert-Equal $fixed.json.added[0].result 'header_updated' '같은 바이트에서 달라진 머리글 기준을 적용하지 않았습니다.'
        Assert-Equal $fixed.json.files[0].name '설문' '머리글을 다시 찾다가 자료 이름을 바꿨습니다.'
        Assert-Equal $fixed.json.files[0].header_row 2 '수정한 머리글 행이 기록되지 않았습니다.'
        Assert-NoPrivateOutput $fixed @('가상머리글수정값')
        $missing = Invoke-Feedback 1 @('-Kind', '설문', '-From', $file, '-HeaderHas', '없는머리글')
        Assert-Equal $missing.json.skipped[0].reason 'no_header' '찾을 수 없는 기준을 그대로 받았습니다.'
        Assert-Equal $missing.json.files[0].header_row 2 '실패한 머리글 기준을 기록했습니다.'
        Assert-NoPrivateOutput $missing @('가상머리글수정값', '없는머리글')
    }

    Test-Case F28 {
        $file = Write-Sample (Join-Path $inbox '해시 확인.txt') '사본 검사 시험'
        $prepared = Invoke-Feedback 0 @('-Kind', '기타', '-From', $file)
        $item = $prepared.json.files[0]
        $copyPath = Join-Path $work $item.copy
        $originalCopy = Get-Copy $item
        Assert-Equal $item.copy_sha256 (Get-FileHash -LiteralPath $copyPath).Hash.ToLowerInvariant() '사본 해시가 틀립니다.'
        [void](Write-Sample $copyPath '바꾼 시험 사본')
        $list = Invoke-Feedback 0 @('-Action', 'list')
        Assert-True $list.json.stale '바꾼 사본을 최신으로 보았습니다.'
        Assert-Equal $list.json.files.Count 0 '바뀐 사본을 읽을 경로로 돌려주었습니다.'
        [IO.File]::Delete($copyPath)
        Assert-True (Invoke-Feedback 0 @('-Action', 'list')).json.stale '없어진 사본을 최신으로 보았습니다.'
        [void](Write-Sample $copyPath $originalCopy)
        $copyFolder = [IO.Path]::GetDirectoryName($copyPath)
        $otherFolder = Join-Path $work '다른 사본 폴더'
        [IO.Directory]::Move($copyFolder, $otherFolder)
        $linkType = if ($windows) { 'Junction' } else { 'SymbolicLink' }
        [void](New-Item -ItemType $linkType -Path $copyFolder -Value $otherFolder)
        try {
            Assert-True (Invoke-Feedback 0 @('-Action', 'list')).json.stale '연결된 사본 폴더를 일반 폴더로 보았습니다.'
        } finally {
            if ($windows) { [IO.Directory]::Delete($copyFolder) }
            else { [IO.File]::Delete($copyFolder) }
        }
        [IO.Directory]::Move($otherFolder, $copyFolder)
        $manifest = Join-Path $feedback '자료목록.json'
        $outside = Write-Sample (Join-Path $work '다른 사본.txt') $originalCopy
        $content = ConvertFrom-Json ([IO.File]::ReadAllText($manifest, $utf8))
        $content.files[0].copy = [IO.Path]::GetFileName($outside)
        [IO.File]::WriteAllText($manifest, (ConvertTo-Json $content -Depth 16), $utf8)
        Assert-True (Invoke-Feedback 0 @('-Action', 'list')).json.stale '같은 해시의 다른 폴더 파일을 읽을 사본으로 보았습니다.'
    }

    Test-Case F29 {
        $survey = Write-Sample (Join-Path $inbox '허용 조정 설문.csv') "질문,응답`n주제,설문고유선택지`n안건,설문고유선택지`n"
        $team = Write-Sample (Join-Path $inbox '허용 조정 기록.txt') '진행팀 허용 값'
        [void](Invoke-Feedback 0 @('-Kind', '설문', '-From', $survey, '-Allow', '설문|진행팀'))
        [void](Invoke-Feedback 0 @('-Kind', '진행팀', '-From', $team, '-Allow', '설문|진행팀'))
        $list = Invoke-Feedback 0 @('-Action', 'list', '-Allow', '진행팀')
        Assert-True (-not $list.json.stale) '허용하지 않은 원본 때문에 목록이 오래됐다고 판정했습니다.'
        Assert-Equal ($list.json.files.name -join ',') '진행팀' 'list에서 철회한 종류가 남았습니다.'
        Assert-NoPrivateOutput $list @('설문고유선택지', '허용 조정 설문.csv')
        Assert-True (-not [IO.File]::Exists((Join-Path $feedback '정리용/설문.md'))) '철회한 설문 사본이 남았습니다.'
        $storedOriginal = Join-Path $originals '설문/설문__허용 조정 설문.csv'
        Assert-Equal (Get-FileHash -LiteralPath $storedOriginal).Hash (Get-FileHash -LiteralPath $survey).Hash '철회하면서 원본을 바꿨습니다.'
        $direct = Write-Sample (Join-Path $originals '소감문/가상직접원본.txt') '가상직접원본비공개'
        $restored = Invoke-Feedback 0 @('-Action', 'list', '-Allow', '진행팀|설문')
        Assert-Equal ($restored.json.files.name -join ',') '설문,진행팀' '다시 허용한 설문 사본을 복원하지 않았습니다.'
        Assert-Contains (Get-Copy $restored.json.files[0]) '설문고유선택지' '복원한 사본에 설문 내용이 없습니다.'
        $prep = Invoke-Feedback 0 @('-Kind', '기타', '-From', $direct, '-Allow', '기타|진행팀')
        Assert-Equal ($prep.json.files.name -join ',') '진행팀' 'prep에서 철회한 종류가 남았거나 원본 종류가 바뀌었습니다.'
        Assert-True ([IO.File]::Exists($direct)) '허용하지 않은 직접 원본이 움직였습니다.'
        Assert-NoPrivateOutput $prep @('가상직접원본', '설문고유선택지')
        $empty = Invoke-Feedback 0 @('-Action', 'list', '-Allow', '|')
        Assert-Equal $empty.json.files.Count 0 '허용 종류가 하나도 없을 때 목록이 비지 않았습니다.'
        Assert-Equal (Invoke-Feedback 0 @('-Action', 'list')).json.files.Count 0 '허용 인수를 생략했을 때 철회된 자료를 다시 냈습니다.'
    }

    Test-Case F30 {
        $file = Write-Sample (Join-Path $inbox '되돌릴 설문.csv') "주제,응답`n안내,원래 의견`n"
        [void](Invoke-Feedback 0 @('-Kind', '설문', '-From', $file))
        $incoming = Write-Sample (Join-Path $feedback '되돌릴 설문.csv') "주제,응답`n안내,바뀐 의견`n"
        $before = Get-FileSnapshot $work
        $original = Join-Path $originals '설문/설문__되돌릴 설문.csv'
        $archiveFolder = [IO.Path]::Combine($originals, '_이전', '시험 보관', '설문')
        [void][IO.Directory]::CreateDirectory($archiveFolder)
        $archive = Join-Path $archiveFolder ([IO.Path]::GetFileName($original))
        $stage = Join-Path $originals ('.feedback-' + [Guid]::NewGuid().ToString('N'))
        [void][IO.Directory]::CreateDirectory($stage)
        $copyRoot = Join-Path $feedback '정리용'
        $backup = Join-Path $stage 'backup-2'
        $stagedCopy = Join-Path $stage '정리용'
        [void](Write-Sample (Join-Path $stagedCopy '설문.md') '아직 발표하지 않은 사본')
        $steps = @(
            @{ old = $original; new = $archive; directory = $false },
            @{ old = $incoming; new = $original; directory = $false },
            @{ old = $copyRoot; new = $backup; directory = $true },
            @{ old = $stagedCopy; new = $copyRoot; directory = $true }
        )
        $journal = @{ stage = $stage; undo = $steps; directories = @(
            $stage, $stagedCopy, (Join-Path $originals '_이전'), [IO.Path]::GetDirectoryName($archiveFolder), $archiveFolder
        ) }
        [void](Write-Sample (Join-Path $originals '_작업중.json') (ConvertTo-Json $journal -Depth 8))
        [IO.File]::Move($original, $archive)
        [IO.File]::Move($incoming, $original)
        [IO.Directory]::Move($copyRoot, $backup)
        # 마지막 교체는 작업 기록에만 남고, 옮기기 전에 중간 종료된 상태다.
        $list = Invoke-Feedback 0 @('-Action', 'list')
        Assert-True (-not $list.json.stale) '중간 종료 복구 뒤 사본과 목록이 맞지 않습니다.'
        Assert-Contains (Get-Copy $list.json.files[0]) '원래 의견' '복구에서 이전 사본을 살리지 못했습니다.'
        Assert-Equal (Get-FileSnapshot $work) $before '복구에서 원본·사본·목록 또는 임시 폴더를 제자리로 돌리지 못했습니다.'
        $orphan = Join-Path $originals ('.feedback-' + [Guid]::NewGuid().ToString('N'))
        [void](Write-Sample (Join-Path $orphan '임시 파일.txt') '중간 종료 때 남은 파일')
        [void](Invoke-Feedback 0 @('-Action', 'list'))
        Assert-Equal (Get-FileSnapshot $work) $before '작업 기록 생성 전에 중단된 임시 폴더가 남았습니다.'
    }

    Test-Case F31 {
        $file = Write-Sample (Join-Path $inbox '받은 탭.csv') "항목,값`n조명,첫 값`n"
        $options = @('-Action', 'manual', '-Manual', '시험 매뉴얼', '-From', $file)
        [void](Invoke-Feedback 0 ($options + @('-Tab', 'Room')))
        [void](Write-Sample $file "항목,값`n조명,바꾼 값`n")
        $second = Invoke-Feedback 0 ($options + @('-Tab', 'room'))
        Assert-Equal $second.json.tabs[0].tab 'Room' '대소문자만 다른 탭에서 기존 이름을 잃었습니다.'
        $manual = [IO.Path]::Combine($work, '지식', '매뉴얼', '시험 매뉴얼')
        $manualOriginal = Join-Path $manual '원본/Room.csv'
        $receiptPath = Join-Path $manual '읽은때.json'
        Assert-Equal (ConvertFrom-Json ([IO.File]::ReadAllText($receiptPath, $utf8))).tabs.Count 1 '같은 탭이 읽은때에 두 건 생겼습니다.'
        Assert-Equal ([IO.Directory]::GetFiles((Join-Path $manual '원본'), '*.csv').Length) 1 '같은 탭 원본이 두 개 생겼습니다.'
        Assert-Equal ([IO.Directory]::GetFiles((Join-Path $manual '정리용'), '*.md').Length) 1 '같은 탭 사본이 두 개 생겼습니다.'
        Assert-True (Get-Copy $second.json.tabs[0]).Contains('바꾼 값') '대소문자만 바꿔 받았을 때 내용을 갱신하지 않았습니다.'
        Assert-NoPrivateOutput $second @('받은 탭.csv')
        $archives = Join-Path $manual '원본/_이전'
        $before = Get-FileSnapshot $archives
        [IO.File]::Delete($manualOriginal)
        [void](Write-Sample $file "항목,값`n조명,복원 값`n")
        $restored = Invoke-Feedback 0 ($options + @('-Tab', 'ROOM'))
        Assert-Equal (Get-FileSnapshot $archives) $before '없는 원본의 이전본이 생겼습니다.'
        Assert-Equal (Get-FileHash -LiteralPath $manualOriginal).Hash (Get-FileHash -LiteralPath $file).Hash '현재 원본이 복원되지 않았습니다.'
        Assert-Contains (Get-Copy $restored.json.tabs[0]) '복원 값' '매뉴얼 사본이 복원되지 않았습니다.'
    }

    Test-Case F32 {
        $file = Write-Sample (Join-Path $inbox '줄바꿈 머리글.csv') "`"숨길`n열`",`"프로그램`n이름`",의견`n줄바꿈비공개값,산책,일반 의견`n"
        $result = Invoke-Feedback 0 @('-Kind', '설문', '-From', $file, '-DropColumns', "숨길`r`n열", '-KeepColumns', "프로그램`n이름")
        Assert-Equal $result.json.files[0].dropped[0].why 'org' '줄바꿈을 맞춘 지울 열을 처리하지 못했습니다.'
        Assert-Contains (Get-Copy $result.json.files[0]) '프로그램 이름: 산책' '줄바꿈을 맞춘 남길 열을 처리하지 못했습니다.'
        Assert-NoPrivateOutput $result @('줄바꿈비공개값', '숨길 열')
    }

    Test-Case F33 {
        $sample = "Question,Response`r`nExample,Value`r`n"
        foreach ($bigEndian in @($false, $true)) {
            $utf16 = [Text.UnicodeEncoding]::new($bigEndian, $false, $true)
            $path = Write-Sample (Join-Path $inbox "BOM 없는 $bigEndian.csv") ($sample + "$bigEndian,Value`r`n") $utf16
            $result = Invoke-Feedback 0 @('-Kind', '설문', '-From', $path)
            Assert-Equal $result.json.files[-1].rows 3 'BOM 없는 UTF-16의 행 수가 달라졌습니다.'
            Assert-Equal $result.json.files[-1].encoding $(if ($bigEndian) { 'utf-16be' } else { 'utf-16le' }) 'UTF-16의 바이트 순서가 다릅니다.'
            $utf32 = [Text.UTF32Encoding]::new($bigEndian, $true, $true)
            $bad = Write-Sample (Join-Path $inbox "UTF32 $bigEndian.csv") $sample $utf32
            $skipped = Invoke-Feedback 1 @('-Kind', '설문', '-From', $bad)
            Assert-Equal $skipped.json.skipped[0].reason 'encoding_unknown' 'UTF-32 BOM을 다른 인코딩으로 읽었습니다.'
            Assert-NoPrivateOutput $skipped @([IO.Path]::GetFileName($bad))
        }
    }

    Test-Case F34 {
        $multi = Write-Sample (Join-Path $inbox '01 반복 표.csv') "항목,값,,,`n안내,설명,,,`n항목,값,,,`n준비,점검,,,`n"
        $single = Write-Sample (Join-Path $inbox '02 한 열 반복.csv') "의견`n먼저`n의견`n다음`n"
        $result = Invoke-Feedback 0 @('-Kind', '설문', '-From', "$multi|$single")
        foreach ($item in $result.json.files) {
            Assert-Equal ($item.section_rows -join ',') '3' '빈 칸이 많거나 한 열인 표에서 반복 머리글을 놓쳤습니다.'
            Assert-Equal $item.records 2 '반복 머리글을 의견으로 셌습니다.'
            Assert-Contains (Get-Copy $item) '## 3행 (구역 머리글)' '반복 머리글 표시가 없습니다.'
        }
        $contacts = Write-Sample (Join-Path $inbox '03 지운 연락처.csv') "이메일 주소,의견`n$email,정상 의견`n$email,정상 의견`n"
        $masked = Invoke-Feedback 0 @('-Kind', '설문', '-From', $contacts)
        Assert-Equal $masked.json.files[2].masked.email 0 '통째로 뺀 열의 이메일을 masked에 셌습니다.'
        Assert-NoPrivateOutput $masked @($email, '이메일 주소')
    }

    Test-Case F35 {
        $profile = [Environment]::GetFolderPath('UserProfile')
        $safe = Write-Sample (Join-Path $inbox '안전한 폴더/하나.txt') '이번 회차만 든 폴더'
        $options = @('-Kind', '소감문', '-From', "$safe|$profile")
        $result = Invoke-Feedback 2 $options
        Assert-Equal $result.json.error 'folder_too_broad' '사용자 홈을 통째로 받았습니다.'
        Assert-Equal $result.json.message '이 폴더에는 다른 파일도 있어 통째로 받지 않습니다. 파일을 하나씩 알려 주시거나 이번 자료만 든 폴더를 만들어 주세요.' '넓은 폴더 안내가 다릅니다.'
        Assert-NoPrivateOutput $result @('하나.txt')
        Assert-True (-not [IO.Directory]::Exists($feedback)) '넓은 폴더를 거부하면서 업무 폴더가 바뀌었습니다.'
        foreach ($folder in @($profile.ToUpperInvariant(), (Join-Path $profile 'Downloads'),
                              [Environment]::GetFolderPath('DesktopDirectory'), [Environment]::GetFolderPath('MyDocuments'))) {
            if ($folder -and [IO.Directory]::Exists($folder)) {
                [void](Assert-CleanFailure 'folder_too_broad' @('-Kind', '소감문', '-From', $folder))
                [void](Assert-CleanFailure 'folder_too_broad' @('-Action', 'manual', '-Manual', '시험 매뉴얼', '-From', $folder))
            }
        }
        $valid = Invoke-Feedback 0 @('-Kind', '기타', '-From', ([IO.Path]::GetDirectoryName($safe)), '-Allow', '기타')
        Assert-Contains (Get-Copy $valid.json.files[0]) '이번 회차만 든 폴더' '이번 자료만 든 폴더를 받지 못했습니다.'
    }
    Test-Case F36 {
        $csv = @'
항목,설명,비고
배정,"홍길동-성춘향 101호
이몽룡 – 심청이 102호",기록
안내,"홍길동님, 성춘향님 / 이몽룡님",정상
자리,"홍길동/성춘향
이몽룡·심청이",정상
묶음,"홍길동—성춘향
이몽룡,심청이",정상
역할,도움님 조장님 강사님 선생님 참가자님 팀장님 원장님 회원님 진행자님 명상전문가님 상담사님 부모님 보호자님,정상
한줄,장길산-임꺽정,정상
두사람,장길산님 임꺽정님,정상
'@
        $file = Write-Sample (Join-Path $inbox '시험 배정.csv') $csv
        $marker = '[이름 목록으로 보여 가림]'
        $secrets = @('홍길동', '성춘향', '이몽룡', '심청이', '101호', '102호')
        $team = Invoke-Feedback 0 @('-Kind', '진행팀', '-From', $file)
        $manual = Invoke-Feedback 0 @('-Action', 'manual', '-Manual', '시험 매뉴얼', '-From', $file)
        foreach ($result in @($team, $manual)) {
            Assert-NoPrivateOutput $result $secrets
            $item = if ($result.json.action -ceq 'manual') { $result.json.tabs[0] } else { $result.json.files[0] }
            Assert-Equal $item.masked.name_list 4 '이름 목록으로 가린 칸 수가 다릅니다.'
            Assert-Equal ($item.name_list_cells -join ',') 'B2,B3,B4,B5' '이름 목록 칸 주소가 다릅니다.'
            $copy = Get-Copy $item
            Assert-Equal ([regex]::Matches($copy, [regex]::Escape($marker)).Count) 4 '이름 목록이 든 칸 전체를 바꾸지 않았습니다.'
            foreach ($word in @('조장님 강사님', '명상전문가님 상담사님', '장길산-임꺽정', '장길산님 임꺽정님')) {
                Assert-Contains $copy $word '역할 낱말 또는 기준 미만인 기록을 가렸습니다.'
            }
        }
        $list = ConvertFrom-Json ([IO.File]::ReadAllText((Join-Path $feedback '자료목록.json'), $utf8))
        Assert-Equal ($list.files[0].name_list_cells -join ',') 'B2,B3,B4,B5' '자료 목록 JSON에 칸 주소가 없습니다.'
        Assert-Contains ([IO.File]::ReadAllText((Join-Path $feedback '자료목록.md'), $utf8)) 'B2, B3, B4, B5' '직원용 자료 목록에 칸 주소가 없습니다.'
        $receiptPath = [IO.Path]::Combine($work, '지식', '매뉴얼', '시험 매뉴얼', '읽은때.json')
        $receipt = [IO.File]::ReadAllText($receiptPath, $utf8)
        Assert-Equal ((ConvertFrom-Json $receipt).tabs[0].name_list_cells -join ',') 'B2,B3,B4,B5' '매뉴얼 읽은때 기록에 칸 주소가 없습니다.'
        foreach ($secret in $secrets) { Assert-True (-not $receipt.Contains($secret)) '매뉴얼 읽은때 기록에 가린 글을 남겼습니다.' }

        $txt = Write-Sample (Join-Path $inbox '시험 글 목록.txt') "일반 진행 의견을 적습니다.`n홍길동-성춘향 301호`n이몽룡 심청이 302호`n조장님 강사님 팀장님`n홍길동님 성춘향님 이몽룡님`n"
        $text = Invoke-Feedback 0 @('-Kind', '기타', '-From', $txt)
        Assert-NoPrivateOutput $text $secrets
        $item = @($text.json.files | Where-Object { $_.type -ceq 'text' })[0]
        Assert-Equal $item.masked.name_list 3 '글 목록에서 가린 줄 수가 다릅니다.'
        Assert-Equal (Get-Copy $item) "일반 진행 의견을 적습니다.`n$marker`n$marker`n조장님 강사님 팀장님`n$marker`n" '글의 일반 의견이나 줄 배치를 잃었습니다.'
    }

    Test-Case F37 {
        $file = Write-Sample (Join-Path $inbox '의견 오탐 시험.csv') @'
담당자 연락 정보,가상머리글위값,,
주제,항목,의견,조치
연락처 안내,일반,연락처 문구를 고쳐 주세요,공개 조치 하나
휴대폰 관리: 개선,일반,휴대폰 보관 안내 필요,공개 조치 둘
안내,담당자,공개 의견 셋,공개 조치 셋
1,핸드폰 보관,공개 의견 넷,공개 조치 넷
2,담당자,번호뒤가상값,번호뒤가상조치
,참석자,빈칸뒤가상값,빈칸뒤가상조치
작성자/붙은가상값,,,
회의참석자,가상회의값,,
'@
        $result = Invoke-Feedback 0 @('-Kind', '진행팀', '-From', $file, '-HeaderHas', '주제')
        $item = $result.json.files[0]
        Assert-Equal $item.masked.row_label 5 '정확한 행 라벨과 머리글 위 라벨 가리기 수가 다릅니다.'
        Assert-NoPrivateOutput $result @('가상머리글위값', '번호뒤가상값', '번호뒤가상조치', '빈칸뒤가상값', '빈칸뒤가상조치', '붙은가상값', '가상회의값')
        $copy = Get-Copy $item
        foreach ($value in @('연락처 문구를 고쳐 주세요', '휴대폰 보관 안내 필요', '공개 의견 셋', '공개 의견 넷', '공개 조치 하나', '공개 조치 둘', '공개 조치 셋', '공개 조치 넷')) {
            Assert-Contains $copy $value '머리글이 있는 표에서 개인정보 낱말을 담은 일반 의견을 잘못 가렸습니다.'
        }
        Assert-Contains $copy '작성자/ [지움]' '값이 붙은 정확한 라벨을 가리지 않았습니다.'
    }

    Test-Case F38 {
        $file = Write-Sample (Join-Path $inbox '구역 머리글 변화.csv') @'
주제,의견,조치,언제,,,
안내,안내 의견,첫 조치,오늘,,,
주제,내용,대책,,,,,
시설,두번째 내용,두번째 대책,,,,,
분류,내용,상태,,,,,
식당,세번째 내용,완료,,,,,
'@
        $result = Invoke-Feedback 0 @('-Kind', '진행팀', '-From', $file, '-HeaderHas', '주제')
        $item = $result.json.files[0]
        Assert-Equal ($item.section_rows -join ',') '3' '첫 칸이 기준 글과 같은 새 구역 머리글을 찾지 못했습니다.'
        $copy = Get-Copy $item
        Assert-Contains $copy '[B] 내용: 두번째 내용' '첫 칸으로 찾은 새 머리글을 본문에 쓰지 않았습니다.'
        # 머리글의 찬 칸 세 개 중 두 개가 일치(넓이는 일곱 칸).
        [void](Write-Sample $file ([IO.File]::ReadAllText($file, $utf8).Replace('분류,내용,상태', '분류,내용,대책')))
        $replaced = Invoke-Feedback 0 @('-Kind', '진행팀', '-From', $file, '-HeaderHas', '주제', '-OnSameName', 'replace')
        $item = $replaced.json.files[0]
        Assert-Equal ($item.section_rows -join ',') '3,5' '찬 칸만을 분모로 한 절반 판정을 놓쳤습니다.'
        Assert-Equal $item.records 3 '구역 머리글이 의견 기록에 섞였습니다.'
        $copy = Get-Copy $item
        Assert-Contains $copy '[A] 분류: 식당' '다음 구역의 첫 열 이름을 반영하지 않았습니다.'
        Assert-Contains $copy '[C] 대책: 완료' '다음 구역의 열 이름을 반영하지 않았습니다.'
    }

    Test-Case F39 {
        $file = Write-Sample (Join-Path $inbox '세로 표.csv') @'
주제,첫 회의,
회의 참석 명단,홍길동,성춘향
내용,안내 순서 검토,
,,
주제,둘째 회의,
담당자: 홍길동,성춘향,
내용,시설 점검 검토,공개 참고
'@
        $result = Invoke-Feedback 0 @('-Kind', '회의록', '-From', $file, '-HeaderHas', '(세로)')
        $item = $result.json.files[0]
        Assert-True ($null -eq $item.header_row) '세로 표의 첫 기록을 머리글로 삼았습니다.'
        Assert-Equal $item.section_rows.Count 0 '세로 표의 항목을 구역 머리글로 바꿨습니다.'
        Assert-Equal $item.columns.Count 0 '세로 표에 열 통계를 붙였습니다.'
        Assert-Equal $item.rows 7 '세로 표의 행 수가 달라졌습니다.'
        Assert-Equal $item.records 6 '세로 표의 모든 찬 행을 기록으로 세지 않았습니다.'
        Assert-Equal $item.empty_rows 1 '세로 표의 빈 행을 세지 않았습니다.'
        Assert-Equal $item.masked.row_label 2 '세로 표의 라벨 가림이 다릅니다.'
        Assert-NoPrivateOutput $result @('홍길동', '성춘향')
        $copy = Get-Copy $item
        Assert-Contains $copy "## 1행`n- [A] 주제: 첫 회의" '세로 표의 첫 항목이 빠졌습니다.'
        Assert-Contains $copy "## 5행`n- [A] 주제: 둘째 회의" '둘째 회의 주제를 독립 항목으로 보존하지 않았습니다.'
        Assert-Contains $copy "## 2행`n- [A] 회의 참석 명단: [지움]`n- [C] [지움]" '세로 표의 라벨과 값 가림이 다릅니다.'
        Assert-Contains $copy "## 7행`n- [A] 내용: 시설 점검 검토`n- [C] 공개 참고" '세로 표에 이전 회의의 열 이름이 붙거나 뒤 칸을 잃었습니다.'
        Assert-Equal (Get-Copy (Invoke-Feedback 0 @()).json.files[0]) $copy '세로 모드를 다음 prep에서 잃었습니다.'
        $manual = Invoke-Feedback 0 @('-Action', 'manual', '-Manual', '시험 매뉴얼', '-Tab', '세로 탭', '-From', $file, '-HeaderHas', '(세로)')
        Assert-Contains (Get-Copy $manual.json.tabs[0]) "## 7행`n- [A] 내용: 시설 점검 검토" '매뉴얼에 세로 표 모드를 적용하지 않았습니다.'
        foreach ($entry in @(@('A7', '내용'), @('B7', '시설 점검 검토'), @('B2', '[지움]'))) {
            $cell = Invoke-Feedback 0 @('-Action', 'cell', '-Manual', '시험 매뉴얼', '-Tab', '세로 탭', '-Cell', $entry[0])
            Assert-Equal $cell.json.value $entry[1] '세로 표의 칸 글이 다릅니다.'
        }
    }

    Test-Case F40 {
        $manual = '시험 매뉴얼'
        $tab = '시설 점검'
        $value = "  첫줄:  인사`n`n  ## 9행`n  - [B] $emoji`n  `"끝`"  "
        $escaped = '"' + $value.Replace('"', '""') + '"'
        $sample = "항목,설명: 참고,이름,할 일`n조명,$escaped,홍길동,확인`n연락 안내,참고,,`"$phone`"`n배정,`"홍길동-성춘향 101호`n이몽룡-심청이 102호`",,완료`n"
        $source = Write-Sample (Join-Path $inbox '시험 탭.csv') $sample
        $options = @('-Manual', $manual, '-Tab', $tab)
        $prepared = Invoke-Feedback 0 (@('-Action', 'manual', '-From', $source) + $options)
        $manualRoot = [IO.Path]::Combine($work, '지식', '매뉴얼', $manual)
        $copyPath = Join-Path $work $prepared.json.tabs[0].copy
        $savedText = Get-Copy $prepared.json.tabs[0]
        Assert-Contains $savedText ('[B] 설명: 참고: ' + $value.Replace("`n", "`n  ")) '사본에 칸의 공백과 줄바꿈이 달라졌습니다.'
        $cellOptions = @('-Action', 'cell') + $options
        # 원본 내용이 달라져도 칸 읽기는 정리용 사본에 있는 글만 읽는다.
        [void](Write-Sample (Join-Path $manualRoot '원본/시설 점검.csv') "항목,설명`n다른원본,원본비공개값`n")
        $before = Get-FileSnapshot $work
        foreach ($entry in @(@('b2', $value), @('C2', '[지움]'), @('D3', '[연락처 지움]'), @('B4', '[이름 목록으로 보여 가림]'))) {
            $result = Invoke-Feedback 0 ($cellOptions + @('-Cell', $entry[0]))
            Assert-Equal $result.json.cell $entry[0].ToUpperInvariant() '칸 주소가 다릅니다.'
            Assert-Equal $result.json.value $entry[1] '정리용 사본의 칸을 글자 그대로 꺼내지 않았습니다.'
            Assert-NoPrivateOutput $result @('홍길동', '성춘향', '원본비공개값', $phone)
        }
        Assert-Equal (Get-FileSnapshot $work) $before '칸 보기에서 업무 폴더를 바꿨습니다.'
        [void](Assert-CleanFailure 'cell_invalid' ($cellOptions + @('-Cell', 'D0')))
        [void](Assert-CleanFailure 'cell_missing' ($cellOptions + @('-Cell', 'A99')))
        [void](Assert-CleanFailure 'manual_copy_missing' @('-Action', 'cell', '-Manual', $manual, '-Tab', '없는 탭', '-Cell', 'A2'))
        [void](Write-Sample $copyPath ($savedText + '바뀐 사본'))
        $changed = Assert-CleanFailure 'manual_copy_changed' ($cellOptions + @('-Cell', 'B2'))
        Assert-True ($null -eq $changed.value) '달라진 사본의 칸을 출력했습니다.'
        [IO.File]::Delete($copyPath)
        [void](Assert-CleanFailure 'manual_copy_missing' ($cellOptions + @('-Cell', 'B2')))
    }

    Test-Case F41 {
        $file = Write-Sample (Join-Path $inbox '첫 구역 제목.csv') @'
전체 제목,,,
범례,완료,대기,
시설에 전달할 의견,,,
주제,의견,조치,언제
시설,난방 점검,검토,다음 회차
'@
        $result = Invoke-Feedback 0 @('-Kind', '진행팀', '-From', $file, '-HeaderHas', '주제')
        $item = $result.json.files[0]
        Assert-Equal $item.header_row 4 '머리글 행 번호가 달라졌습니다.'
        Assert-Equal $item.records 1 '머리글 위 구역 제목 후보를 의견으로 셌습니다.'
        $copy = Get-Copy $item
        Assert-Contains $copy "## 1행 (머리글 위)`n- [A] 전체 제목" '머리글에서 떨어진 제목까지 구역 제목 후보로 바꿨습니다.'
        Assert-Contains $copy "## 2행 (머리글 위)" '칸 여럿인 범례를 잘못 표시했습니다.'
        Assert-Contains $copy "## 3행 (머리글 위, 구역 제목 후보)`n- [A] 시설에 전달할 의견" '바로 위 한 칸짜리 제목 후보를 표시하지 않았습니다.'
    }

    Test-Case F42 {
        # 생성기의 설문 F10과 같은 칸: 보통 문장 조각과 가짜 행 제목을 보존한다.
        $praise = "산책 시간이 좋았어요.`n저녁 나눔도 좋았어요.`n## 9행"
        $lines = @('항목,확인,참고,평가,메모,좋았던 점')
        foreach ($number in 1..8) { $lines += "$number,확인,참고,평가,메모,좋았어요" }
        $lines += '9,확인,참고,평가,메모,"' + $praise + '"'
        $lines += '10,확인,참고,평가,메모,"저녁 나눔 시간이 좋았어요'
        $lines += '산책 시간 덕분에 마음이 편했어요"'
        $lines += '11,확인,참고,평가,메모,"산책 시간'
        $lines += '저녁 나눔"'
        $lines += '12,확인,참고,평가,메모,"홍길동 성춘향 101'
        $lines += '이몽룡 심청이 102"'
        $lines += '13,확인,참고,평가,메모,"홍길동-성춘향 덕분에 즐거웠어요'
        $lines += '이몽룡/심청이 덕분에 편했어요"'
        $file = Write-Sample (Join-Path $inbox '칭찬 의견.csv') ($lines -join "`n")
        $team = Invoke-Feedback 0 @('-Kind', '설문', '-From', $file)
        $manual = Invoke-Feedback 0 @('-Action', 'manual', '-Manual', '시험 매뉴얼', '-Tab', '칭찬', '-From', $file)
        foreach ($result in @($team, $manual)) {
            $item = if ($result.json.action -ceq 'manual') { $result.json.tabs[0] } else { $result.json.files[0] }
            Assert-Equal $item.masked.name_list 0 '보통 문장 또는 방 번호 없는 공백 쌍을 이름 목록으로 가렸습니다.'
            Assert-Equal $item.name_list_cells.Count 0 '칭찬 글이 이름 목록 칸에 들어갔습니다.'
            $copy = Get-Copy $item
            Assert-Contains $copy $praise.Replace("`n", "`n  ") 'F10 칸의 칭찬 글과 가짜 행 제목을 잃었습니다.'
            Assert-Contains $copy '저녁 나눔 시간이 좋았어요' '공백이 많은 칭찬 글을 가렸습니다.'
            Assert-Contains $copy "산책 시간`n  저녁 나눔" '공백으로 이은 짧은 일반 글을 가렸습니다.'
            Assert-Contains $copy '홍길동 성춘향 101' '호가 없는 공백 쌍을 가렸습니다.'
            Assert-Contains $copy '홍길동-성춘향 덕분에 즐거웠어요' '줄 일부의 이름 쌍만 보고 가렸습니다.'
        }
        $cell = Invoke-Feedback 0 @('-Action', 'cell', '-Manual', '시험 매뉴얼', '-Tab', '칭찬', '-Cell', 'F10')
        Assert-Equal $cell.json.value $praise 'F10 칸의 원래 글과 줄바꿈을 보존하지 못했습니다.'
        $txt = Write-Sample (Join-Path $inbox '칭찬 의견.txt') "산책 시간`n저녁 나눔`n저녁 나눔 시간이 좋았어요`n"
        $text = Invoke-Feedback 0 @('-Kind', '기타', '-From', $txt)
        $item = @($text.json.files | Where-Object { $_.type -ceq 'text' })[0]
        Assert-Equal $item.masked.name_list 0 '글 사본에서 공백만 있는 일반 글을 가렸습니다.'
        Assert-Equal (Get-Copy $item) ([IO.File]::ReadAllText($txt, $utf8)) '글 사본의 칭찬 글을 보존하지 못했습니다.'
    }

    Test-Case F43 {
        $pairs = @(
            "홍길동-성춘향 101호`n이몽룡-심청이 102호",
            "홍길동 성춘향 102호`n이몽룡 심청이 103호",
            "1. 홍길동/성춘향`n2) 이몽룡/심청이",
            "홍길동–성춘향–101호`n이몽룡—심청이—102호",
            "홍길동·성춘향(101)`n이몽룡,심청이 (102호)"
        )
        $lines = @('항목,설명')
        foreach ($pair in $pairs) { $lines += '배정,"' + $pair + '"' }
        $file = Write-Sample (Join-Path $inbox '이름 목록.csv') ($lines -join "`n")
        $team = Invoke-Feedback 0 @('-Kind', '진행팀', '-From', $file)
        $manual = Invoke-Feedback 0 @('-Action', 'manual', '-Manual', '시험 매뉴얼', '-From', $file)
        foreach ($result in @($team, $manual)) {
            Assert-NoPrivateOutput $result @('홍길동', '성춘향', '이몽룡', '심청이', '101호', '102호')
            $item = if ($result.json.action -ceq 'manual') { $result.json.tabs[0] } else { $result.json.files[0] }
            Assert-Equal $item.masked.name_list $pairs.Count '이름 목록 형식을 놓쳤습니다.'
            Assert-Equal ($item.name_list_cells -join ',') 'B2,B3,B4,B5,B6' '이름 목록 칸 주소가 다릅니다.'
        }
        $txt = Write-Sample (Join-Path $inbox '이름 목록.txt') ($pairs -join "`n")
        $text = Invoke-Feedback 0 @('-Kind', '기타', '-From', $txt)
        Assert-NoPrivateOutput $text @('홍길동', '성춘향', '이몽룡', '심청이')
        $item = @($text.json.files | Where-Object { $_.type -ceq 'text' })[0]
        Assert-Equal $item.masked.name_list ($pairs.Count * 2) '글 사본의 이름 목록 줄을 놓쳤습니다.'
    }

    Test-Case F44 {
        # 실제 시운전에서 필요했던 이름-이름-방 번호 아홉 줄을 계속 가린다.
        $assignments = (1..9 | ForEach-Object { "홍길동-성춘향-$($_ + 100)호" }) -join "`n"
        $file = Write-Sample (Join-Path $inbox '아홉 줄 배정.csv') ('항목,설명' + "`n" + '배정,"' + $assignments + '"')
        $result = Invoke-Feedback 0 @('-Kind', '진행팀', '-From', $file)
        $item = $result.json.files[0]
        Assert-Equal $item.masked.name_list 1 '아홉 줄 배정 목록을 가리지 않았습니다.'
        Assert-Equal ($item.name_list_cells -join ',') 'B2' '아홉 줄 배정 칸 주소가 다릅니다.'
        Assert-Contains (Get-Copy $item) '[이름 목록으로 보여 가림]' '배정 칸을 통째로 가리지 않았습니다.'
        Assert-NoPrivateOutput $result @('홍길동', '성춘향', '101호', '109호')
    }
    Test-Case F45 {
        $privateFeedback = '예전 피드백 본문에는 공개하지 않을 가짜 사정이 있습니다.'
        $privateTab = '예전 매뉴얼 본문에는 공개하지 않을 가짜 사정이 있습니다.'
        $accepted = '담당자가 확인한 문장입니다.'
        $defaultText = '받은 자리에 바로 둔 미확인 문장입니다.'
        $normalFeedback = Write-Sample (Join-Path $inbox '지난 의견.csv') "주제,의견`n안내,$privateFeedback"
        $normalTab = Write-Sample (Join-Path $inbox '지난 탭.csv') "주제,의견`n안내,$privateTab"
        $reviewed = Write-Sample (Join-Path $inbox '확인한 의견.csv') "주제,의견`n안내,$accepted"
        $manual = @('-Manual', '시험 매뉴얼')
        $normalPrep = Invoke-Feedback 0 @('-Kind', '설문', '-From', $normalFeedback)
        $normalManual = Invoke-Feedback 0 (@('-Action', 'manual', '-Tab', '지난 탭', '-From', $normalTab) + $manual)
        $normalOriginals = Get-FileSnapshot $originals
        $normalListText = [IO.File]::ReadAllText((Join-Path $feedback '자료목록.json'), $utf8)
        $normalFeedbackCopy = Get-Copy $normalPrep.json.files[0]
        $normalManualCopy = Get-Copy $normalManual.json.tabs[0]
        Assert-Contains $normalFeedbackCopy $privateFeedback '예전 피드백 문장이 시험 사본에 없습니다.'
        Assert-Contains $normalManualCopy $privateTab '예전 탭 문장이 시험 사본에 없습니다.'

        $oldCell = @('-Action', 'cell', '-Tab', '지난 탭', '-Cell', 'B2') + $manual
        $reviewedList = @('-Action', 'list', '-ReviewedOnly')
        Assert-Equal (Invoke-Feedback 0 $reviewedList).json.files.Count 0 '일반 자료를 승인 자료 목록이 반환했습니다.'
        [void](Assert-CleanFailure 'manual_copy_missing' ($oldCell + '-ReviewedOnly'))
        $default = Write-Sample (Join-Path $feedback '미확인.csv') "주제,의견`n안내,$defaultText"
        [void](Assert-CleanFailure 'no_files' @('-ReviewedOnly', '-Kind', '설문'))
        $oldFeedbackPath = [IO.Path]::Combine($originals, '설문', '설문__지난 의견.csv')
        $oldManualPath = [IO.Path]::Combine($work, '지식', '매뉴얼', '시험 매뉴얼', '원본', '지난 탭.csv')
        [void](Assert-CleanFailure 'reviewed_source_required' @('-ReviewedOnly', '-Kind', '설문', '-From', $oldFeedbackPath))
        [void](Assert-CleanFailure 'reviewed_source_required' (@('-Action', 'manual', '-ReviewedOnly', '-From', $oldManualPath) + $manual))
        $otherWork = Join-Path $root 'F45 다른 업무'
        [void][IO.Directory]::CreateDirectory($otherWork)
        [void](Assert-CleanFailure 'reviewed_source_required' @('-ReviewedOnly', '-Kind', '설문', '-From', $oldFeedbackPath) $otherWork)

        $prep = Invoke-Feedback 0 @('-ReviewedOnly', '-Kind', '설문', '-From', $reviewed)
        $tab = Invoke-Feedback 0 (@('-Action', 'manual', '-ReviewedOnly', '-Tab', '확인 탭', '-From', $reviewed) + $manual)
        Assert-Equal $prep.json.reviewed_root "지식/행사/$session/피드백/확인자료" '확인 자료 피드백 위치가 다릅니다.'
        Assert-Equal $tab.json.reviewed_root '지식/매뉴얼/시험 매뉴얼/확인자료' '확인 자료 매뉴얼 위치가 다릅니다.'
        $list = Invoke-Feedback 0 $reviewedList
        Assert-Equal $list.json.files.Count 1 '승인 자료 1개가 목록에 있어야 합니다.'
        foreach ($outcome in @($prep, $tab, $list)) {
            Assert-NoPrivateOutput $outcome @($privateFeedback, $privateTab, $defaultText)
        }
        Assert-Contains (Get-Copy $list.json.files[0]) $accepted '확인한 피드백 글을 읽지 못했습니다.'
        $newCell = @('-Action', 'cell', '-ReviewedOnly', '-Tab', '확인 탭', '-Cell', 'B2') + $manual
        Assert-Equal (Invoke-Feedback 0 $newCell).json.value $accepted '확인한 탭의 칸을 읽지 못했습니다.'
        [void](Assert-CleanFailure 'manual_copy_missing' ($oldCell + '-ReviewedOnly'))
        Assert-True ([IO.File]::Exists($default)) '받은 자리의 미확인 파일이 이동했습니다.'
        Assert-Equal (Get-FileSnapshot $originals) $normalOriginals '일반 피드백 원본이 바뀌었습니다.'
        Assert-Equal ([IO.File]::ReadAllText((Join-Path $feedback '자료목록.json'), $utf8)) $normalListText '일반 자료 목록이 바뀌었습니다.'
        Assert-Equal (Get-Copy $normalPrep.json.files[0]) $normalFeedbackCopy '일반 피드백 정리용 파일이 바뀌었습니다.'
        Assert-Equal (Get-Copy $normalManual.json.tabs[0]) $normalManualCopy '일반 매뉴얼 정리용 파일이 바뀌었습니다.'
        Assert-Equal (Invoke-Feedback 0 $oldCell).json.value $privateTab '일반 모드에서 예전 칸을 읽지 못했습니다.'
    }

    Test-Case F46 {
        $first = '처음 확인한 내용입니다.'
        $second = '나중에 확인한 내용입니다.'
        $changed = '승인 기록을 쓴 뒤 바꾼 본문입니다.'
        $unreviewed = '폴더에 놓기만 한 미확인 본문입니다.'
        $a = Write-Sample (Join-Path $inbox '첫째.csv') "주제,의견`n안내,$first"
        $b = Write-Sample (Join-Path $inbox '둘째.csv') "주제,의견`n안내,$second"
        $activeManual = @('-Manual', '시험 매뉴얼', '-ReviewedOnly')
        $prep = @('-ReviewedOnly', '-Kind', '설문')
        $listCommand = @('-Action', 'list', '-ReviewedOnly')
        $aPrep = Invoke-Feedback 0 ($prep + @('-From', $a))
        [void](Invoke-Feedback 0 ($prep + @('-From', $b)))
        $list = Invoke-Feedback 0 $listCommand
        Assert-Equal $list.json.files.Count 2 '별도 호출에서 확인한 두 파일을 함께 유지하지 않았습니다.'
        Assert-Contains (Get-Copy $list.json.files[0]) $first '첫 자료의 원래 글이 없습니다.'
        Assert-Contains (Get-Copy $list.json.files[1]) $second '둘째 자료의 원래 글이 없습니다.'
        $copyA = [IO.Path]::Combine($work, $aPrep.json.reviewed_root, '원본', '설문', '설문__첫째.csv')
        Assert-Equal (Get-FileHash -LiteralPath $copyA).Hash (Get-FileHash -LiteralPath $a).Hash '확인한 사본의 바이트가 보관본과 다릅니다.'
        $addedUnknown = Join-Path (Split-Path $copyA) '설문-99__미확인.csv'
        [void](Write-Sample $addedUnknown "주제,의견`n안내,$unreviewed")
        [void](Write-Sample $copyA "주제,의견`n안내,$changed")
        [void](Assert-CleanFailure 'reviewed_source_required' ($prep + @('-From', $copyA)))
        [void](Assert-CleanFailure 'reviewed_file_required' ($prep + @('-From', "$b|$inbox")))
        $list = Invoke-Feedback 0 $listCommand
        Assert-True $list.json.stale '바뀐 보관본이 있는데 목록을 최신으로 표시했습니다.'
        Assert-Equal $list.json.files.Count 1 '바뀐 보관본이나 직접 넣은 자료를 목록이 반환했습니다.'
        Assert-Contains (Get-Copy $list.json.files[0]) $second '다른 확인 자료가 목록에서 사라졌습니다.'
        Assert-NoPrivateOutput $list @($changed, $unreviewed)
        $refresh = Invoke-Feedback 1 ($prep + @('-Allow', '설문'))
        Assert-Equal $refresh.json.skipped[0].reason 'reviewed_input_changed' '바뀐 보관본의 건너뛴 이유가 다릅니다.'
        Assert-Equal $refresh.json.files.Count 1 '다시 정리할 때 미확인 자료나 바뀐 보관본을 받았습니다.'
        Assert-NoPrivateOutput $refresh @($changed, $unreviewed)
        [void](Invoke-Feedback 0 ($listCommand + @('-Allow', '진행팀')))
        $list = Invoke-Feedback 1 ($listCommand + @('-Allow', '설문|진행팀'))
        Assert-True $list.json.stale '허용 종류를 되돌린 목록이 바뀐 보관본을 놓쳤습니다.'
        Assert-Equal $list.json.files.Count 1 '허용 종류 변경으로 승인 범위가 넓어졌습니다.'
        Assert-NoPrivateOutput $list @($changed, $unreviewed)
        Assert-Equal ([IO.File]::ReadAllText($copyA, $utf8)) "주제,의견`n안내,$changed" '바뀐 보관본을 임의로 수정했습니다.'

        $manualCommand = @('-Action', 'manual') + $activeManual
        $cellCommand = @('-Action', 'cell', '-Cell', 'B2') + $activeManual
        $aTab = Invoke-Feedback 0 ($manualCommand + @('-Tab', '첫 탭', '-From', $a))
        [void](Invoke-Feedback 0 ($manualCommand + @('-Tab', '둘째 탭', '-From', $b)))
        Assert-Equal (Invoke-Feedback 0 ($cellCommand + @('-Tab', '첫 탭'))).json.value $first '다른 탭과 합치면서 첫 탭이 사라졌습니다.'
        $manualOriginals = [IO.Path]::Combine($work, $aTab.json.reviewed_root, '원본')
        $aManualCopy = Join-Path $manualOriginals '첫 탭.csv'
        [void](Write-Sample $aManualCopy "주제,의견`n안내,$changed")
        [void](Write-Sample (Join-Path $manualOriginals '미확인 탭.csv') "주제,의견`n안내,$unreviewed")
        [void](Assert-CleanFailure 'reviewed_input_changed' ($cellCommand + @('-Tab', '첫 탭')))
        [void](Assert-CleanFailure 'reviewed_file_required' ($manualCommand + @('-From', $inbox)))
        $merged = Invoke-Feedback 1 ($manualCommand + @('-Tab', '둘째 탭', '-From', $b))
        Assert-NoPrivateOutput $merged @($changed, $unreviewed)
        [void](Assert-CleanFailure 'manual_copy_missing' ($cellCommand + @('-Tab', '첫 탭')))
        [void](Assert-CleanFailure 'manual_copy_missing' ($cellCommand + @('-Tab', '미확인 탭')))
        Assert-Equal (Invoke-Feedback 0 ($cellCommand + @('-Tab', '둘째 탭'))).json.value $second '정상 확인 탭을 읽지 못했습니다.'
    }

} finally {
    if ([IO.Directory]::Exists($root)) { [IO.Directory]::Delete($root, $true) }
}
if ($failed.Count) { throw "피드백 시험 실패 ($($failed.Count)개) — $($failed -join ', ')" }
Write-Host '피드백 준비 시험 F1~F46 모두 통과.'
