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
        Assert-Contains $copy '[D] 열 D: 끝' '끝의 빈 머리글 자리 또는 열 번호를 잃었습니다.'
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
        Assert-Contains $copy '[C] 열 C:' '빈 머리글의 열 글자가 없습니다.'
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
        Assert-Equal ($again.settings.drop_columns -join '|') '조장' '지울 열 설정을 잃었습니다.'
        Assert-Equal ($again.settings.keep_columns -join '|') '프로그램 이름' '남길 열 설정을 잃었습니다.'
        Assert-Equal ($again.files[0].dropped.name -join ',') '이름,조장' '이전 실행의 지울 열을 적용하지 않았습니다.'
    }

    Test-Case F7 {
        $csv = Write-Sample (Join-Path $inbox '칸.csv') "의견,추가`n참고: $phone,메일: $email`n참고: $rrn,안내`n"
        $txt = Write-Sample (Join-Path $inbox '줄.txt') "이름: 가상인`n질문 $phone $email $rrn`n이메일:$email`n"
        $result = (Invoke-Feedback 0 @('-Kind', '기타', '-From', "$csv|$txt")).json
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
                Assert-Equal $file.masked.email 2 '글에서 메일을 가린 횟수가 다릅니다.'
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
        $combined = $first.raw + $result.raw + [IO.File]::ReadAllText((Join-Path $feedback '자료목록.json'), $utf8) +
            [IO.File]::ReadAllText((Join-Path $feedback '자료목록.md'), $utf8)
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
        Assert-Equal ($result.files.source -join ',') '중간.txt,Z 문서.txt,a 문서.txt' '기존 이름 보존 또는 원래 이름의 서수 정렬이 다릅니다.'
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
            Assert-Equal ($result.files.source -join ',') '정상.txt' '못 읽은 파일이 섞였거나 정상 파일을 놓쳤습니다.'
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
        Assert-Contains (Get-Copy $first.tabs[0]) "## 1행 (머리글 위)`n- [A] ○○ 점검" '매뉴얼 제목 줄의 행·열을 보존하지 못했습니다.'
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
        $file = Write-Sample (Join-Path $inbox "한글 $emoji.csv") "의견,응답`n$emoji,좋음`n"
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
        Assert-Equal $result.files[0].source "한글 $emoji.csv" 'UTF-8 stdout의 한글이나 이모지가 깨졌습니다.'
    }

    Test-Case F21 {
        $file = Write-Sample (Join-Path $inbox '구역이 있는 표.csv') @'
○○ 의견 모음,,,
반영 완료,반영하지 않음,검토 중,
지난 회차 의견,,,
여기부터 아래를 읽으세요,,,
모듈,피드백,결과 및 대책,실행 일자
안내,순서를 바꿔 주세요,검토,다음 회차
시설 전달 의견,,,
모듈,피드백,결과 및 대책,실행 일자
시설,표시를 더해 주세요,다음에 반영,다음 회차
'@
        $default = (Invoke-Feedback 0 @('-Kind', '진행팀', '-From', $file)).json
        Assert-Equal $default.files[0].header_row 2 '기본 머리글이 첫 다중 칸 기록을 잡지 못했습니다.'
        $anotherSession = '2027-01_○○캠프_2차'
        $nfd = '모듈'.Normalize([Text.NormalizationForm]::FormD)
        $exact = (Invoke-Feedback 0 @('-Kind', '진행팀', '-From', $file, '-HeaderHas', " $nfd ") $work $anotherSession).json
        $item = $exact.files[0]
        Assert-Equal $item.header_row 5 '공백과 NFC를 맞춘 -HeaderHas가 5행을 찾지 못했습니다.'
        Assert-Equal $item.header_has " $nfd " '받은 HeaderHas 값이 기록되지 않았습니다.'
        Assert-Equal ($item.section_rows -join ',') '8' '구역 머리글의 행 번호가 다릅니다.'
        Assert-Equal $item.records 3 '구역 머리글을 본문 의견 수에 넣었거나 칸 하나 기록을 뺐습니다.'
        $copy = Get-Copy $item
        Assert-Contains $copy "## 8행 (구역 머리글)`n- [A] 모듈" '구역 머리글 사본 표시가 빠졌습니다.'
        Assert-Contains $copy "## 7행 (칸 하나)`n- [A] 모듈: 시설 전달 의견" '칸 하나 구역 제목을 보존하지 않았습니다.'
        $again = (Invoke-Feedback 0 @() $work $anotherSession).json
        Assert-Equal $again.files[0].header_row 5 '기존 원본의 머리글 기준이 다음 실행에서 사라졌습니다.'
        $miss = (Invoke-Feedback 1 @('-Kind', '설문', '-From', $file, '-HeaderHas', '모듈은') $work '2027-01_○○캠프_3차').json
        Assert-Equal $miss.skipped[0].reason 'no_header' '일부만 같은 머리글을 받아들였습니다.'
        $manual = (Invoke-Feedback 0 @('-Action', 'manual', '-Manual', '○○ 매뉴얼', '-From', $file, '-HeaderHas', '모듈')).json
        Assert-Contains (Get-Copy $manual.tabs[0]) '머리글이 5행' 'manual에서 -HeaderHas를 쓰지 않았습니다.'
    }
    Test-Case F22 {
        $file = Write-Sample (Join-Path $inbox '세로 회의록.csv') @'
담당자,가상인,
항목,값,제출시각
주제,첫 회의,
날짜,2027-01-10,
미팅참석자,나상인,다상인
내용,안내 순서 검토,
주제,둘째 회의,
날짜,2027-01-11,
미팅 참석자,나상인,다상인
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
        Assert-Contains $copy "## 5행`n- [A] 항목: 미팅참석자`n- [B] 값: [지움]`n- [C] 제출시각: [지움]" '세로 머리글 뒤의 여러 칸이 가려지지 않았습니다.'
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
} finally {
    if ([IO.Directory]::Exists($root)) { [IO.Directory]::Delete($root, $true) }
}
if ($failed.Count) { throw "피드백 시험 실패 ($($failed.Count)개) — $($failed -join ', ')" }
Write-Host '피드백 준비 시험 F1~F22 모두 통과.'
