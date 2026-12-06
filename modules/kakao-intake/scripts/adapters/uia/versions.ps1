# 확인한 실행 파일과 버전은 실측 뒤에만 더한다. 버전 차이는 안내하며 수집을 막지 않는다.
$script:KakaoUiaVerifiedVersions = @(
    [pscustomobject]@{ executable = 'KakaoTalkUI.exe'; version = '26.10.0.492' },
    [pscustomobject]@{ executable = 'KakaoTalk.exe'; version = '26.10.0.5364' }
)

function Get-KakaoUiaVersions {
    # 같은 로그인 세션의 실행 파일만 읽는다. 경로, 계정, 프로세스 번호는 결과에 남기지 않는다.
    try { $session = (Get-Process -Id $PID -ErrorAction Stop).SessionId } catch { return }
    foreach ($name in @('KakaoTalkUI', 'KakaoTalk')) {
        try { $processes = @(Get-Process -Name $name -ErrorAction Stop) } catch { continue }
        $seen = @{}
        foreach ($process in $processes) {
            try {
                if ($process.SessionId -ne $session) { continue }
                $raw = $process.MainModule.FileVersionInfo.FileVersion
                $match = [regex]::Match([string]$raw, '^\s*([0-9]+)\.([0-9]+)\.([0-9]+)\.([0-9]+)(?:\s|$)')
                if (-not $match.Success) { continue }
                $version = ($match.Groups[1..4] | ForEach-Object { $_.Value }) -join '.'
                if ($seen.ContainsKey($version)) { continue }
                $seen[$version] = $true
                [pscustomobject]@{ executable = ($name + '.exe'); version = $version }
            } catch { continue }
        }
    }
}

function Get-KakaoUiaVersionNotice {
    param([object[]]$Versions, [string]$Contact = '키트 담당자')
    $unknown = @(foreach ($version in $Versions) {
        if ($null -eq $version -or $version.version -isnot [string] -or
            $version.version -cnotmatch '^[0-9]+\.[0-9]+\.[0-9]+\.[0-9]+$' -or
            $version.executable -cnotin @('KakaoTalkUI.exe', 'KakaoTalk.exe')) { continue }
        $known = @($script:KakaoUiaVerifiedVersions | Where-Object {
            $_.executable -ceq $version.executable -and $_.version -ceq $version.version
        })
        if ($known.Count -eq 0) { $version.executable + ' ' + $version.version }
    })
    if ($unknown.Count -gt 0) {
        return "확인하지 않은 카카오톡 버전 $($unknown -join ', ') — 결과가 이상하면 ${Contact}에게 알려 주세요"
    }
    return $null
}

function Get-KakaoUiaScaleNotice {
    param($Scale, [string]$Contact = '키트 담당자')
    if ($Scale -eq 1.0) { return $null }
    $label = '모름'
    if ($null -ne $Scale -and $Scale -gt 0) { $label = ([Math]::Round(100.0 * [double]$Scale, 2).ToString([Globalization.CultureInfo]::InvariantCulture) + '%') }
    return "확인하지 않은 화면 배율 $label — 긴 글 뒤 놓친 구간 안내가 더 자주 날 수 있습니다. 잦으면 ${Contact}에게 알려 주세요"
}
