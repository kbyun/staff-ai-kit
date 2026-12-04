# 자정까지 MarginSeconds 이내일 때만 다음 날 00:00:01까지 기다립니다.
# -Now와 -Measure를 함께 주면 지정한 시각에서 대기 시간(밀리초)만 계산합니다.
function Wait-NoticeDate {
    param([int]$MarginSeconds, [DateTime]$Now = [DateTime]::Now, [switch]$Measure)
    $untilMidnight = $Now.Date.AddDays(1) - $Now
    $milliseconds = 0
    if ($untilMidnight.TotalSeconds -le $MarginSeconds) {
        $milliseconds = [int][Math]::Ceiling($untilMidnight.TotalMilliseconds + 1000)
    }
    if ($Measure) { return $milliseconds }
    if ($milliseconds -gt 0) { Start-Sleep -Milliseconds $milliseconds }
}
