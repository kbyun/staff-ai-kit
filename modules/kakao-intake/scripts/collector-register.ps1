[CmdletBinding()]
param(
    [Parameter(Mandatory)][ValidateSet('Register', 'Unregister', 'Status')][string]$Action,
    [Parameter(Mandatory)][string]$WorkDir
)

. (Join-Path $PSScriptRoot 'common.ps1')

if ([Environment]::OSVersion.Platform -ne [PlatformID]::Win32NT) {
    throw '카카오톡 화면 수집기는 윈도우에서만 등록할 수 있습니다.'
}
$root = [IO.Path]::GetFullPath($WorkDir).TrimEnd([IO.Path]::DirectorySeparatorChar)
if ($root -match '^[a-zA-Z]:$') { $root += [IO.Path]::DirectorySeparatorChar }
$identity = [Security.Principal.WindowsIdentity]::GetCurrent()
try { $sid = $identity.User.Value } finally { $identity.Dispose() }
$key = Get-KakaoHash $sid '' '' $root.ToUpperInvariant()
$name = "StaffAIKit-KakaoCollector-$($key.Substring(0,24))"
$task = Get-ScheduledTask -TaskPath '\' -TaskName $name -ErrorAction SilentlyContinue
if ($Action -eq 'Register') {
    $paths = Get-KakaoPaths $root
    $settings = Read-KakaoSettings $paths
    if (@($settings.rooms | Where-Object { (Get-KakaoFlag $_ 'intake' $true) -and (Get-KakaoAdapterId $_) -ceq 'uia' }).Count -eq 0) {
        throw '먼저 화면으로 읽을 카카오톡 방을 기관 방 목록에 등록해 주세요.'
    }
    $powershell = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $scriptPath = Join-Path $PSScriptRoot 'collector-run.ps1'
    # 끝의 백슬래시는 Windows 인수 규칙에 따라 두 번 쓴다.
    $argumentRoot = $paths.Root -replace '(\\+)$', '$1$1'
    $argsText = '-NoProfile -NonInteractive -STA -WindowStyle Hidden -ExecutionPolicy Bypass -File "{0}" -WorkDir "{1}"' -f $scriptPath, $argumentRoot
    $when = [DateTime]::Now.AddSeconds(30).ToString('s', $script:KakaoCulture)
    $command = [Security.SecurityElement]::Escape($powershell)
    $arguments = [Security.SecurityElement]::Escape($argsText)
    $definition = @"
<Task version="1.3" xmlns="http://schemas.microsoft.com/windows/2004/02/mit/task">
  <RegistrationInfo><Description>직원 AI 업무 도우미의 카카오톡 화면 읽기</Description></RegistrationInfo>
  <Triggers><TimeTrigger>
    <Repetition><Interval>PT2M</Interval><StopAtDurationEnd>false</StopAtDurationEnd></Repetition>
    <StartBoundary>$when</StartBoundary><Enabled>true</Enabled>
  </TimeTrigger></Triggers>
  <Principals><Principal id="CurrentUser">
    <UserId>$sid</UserId><LogonType>InteractiveToken</LogonType><RunLevel>LeastPrivilege</RunLevel>
  </Principal></Principals>
  <Settings>
    <MultipleInstancesPolicy>IgnoreNew</MultipleInstancesPolicy>
    <DisallowStartIfOnBatteries>false</DisallowStartIfOnBatteries>
    <StopIfGoingOnBatteries>false</StopIfGoingOnBatteries>
    <ExecutionTimeLimit>PT90S</ExecutionTimeLimit>
  </Settings>
  <Actions Context="CurrentUser"><Exec><Command>$command</Command><Arguments>$arguments</Arguments></Exec></Actions>
</Task>
"@
    $task = Register-ScheduledTask -TaskPath '\' -TaskName $name -Xml $definition -Force
} elseif ($Action -eq 'Unregister' -and $null -ne $task) {
    Stop-ScheduledTask -InputObject $task
    Unregister-ScheduledTask -InputObject $task -Confirm:$false
    $task = $null
}

if ($null -eq $task) {
    [ordered]@{ registered = $false } | ConvertTo-Json -Compress
} else {
    $info = Get-ScheduledTaskInfo -InputObject $task
    [ordered]@{
        registered = $true; state = [string]$task.State; interval_minutes = 2
        last_run = $info.LastRunTime; next_run = $info.NextRunTime; last_result = $info.LastTaskResult
    } | ConvertTo-Json -Compress
}
