# 직원이 윈도우에서 직접 여는 창입니다. 원래 이름을 파일이나 콘솔에 내보내지 않습니다.
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[Windows.Forms.Application]::EnableVisualStyles()
. (Join-Path $PSScriptRoot 'roster.ps1')
. (Join-Path $PSScriptRoot 'roster-alias.ps1')

function Show-Notice([string]$Text) {
    [void][Windows.Forms.MessageBox]::Show($Text, '명단 대조')
}

function Select-LocalSheet($Blocks, [string]$Role) {
    $available = @($Blocks | Where-Object { $_.Kind -eq 'table' -and $_.Rows.Count -gt 0 })
    if ($available.Count -eq 0) { throw '읽을 수 있는 표가 없습니다.' }
    if ($available.Count -eq 1) { return $available[0] }

    $form = New-Object Windows.Forms.Form
    $form.Text = "$Role 시트 고르기"
    $form.ClientSize = New-Object Drawing.Size(400, 90)
    $form.StartPosition = 'CenterScreen'
    $list = New-Object Windows.Forms.ComboBox
    $list.DropDownStyle = 'DropDownList'
    $list.SetBounds(12, 12, 375, 25)
    foreach ($b in $available) { [void]$list.Items.Add($b.Label) }
    $list.SelectedIndex = 0
    $form.Controls.Add($list)
    $ok = New-Object Windows.Forms.Button
    $ok.Text = '이 시트 사용'
    $ok.SetBounds(12, 48, 110, 30)
    $ok.DialogResult = 'OK'
    $form.AcceptButton = $ok
    $form.Controls.Add($ok)
    try {
        if ($form.ShowDialog() -ne 'OK') { return $null }
        return $available[$list.SelectedIndex]
    }
    finally { $form.Dispose() }
}

function Open-LocalTable([string]$Role) {
    $dialog = New-Object Windows.Forms.OpenFileDialog
    $dialog.Title = "$Role 파일을 고르세요"
    $dialog.Filter = '명단 표 (*.csv;*.tsv;*.xlsx;*.xlsm)|*.csv;*.tsv;*.xlsx;*.xlsm'
    try {
        if ($dialog.ShowDialog() -ne 'OK') { return $null }
        $blocks = Read-Blocks $dialog.FileName
    }
    finally { $dialog.Dispose() }

    $sheet = Select-LocalSheet $blocks $Role
    if ($null -eq $sheet) { return $null }
    $table = Read-People $sheet '' '' '' $Role
    if ($null -eq $table) { throw '이름 열을 찾지 못했습니다.' }
    $notes = New-Object System.Collections.Generic.List[string]
    $notes.Add("$Role 원본 시트: $($sheet.Label)")
    foreach ($b in $blocks) {
        if ($b.Kind -eq 'unread') { $notes.Add("읽지 못한 시트: $($b.Label)") }
        elseif ($b.IsHidden) { $notes.Add("건너뛴 숨긴 시트: $($b.Label)") }
    }
    return @{ Table = $table; Notes = $notes }
}

function Show-LocalComparison([string]$WorkFolder, $Copies, [string]$Notes) {
    $window = New-Object Windows.Forms.Form
    $window.Text = '가명 명단 대조 — 이 창을 열어 두세요'
    $window.ClientSize = New-Object Drawing.Size(780, 520)
    $window.MinimumSize = New-Object Drawing.Size(620, 420)
    $window.StartPosition = 'CenterScreen'

    $instructions = New-Object Windows.Forms.TextBox
    $instructions.Multiline = $true
    $instructions.ReadOnly = $true
    $instructions.ScrollBars = 'Vertical'
    $instructions.SetBounds(12, 12, 752, 112)
    $instructions.Anchor = 'Top, Left, Right'
    $instructions.Text = @"
staff-roster-check 스킬로 가명 사본 두 개만 대조해 줘. 표 방식과 -Aliases 를 쓰고 원본은 열지 마.
기준: $($Copies.Base)
대상: $($Copies.Target)
업무 폴더: $WorkFolder
저장할 파일: $($Copies.Report)
"@
    $window.Controls.Add($instructions)

    $load = New-Object Windows.Forms.Button
    $load.Text = '저장된 결과를 원래 이름으로 보기'
    $load.SetBounds(12, 136, 250, 34)
    $window.Controls.Add($load)

    $view = New-Object Windows.Forms.TextBox
    $view.Multiline = $true
    $view.ReadOnly = $true
    $view.ShortcutsEnabled = $false
    $view.ScrollBars = 'Both'
    $view.WordWrap = $false
    $view.SetBounds(12, 182, 752, 322)
    $view.Anchor = 'Top, Bottom, Left, Right'
    $view.Text = "위 상자 내용을 Claude 앱의 「Code」에 붙여 넣으세요.`r`n대조 결과가 저장됐다는 말을 들으면 버튼을 누르세요.`r`n`r`n$Notes"
    $window.Controls.Add($view)
    $load.Add_Click({
        try {
            $root = Get-ResultRoot $WorkFolder
            $reportPath = Get-SafeResultPath $root $Copies.Report
            $restored = Restore-AliasReport (Read-TextFile $reportPath) $Copies.Names
            $view.Text = $Notes + "`r`n`r`n" + $restored
        }
        catch { Show-Notice '이 창에서 만든 가명 사본의 대조 결과를 아직 읽을 수 없습니다. 저장 위치를 확인해 주세요.' }
    })
    try { [void]$window.ShowDialog() }
    finally {
        $Copies.Names.Clear()
        $view.Clear()
        $window.Dispose()
    }
}

try {
    $folderDialog = New-Object Windows.Forms.FolderBrowserDialog
    $folderDialog.Description = '설치할 때 정한 업무 폴더를 고르세요.'
    $folderDialog.ShowNewFolderButton = $false
    try {
        if ($folderDialog.ShowDialog() -ne 'OK') { return }
        $workFolder = $folderDialog.SelectedPath
    }
    finally { $folderDialog.Dispose() }
    $originalBase = Open-LocalTable '기준'
    if ($null -eq $originalBase) { return }
    $originalTarget = Open-LocalTable '대상'
    if ($null -eq $originalTarget) { return }
    $copies = New-AliasCopies $workFolder $originalBase.Table $originalTarget.Table
    $notes = (@($originalBase.Notes.ToArray()) + @($originalTarget.Notes.ToArray())) -join "`r`n"
    Show-LocalComparison $workFolder $copies $notes
}
catch {
    Show-Notice '가명 사본을 만들지 못했습니다. 업무 폴더와 파일 형식, 이름 열을 확인해 주세요.'
}
