# 가명 사본은 임의 코드만 내보냅니다. 대응표는 호출한 창의 메모리에 둡니다.
function Get-AliasCode($Codes, [string]$Key, [string]$Prefix) {
    if (-not $Key) { return '' }
    if (-not $Codes.ContainsKey($Key)) { $Codes[$Key] = $Prefix + [guid]::NewGuid().ToString('N') }
    return $Codes[$Key]
}

function Format-AliasTable($Table, $AliasesByName, $OriginalNames, $FullCodes, $TailCodes) {
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add('이름,조,상태,대조코드,끝자리대조코드')
    $people = @($Table.People.ToArray()) + @($Table.Excluded.ToArray())
    $rowNumber = 1
    $groupFields = @($Table.FieldColumns.Keys | Where-Object { $Table.FieldColumns[$_].Label -eq '조' } |
        Sort-Object { $Table.FieldColumns[$_].Col })
    $statusFields = @($Table.FieldColumns.Keys | Where-Object { $Table.FieldColumns[$_].Label -eq '상태' } |
        Sort-Object { $Table.FieldColumns[$_].Col })
    foreach ($person in ($people | Sort-Object Row)) {
        $alias = Get-AliasCode $AliasesByName $person.Key '가명-'
        if (-not $OriginalNames.ContainsKey($alias)) { $OriginalNames[$alias] = $person.OriginalName }
        # 연락처가 같은지 비교할 수 있도록 임의 코드만 남깁니다.
        $full = ''
        $tail = ''
        if ($person.Identity.Full) { $full = Get-AliasCode $FullCodes ($alias + ':' + $person.Identity.Full) 'F' }
        if ($person.Identity.Tail) { $tail = Get-AliasCode $TailCodes ($alias + ':' + $person.Identity.Tail) 'T' }
        $group = ''
        $status = ''
        if ($groupFields.Count -gt 0) { $group = Get-SafeValue '조' $person.Fields[$groupFields[0]] }
        if ($statusFields.Count -gt 0) { $status = Get-SafeValue '상태' $person.Fields[$statusFields[0]] }
        if ($person.Excluded) { $status = '취소' }

        # 결과의 행 번호가 원본의 행 번호와 같도록 비어 있는 줄을 채웁니다.
        while (++$rowNumber -lt $person.Row) { $lines.Add('') }
        $lines.Add(@($alias, $group, $status, $full, $tail) -join ',')
    }
    return ($lines -join "`r`n") + "`r`n"
}

function New-AliasCopies([string]$WorkFolder, $BaseTable, $TargetTable) {
    $root = Get-ResultRoot $WorkFolder
    $runName = '가명-' + [guid]::NewGuid().ToString('N')
    $folder = Get-SafeResultPath $root (Join-Path (Join-Path $root '명단대조') $runName)
    [void][IO.Directory]::CreateDirectory($folder)
    $aliasBase = Get-SafeResultPath $root (Join-Path $folder '기준.csv')
    $aliasTarget = Get-SafeResultPath $root (Join-Path $folder '대상.csv')
    $aliasReport = Get-SafeResultPath $root (Join-Path $folder '대조.md')

    $aliasesByName = @{}
    $originalNames = @{}
    $full = @{}
    $tail = @{}
    $baseText = Format-AliasTable $BaseTable $aliasesByName $originalNames $full $tail
    $targetText = Format-AliasTable $TargetTable $aliasesByName $originalNames $full $tail
    Write-NewText $aliasBase $baseText
    Write-NewText $aliasTarget $targetText
    return @{ Base = $aliasBase; Target = $aliasTarget; Report = $aliasReport; Names = $originalNames }
}

function Restore-AliasReport([string]$Text, $Names) {
    if (-not $Text.StartsWith('# 명단 대조 결과')) { throw '이 창에서 만든 가명 사본의 대조 결과를 찾지 못했습니다.' }
    $pattern = '(?<![p{L}p{N}])' + $script:AliasPattern + '(?![p{L}p{N}])'
    foreach ($match in [regex]::Matches($Text, $pattern)) {
        if (-not $Names.ContainsKey($match.Value)) { throw '다른 가명 사본의 대조 결과입니다.' }
    }
    return [regex]::Replace($Text, $pattern, { param($match) return $Names[$match.Value] })
}
