# The routing tables use a restricted Markdown form. Hidden HTML remains
# excluded until the element and, for raw Markdown blocks, the blank-line boundary end.
# https://spec.commonmark.org/0.31.2/#html-blocks
function Get-StaffRoutingMarkdownBody {
    param([string]$Text)
    $blank = '\A[ \t]*\z'
    $void = @('area','base','basefont','br','col','embed','frame','hr','img','input','link','meta','param','source','track','wbr')
    $literal = @('script','style','textarea','xmp','iframe')
    $inline = @('code','samp','kbd','em','strong','span','b','i','u','small','mark','sub','sup','abbr')
    $blocks = 'address|article|aside|base|basefont|blockquote|body|caption|center|col|colgroup|dd|details|dialog|dir|div|dl|dt|fieldset|figcaption|figure|footer|form|frame|frameset|h[1-6]|head|header|hr|html|iframe|legend|li|link|main|menu|menuitem|nav|noframes|ol|optgroup|option|p|param|search|section|summary|table|tbody|td|tfoot|th|thead|title|tr|track|ul'
    $blockStart = [regex]('(?i:\A {0,3}</?(?:' + $blocks + ')(?=[ \t]|/?>|\z))')
    $atx = [regex]'\A {0,3}(?<marks>#{1,6})[ \t]+(?<title>.*)\z'
    $structure = '\A {0,3}(?:#{1,6}[ \t]|\|)'
    $markupPattern = '<!--|<!\[CDATA\[|<\?|<![A-Z]|<(?<closing>/)?(?<name>[A-Za-z][A-Za-z0-9-]*)(?=[\s/>]|\z)'
    $token = [regex]('\\.|(?<!`)(?<ticks>`+)(?!`)' + '|' + $markupPattern)
    $rawToken = [regex]$markupPattern
    $attributes = '(?:[^<>"'']|"[^"]*"|''[^'']*'')*'
    $openingEnd = [regex]('\G' + $attributes + '>')
    $inlineContent = '(?i:\G(?:[^<]|<(?<inline>' + ($inline -join '|') + ')(?=[ \t>])' + $attributes +
        '>|</\k<inline>[ \t]*>(?<-inline>))*(?(inline)(?!))</'
    $closingEnd = [regex]'\G[ \t]*>'
    $tags = [Collections.Generic.Stack[string]]::new()
    $fragmentEnd = $null
    $fence = $null
    $gap = $false
    $blocked = $false
    $lines = [Collections.Generic.List[string]]::new()

    foreach ($line in ($Text -split '\r\n|\n|\r')) {
        if ($blocked) { $lines.Add(''); continue }
        if ($fence) {
            if ($line -cmatch $fence) { $fence = $null }
            $lines.Add('')
            continue
        }
        if ($gap -and !$tags.Count -and !$fragmentEnd) {
            if ($line -cmatch $blank) {
                $gap = $false
                $lines.Add('')
                continue
            }
            # A structural line inside the raw block cannot begin a routing section.
            if ($line -cmatch '\A {0,3}(?:#{2,3}[ \t]|\|)') {
                $blocked = $true
                $lines.Add('')
                continue
            }
        }
        $hidden = $gap -or $tags.Count -gt 0 -or $null -ne $fragmentEnd
        if (!$hidden) {
            if ($line -cmatch '\A(?: {0,3}>| {4}| {0,3}\t)') { $lines.Add(''); continue }
            if ($line -cmatch '\A {0,3}(?<mark>`{3,}|~{3,})(?<info>.*)\z') {
                $mark = $Matches.mark
                if ($mark[0] -eq '~' -or !$Matches.info.Contains('`')) {
                    $fence = '\A {0,3}' + $mark[0] + '{' + $mark.Length + ',}[ \t]*\z'
                    $lines.Add('')
                    continue
                }
            }
        }
        $body = [Text.StringBuilder]::new()
        $index = 0
        while ($index -lt $line.Length) {
            if ($fragmentEnd) {
                $end = $fragmentEnd.Match($line, $index)
                if (!$end.Success) { break }
                $index = $end.Index + $end.Length
                $fragmentEnd = $null
                continue
            }
            if ($tags.Count -and $tags.Peek() -in $literal) {
                $end = [regex]::new('(?i:</' + $tags.Peek() + '[ \t]*>)').Match($line, $index)
                if (!$end.Success) { break }
                $index = $end.Index + $end.Length
                $null = $tags.Pop()
                continue
            }
            # HTML treats Markdown backslashes and backticks as literal text.
            $part = if ($hidden) { $rawToken.Match($line, $index) } else { $token.Match($line, $index) }
            if (!$part.Success) {
                if (!$tags.Count) { $null = $body.Append($line.Substring($index)) }
                break
            }
            if (!$tags.Count) { $null = $body.Append($line, $index, $part.Index - $index) }
            $index = $part.Index + $part.Length
            if ($part.Groups['ticks'].Success -and !$tags.Count) {
                $end = [regex]::new('(?<!`)' + $part.Value + '(?!`)').Match($line, $index)
                if ($end.Success) { $index = $end.Index + $end.Length }
                $null = $body.Append($line, $part.Index, $index - $part.Index)
                continue
            }
            if ($part.Value.StartsWith('\', [StringComparison]::Ordinal)) {
                if (!$tags.Count) { $null = $body.Append($part.Value) }
                continue
            }
            if (!$part.Groups['name'].Success) {
                if ($line.Substring(0,$part.Index) -cmatch '\A {0,3}\z') { $hidden = $true }
                $fragmentEnd = switch -CaseSensitive ($part.Value) {
                    '<!--' { [regex]'-->' }
                    '<![CDATA[' { [regex]'\]\]>' }
                    '<?' { [regex]'\?>' }
                    default { [regex]'>' }
                }
                continue
            }
            $name = $part.Groups['name'].Value.ToLowerInvariant()
            $closing = $part.Groups['closing'].Success
            $end = if ($closing) { $closingEnd.Match($line, $index) } else { $openingEnd.Match($line, $index) }
            if (!$end.Success -or $name -eq 'plaintext') { $blocked = $true; break }
            $index = $end.Index + $end.Length
            if ($tags.Count) {
                if ($closing) {
                    if ($tags.Peek() -cne $name) { $blocked = $true; break }
                    $null = $tags.Pop()
                } elseif ($name -notin $void) { $tags.Push($name) }
                continue
            }
            if (!$closing -and $name -in $inline) {
                $simpleClose = [regex]::new($inlineContent + $name + '[ \t]*>)').Match($line, $index)
                if ($simpleClose.Success) {
                    $index = $simpleClose.Index + $simpleClose.Length
                    $null = $body.Append($line, $part.Index, $index - $part.Index)
                    continue
                }
            }
            $atStart = $line.Substring(0,$part.Index) -cmatch '\A {0,3}\z'
            if ($closing -and $atStart -and $name -in @('pre','script','style','textarea')) {
                return
            }
            if ($closing -or $name -in $void) {
                if ($atStart -and ($blockStart.IsMatch($line) -or $line.Substring($index) -cmatch $blank)) {
                    $hidden = $true
                    $gap = $true
                } else { $null = $body.Append($line, $part.Index, $index - $part.Index) }
                continue
            }
            $tags.Push($name)
            $hidden = $true
            $gap = $name -notin @('pre','script','style','textarea') -or $gap
        }
        $visible = $body.ToString()
        if ($hidden -or $blocked -or $fragmentEnd -or $tags.Count -or ($visible -cmatch $structure -and $line -cnotmatch $structure)) { $lines.Add('') }
        else {
            $heading = $atx.Match($visible)
            if ($heading.Success) {
                $title = $heading.Groups['title'].Value
                # An HTML fragment removed above must not turn a literal # into a closing marker.
                if ($line -cmatch '[ \t]+#+[ \t]*\z') {
                    $title = $title -creplace '(?:\A|[ \t]+)#+[ \t]*\z', ''
                }
                $title = $title -creplace '[ \t]+\z', ''
                $visible = $heading.Groups['marks'].Value + ' ' + $title
            }
            $lines.Add($visible)
        }
    }
    $lines
}

function Get-StaffRoutingWorkSections {
    param([string]$Text)
    $body = (Get-StaffRoutingMarkdownBody $Text) -join "`n"
    # A work heading at the wrong level still separates sections. Callers reject it if selected.
    [regex]::Matches($body, '(?m)^(?<marks>#{1,6}) 업무:[ \t]*(?<name>[^\n]*)(?:\n|\z)(?<body>[\s\S]*?)(?=^#{1,6} 업무:|\z)')
}
