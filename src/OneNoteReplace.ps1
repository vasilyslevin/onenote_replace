#requires -version 5.1
param(
    [switch]$FunctionsOnly
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$script:stage = 'startup'

function Get-AppIcon {
    Add-Type -AssemblyName System.Drawing
    $bytes = [Convert]::FromBase64String('AAABAAEAICAAAAEAIAAlAQAAFgAAAIlQTkcNChoKAAAADUlIRFIAAAAgAAAAIAgGAAAAc3p69AAAAOxJREFUeNpjYBjpgBFdIEao7T8tLVzyrooRpwNwWS7NrkI1Bzz9eQfFEUwDHQWD0wHmCg4M5goOdHEACymKO56FkmVJhdRq0hxw8sEBukUBC7V8MrwSIT0BC65cgC0t0CIRDs4QwJULRhPhkCwJCUUbTeqCWOF2oh1NlZIQZgmyxTD24reVDB3PQnHqZcKVCyitDxYfeUD9NEAo2NEtXXzkAUT8bSXtHbD4bSVKFCw+8oAh1kYBr+U0zYbEWE61XABLYIvfVsItJcZyqoYAcirHZjmu7EiXZjmy5bHC7fRvlpPcJqSnIwa8azYKADUcYxQbgZRMAAAAAElFTkSuQmCC')
    $stream = New-Object IO.MemoryStream(,$bytes)
    $icon = $null
    try {
        $icon = New-Object Drawing.Icon($stream)
        return $icon.Clone()
    } finally {
        if ($null -ne $icon) { $icon.Dispose() }
        $stream.Dispose()
    }
}

function ConvertTo-ColorToken([string]$Color) {
    # Returns a comparable color token. Empty string means automatic color.
    if ([string]::IsNullOrWhiteSpace($Color)) { return '' }
    $value = $Color.Trim().ToLowerInvariant()
    if ($value -eq 'automatic' -or $value -eq 'auto') { return '' }
    if ([Regex]::IsMatch($value, '^#[0-9a-f]{3}$')) {
        return '#' + $value[1] + $value[1] + $value[2] + $value[2] + $value[3] + $value[3]
    }
    return $value
}

function Get-MarkupTokens([string]$Fragment) {
    # Splits a OneNote one:T fragment into text and tag tokens. Returns $null when a tag never closes.
    $tokens = New-Object System.Collections.Generic.List[object]
    $length = $Fragment.Length
    $index = 0
    $textStart = 0
    while ($index -lt $length) {
        if ($Fragment[$index] -ne '<') { $index++; continue }
        if ($index -gt $textStart) {
            $tokens.Add([pscustomobject]@{ Kind = 'Text'; Value = $Fragment.Substring($textStart, $index - $textStart) })
        }
        $scan = $index + 1
        $quote = [char]0
        while ($scan -lt $length) {
            $character = $Fragment[$scan]
            if ($quote -ne [char]0) {
                if ($character -eq $quote) { $quote = [char]0 }
            }
            elseif ($character -eq '"' -or $character -eq "'") { $quote = $character }
            elseif ($character -eq '>') { break }
            $scan++
        }
        if ($scan -ge $length) { return $null }
        $tokens.Add([pscustomobject]@{ Kind = 'Tag'; Value = $Fragment.Substring($index, $scan - $index + 1) })
        $index = $scan + 1
        $textStart = $index
    }
    if ($textStart -lt $length) {
        $tokens.Add([pscustomobject]@{ Kind = 'Text'; Value = $Fragment.Substring($textStart) })
    }
    return ,$tokens
}

function Get-TagInfo([string]$Raw) {
    $match = [Regex]::Match($Raw, '^<\s*(/?)\s*([A-Za-z][A-Za-z0-9:._-]*)')
    if (-not $match.Success) { return $null }
    return [pscustomobject]@{
        Name = $match.Groups[2].Value.ToLowerInvariant()
        IsClose = ($match.Groups[1].Value -eq '/')
        IsSelfClose = [Regex]::IsMatch($Raw, '/\s*>$')
    }
}

function Get-TagAttribute([string]$Raw, [string]$Attribute) {
    $pattern = '(?i)(?:^|\s)' + [Regex]::Escape($Attribute) + '\s*=\s*(?:"([^"]*)"|' + "'([^']*)'" + ')'
    $match = [Regex]::Match($Raw, $pattern)
    if (-not $match.Success) { return $null }
    if ($match.Groups[1].Success) { return $match.Groups[1].Value }
    return $match.Groups[2].Value
}

function Get-StyleColor([string]$Style) {
    if ([string]::IsNullOrEmpty($Style)) { return $null }
    $match = [Regex]::Match($Style, '(?i)(?:^|;)\s*color\s*:\s*([^;]*)')
    if ($match.Success) { return $match.Groups[1].Value.Trim() }
    return $null
}

function Set-StyleColor([string]$Style, [string]$Color) {
    # Replaces the color declaration and keeps every other declaration in order. Empty $Color removes the color.
    $declarations = New-Object System.Collections.Generic.List[string]
    $found = $false
    foreach ($declaration in ($Style -split ';')) {
        $trimmed = $declaration.Trim()
        if ($trimmed.Length -eq 0) { continue }
        if ([Regex]::IsMatch($trimmed, '(?i)^color\s*:')) {
            if (-not $found -and -not [string]::IsNullOrEmpty($Color)) { $declarations.Add("color:$Color") }
            $found = $true
            continue
        }
        $declarations.Add($trimmed)
    }
    if (-not $found -and -not [string]::IsNullOrEmpty($Color)) { $declarations.Add("color:$Color") }
    return ($declarations -join ';')
}

function Set-TagStyle([string]$Raw, [string]$Style) {
    $pattern = '(?i)(\sstyle\s*=\s*)("([^"]*)"|''([^'']*)'')'
    $match = [Regex]::Match($Raw, $pattern)
    if ($match.Success) {
        if ([string]::IsNullOrEmpty($Style)) { return $Raw.Remove($match.Index, $match.Length) }
        $quote = if ($match.Groups[4].Success) { "'" } else { '"' }
        return $Raw.Substring(0, $match.Index) + $match.Groups[1].Value + $quote + $Style + $quote + $Raw.Substring($match.Index + $match.Length)
    }
    if ([string]::IsNullOrEmpty($Style)) { return $Raw }
    $closing = [Regex]::Match($Raw, '(\s*/?>)$')
    return $Raw.Substring(0, $closing.Index) + ' style="' + $Style + '"' + $closing.Value
}

function Replace-TextInMarkup([string]$Fragment, $Regex, [string]$EscapedReplacement) {
    $entityPattern = '^(&#[0-9]+;|&#x[0-9A-Fa-f]+;|&[A-Za-z][A-Za-z0-9]+;)$'
    $output = New-Object Text.StringBuilder
    $buffer = New-Object Text.StringBuilder
    $inTag = $false
    $quote = [char]0
    $linkDepth = 0
    $count = 0
    $linkCount = 0

    for ($i = 0; $i -lt $Fragment.Length; $i++) {
        $character = $Fragment[$i]
        if (-not $inTag) {
            if ($character -eq '<') {
                $textPart = $buffer.ToString()
                $buffer.Clear() | Out-Null
                if ($textPart.Length -gt 0) {
                    foreach ($chunkValue in [Text.RegularExpressions.Regex]::Split($textPart, '(&#[0-9]+;|&#x[0-9A-Fa-f]+;|&[A-Za-z][A-Za-z0-9]+;)')) {
                        $chunk = [string]$chunkValue
                        if ($chunk -match $entityPattern) { $output.Append($chunk) | Out-Null; continue }
                        $matches = $Regex.Matches($chunk)
                        if ($matches.Count -gt 0) {
                            $count += $matches.Count
                            if ($linkDepth -gt 0) { $linkCount += $matches.Count }
                            $chunk = $Regex.Replace($chunk, [Text.RegularExpressions.MatchEvaluator]{ param($match) $EscapedReplacement })
                        }
                        $output.Append($chunk) | Out-Null
                    }
                }
                $inTag = $true
                $quote = [char]0
                $buffer.Append($character) | Out-Null
            }
            else { $buffer.Append($character) | Out-Null }
        }
        else {
            $buffer.Append($character) | Out-Null
            if ($quote -ne [char]0) {
                if ($character -eq $quote) { $quote = [char]0 }
            }
            elseif ($character -eq '"' -or $character -eq "'") { $quote = $character }
            elseif ($character -eq '>') {
                $tag = $buffer.ToString()
                $buffer.Clear() | Out-Null
                $output.Append($tag) | Out-Null
                if ($tag -match '^<\s*/\s*a\s*>') {
                    if ($linkDepth -gt 0) { $linkDepth-- }
                }
                elseif ($tag -match '^<\s*a(?:\s|>)' -and $tag -notmatch '/\s*>$') { $linkDepth++ }
                $inTag = $false
            }
        }
    }

    if ($inTag) { return [pscustomobject]@{ Success = $false; Count = 0; LinkCount = 0; Content = $Fragment } }

    $textPart = $buffer.ToString()
    if ($textPart.Length -gt 0) {
        foreach ($chunkValue in [Text.RegularExpressions.Regex]::Split($textPart, '(&#[0-9]+;|&#x[0-9A-Fa-f]+;|&[A-Za-z][A-Za-z0-9]+;)')) {
            $chunk = [string]$chunkValue
            if ($chunk -match $entityPattern) { $output.Append($chunk) | Out-Null; continue }
            $matches = $Regex.Matches($chunk)
            if ($matches.Count -gt 0) {
                $count += $matches.Count
                if ($linkDepth -gt 0) { $linkCount += $matches.Count }
                $chunk = $Regex.Replace($chunk, [Text.RegularExpressions.MatchEvaluator]{ param($match) $EscapedReplacement })
            }
            $output.Append($chunk) | Out-Null
        }
    }

    return [pscustomobject]@{ Success = $true; Count = $count; LinkCount = $linkCount; Content = $output.ToString() }
}

function Reset-ColonColorsInMarkup([string]$Fragment, [string]$TargetColor) {
    # Resets colons that sit inside a colored span. Only the color declaration of that span changes.
    $tokens = Get-MarkupTokens $Fragment
    if ($null -eq $tokens) { return [pscustomobject]@{ Success = $false; Count = 0; LinkCount = 0; Content = $Fragment } }

    $target = ConvertTo-ColorToken $TargetColor
    $colorStack = New-Object System.Collections.Generic.List[object]
    $rewrite = New-Object 'System.Collections.Generic.HashSet[int]'
    $depth = 0
    $linkDepth = 0
    $count = 0
    $linkCount = 0

    for ($i = 0; $i -lt $tokens.Count; $i++) {
        $token = $tokens[$i]
        if ($token.Kind -eq 'Tag') {
            $info = Get-TagInfo $token.Value
            if ($null -eq $info) { continue }
            if ($info.IsClose) {
                if ($info.Name -eq 'a' -and $linkDepth -gt 0) { $linkDepth-- }
                if ($depth -gt 0) { $depth-- }
                while ($colorStack.Count -gt 0 -and $colorStack[$colorStack.Count - 1].Depth -ge $depth) {
                    $colorStack.RemoveAt($colorStack.Count - 1)
                }
                continue
            }
            $style = Get-TagAttribute $token.Value 'style'
            $color = Get-StyleColor $style
            if ($null -ne $color -and -not $info.IsSelfClose) {
                $colorStack.Add([pscustomobject]@{ Depth = $depth; TagIndex = $i; Color = (ConvertTo-ColorToken $color) })
            }
            if ($info.Name -eq 'a' -and -not $info.IsSelfClose) { $linkDepth++ }
            if (-not $info.IsSelfClose) { $depth++ }
            continue
        }

        if ($colorStack.Count -eq 0) { continue }
        if ($token.Value.IndexOf(':') -lt 0) { continue }
        $effective = [string]$colorStack[$colorStack.Count - 1].Color
        if ($effective -eq $target) { continue }
        foreach ($chunkValue in [Text.RegularExpressions.Regex]::Split($token.Value, '(&#[0-9]+;|&#x[0-9A-Fa-f]+;|&[A-Za-z][A-Za-z0-9]+;)')) {
            $chunk = [string]$chunkValue
            if ($chunk.Length -eq 0) { continue }
            if ($chunk -match '^(&#[0-9]+;|&#x[0-9A-Fa-f]+;|&[A-Za-z][A-Za-z0-9]+;)$') { continue }
            $hits = ([Regex]::Matches($chunk, ':')).Count
            if ($hits -eq 0) { continue }
            $count += $hits
            if ($linkDepth -gt 0) { $linkCount += $hits }
            [void]$rewrite.Add([int]$colorStack[$colorStack.Count - 1].TagIndex)
        }
    }

    if ($count -eq 0) { return [pscustomobject]@{ Success = $true; Count = 0; LinkCount = 0; Content = $Fragment } }

    $output = New-Object Text.StringBuilder
    for ($i = 0; $i -lt $tokens.Count; $i++) {
        $token = $tokens[$i]
        if ($token.Kind -eq 'Tag' -and $rewrite.Contains($i)) {
            $style = Get-TagAttribute $token.Value 'style'
            $newStyle = Set-StyleColor $style $target
            $output.Append((Set-TagStyle $token.Value $newStyle)) | Out-Null
            continue
        }
        $output.Append($token.Value) | Out-Null
    }

    return [pscustomobject]@{ Success = $true; Count = $count; LinkCount = $linkCount; Content = $output.ToString() }
}

function Add-WordColorInMarkup([string]$Fragment, $Regex, [string]$Color) {
    # Wraps each matched word in its own span. Tag text, entity text, and adjacent runs stay untouched.
    $target = ConvertTo-ColorToken $Color
    if ($target -notmatch '^#[0-9a-f]{6}$') { throw "Enter a word color as #RRGGBB, not '$Color'." }
    $tokens = Get-MarkupTokens $Fragment
    if ($null -eq $tokens) { return [pscustomobject]@{ Success = $false; Count = 0; LinkCount = 0; Content = $Fragment } }

    $output = New-Object Text.StringBuilder
    $colorStack = New-Object System.Collections.Generic.List[object]
    $depth = 0
    $linkDepth = 0
    $count = 0
    $linkCount = 0

    foreach ($token in $tokens) {
        if ($token.Kind -eq 'Tag') {
            $output.Append($token.Value) | Out-Null
            $info = Get-TagInfo $token.Value
            if ($null -eq $info) { continue }
            if ($info.IsClose) {
                if ($info.Name -eq 'a' -and $linkDepth -gt 0) { $linkDepth-- }
                if ($depth -gt 0) { $depth-- }
                while ($colorStack.Count -gt 0 -and $colorStack[$colorStack.Count - 1].Depth -ge $depth) {
                    $colorStack.RemoveAt($colorStack.Count - 1)
                }
                continue
            }
            $style = Get-TagAttribute $token.Value 'style'
            $color = Get-StyleColor $style
            if ($null -ne $color -and -not $info.IsSelfClose) {
                $colorStack.Add([pscustomobject]@{ Depth = $depth; Color = (ConvertTo-ColorToken $color) })
            }
            if ($info.Name -eq 'a' -and -not $info.IsSelfClose) { $linkDepth++ }
            if (-not $info.IsSelfClose) { $depth++ }
            continue
        }

        $alreadyColored = ($colorStack.Count -gt 0 -and [string]$colorStack[$colorStack.Count - 1].Color -eq $target)
        if ($alreadyColored) { $output.Append($token.Value) | Out-Null; continue }

        foreach ($chunkValue in [Text.RegularExpressions.Regex]::Split($token.Value, '(&#[0-9]+;|&#x[0-9A-Fa-f]+;|&[A-Za-z][A-Za-z0-9]+;)')) {
            $chunk = [string]$chunkValue
            if ($chunk.Length -eq 0) { continue }
            if ($chunk -match '^(&#[0-9]+;|&#x[0-9A-Fa-f]+;|&[A-Za-z][A-Za-z0-9]+;)$') { $output.Append($chunk) | Out-Null; continue }
            $matches = $Regex.Matches($chunk)
            if ($matches.Count -eq 0) { $output.Append($chunk) | Out-Null; continue }
            $count += $matches.Count
            if ($linkDepth -gt 0) { $linkCount += $matches.Count }
            $output.Append($Regex.Replace($chunk, [Text.RegularExpressions.MatchEvaluator]{ param($match) '<span style="color:' + $target + '">' + $match.Value + '</span>' })) | Out-Null
        }
    }

    return [pscustomobject]@{ Success = $true; Count = $count; LinkCount = $linkCount; Content = $output.ToString() }
}

function Get-CanvasColor {
    # OneNote COM does not expose the canvas color. The operator confirms it through this documented override.
    $value = $env:ONENOTE_CANVAS_COLOR
    if ([string]::IsNullOrWhiteSpace($value)) { return 'unknown' }
    return $value.Trim()
}

function Test-WhiteCanvas([string]$Color) {
    # Returns White, Dark, or Unknown.
    $value = ConvertTo-ColorToken $Color
    if ([string]::IsNullOrWhiteSpace($value) -or $value -eq 'unknown') { return 'Unknown' }
    $palette = @{
        '#ffffff' = 'White'; 'white' = 'White'; '#fafafa' = 'White'; '#f8f8f8' = 'White'; '#f2f2f2' = 'White'
        '#000000' = 'Dark'; 'black' = 'Dark'; '#1f1f1f' = 'Dark'; '#201f1e' = 'Dark'; '#0f0f0f' = 'Dark'; '#2b2b2b' = 'Dark'
    }
    if ($palette.ContainsKey($value)) { return $palette[$value] }
    if ([Regex]::IsMatch($value, '^#[0-9a-f]{6}$')) {
        $red = [Convert]::ToInt32($value.Substring(1, 2), 16)
        $green = [Convert]::ToInt32($value.Substring(3, 2), 16)
        $blue = [Convert]::ToInt32($value.Substring(5, 2), 16)
        $luminance = 0.2126 * $red + 0.7152 * $green + 0.0722 * $blue
        if ($luminance -ge 200) { return 'White' }
        return 'Dark'
    }
    return 'Unknown'
}

function Assert-WhiteCanvas([string]$Color) {
    # Refuses a dark canvas, warns when the canvas state is unknown, and never writes silently.
    $state = Test-WhiteCanvas $Color
    if ($state -eq 'Dark') {
        throw "Refused update: the page canvas is dark ($Color). Switch OneNote to a white canvas (View > Switch Background) and preview again."
    }
    if ($state -eq 'Unknown') {
        Write-Warning 'The page canvas color could not be verified. Confirm the canvas is white before the update.'
        return [pscustomobject]@{ State = 'Unknown'; Warning = $true }
    }
    return [pscustomobject]@{ State = $state; Warning = $false }
}

function Get-OneNoteApplication {
    $script:stage = 'create OneNote COM object'
    return New-Object -ComObject OneNote.Application
}

function Get-CurrentPageId($OneNote) {
    $script:stage = 'GetHierarchy for currently viewed page'
    [string]$hierarchyXml = ''
    $OneNote.GetHierarchy($null, 4, [ref]$hierarchyXml)
    $document = New-Object System.Xml.XmlDocument
    $document.LoadXml($hierarchyXml)
    $manager = New-Object System.Xml.XmlNamespaceManager($document.NameTable)
    $manager.AddNamespace('one', [string]$document.DocumentElement.NamespaceURI)
    $pages = @($document.SelectNodes('//one:Page[@isCurrentlyViewed="true"]', $manager))
    if ($pages.Count -eq 0) { throw 'No currently viewed page was found. Click inside a OneNote page and try again.' }
    if ($pages.Count -gt 1) {
        $names = @($pages | ForEach-Object { $_.GetAttribute('name') }) -join ', '
        throw "Multiple pages are currently viewed: $names. Close extra OneNote windows and try again."
    }
    $id = [string]$pages[0].GetAttribute('ID')
    if ([string]::IsNullOrWhiteSpace($id)) { throw 'The currently viewed page did not contain a page ID.' }
    return $id
}

function New-SnapshotFromXml([string]$PageId, [string]$PageXml) {
    $document = New-Object System.Xml.XmlDocument
    $document.PreserveWhitespace = $true
    $document.LoadXml($PageXml)
    $modifiedText = [string]$document.DocumentElement.GetAttribute('lastModifiedTime')
    if ([string]::IsNullOrWhiteSpace($modifiedText)) { throw 'The page XML did not contain a last-modified timestamp.' }
    $modifiedDate = [DateTime]::Parse($modifiedText, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::RoundtripKind)
    return [pscustomobject]@{
        PageId = $PageId
        Xml = $PageXml
        Document = $document
        LastModifiedText = $modifiedText
        LastModifiedDate = $modifiedDate
    }
}

function Get-PageSnapshot($OneNote, [string]$PageId) {
    $script:stage = 'GetPageContent'
    [string]$pageXml = ''
    $OneNote.GetPageContent($PageId, [ref]$pageXml, 0, 2)
    return New-SnapshotFromXml $PageId $pageXml
}

function New-FindRegex([string]$Find, [bool]$CaseSensitive, [bool]$WholeWord) {
    if ([string]::IsNullOrEmpty($Find)) { throw 'Enter text to find.' }
    $pattern = [Regex]::Escape($Find)
    if ($WholeWord) { $pattern = '(?<![\p{L}\p{Nd}_])' + $pattern + '(?![\p{L}\p{Nd}_])' }
    $options = [Text.RegularExpressions.RegexOptions]::CultureInvariant
    if (-not $CaseSensitive) { $options = $options -bor [Text.RegularExpressions.RegexOptions]::IgnoreCase }
    return New-Object Text.RegularExpressions.Regex($pattern, $options)
}

function Assert-PageUnchanged($Snapshot, $Latest) {
    # Blocks a write when the page moved between preview and apply.
    if ($null -eq $Latest) { throw 'The page could not be read again. Nothing was written.' }
    if ([string]$Latest.PageId -ne [string]$Snapshot.PageId) {
        throw "The viewed page changed after analysis ($($Snapshot.PageId) became $($Latest.PageId)). Nothing was written."
    }
    if ([string]$Latest.LastModifiedText -ne [string]$Snapshot.LastModifiedText) {
        throw 'The page changed after analysis. Nothing was written. Preview again.'
    }
    return $true
}

function Get-OutlineIndex($Snapshot) {
    # Compares against the untouched page XML, because analysis mutates the working document.
    $document = New-Object System.Xml.XmlDocument
    $document.PreserveWhitespace = $true
    $document.LoadXml([string]$Snapshot.Xml)
    $manager = New-Object System.Xml.XmlNamespaceManager($document.NameTable)
    $manager.AddNamespace('one', [string]$document.DocumentElement.NamespaceURI)
    $index = @{}
    foreach ($outline in $document.SelectNodes('//one:Outline', $manager)) {
        $id = [string]$outline.GetAttribute('objectID')
        if (-not [string]::IsNullOrWhiteSpace($id)) { $index[$id] = [string]$outline.OuterXml }
    }
    return $index
}

function New-MinimalUpdateXml($Snapshot, $Outlines) {
    # Builds the payload from changed outlines only. It carries the page ID and nothing else.
    $document = New-Object System.Xml.XmlDocument
    $document.PreserveWhitespace = $true
    $page = $document.CreateElement('one', 'Page', [string]$Snapshot.Document.DocumentElement.NamespaceURI)
    $page.SetAttribute('ID', $Snapshot.PageId)
    $document.AppendChild($page) | Out-Null
    foreach ($outline in $Outlines) {
        $page.AppendChild($document.ImportNode($outline, $true)) | Out-Null
    }
    return $document.OuterXml
}

function Get-ComparableMarkup([string]$Xml) {
    return (($Xml -replace '>\s+<', '><').Trim())
}

function Assert-MinimalUpdatePayload([string]$UpdateXml, $Snapshot) {
    # Refuses a full-page payload, an unknown outline, an unchanged outline, and a missing page ID.
    if ([string]::IsNullOrWhiteSpace($UpdateXml)) { throw 'Refused update payload: the payload is empty.' }
    $document = New-Object System.Xml.XmlDocument
    $document.PreserveWhitespace = $true
    try { $document.LoadXml($UpdateXml) }
    catch { throw "Refused update payload: the XML could not be parsed. $($_.Exception.Message)" }

    $root = $document.DocumentElement
    if ($root.LocalName -ne 'Page') { throw "Refused update payload: the root element is $($root.LocalName), not Page." }
    $extras = @($root.Attributes | Where-Object { $_.Name -ne 'ID' -and $_.Prefix -ne 'xmlns' -and $_.Name -ne 'xmlns' })
    if ($extras.Count -gt 0) {
        throw "Refused full-page payload: the page element carries $($extras[0].Name). Submit one:Outline elements with a page ID only."
    }
    $pageId = [string]$root.GetAttribute('ID')
    if ([string]::IsNullOrWhiteSpace($pageId)) { throw 'Refused update payload: the page ID is missing.' }
    if ($pageId -ne [string]$Snapshot.PageId) { throw "Refused update payload: page $pageId is not the previewed page $($Snapshot.PageId)." }

    $children = @($root.ChildNodes | Where-Object { $_.NodeType -eq [System.Xml.XmlNodeType]::Element })
    if ($children.Count -eq 0) { throw 'Refused update payload: no outlines were submitted.' }
    $known = Get-OutlineIndex $Snapshot
    foreach ($child in $children) {
        if ($child.LocalName -ne 'Outline') { throw "Refused update payload: unexpected element $($child.LocalName). Submit one:Outline elements only." }
        $id = [string]$child.GetAttribute('objectID')
        if ([string]::IsNullOrWhiteSpace($id)) { throw 'Refused update payload: an outline has no objectID.' }
        if (-not $known.ContainsKey($id)) { throw "Refused update payload: outline $id is not on the previewed page." }
        if ((Get-ComparableMarkup $child.OuterXml) -eq (Get-ComparableMarkup ([string]$known[$id]))) {
            throw "Refused update payload: outline $id is unchanged."
        }
    }
    return $true
}

function Invoke-MinimalOutlineAnalysis($Snapshot, [string]$Mode, $Regex, [string]$Value) {
    $script:stage = "analyze page and build minimal outline update ($Mode)"
    $document = $Snapshot.Document
    $namespace = [string]$document.DocumentElement.NamespaceURI
    $manager = New-Object System.Xml.XmlNamespaceManager($document.NameTable)
    $manager.AddNamespace('one', $namespace)
    $blocks = @($document.SelectNodes('//one:T[not(ancestor::one:Title)]', $manager))

    $total = 0
    $changedBlocks = 0
    $linkCount = 0
    $skippedBlocks = 0
    $previews = New-Object System.Collections.Generic.List[string]
    $changedOutlineIds = New-Object 'System.Collections.Generic.HashSet[string]'
    $changedOutlines = New-Object 'System.Collections.Generic.List[System.Xml.XmlElement]'

    foreach ($block in $blocks) {
        $fragment = [string]$block.InnerText
        if ([string]::IsNullOrEmpty($fragment)) { continue }
        switch ($Mode) {
            'replace' { $result = Replace-TextInMarkup $fragment $Regex $Value }
            'colon' { $result = Reset-ColonColorsInMarkup $fragment $Value }
            'word' { $result = Add-WordColorInMarkup $fragment $Regex $Value }
            default { throw "Unknown minimal-outline mode: $Mode" }
        }
        if (-not $result.Success) { $skippedBlocks++; continue }
        if ($result.Count -eq 0) { continue }

        $outline = $block.SelectSingleNode('ancestor::one:Outline[1]', $manager)
        if ($null -eq $outline) { $skippedBlocks++; continue }
        $outlineId = [string]$outline.GetAttribute('objectID')
        if ([string]::IsNullOrWhiteSpace($outlineId)) { $skippedBlocks++; continue }

        $total += $result.Count
        $linkCount += $result.LinkCount
        $changedBlocks++
        $newFragment = [string]$result.Content

        if ($block.ChildNodes.Count -eq 1 -and $block.FirstChild.NodeType -eq [System.Xml.XmlNodeType]::CDATA) {
            $block.FirstChild.Value = $newFragment
        }
        else {
            $block.RemoveAll()
            $block.AppendChild($document.CreateCDataSection($newFragment)) | Out-Null
        }

        if ($changedOutlineIds.Add($outlineId)) { $changedOutlines.Add($outline) }

        if ($previews.Count -lt 20) {
            $beforePlain = [Net.WebUtility]::HtmlDecode(($fragment -replace '<[^>]+>', ''))
            $afterPlain = [Net.WebUtility]::HtmlDecode(($newFragment -replace '<[^>]+>', ''))
            $beforeLine = ($beforePlain -replace '\s+', ' ').Trim()
            $afterLine = ($afterPlain -replace '\s+', ' ').Trim()
            if ($beforeLine.Length -gt 150) { $beforeLine = $beforeLine.Substring(0, 147) + '...' }
            if ($afterLine.Length -gt 150) { $afterLine = $afterLine.Substring(0, 147) + '...' }
            $label = if ($result.LinkCount -gt 0) { '[INCLUDES HYPERLINK NAME]' } else { '[TEXT]' }
            $previews.Add("$label`r`nBEFORE: $beforeLine`r`nAFTER:  $afterLine")
        }
    }

    return [pscustomobject]@{
        Count = $total
        LinkCount = $linkCount
        ChangedBlocks = $changedBlocks
        ChangedOutlines = $changedOutlines.Count
        SkippedBlocks = $skippedBlocks
        Preview = $previews
        Outlines = $changedOutlines
        UpdateXml = New-MinimalUpdateXml $Snapshot $changedOutlines
    }
}

function Analyze-Page($Snapshot, $Regex, [string]$Replacement) {
    $escapedReplacement = [Security.SecurityElement]::Escape($Replacement)
    if ($null -eq $escapedReplacement) { $escapedReplacement = '' }
    $result = Invoke-MinimalOutlineAnalysis $Snapshot 'replace' $Regex $escapedReplacement
    return [pscustomobject]@{
        Count = $result.Count
        HyperlinkMatches = $result.LinkCount
        ChangedBlocks = $result.ChangedBlocks
        ChangedOutlines = $result.ChangedOutlines
        SkippedBlocks = $result.SkippedBlocks
        Preview = $result.Preview
        UpdateXml = $result.UpdateXml
    }
}

function Get-ColonColorAnalysis($Snapshot, [string]$TargetColor) {
    $result = Invoke-MinimalOutlineAnalysis $Snapshot 'colon' $null $TargetColor
    return [pscustomobject]@{
        Count = $result.Count
        HyperlinkMatches = $result.LinkCount
        ChangedBlocks = $result.ChangedBlocks
        ChangedOutlines = $result.ChangedOutlines
        SkippedBlocks = $result.SkippedBlocks
        Preview = $result.Preview
        UpdateXml = $result.UpdateXml
    }
}

function Get-WordColorAnalysis($Snapshot, $Regex, [string]$Color) {
    $result = Invoke-MinimalOutlineAnalysis $Snapshot 'word' $Regex $Color
    return [pscustomobject]@{
        Count = $result.Count
        HyperlinkMatches = $result.LinkCount
        ChangedBlocks = $result.ChangedBlocks
        ChangedOutlines = $result.ChangedOutlines
        SkippedBlocks = $result.SkippedBlocks
        Preview = $result.Preview
        UpdateXml = $result.UpdateXml
    }
}

function Save-Backup($Snapshot, [string]$Folder) {
    $script:stage = 'save local backup'
    if ([string]::IsNullOrWhiteSpace($Folder)) {
        $Folder = Join-Path $env:LOCALAPPDATA 'OneNoteLocalFindReplace\Backups'
    }
    [IO.Directory]::CreateDirectory($Folder) | Out-Null
    $safeId = $Snapshot.PageId -replace '[^A-Za-z0-9_-]', '_'
    $path = Join-Path $Folder "$(Get-Date -Format 'yyyyMMdd-HHmmss-fff')-$safeId.xml"
    [IO.File]::WriteAllText($path, $Snapshot.Xml, (New-Object Text.UTF8Encoding($false)))
    if (-not [IO.File]::Exists($path)) { throw "The backup was not written: $path" }
    if ([IO.File]::ReadAllText($path) -ne [string]$Snapshot.Xml) { throw "The backup content does not match the page snapshot: $path" }
    return $path
}

function Get-FormAnalysis {
    $oneNote = New-Object -ComObject OneNote.Application
    $pageId = Get-CurrentPageId $oneNote
    $snapshot = Get-PageSnapshot $oneNote $pageId
    $regex = New-FindRegex $findBox.Text $caseBox.Checked $wordBox.Checked
    $analysis = Analyze-Page $snapshot $regex $replaceBox.Text
    return [pscustomobject]@{ OneNote = $oneNote; Snapshot = $snapshot; Analysis = $analysis }
}

function Get-ColonFormAnalysis {
    $oneNote = New-Object -ComObject OneNote.Application
    $pageId = Get-CurrentPageId $oneNote
    $snapshot = Get-PageSnapshot $oneNote $pageId
    $target = if ($autoColorBox.Checked) { 'automatic' } else { '#000000' }
    $analysis = Get-ColonColorAnalysis $snapshot $target
    return [pscustomobject]@{ OneNote = $oneNote; Snapshot = $snapshot; Analysis = $analysis; Target = $target }
}

function Get-WordColorFormAnalysis {
    $color = $colorBox.Text.Trim()
    if ($color -notmatch '^#[0-9A-Fa-f]{6}$') { throw 'Enter the word color as #RRGGBB, for example #C00000.' }
    $oneNote = New-Object -ComObject OneNote.Application
    $pageId = Get-CurrentPageId $oneNote
    $snapshot = Get-PageSnapshot $oneNote $pageId
    $regex = New-FindRegex $findBox.Text $caseBox.Checked $wordBox.Checked
    $analysis = Get-WordColorAnalysis $snapshot $regex $color
    return [pscustomobject]@{ OneNote = $oneNote; Snapshot = $snapshot; Analysis = $analysis; Color = $color }
}

function Show-PreviewText($Analysis) {
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add('DRY RUN - no changes made')
    $lines.Add("All matches: $($Analysis.Count)")
    $lines.Add("Matches in hyperlink names: $($Analysis.HyperlinkMatches)")
    $lines.Add("Changed text blocks: $($Analysis.ChangedBlocks)")
    $lines.Add("Page-level outlines to update: $($Analysis.ChangedOutlines)")
    $lines.Add("Unsafe blocks skipped: $($Analysis.SkippedBlocks)")
    $lines.Add('')
    foreach ($item in $Analysis.Preview) { $lines.Add($item); $lines.Add(('-' * 72)) }
    if ($Analysis.ChangedBlocks -gt 20) { $lines.Add('Preview is limited to the first 20 changed text blocks.') }
    if ($Analysis.Count -eq 0) { $lines.Add('No eligible matches were found.') }
    return ($lines -join "`r`n")
}

if ($FunctionsOnly) { return }

if ($env:OS -ne 'Windows_NT') { throw 'This utility requires Windows and desktop OneNote.' }

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[Windows.Forms.Application]::EnableVisualStyles()

function Show-Exception($Exception) {
    $code = '0x{0:X8}' -f ($Exception.HResult -band 0xFFFFFFFFL)
    $message = "Failed stage: $script:stage`r`n`r`nHRESULT: $code`r`n$($Exception.Message)"
    [Windows.Forms.MessageBox]::Show($message, 'OneNote Replace', [Windows.Forms.MessageBoxButtons]::OK, [Windows.Forms.MessageBoxIcon]::Error) | Out-Null
}

$form = New-Object Windows.Forms.Form
$form.Text = 'OneNote Replace v3.5'
$form.StartPosition = 'CenterScreen'
$form.ClientSize = New-Object Drawing.Size(800, 640)
$form.MinimumSize = New-Object Drawing.Size(816, 679)
$icon = Get-AppIcon
$form.Icon = $icon
$form.Font = New-Object Drawing.Font('Segoe UI', 9)

$intro = New-Object Windows.Forms.Label
$intro.Location = New-Object Drawing.Point(18, 14)
$intro.Size = New-Object Drawing.Size(760, 42)
$intro.Text = 'Current page only. Only outlines containing matches are updated. Hyperlink names are included; destinations are preserved.'
$form.Controls.Add($intro)

$findLabel = New-Object Windows.Forms.Label
$findLabel.Location = New-Object Drawing.Point(18, 66)
$findLabel.Size = New-Object Drawing.Size(95, 22)
$findLabel.Text = 'Find:'
$form.Controls.Add($findLabel)
$findBox = New-Object Windows.Forms.TextBox
$findBox.Location = New-Object Drawing.Point(118, 63)
$findBox.Size = New-Object Drawing.Size(660, 25)
$form.Controls.Add($findBox)

$replaceLabel = New-Object Windows.Forms.Label
$replaceLabel.Location = New-Object Drawing.Point(18, 102)
$replaceLabel.Size = New-Object Drawing.Size(95, 22)
$replaceLabel.Text = 'Replace with:'
$form.Controls.Add($replaceLabel)
$replaceBox = New-Object Windows.Forms.TextBox
$replaceBox.Location = New-Object Drawing.Point(118, 99)
$replaceBox.Size = New-Object Drawing.Size(660, 25)
$form.Controls.Add($replaceBox)

$caseBox = New-Object Windows.Forms.CheckBox
$caseBox.Location = New-Object Drawing.Point(118, 136)
$caseBox.Size = New-Object Drawing.Size(135, 24)
$caseBox.Text = 'Case-sensitive'
$form.Controls.Add($caseBox)
$wordBox = New-Object Windows.Forms.CheckBox
$wordBox.Location = New-Object Drawing.Point(270, 136)
$wordBox.Size = New-Object Drawing.Size(145, 24)
$wordBox.Text = 'Whole words only'
$form.Controls.Add($wordBox)
$autoColorBox = New-Object Windows.Forms.CheckBox
$autoColorBox.Location = New-Object Drawing.Point(430, 136)
$autoColorBox.Size = New-Object Drawing.Size(250, 24)
$autoColorBox.Text = 'Colon color: automatic instead of #000000'
$form.Controls.Add($autoColorBox)

$previewButton = New-Object Windows.Forms.Button
$previewButton.Location = New-Object Drawing.Point(18, 172)
$previewButton.Size = New-Object Drawing.Size(135, 35)
$previewButton.Text = 'Preview (dry run)'
$form.Controls.Add($previewButton)
$applyButton = New-Object Windows.Forms.Button
$applyButton.Location = New-Object Drawing.Point(164, 172)
$applyButton.Size = New-Object Drawing.Size(135, 35)
$applyButton.Text = 'Apply replacement'
$form.Controls.Add($applyButton)
$colonButton = New-Object Windows.Forms.Button
$colonButton.Location = New-Object Drawing.Point(310, 172)
$colonButton.Size = New-Object Drawing.Size(160, 35)
$colonButton.Text = 'Preview colon colors'
$form.Controls.Add($colonButton)
$colonApplyButton = New-Object Windows.Forms.Button
$colonApplyButton.Location = New-Object Drawing.Point(480, 172)
$colonApplyButton.Size = New-Object Drawing.Size(150, 35)
$colonApplyButton.Text = 'Reset colon colors'
$form.Controls.Add($colonApplyButton)

$colorLabel = New-Object Windows.Forms.Label
$colorLabel.Location = New-Object Drawing.Point(18, 217)
$colorLabel.Size = New-Object Drawing.Size(60, 22)
$colorLabel.Text = 'Color:'
$form.Controls.Add($colorLabel)
$colorBox = New-Object Windows.Forms.TextBox
$colorBox.Location = New-Object Drawing.Point(80, 214)
$colorBox.Size = New-Object Drawing.Size(100, 25)
$colorBox.Text = '#C00000'
$form.Controls.Add($colorBox)
$wordPreviewButton = New-Object Windows.Forms.Button
$wordPreviewButton.Location = New-Object Drawing.Point(190, 210)
$wordPreviewButton.Size = New-Object Drawing.Size(155, 33)
$wordPreviewButton.Text = 'Preview word color'
$form.Controls.Add($wordPreviewButton)
$wordApplyButton = New-Object Windows.Forms.Button
$wordApplyButton.Location = New-Object Drawing.Point(357, 210)
$wordApplyButton.Size = New-Object Drawing.Size(140, 33)
$wordApplyButton.Text = 'Color words'
$form.Controls.Add($wordApplyButton)

$statusLabel = New-Object Windows.Forms.Label
$statusLabel.Location = New-Object Drawing.Point(18, 250)
$statusLabel.Size = New-Object Drawing.Size(760, 24)
$statusLabel.Text = 'Ready. Use a white page canvas for updates.'
$form.Controls.Add($statusLabel)

$previewBox = New-Object Windows.Forms.TextBox
$previewBox.Location = New-Object Drawing.Point(18, 278)
$previewBox.Size = New-Object Drawing.Size(760, 337)
$previewBox.Anchor = 'Top, Bottom, Left, Right'
$previewBox.Multiline = $true
$previewBox.ReadOnly = $true
$previewBox.ScrollBars = 'Vertical'
$previewBox.Font = New-Object Drawing.Font('Consolas', 9)
$form.Controls.Add($previewBox)

$previewButton.Add_Click({
    try {
        $form.UseWaitCursor = $true
        $bundle = Get-FormAnalysis
        $a = $bundle.Analysis
        $previewBox.Text = (Show-PreviewText $a)
        $statusLabel.Text = "Found $($a.Count) match(es) in $($a.ChangedOutlines) outline(s)."
    }
    catch { Show-Exception $_.Exception }
    finally { $form.UseWaitCursor = $false }
})

$applyButton.Add_Click({
    try {
        $form.UseWaitCursor = $true
        $bundle = Get-FormAnalysis
        $oneNote = $bundle.OneNote
        $snapshot = $bundle.Snapshot
        $a = $bundle.Analysis

        if ($a.Count -eq 0) {
            [Windows.Forms.MessageBox]::Show('No eligible matches were found.', 'OneNote Replace', [Windows.Forms.MessageBoxButtons]::OK, [Windows.Forms.MessageBoxIcon]::Information) | Out-Null
            return
        }

        Assert-WhiteCanvas (Get-CanvasColor) | Out-Null
        Assert-MinimalUpdatePayload $a.UpdateXml $snapshot | Out-Null

        $question = "Replace $($a.Count) occurrence(s) in $($a.ChangedOutlines) outline(s)?`r`n`r`nUse a white page canvas. Hyperlink destinations will remain unchanged. A local XML backup will be created first."
        $answer = [Windows.Forms.MessageBox]::Show($question, 'Confirm replacement', [Windows.Forms.MessageBoxButtons]::YesNo, [Windows.Forms.MessageBoxIcon]::Warning, [Windows.Forms.MessageBoxDefaultButton]::Button2)
        if ($answer -ne [Windows.Forms.DialogResult]::Yes) { return }

        $latestId = Get-CurrentPageId $oneNote
        $latest = Get-PageSnapshot $oneNote $latestId
        Assert-PageUnchanged $snapshot $latest | Out-Null

        $backup = Save-Backup $snapshot
        $script:stage = 'UpdatePageContent with changed outlines only'
        $oneNote.UpdatePageContent($a.UpdateXml, $snapshot.LastModifiedDate, 2, $false)

        $statusLabel.Text = "Applied $($a.Count) replacement(s)."
        $previewBox.Text = "COMPLETED`r`n`r`nAll replacements: $($a.Count)`r`nHyperlink-name replacements: $($a.HyperlinkMatches)`r`nUpdated outlines: $($a.ChangedOutlines)`r`nBackup: $backup"
        [Windows.Forms.MessageBox]::Show("Completed $($a.Count) replacement(s) in $($a.ChangedOutlines) outline(s).`r`n`r`nBackup:`r`n$backup", 'OneNote Replace', [Windows.Forms.MessageBoxButtons]::OK, [Windows.Forms.MessageBoxIcon]::Information) | Out-Null
    }
    catch { Show-Exception $_.Exception }
    finally { $form.UseWaitCursor = $false }
})

$colonButton.Add_Click({
    try {
        $form.UseWaitCursor = $true
        $bundle = Get-ColonFormAnalysis
        $a = $bundle.Analysis
        $previewBox.Text = (Show-PreviewText $a)
        $statusLabel.Text = "Found $($a.Count) colored colon(s) in $($a.ChangedOutlines) outline(s). Target color: $(if ($bundle.Target -eq 'automatic') { 'automatic' } else { '#000000' })."
    }
    catch { Show-Exception $_.Exception }
    finally { $form.UseWaitCursor = $false }
})

$colonApplyButton.Add_Click({
    try {
        $form.UseWaitCursor = $true
        $bundle = Get-ColonFormAnalysis
        $oneNote = $bundle.OneNote
        $snapshot = $bundle.Snapshot
        $a = $bundle.Analysis

        if ($a.Count -eq 0) {
            [Windows.Forms.MessageBox]::Show('No colored colons were found.', 'OneNote Replace', [Windows.Forms.MessageBoxButtons]::OK, [Windows.Forms.MessageBoxIcon]::Information) | Out-Null
            return
        }

        Assert-WhiteCanvas (Get-CanvasColor) | Out-Null
        Assert-MinimalUpdatePayload $a.UpdateXml $snapshot | Out-Null

        $targetLabel = if ($bundle.Target -eq 'automatic') { 'automatic color' } else { '#000000' }
        $question = "Reset $($a.Count) colon(s) to $targetLabel in $($a.ChangedOutlines) outline(s)?`r`n`r`nUse a white page canvas. Paragraph formatting and hyperlink destinations remain unchanged. A local XML backup will be created first."
        $answer = [Windows.Forms.MessageBox]::Show($question, 'Confirm colon color reset', [Windows.Forms.MessageBoxButtons]::YesNo, [Windows.Forms.MessageBoxIcon]::Warning, [Windows.Forms.MessageBoxDefaultButton]::Button2)
        if ($answer -ne [Windows.Forms.DialogResult]::Yes) { return }

        $latestId = Get-CurrentPageId $oneNote
        $latest = Get-PageSnapshot $oneNote $latestId
        Assert-PageUnchanged $snapshot $latest | Out-Null

        $backup = Save-Backup $snapshot
        $script:stage = 'UpdatePageContent with changed outlines only'
        $oneNote.UpdatePageContent($a.UpdateXml, $snapshot.LastModifiedDate, 2, $false)

        $statusLabel.Text = "Reset $($a.Count) colon(s)."
        $previewBox.Text = "COMPLETED`r`n`r`nColons reset: $($a.Count)`r`nTarget color: $targetLabel`r`nUpdated outlines: $($a.ChangedOutlines)`r`nBackup: $backup"
        [Windows.Forms.MessageBox]::Show("Reset $($a.Count) colon(s) in $($a.ChangedOutlines) outline(s).`r`n`r`nBackup:`r`n$backup", 'OneNote Replace', [Windows.Forms.MessageBoxButtons]::OK, [Windows.Forms.MessageBoxIcon]::Information) | Out-Null
    }
    catch { Show-Exception $_.Exception }
    finally { $form.UseWaitCursor = $false }
})

$wordPreviewButton.Add_Click({
    try {
        $form.UseWaitCursor = $true
        $bundle = Get-WordColorFormAnalysis
        $a = $bundle.Analysis
        $previewBox.Text = (Show-PreviewText $a)
        $statusLabel.Text = "Found $($a.Count) word(s) to color $($bundle.Color) in $($a.ChangedOutlines) outline(s)."
    }
    catch { Show-Exception $_.Exception }
    finally { $form.UseWaitCursor = $false }
})

$wordApplyButton.Add_Click({
    try {
        $form.UseWaitCursor = $true
        $bundle = Get-WordColorFormAnalysis
        $oneNote = $bundle.OneNote
        $snapshot = $bundle.Snapshot
        $a = $bundle.Analysis

        if ($a.Count -eq 0) {
            [Windows.Forms.MessageBox]::Show('No words matched the Find text.', 'OneNote Replace', [Windows.Forms.MessageBoxButtons]::OK, [Windows.Forms.MessageBoxIcon]::Information) | Out-Null
            return
        }

        Assert-WhiteCanvas (Get-CanvasColor) | Out-Null
        Assert-MinimalUpdatePayload $a.UpdateXml $snapshot | Out-Null

        $question = "Color $($a.Count) word(s) as $($bundle.Color) in $($a.ChangedOutlines) outline(s)?`r`n`r`nUse a white page canvas. Adjacent text, emphasis, and hyperlink destinations remain unchanged. A local XML backup will be created first."
        $answer = [Windows.Forms.MessageBox]::Show($question, 'Confirm word coloring', [Windows.Forms.MessageBoxButtons]::YesNo, [Windows.Forms.MessageBoxIcon]::Warning, [Windows.Forms.MessageBoxDefaultButton]::Button2)
        if ($answer -ne [Windows.Forms.DialogResult]::Yes) { return }

        $latestId = Get-CurrentPageId $oneNote
        $latest = Get-PageSnapshot $oneNote $latestId
        Assert-PageUnchanged $snapshot $latest | Out-Null

        $backup = Save-Backup $snapshot
        $script:stage = 'UpdatePageContent with changed outlines only'
        $oneNote.UpdatePageContent($a.UpdateXml, $snapshot.LastModifiedDate, 2, $false)

        $statusLabel.Text = "Colored $($a.Count) word(s)."
        $previewBox.Text = "COMPLETED`r`n`r`nWords colored: $($a.Count)`r`nColor: $($bundle.Color)`r`nUpdated outlines: $($a.ChangedOutlines)`r`nBackup: $backup"
        [Windows.Forms.MessageBox]::Show("Colored $($a.Count) word(s) in $($a.ChangedOutlines) outline(s).`r`n`r`nBackup:`r`n$backup", 'OneNote Replace', [Windows.Forms.MessageBoxButtons]::OK, [Windows.Forms.MessageBoxIcon]::Information) | Out-Null
    }
    catch { Show-Exception $_.Exception }
    finally { $form.UseWaitCursor = $false }
})

$form.Add_Shown({ $findBox.Focus() })
try { [void]$form.ShowDialog() } finally { $form.Dispose(); $icon.Dispose() }
