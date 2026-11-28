#requires -version 5.1
# Unit tests for the OneNote Replace minimal-outline engine.
# Runs without OneNote and without Windows Forms: the source is dot-sourced with -FunctionsOnly.
param(
    [switch]$Quiet
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$script:passed = 0
$script:failed = 0
$script:failures = New-Object System.Collections.Generic.List[string]

. (Join-Path (Split-Path -Parent $PSScriptRoot) 'src\OneNoteReplace.ps1') -FunctionsOnly

function Assert-Equal($Expected, $Actual, [string]$Message) {
    if ("$Expected" -ne "$Actual") { throw "$Message (expected [$Expected], got [$Actual])" }
}

function Assert-True($Condition, [string]$Message) {
    if (-not $Condition) { throw $Message }
}

function Assert-False($Condition, [string]$Message) {
    if ($Condition) { throw $Message }
}

function Assert-Match([string]$Text, [string]$Pattern, [string]$Message) {
    if ($Text -notmatch $Pattern) { throw "$Message (no match for [$Pattern] in [$Text])" }
}

function Assert-NotMatch([string]$Text, [string]$Pattern, [string]$Message) {
    if ($Text -match $Pattern) { throw "$Message (unexpected match for [$Pattern] in [$Text])" }
}

function Assert-Throws([scriptblock]$Body, [string]$Pattern, [string]$Message) {
    $threw = $false
    try { & $Body | Out-Null }
    catch {
        $threw = $true
        if ($Pattern -and $_.Exception.Message -notmatch $Pattern) {
            throw "$Message (message [$($_.Exception.Message)] did not match [$Pattern])"
        }
    }
    if (-not $threw) { throw "$Message (no exception was thrown)" }
}

function Test-Case([string]$Name, [scriptblock]$Body) {
    try {
        & $Body
        $script:passed++
        if (-not $Quiet) { Write-Host "PASS  $Name" }
    }
    catch {
        $script:failed++
        $script:failures.Add("$Name :: $($_.Exception.Message)")
        Write-Host "FAIL  $Name"
        Write-Host "      $($_.Exception.Message)"
    }
}

function Get-OutlineIds([string]$UpdateXml) {
    $document = New-Object System.Xml.XmlDocument
    $document.LoadXml($UpdateXml)
    $ids = @($document.DocumentElement.ChildNodes | Where-Object { $_.NodeType -eq 'Element' } | ForEach-Object { [string]$_.GetAttribute('objectID') })
    return ,$ids
}

$script:ColonPageXml = @'
<one:Page ID="{PAGE-1}" lastModifiedTime="2026-11-27T12:00:00.000Z" pageLevel="0" xmlns:one="http://schemas.microsoft.com/office/onenote/2013/onenote">
  <one:Title>
    <one:OEChildren>
      <one:OE objectID="{OE-T}">
        <one:T><![CDATA[<span style='color:#C00000'>:</span> Page title colon]]></one:T>
      </one:OE>
    </one:OEChildren>
  </one:Title>
  <one:Outline objectID="{OUT-A}">
    <one:OEChildren>
      <one:OE objectID="{OE-1}" alignment="left">
        <one:T><![CDATA[<span style='font-family:"Century Schoolbook"'>Heading</span><span style='color:#C00000'>:</span> body text]]></one:T>
      </one:OE>
      <one:OE objectID="{OE-2}">
        <one:T><![CDATA[See <a href="https://example.com/a">Reference note</a> for details]]></one:T>
      </one:OE>
    </one:OEChildren>
  </one:Outline>
  <one:Outline objectID="{OUT-B}">
    <one:OEChildren>
      <one:OE objectID="{OE-3}">
        <one:T><![CDATA[Untouched paragraph with a plain colon: here]]></one:T>
      </one:OE>
    </one:OEChildren>
  </one:Outline>
</one:Page>
'@

$script:LinkColonPageXml = @'
<one:Page ID="{PAGE-2}" lastModifiedTime="2026-11-27T12:05:00.000Z" pageLevel="0" xmlns:one="http://schemas.microsoft.com/office/onenote/2013/onenote">
  <one:Outline objectID="{OUT-L}">
    <one:OEChildren>
      <one:OE objectID="{OE-L1}">
        <one:T><![CDATA[Read <a href="https://example.com/document?x=1"><span style='color:#C00000'>:</span> linked note</a> now]]></one:T>
      </one:OE>
    </one:OEChildren>
  </one:Outline>
</one:Page>
'@

$script:PlainPageXml = @'
<one:Page ID="{PAGE-3}" lastModifiedTime="2026-11-27T12:10:00.000Z" pageLevel="0" xmlns:one="http://schemas.microsoft.com/office/onenote/2013/onenote">
  <one:Outline objectID="{OUT-P}">
    <one:OEChildren>
      <one:OE objectID="{OE-P1}">
        <one:T><![CDATA[Automatically colored colon: plain text]]></one:T>
      </one:OE>
    </one:OEChildren>
  </one:Outline>
</one:Page>
'@

$script:ReplacePageXml = @'
<one:Page ID="{PAGE-4}" lastModifiedTime="2026-11-27T12:15:00.000Z" pageLevel="0" xmlns:one="http://schemas.microsoft.com/office/onenote/2013/onenote">
  <one:Outline objectID="{OUT-R}">
    <one:OEChildren>
      <one:OE objectID="{OE-R1}">
        <one:T><![CDATA[<span style='font-family:"Century Schoolbook"'>old words here</span> and <a href="https://example.com/keep">old link name</a>]]></one:T>
      </one:OE>
    </one:OEChildren>
  </one:Outline>
</one:Page>
'@

$script:WordPageXml = @'
<one:Page ID="{PAGE-5}" lastModifiedTime="2026-11-27T12:20:00.000Z" pageLevel="0" xmlns:one="http://schemas.microsoft.com/office/onenote/2013/onenote">
  <one:Outline objectID="{OUT-W}">
    <one:OEChildren>
      <one:OE objectID="{OE-W1}">
        <one:T><![CDATA[<span style='font-family:"Century Schoolbook"'>alpha beta gamma</span>]]></one:T>
      </one:OE>
      <one:OE objectID="{OE-W2}">
        <one:T><![CDATA[<a href="https://example.com/beta/page">beta link</a>]]></one:T>
      </one:OE>
      <one:OE objectID="{OE-W3}">
        <one:T><![CDATA[<b>beta</b> bold and betaplain here]]></one:T>
      </one:OE>
    </one:OEChildren>
  </one:Outline>
  <one:Outline objectID="{OUT-W2}">
    <one:OEChildren>
      <one:OE objectID="{OE-W4}">
        <one:T><![CDATA[Second outline without the word]]></one:T>
      </one:OE>
    </one:OEChildren>
  </one:Outline>
</one:Page>
'@

Test-Case 'FunctionsOnly exposes the engine functions' {
    foreach ($name in 'Reset-ColonColorsInMarkup', 'Add-WordColorInMarkup', 'Assert-MinimalUpdatePayload', 'Assert-WhiteCanvas', 'Save-Backup', 'Assert-PageUnchanged', 'Get-ColonColorAnalysis', 'Get-WordColorAnalysis', 'Analyze-Page', 'New-SnapshotFromXml') {
        Assert-True ($null -ne (Get-Command $name -ErrorAction SilentlyContinue)) "Function $name is not available after -FunctionsOnly"
    }
}

Test-Case 'Colon: colored colon resets to #000000' {
    $snapshot = New-SnapshotFromXml '{PAGE-1}' $script:ColonPageXml
    $analysis = Get-ColonColorAnalysis $snapshot '#000000'
    Assert-Equal 1 $analysis.Count 'Exactly one colored colon should be found'
    Assert-Equal 1 $analysis.ChangedOutlines 'One outline should change'
    Assert-Match $analysis.UpdateXml 'color:#000000' 'The payload should carry the reset color'
    Assert-NotMatch $analysis.UpdateXml '#C00000' 'The old color should not survive'
}

Test-Case 'Colon: font-family and other declarations survive the reset' {
    $snapshot = New-SnapshotFromXml '{PAGE-1}' $script:ColonPageXml
    $analysis = Get-ColonColorAnalysis $snapshot '#000000'
    Assert-Match $analysis.UpdateXml 'font-family:"Century Schoolbook"' 'Century Schoolbook must survive'
    Assert-Match $analysis.UpdateXml 'body text' 'Surrounding text must survive'
    Assert-Match $analysis.UpdateXml 'Heading' 'The preceding run must survive'
}

Test-Case 'Colon: automatic target removes the color declaration' {
    $snapshot = New-SnapshotFromXml '{PAGE-1}' $script:ColonPageXml
    $analysis = Get-ColonColorAnalysis $snapshot 'automatic'
    Assert-Equal 1 $analysis.Count 'One colored colon should be found'
    Assert-NotMatch $analysis.UpdateXml 'color:' 'Automatic mode should drop the color declaration'
    Assert-Match $analysis.UpdateXml '<span>:</span>' 'The span should stay without a style attribute'
}

Test-Case 'Colon: uncolored colon is left alone' {
    $snapshot = New-SnapshotFromXml '{PAGE-3}' $script:PlainPageXml
    $analysis = Get-ColonColorAnalysis $snapshot '#000000'
    Assert-Equal 0 $analysis.Count 'A colon without a color span must not be a match'
    Assert-Equal 0 $analysis.ChangedOutlines 'No outline should change'
}

Test-Case 'Colon: reset is idempotent' {
    $once = Reset-ColonColorsInMarkup '<span style=''color:#C00000''>:</span> note' '#000000'
    Assert-Equal 1 $once.Count 'The first pass should reset one colon'
    $twice = Reset-ColonColorsInMarkup $once.Content '#000000'
    Assert-Equal 0 $twice.Count 'A second pass must find nothing'
    Assert-Equal $once.Content $twice.Content 'The second pass must not change the markup'
}

Test-Case 'Colon: hyperlink destination is preserved' {
    $snapshot = New-SnapshotFromXml '{PAGE-2}' $script:LinkColonPageXml
    $analysis = Get-ColonColorAnalysis $snapshot '#000000'
    Assert-Equal 1 $analysis.Count 'One colored colon inside the link should be found'
    Assert-Equal 1 $analysis.HyperlinkMatches 'The colon sits inside a hyperlink name'
    Assert-Match $analysis.UpdateXml 'href="https://example.com/document\?x=1"' 'The destination must survive byte for byte'
    Assert-Match $analysis.UpdateXml 'linked note' 'The visible link name must survive'
}

Test-Case 'Colon: payload lists only outlines that contain matches' {
    $snapshot = New-SnapshotFromXml '{PAGE-1}' $script:ColonPageXml
    $analysis = Get-ColonColorAnalysis $snapshot '#000000'
    $ids = Get-OutlineIds $analysis.UpdateXml
    Assert-Equal 1 $ids.Count 'The payload should hold one outline'
    Assert-Equal '{OUT-A}' $ids[0] 'Only outline A should be submitted'
    Assert-NotMatch $analysis.UpdateXml '{OUT-B}' 'Outline B must not be submitted'
    Assert-NotMatch $analysis.UpdateXml 'Untouched paragraph' 'Untouched text must not be submitted'
    Assert-NotMatch $analysis.UpdateXml 'Page title colon' 'The page title must not be submitted'
}

Test-Case 'Colon: payload root carries the page ID only' {
    $snapshot = New-SnapshotFromXml '{PAGE-1}' $script:ColonPageXml
    $analysis = Get-ColonColorAnalysis $snapshot '#000000'
    $document = New-Object System.Xml.XmlDocument
    $document.LoadXml($analysis.UpdateXml)
    $attributes = @($document.DocumentElement.Attributes | Where-Object { $_.Prefix -ne 'xmlns' -and $_.Name -ne 'xmlns' })
    Assert-Equal 1 $attributes.Count 'The page element should carry a single attribute'
    Assert-Equal 'ID' $attributes[0].Name 'The only attribute should be ID'
    Assert-Equal '{PAGE-1}' $attributes[0].Value 'The page ID should identify the previewed page'
}

Test-Case 'Payload validator accepts the generated colon payload' {
    $snapshot = New-SnapshotFromXml '{PAGE-1}' $script:ColonPageXml
    $analysis = Get-ColonColorAnalysis $snapshot '#000000'
    Assert-True (Assert-MinimalUpdatePayload $analysis.UpdateXml $snapshot) 'The generated payload should validate'
}

Test-Case 'Payload validator refuses a full-page payload' {
    $snapshot = New-SnapshotFromXml '{PAGE-1}' $script:ColonPageXml
    Assert-Throws { Assert-MinimalUpdatePayload $script:ColonPageXml $snapshot } 'full-page' 'A full page snapshot must be refused'
}

Test-Case 'Payload validator refuses an unchanged outline' {
    $snapshot = New-SnapshotFromXml '{PAGE-1}' $script:ColonPageXml
    $document = $snapshot.Document
    $manager = New-Object System.Xml.XmlNamespaceManager($document.NameTable)
    $manager.AddNamespace('one', [string]$document.DocumentElement.NamespaceURI)
    $unchanged = $document.SelectSingleNode('//one:Outline[@objectID="{OUT-B}"]', $manager)
    $payload = New-MinimalUpdateXml $snapshot @($unchanged)
    Assert-Throws { Assert-MinimalUpdatePayload $payload $snapshot } 'unchanged' 'An outline without a change must be refused'
}

Test-Case 'Payload validator refuses an outline from another page' {
    $snapshot = New-SnapshotFromXml '{PAGE-1}' $script:ColonPageXml
    $payload = '<one:Page ID="{PAGE-1}" xmlns:one="http://schemas.microsoft.com/office/onenote/2013/onenote"><one:Outline objectID="{OUT-Z}"><one:OEChildren><one:OE><one:T><![CDATA[x]]></one:T></one:OE></one:OEChildren></one:Outline></one:Page>'
    Assert-Throws { Assert-MinimalUpdatePayload $payload $snapshot } 'not on the previewed page' 'An unknown outline must be refused'
}

Test-Case 'Payload validator refuses a payload for another page' {
    $snapshot = New-SnapshotFromXml '{PAGE-1}' $script:ColonPageXml
    $payload = '<one:Page ID="{PAGE-9}" xmlns:one="http://schemas.microsoft.com/office/onenote/2013/onenote"><one:Outline objectID="{OUT-A}"><one:OEChildren><one:OE><one:T><![CDATA[x]]></one:T></one:OE></one:OEChildren></one:Outline></one:Page>'
    Assert-Throws { Assert-MinimalUpdatePayload $payload $snapshot } 'not the previewed page' 'A payload for another page must be refused'
}

Test-Case 'Canvas guard refuses a dark canvas' {
    Assert-Throws { Assert-WhiteCanvas '#1F1F1F' } 'dark' 'A dark canvas must be refused'
    Assert-Throws { Assert-WhiteCanvas 'black' } 'dark' 'A named dark canvas must be refused'
    Assert-Equal 'Dark' (Test-WhiteCanvas '#000000') 'Black should classify as dark'
}

Test-Case 'Canvas guard accepts white and warns when unknown' {
    $white = Assert-WhiteCanvas '#FFFFFF'
    Assert-Equal 'White' $white.State 'White should be accepted'
    Assert-False $white.Warning 'White should not warn'
    Assert-Equal 'White' (Test-WhiteCanvas '#fafafa') 'Near white should classify as white'
    $unknown = & { $WarningPreference = 'SilentlyContinue'; Assert-WhiteCanvas 'unknown' }
    Assert-Equal 'Unknown' $unknown.State 'Unknown should not be treated as white'
    Assert-True $unknown.Warning 'Unknown should warn the operator'
}

Test-Case 'Backup is written before the write and matches the page XML' {
    $snapshot = New-SnapshotFromXml '{PAGE-1}' $script:ColonPageXml
    $folder = Join-Path ([IO.Path]::GetTempPath()) ('onr-test-' + [Guid]::NewGuid().ToString('N'))
    try {
        $path = Save-Backup $snapshot $folder
        Assert-True ([IO.File]::Exists($path)) 'The backup file must exist'
        Assert-Equal $script:ColonPageXml ([IO.File]::ReadAllText($path)) 'The backup must hold the page XML'
        Assert-Match ([IO.Path]::GetFileName($path)) '^\d{8}-\d{6}-\d{3}-_PAGE-1_\.xml$' 'The backup name should carry a timestamp and the page ID'
    }
    finally {
        if ([IO.Directory]::Exists($folder)) { [IO.Directory]::Delete($folder, $true) }
    }
}

Test-Case 'Page change between preview and apply aborts the write' {
    $snapshot = New-SnapshotFromXml '{PAGE-1}' $script:ColonPageXml
    $movedXml = $script:ColonPageXml.Replace('lastModifiedTime="2026-11-27T12:00:00.000Z"', 'lastModifiedTime="2026-11-27T12:00:09.000Z"')
    $moved = New-SnapshotFromXml '{PAGE-1}' $movedXml
    Assert-Throws { Assert-PageUnchanged $snapshot $moved } 'page changed' 'A modified page must abort the write'
    $other = New-SnapshotFromXml '{PAGE-9}' $script:ColonPageXml
    Assert-Throws { Assert-PageUnchanged $snapshot $other } 'viewed page changed' 'A different viewed page must abort the write'
}

Test-Case 'Unchanged page passes the page-change gate' {
    $snapshot = New-SnapshotFromXml '{PAGE-1}' $script:ColonPageXml
    $latest = New-SnapshotFromXml '{PAGE-1}' $script:ColonPageXml
    Assert-True (Assert-PageUnchanged $snapshot $latest) 'An identical page should pass'
}

Test-Case 'Replace: hyperlink name changes and the destination stays' {
    $snapshot = New-SnapshotFromXml '{PAGE-4}' $script:ReplacePageXml
    $regex = New-FindRegex 'old' $false $false
    $analysis = Analyze-Page $snapshot $regex 'new'
    Assert-Equal 2 $analysis.Count 'Both visible occurrences should match'
    Assert-Equal 1 $analysis.HyperlinkMatches 'One match sits inside a hyperlink name'
    Assert-Match $analysis.UpdateXml 'href="https://example.com/keep"' 'The destination must survive'
    Assert-Match $analysis.UpdateXml 'new link name' 'The visible link name should change'
    Assert-NotMatch $analysis.UpdateXml 'old link name' 'The old link name should be gone'
}

Test-Case 'Replace: Century Schoolbook survives a replacement' {
    $snapshot = New-SnapshotFromXml '{PAGE-4}' $script:ReplacePageXml
    $regex = New-FindRegex 'words' $false $false
    $analysis = Analyze-Page $snapshot $regex 'terms'
    Assert-Equal 1 $analysis.Count 'One occurrence should match'
    Assert-Match $analysis.UpdateXml 'font-family:"Century Schoolbook"' 'Century Schoolbook must survive'
    Assert-Match $analysis.UpdateXml 'terms' 'The replacement text should appear'
    Assert-Equal '{OUT-R}' (Get-OutlineIds $analysis.UpdateXml)[0] 'Only the changed outline should be submitted'
}

Test-Case 'Replace: no match produces no outlines and no writable payload' {
    $snapshot = New-SnapshotFromXml '{PAGE-4}' $script:ReplacePageXml
    $regex = New-FindRegex 'absent' $false $false
    $analysis = Analyze-Page $snapshot $regex 'x'
    Assert-Equal 0 $analysis.Count 'Nothing should match'
    Assert-Equal 0 (Get-OutlineIds $analysis.UpdateXml).Count 'The payload should hold no outlines'
    Assert-Throws { Assert-MinimalUpdatePayload $analysis.UpdateXml $snapshot } 'no outlines' 'An empty payload must be refused'
}

Test-Case 'Word: only the selected words are colored' {
    $snapshot = New-SnapshotFromXml '{PAGE-5}' $script:WordPageXml
    $regex = New-FindRegex 'beta' $false $true
    $analysis = Get-WordColorAnalysis $snapshot $regex '#C00000'
    Assert-Equal 3 $analysis.Count 'Three whole-word matches should be found'
    Assert-Equal 1 $analysis.ChangedOutlines 'One outline should change'
    Assert-Match $analysis.UpdateXml 'alpha <span style="color:#c00000">beta</span> gamma' 'Only the middle word should be wrapped'
}

Test-Case 'Word: adjacent runs and emphasis stay byte-identical' {
    $result = Add-WordColorInMarkup '<b>beta</b> bold and betaplain here' (New-FindRegex 'beta' $false $true) '#C00000'
    Assert-Equal 1 $result.Count 'Only the standalone bold word should match'
    Assert-Match $result.Content '^<b><span style="color:#c00000">beta</span></b> bold and betaplain here$' 'The bold tags and the neighbouring text must not change'
}

Test-Case 'Word: hyperlink destination is preserved' {
    $snapshot = New-SnapshotFromXml '{PAGE-5}' $script:WordPageXml
    $regex = New-FindRegex 'beta' $false $true
    $analysis = Get-WordColorAnalysis $snapshot $regex '#C00000'
    Assert-Equal 1 $analysis.HyperlinkMatches 'The link name match should be counted'
    Assert-Match $analysis.UpdateXml 'href="https://example.com/beta/page"' 'The destination must survive, including the matching word in the URL'
    Assert-Match $analysis.UpdateXml '<a href="https://example.com/beta/page"><span style="color:#c00000">beta</span> link</a>' 'The link name should be colored inside the anchor'
}

Test-Case 'Word: an already colored word is not wrapped again' {
    $once = Add-WordColorInMarkup 'alpha beta gamma' (New-FindRegex 'beta' $false $true) '#C00000'
    Assert-Equal 1 $once.Count 'The first pass should color one word'
    $twice = Add-WordColorInMarkup $once.Content (New-FindRegex 'beta' $false $true) '#C00000'
    Assert-Equal 0 $twice.Count 'A second pass must find nothing to color'
    Assert-Equal $once.Content $twice.Content 'The second pass must not change the markup'
}

Test-Case 'Word: a word inside an attribute is not colored' {
    $result = Add-WordColorInMarkup '<a href="https://example.com/beta">gamma</a>' (New-FindRegex 'beta' $false $true) '#C00000'
    Assert-Equal 0 $result.Count 'URL text must not be treated as visible text'
    Assert-Equal '<a href="https://example.com/beta">gamma</a>' $result.Content 'The markup must stay unchanged'
}

Test-Case 'Word: payload lists only outlines that contain matches' {
    $snapshot = New-SnapshotFromXml '{PAGE-5}' $script:WordPageXml
    $regex = New-FindRegex 'beta' $false $true
    $analysis = Get-WordColorAnalysis $snapshot $regex '#C00000'
    $ids = Get-OutlineIds $analysis.UpdateXml
    Assert-Equal 1 $ids.Count 'The payload should hold one outline'
    Assert-Equal '{OUT-W}' $ids[0] 'Only the changed outline should be submitted'
    Assert-NotMatch $analysis.UpdateXml 'Second outline without the word' 'The unrelated outline must not be submitted'
    Assert-True (Assert-MinimalUpdatePayload $analysis.UpdateXml $snapshot) 'The word color payload should validate'
}

Test-Case 'Word: Century Schoolbook survives the coloring' {
    $snapshot = New-SnapshotFromXml '{PAGE-5}' $script:WordPageXml
    $regex = New-FindRegex 'beta' $false $true
    $analysis = Get-WordColorAnalysis $snapshot $regex '#C00000'
    Assert-Match $analysis.UpdateXml 'font-family:"Century Schoolbook"' 'Century Schoolbook must survive'
    Assert-Match $analysis.UpdateXml 'alpha' 'The paragraph text must stay'
    Assert-Match $analysis.UpdateXml 'gamma' 'The paragraph text must stay'
}

Test-Case 'Word: an invalid color is rejected and shorthand expands' {
    $snapshot = New-SnapshotFromXml '{PAGE-5}' $script:WordPageXml
    $regex = New-FindRegex 'beta' $false $true
    Assert-Throws { Get-WordColorAnalysis $snapshot $regex 'red' } 'RRGGBB' 'A named color must be refused'
    Assert-Throws { Get-WordColorAnalysis $snapshot $regex '#12345' } 'RRGGBB' 'A malformed color must be refused'
    $short = Get-WordColorAnalysis (New-SnapshotFromXml '{PAGE-5}' $script:WordPageXml) $regex '#C00'
    Assert-Match $short.UpdateXml 'color:#cc0000' 'Shorthand #C00 should expand to #cc0000'
}

Write-Host ''
Write-Host ("Tests passed: $($script:passed)  failed: $($script:failed)")
if ($script:failed -gt 0) {
    Write-Host 'Failures:'
    foreach ($failure in $script:failures) { Write-Host "  $failure" }
    exit 1
}
exit 0
