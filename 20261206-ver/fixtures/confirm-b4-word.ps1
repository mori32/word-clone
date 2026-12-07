param(
    [Parameter(Mandatory, ParameterSetName='Capture')][string] $CaptureTo,
    [Parameter(Mandatory, ParameterSetName='Paste')][string] $PasteFrom
)

$ErrorActionPreference = 'Stop'
if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') { throw 'Run PowerShell with -STA.' }
Add-Type -AssemblyName System.Windows.Forms
$set = $PSCmdlet.ParameterSetName
$priorClipboard = [Windows.Forms.Clipboard]::GetDataObject()
$clipboardChanged = $false
$word = $null
$doc = $null
$canQuit = $false
$utf8 = [Text.UTF8Encoding]::new($false)

function New-HtmlClipboard([string] $Fragment) {
    $before = '<html><body><!--StartFragment-->'
    $after = '<!--EndFragment--></body></html>'
    $layout = "Version:1.0`r`nStartHTML:{0:D10}`r`nEndHTML:{1:D10}`r`nStartFragment:{2:D10}`r`nEndFragment:{3:D10}`r`n"
    $startHtml = $utf8.GetByteCount(($layout -f 0,0,0,0))
    $startFragment = $startHtml + $utf8.GetByteCount($before)
    $endFragment = $startFragment + $utf8.GetByteCount($Fragment)
    $endHtml = $endFragment + $utf8.GetByteCount($after)
    ($layout -f $startHtml,$endHtml,$startFragment,$endFragment) + $before + $Fragment + $after
}

try {
    $word = New-Object -ComObject Word.Application
    if ($word.Documents.Count -ne 0) { throw 'Word already has other documents open.' }
    $canQuit = $true
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $word.AutomationSecurity = 3
    $doc = $word.Documents.Add()

    if ($set -eq 'Capture') {
        if (Test-Path -LiteralPath $CaptureTo) { throw 'Choose a new capture path.' }
        $doc.Content.Text = "契約見出し`r前日本後`r箇条書き"
        $doc.Paragraphs.Item(1).Range.Style = -3  # wdStyleHeading2
        $sample = $doc.Paragraphs.Item(2).Range
        $marked = $doc.Range($sample.Start + 1, $sample.Start + 3)
        $marked.Font.Bold = -1
        $marked.Font.Italic = -1
        $doc.Paragraphs.Item(3).Range.ListFormat.ApplyBulletDefault()
        $clipboardChanged = $true
        $doc.Content.Copy()
        $clipboard = [Windows.Forms.Clipboard]::GetText([Windows.Forms.TextDataFormat]::Html)
        $htmlStart = $clipboard.IndexOf('<html', [StringComparison]::OrdinalIgnoreCase)
        if ($htmlStart -lt 0) { throw 'Word did not provide HTML clipboard data.' }
        [IO.File]::WriteAllText($CaptureTo, $clipboard.Substring($htmlStart), $utf8)
        "Captured Word HTML for $($doc.Paragraphs.Count) paragraphs."
    } else {
        $fragment = [IO.File]::ReadAllText((Resolve-Path -LiteralPath $PasteFrom).ProviderPath)
        $payload = New-HtmlClipboard $fragment
        $clipboardChanged = $true
        [Windows.Forms.Clipboard]::SetText($payload, [Windows.Forms.TextDataFormat]::Html)
        $missing = [Type]::Missing
        $doc.Range(0, 0).PasteSpecial($missing, $false, $missing, $false, 10)
        $heading = $doc.Paragraphs.Item(1).Range
        $sample = $doc.Paragraphs.Item(2).Range
        $list = $doc.Paragraphs.Item(3).Range
        $listFormat = $list.ListFormat
        $numberStyle = [int] $listFormat.ListTemplate.ListLevels.Item($listFormat.ListLevelNumber).NumberStyle
        $marked = $doc.Range($sample.Start + 1, $sample.Start + 3)
        $left = $doc.Range($sample.Start, $sample.Start + 1)
        $right = $doc.Range($sample.Start + 3, $sample.Start + 4)
        if ($heading.Text.Trim() -cne '契約見出し' -or [int] $heading.ParagraphFormat.OutlineLevel -ne 2 -or
            $list.Text.Trim() -cne '箇条書き' -or $numberStyle -ne 23 -or
            $marked.Text -cne '日本' -or $marked.Font.Bold -ne -1 -or $marked.Font.Italic -ne -1 -or
            $left.Text -cne '前' -or $right.Text -cne '後' -or $left.Font.Bold -ne 0 -or $right.Font.Italic -ne 0) {
            throw "Word pasted heading '$($heading.Text.Trim())' at outline $($heading.ParagraphFormat.OutlineLevel), list '$($list.Text.Trim())' with numbering style $numberStyle, and '$($marked.Text)' with bold=$($marked.Font.Bold), italic=$($marked.Font.Italic)."
        }
        [ordered]@{
            wordBuild = (Get-Item -LiteralPath (Join-Path $word.Path 'WINWORD.EXE')).VersionInfo.FileVersion
            headingStyle = [string] $heading.Style.NameLocal
            outlineLevel = [int] $heading.ParagraphFormat.OutlineLevel
            listType = [int] $list.ListFormat.ListType
            bulletNumberStyle = $numberStyle
            boldAndItalic = $marked.Text
        } | ConvertTo-Json
    }
} finally {
    try {
        if ($clipboardChanged) {
            if ($null -eq $priorClipboard) { [Windows.Forms.Clipboard]::Clear() }
            else { [Windows.Forms.Clipboard]::SetDataObject($priorClipboard, $true, 5, 35) }
        }
    } finally {
        try { if ($null -ne $doc) { $doc.Close(0) } }
        finally { if ($canQuit) { $word.Quit(0) } }
    }
}
