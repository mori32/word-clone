# Check a Word-confirmed A2 baseline and the corresponding A7 download in desktop Word.
param(
    [Parameter(Mandatory)][string] $Baseline,
    [Parameter(Mandatory)][string] $BaselineReport,
    [Parameter(Mandatory)][string] $Download,
    [Parameter(Mandatory)][string] $Report
)

$ErrorActionPreference = 'Stop'
$Baseline = (Resolve-Path -LiteralPath $Baseline).ProviderPath
$Download = (Resolve-Path -LiteralPath $Download).ProviderPath
$Report = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Report)
if ($Baseline -eq $Download -or (Test-Path -LiteralPath $Report)) {
    throw 'Use separate baseline and download files, and an unused report path.'
}

$reference = Get-Content -LiteralPath $BaselineReport -Raw -Encoding utf8 | ConvertFrom-Json
$sourceHash = (Get-FileHash -Algorithm SHA256 -LiteralPath $Baseline).Hash
if ($reference.pages -ne 200 -or $reference.sha256 -ne $sourceHash) {
    throw 'The baseline must match the A2 report for a 200-page document.'
}
$needle = '試運転を終えた'
$insert = '本日の'
if ($reference.editAt -ne $needle -or $reference.insertWithIme -ne $insert) {
    throw 'The A2 report does not identify the expected A7 edit.'
}
if ($null -eq [Type]::GetTypeFromProgID('Word.Application', $false)) {
    throw 'Desktop Word is not registered on this computer.'
}

function Get-WordSnapshot($Word, [string] $Path, [string] $Anchor) {
    $missing = [Type]::Missing
    $doc = $null
    try {
        # ReadOnly = true, AddToRecentFiles = false, Visible = false, OpenAndRepair = false.
        $doc = $Word.Documents.Open($Path, $false, $true, $false, $missing, $missing,
            $missing, $missing, $missing, $missing, $missing, $false, $missing, $false)
        $doc.Repaginate()
        $content = [string] $doc.Content.Text
        $offset = $content.IndexOf($Anchor, [StringComparison]::Ordinal)
        if ($offset -lt 1 -or $offset -ne $content.LastIndexOf($Anchor, [StringComparison]::Ordinal)) {
            throw "The edit marker was not found exactly once in Word: $Path"
        }
        $startOfEdit = $doc.Content.Start + $offset
        $endOfEdit = $startOfEdit + $Anchor.Length
        $neighbors = @(
            foreach ($position in ($startOfEdit - 1), $endOfEdit) {
                $range = $doc.Range([int] $position, [int] ($position + 1))
                [ordered]@{
                    text = [string] $range.Text
                    font = [string] $range.Font.Name
                    eastAsiaFont = [string] $range.Font.NameFarEast
                    size = [double] $range.Font.Size
                    bold = [int] $range.Font.Bold
                    italic = [int] $range.Font.Italic
                }
            }
        )
        # The A2 generator places the title, first body paragraph, and first bullet here.
        $styles = @(
            foreach ($index in 1, 2, 6) {
                $paragraph = $doc.Paragraphs.Item($index)
                [ordered]@{
                    paragraph = $index
                    style = [string] $paragraph.Style.NameLocal
                    listType = [int] $paragraph.Range.ListFormat.ListType
                }
            }
        )
        return [pscustomobject]@{
            text = $content
            markerOffset = $offset
            pages = $doc.ComputeStatistics(2)
            paragraphCount = $doc.Paragraphs.Count
            neighbors = $neighbors
            styles = $styles
        }
    } finally {
        if ($null -ne $doc) { $doc.Close(0) }
    }
}

$word = $null
$canQuit = $false
try {
    $word = New-Object -ComObject Word.Application
    if ($word.Documents.Count -ne 0) {
        throw 'Word already has documents open. Run this check in a separate Word session.'
    }
    $canQuit = $true
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $word.AutomationSecurity = 3
    $source = Get-WordSnapshot $word $Baseline $needle
    $saved = Get-WordSnapshot $word $Download ($insert + $needle)

    if ($source.pages -ne 200) { throw "Word now counts $($source.pages) pages in the baseline." }
    if ($saved.text -cne $source.text.Insert($source.markerOffset, $insert) -or
        $saved.paragraphCount -ne $source.paragraphCount) {
        throw 'Word did not show exactly the expected single insertion.'
    }
    if (($source.neighbors | ConvertTo-Json -Compress -Depth 4) -cne ($saved.neighbors | ConvertTo-Json -Compress -Depth 4) -or
        ($source.styles | ConvertTo-Json -Compress -Depth 4) -cne ($saved.styles | ConvertTo-Json -Compress -Depth 4)) {
        throw 'The font, run formatting, or paragraph/list style probes in Word differ.'
    }

    $entry = [ordered]@{
        sourceSha256 = $sourceHash
        outputSha256 = (Get-FileHash -Algorithm SHA256 -LiteralPath $Download).Hash
        wordBuild = (Get-Item -LiteralPath (Join-Path $word.Path 'WINWORD.EXE')).VersionInfo.FileVersion
        sourcePages = $source.pages
        outputPages = $saved.pages
        expectedEdit = $insert + $needle
        matchingParagraphStyles = $saved.styles
        matchingCharacterFormatting = $saved.neighbors
    }
    $json = $entry | ConvertTo-Json -Depth 5
    [IO.File]::WriteAllText($Report, $json + [Environment]::NewLine, [Text.UTF8Encoding]::new($false))
    $json
} finally {
    if ($canQuit) { $word.Quit(0) }
}
