param(
    [Parameter(Mandatory)][string] $Baseline,
    [Parameter(Mandatory)][string] $Objects,
    [Parameter(Mandatory)][string] $Report
)

$ErrorActionPreference = 'Stop'
$baselinePath = (Resolve-Path -LiteralPath $Baseline).ProviderPath
$objectsPath = (Resolve-Path -LiteralPath $Objects).ProviderPath
$reportPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Report)
if (Test-Path -LiteralPath $reportPath) { throw 'Choose a new report path.' }
$word = New-Object -ComObject Word.Application
if ($word.Documents.Count -ne 0) { throw 'Word already has other documents open.' }
$word.Visible = $false
$word.DisplayAlerts = 0
$word.AutomationSecurity = 3
$doc = $null
try {
    $doc = $word.Documents.Open($baselinePath, $false, $true)
    $doc.Repaginate()
    $pages = $doc.ComputeStatistics(2) # wdStatisticPages
    $landmarks = foreach ($number in (1, 100, 150, $pages | Select-Object -Unique)) {
        if ($number -gt $pages) { continue }
        $first = $doc.GoTo(1, 1, $number) # wdGoToPage, wdGoToAbsolute
        $first.Select()
        $null = $word.Selection.EndKey(5, 1) # wdLine, wdExtend
        [ordered]@{page = $number; startPosition = $first.Start; firstLine = $word.Selection.Range.Text.Trim()}
    }
    $marker = $doc.Content.Duplicate
    if (-not $marker.Find.Execute('試運転を終えた')) { throw 'The A2 comparison paragraph is missing.' }
    $paragraphStart = $marker.Paragraphs.Item(1).Range.Start
    $doc.Range($paragraphStart, $paragraphStart).Select()
    $null = $word.Selection.EndKey(5, 1)
    $commonParagraphFirstLine = $word.Selection.Range.Text.Trim()
    $doc.Close(0)
    $doc = $word.Documents.Open($objectsPath, $false, $true)
    $doc.Repaginate()
    $table = $doc.Tables.Item(1)
    $image = $doc.InlineShapes.Item(1)
    $objectStats = [ordered]@{
        tableColumnsPt = @($table.Columns.Item(1).Width, $table.Columns.Item(2).Width)
        tablePage = $table.Range.Information(3) # wdActiveEndPageNumber
        imagePage = $image.Range.Information(3)
        imageWidthPt = $image.Width
        imageHeightPt = $image.Height
    }
    $entry = [ordered]@{
        wordBuild = (Get-Item -LiteralPath (Join-Path $word.Path 'WINWORD.EXE')).VersionInfo.FileVersion
        pages = $pages
        commonParagraphFirstLine = $commonParagraphFirstLine
        landmarks = $landmarks
        objects = $objectStats
    }
    $json = $entry | ConvertTo-Json -Depth 5
    [IO.File]::WriteAllText($reportPath, $json + [Environment]::NewLine, [Text.UTF8Encoding]::new($false))
    $json
} finally {
    try { if ($null -ne $doc) { $doc.Close(0) } }
    finally { $word.Quit(0) }
}
