param(
    [Parameter(Mandatory)][string] $Document,
    [Parameter(Mandatory)][string] $Report
)

$ErrorActionPreference = 'Stop'
$documentPath = (Resolve-Path -LiteralPath $Document).ProviderPath
$reportPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Report)
if (Test-Path -LiteralPath $reportPath) { throw 'Choose a new report path.' }
$hash = (Get-FileHash -LiteralPath $documentPath -Algorithm SHA256).Hash.ToLowerInvariant()
$word = New-Object -ComObject Word.Application
if ($word.Documents.Count -ne 0) { throw 'Word already has other documents open.' }
$word.Visible = $false
$word.DisplayAlerts = 0
$word.AutomationSecurity = 3
$doc = $null
try {
    $doc = $word.Documents.Open($documentPath, $false, $true)
    $doc.Repaginate()
    if ($doc.Tables.Count -ne 1) { throw 'Expected the C7 fixture with one table.' }
    $table = $doc.Tables.Item(1)
    $rows = for ($row = 1; $row -le $table.Rows.Count; $row++) {
        $cell = $table.Cell($row, 1).Range
        $start = $doc.Range($cell.Start, $cell.Start)
        [ordered]@{row = $row; page = $start.Information(3)} # wdActiveEndPageNumber
    }
    $entry = [ordered]@{
        sourceSha256 = $hash
        wordBuild = (Get-Item -LiteralPath (Join-Path $word.Path 'WINWORD.EXE')).VersionInfo.FileVersion
        pages = $doc.ComputeStatistics(2) # wdStatisticPages
        rows = @($rows)
    }
} finally {
    try { if ($null -ne $doc) { $doc.Close(0) } }
    finally { $word.Quit(0) }
}
if ((Get-FileHash -LiteralPath $documentPath -Algorithm SHA256).Hash.ToLowerInvariant() -ne $hash) {
    throw 'The source DOCX changed during comparison.'
}
$json = $entry | ConvertTo-Json -Depth 4
[IO.File]::WriteAllText($reportPath, $json + [Environment]::NewLine, [Text.UTF8Encoding]::new($false))
