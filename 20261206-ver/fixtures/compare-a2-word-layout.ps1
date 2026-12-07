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
    $doc = $word.Documents.Open($documentPath, $false, $true, $false)
    $doc.Repaginate()
    $content = $doc.Content.Text
    if ($doc.Tables.Count -ne 0 -or $doc.Sections.Count -ne 1 -or $content -match '[\x00-\x0c\x0e-\x1f]') {
        throw 'Expected the A2 fixture with a single section of plain body paragraphs.'
    }
    # Use the same UTF-16 offsets as the browser, ignoring paragraph marks.
    $offsets = [int[]]::new($content.Length + 1)
    for ($i = 0; $i -lt $content.Length; $i++) {
        $offsets[$i + 1] = $offsets[$i] + [int]($content[$i] -ne "`r")
    }
    $count = $doc.ComputeStatistics(2) # wdStatisticPages
    $starts = @(for ($page = 1; $page -le $count; $page++) {
        $offsets[$doc.GoTo(1, 1, $page).Start] # wdGoToPage, wdGoToAbsolute
    })
    $selection = $word.Selection
    $ends = @(for ($start = 0; $start -lt $content.Length;) {
        $selection.SetRange($start, $start)
        $null = $selection.EndKey(5, 1) # wdLine, wdExtend
        $end = $selection.End
        if ($end -ge $content.Length) {
            $offsets[-1]
            break
        }
        $offsets[$end]
        if ($content[$end] -eq "`r" -and ($end -eq $start -or $content[$end - 1] -ne "`r")) { $end++ }
        if ($end -le $start) { throw "Word did not advance after position $start." }
        $start = $end
    })
    $entry = [ordered]@{
        sourceSha256 = $hash
        wordBuild = (Get-Item -LiteralPath (Join-Path $word.Path 'WINWORD.EXE')).VersionInfo.FileVersion
        pages = $count
        pageStarts = $starts
        lineEnds = $ends
    }
} finally {
    try { if ($doc) { $doc.Close(0) } }
    finally { $word.Quit(0) }
}
if ((Get-FileHash -LiteralPath $documentPath -Algorithm SHA256).Hash.ToLowerInvariant() -ne $hash) {
    throw 'The source DOCX changed during comparison.'
}
$json = $entry | ConvertTo-Json -Depth 3 -Compress
[IO.File]::WriteAllText($reportPath, $json + [Environment]::NewLine, [Text.UTF8Encoding]::new($false))
