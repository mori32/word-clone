param(
    [Parameter(Mandatory)][string] $Document,
    [Parameter(Mandatory)][string] $Report
)

$ErrorActionPreference = 'Stop'
$Document = (Resolve-Path -LiteralPath $Document).ProviderPath
$Report = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Report)
if (Test-Path -LiteralPath $Report) { throw 'Choose a new report path.' }
$word = $null
$doc = $null
$canQuit = $false
try {
    $word = New-Object -ComObject Word.Application
    if ($word.Documents.Count -ne 0) { throw 'Word already has other documents open.' }
    $canQuit = $true
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $word.AutomationSecurity = 3

    $missing = [Type]::Missing
    $doc = $word.Documents.Open($Document, $false, $true, $false, $missing, $missing,
        $missing, $missing, $missing, $missing, $missing, $false, $missing, $false)
    $first = $doc.Paragraphs.Item(1)
    $second = $doc.Paragraphs.Item(2)
    $third = $doc.Paragraphs.Item(3)
    $heading = [string] $first.Style.NameLocal
    $list = [int] $third.Range.ListFormat.ListType
    $start = [int] $second.Range.Start
    $selected = $doc.Range(($start + 1), ($start + 3))
    $left = $doc.Range($start, ($start + 1))
    $right = $doc.Range(($start + 3), ($start + 4))
    if ($doc.Paragraphs.Count -ne 3 -or $heading -notmatch '^(見出し\s*1|Heading\s*1)$' -or $list -ne 2) {
        throw 'Word did not recognize the expected heading or bulleted list.'
    }
    if ($selected.Text -cne '日本' -or $selected.Font.Bold -ne -1 -or $selected.Font.Italic -ne -1 -or
        $left.Text -cne '前' -or $right.Text -cne '後' -or
        $left.Font.Bold -ne 0 -or $left.Font.Italic -ne 0 -or $right.Font.Bold -ne 0 -or $right.Font.Italic -ne 0) {
        throw 'Word did not recognize the expected character formatting range.'
    }
    $entry = [ordered]@{
        wordBuild = (Get-Item -LiteralPath (Join-Path $word.Path 'WINWORD.EXE')).VersionInfo.FileVersion
        sha256 = (Get-FileHash -Algorithm SHA256 -LiteralPath $Document).Hash
        paragraphs = $doc.Paragraphs.Count
        headingStyle = $heading
        listType = $list
        boldAndItalic = $selected.Text
        surroundingText = $left.Text + $right.Text
    }
    $json = $entry | ConvertTo-Json
    [IO.File]::WriteAllText($Report, $json + [Environment]::NewLine, [Text.UTF8Encoding]::new($false))
    $json
} finally {
    try {
        if ($null -ne $doc) { $doc.Close(0) }
    } finally {
        if ($canQuit) { $word.Quit(0) }
    }
}
