# Save a 200-page baseline in desktop Word and record the confirmation.
param(
    [Parameter(Mandatory)][string] $Candidate,
    [Parameter(Mandatory)][string] $Baseline,
    [Parameter(Mandatory)][string] $Report
)

$ErrorActionPreference = 'Stop'
$Candidate = (Resolve-Path -LiteralPath $Candidate).ProviderPath
$Baseline = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Baseline)
$Report = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Report)
if ($Baseline -eq $Report -or (Test-Path -LiteralPath $Baseline) -or (Test-Path -LiteralPath $Report)) {
    throw 'Specify separate, unused paths for the baseline and report.'
}

$word = $null
$document = $null
$wdStatisticPages = 2
$wdFormatDocumentDefault = 16
$expectedPages = 200
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $word.AutomationSecurity = 3
    $document = $word.Documents.Open($Candidate, $false, $true, $false)
    $document.Repaginate()
    $candidatePages = $document.ComputeStatistics($wdStatisticPages)
    if ($candidatePages -ne $expectedPages) {
        throw "Desktop Word counted $candidatePages pages. Adjust --paragraphs and regenerate the candidate."
    }

    $document.SaveAs2($Baseline, $wdFormatDocumentDefault)
    $document.Close(0)
    $document = $null
    $document = $word.Documents.Open($Baseline, $false, $true, $false)
    $document.Repaginate()
    $savedPages = $document.ComputeStatistics($wdStatisticPages)
    if ($savedPages -ne $expectedPages) {
        throw "Desktop Word counted $savedPages pages after reopening. Discard this unconfirmed baseline."
    }
    $wordExe = Join-Path $word.Path 'WINWORD.EXE'
    $build = (Get-Item -LiteralPath $wordExe).VersionInfo.FileVersion
    $hash = (Get-FileHash -Algorithm SHA256 -LiteralPath $Baseline).Hash
    $entry = [ordered]@{
        file = [IO.Path]::GetFileName($Baseline)
        sha256 = $hash
        pages = $savedPages
        wordVersion = $word.Version
        wordBuild = $build
        font = 'Meiryo'
        windowsVersion = [Environment]::OSVersion.Version.ToString()
        editAt = '試運転を終えた'
        insertWithIme = '本日の'
    }
    [IO.File]::WriteAllText($Report, ($entry | ConvertTo-Json) + [Environment]::NewLine, [Text.UTF8Encoding]::new($false))
    $entry | ConvertTo-Json
} finally {
    try {
        if ($null -ne $document) { $document.Close(0) }
    } finally {
        if ($null -ne $word) { $word.Quit(0) }
    }
}
