param([Parameter(Mandatory)][string] $Directory)

$ErrorActionPreference = 'Stop'
$folder = (Resolve-Path -LiteralPath $Directory).ProviderPath
$source = Join-Path $folder 'release-200p.docx'
$picturePath = Join-Path $folder 'layout-pixel.png'
$report = Join-Path $folder 'release-word.json'
foreach ($path in @($source, $picturePath, $report)) { if (Test-Path -LiteralPath $path) { throw 'Choose a new fixture directory.' } }
$png = 'iVBORw0KGgoAAAANSUhEUgAAABAAAAAQCAIAAACQkWg2AAAAI0lEQVR4nGM0jA9iIAUwkaSaYVQDcYCJSHVwMKqBGEByKAEA5mkBAqC01m0AAAAASUVORK5CYII='
[IO.File]::WriteAllBytes($picturePath, [Convert]::FromBase64String($png))

$word = New-Object -ComObject Word.Application
if ($word.Documents.Count -ne 0) { throw 'Word already has other documents open.' }
$word.Visible = $false
$word.DisplayAlerts = 0
$word.AutomationSecurity = 3
$doc = $null
try {
    $doc = $word.Documents.Add()
    $doc.PageSetup.PageWidth = 595.3
    $doc.PageSetup.PageHeight = 841.9
    $doc.PageSetup.TopMargin = 72
    $doc.PageSetup.BottomMargin = 72
    $doc.PageSetup.LeftMargin = 72
    $doc.PageSetup.RightMargin = 72
    $doc.Content.Font.Name = 'Meiryo'
    $doc.Content.Font.NameFarEast = 'Meiryo'
    $doc.Content.Font.Size = 11
    $doc.Content.Text = ('比較用の本文です。画像の左右の行末とページ境界を確認します。' * 14) + "`r"
    $picture = $doc.InlineShapes.AddPicture($picturePath, $false, $true, $doc.Range(0,0)).ConvertToShape()
    $picture.LockAspectRatio = 0
    $picture.Width = 75
    $picture.Height = 54
    $picture.WrapFormat.Type = 0 # wdWrapSquare
    $picture.RelativeHorizontalPosition = 0 # wdRelativeHorizontalPositionMargin
    $picture.RelativeVerticalPosition = 2 # wdRelativeVerticalPositionParagraph
    $picture.Left = 310
    $picture.Top = 0

    $end = $doc.Content.End - 1
    $table = $doc.Tables.Add($doc.Range($end,$end), 80, 2)
    $table.AllowAutoFit = $false
    $table.Rows.Item(1).HeadingFormat = -1
    $table.Cell(1,1).Range.Text = '項目'
    $table.Cell(1,2).Range.Text = '確認内容'
    for ($row = 2; $row -le 80; $row++) {
        $table.Cell($row,1).Range.Text = "検証項目$row"
        $table.Cell($row,2).Range.Text = "確認用のテキスト$row"
    }
    $doc.Repaginate()
    $before = $doc.ComputeStatistics(2)
    $supplement = [Text.StringBuilder]::new()
    for ($number = $before + 1; $number -le 200; $number++) {
        $null = $supplement.Append([char]12).Append("公開比較ページ $number")
    }
    $end = $doc.Content.End - 1
    $doc.Range($end,$end).InsertAfter($supplement.ToString())
    $doc.Repaginate()
    $count = $doc.ComputeStatistics(2)
    if ($count -lt 200) {
        for ($number = $count + 1; $number -le 200; $number++) {
            $end = $doc.Content.End - 1
            $doc.Range($end,$end).InsertAfter("`r公開比較追加 $number")
            $doc.Paragraphs.Last.Range.ParagraphFormat.PageBreakBefore = -1
        }
        $doc.Repaginate()
        $count = $doc.ComputeStatistics(2)
    }
    $doc.SaveAs2($source, 16)
    if ($count -ne 200) { throw "The fixture has $count Word pages." }
    $start = $table.Range.Duplicate
    $finish = $table.Range.Duplicate
    $start.Collapse(1)
    $finish.Collapse(0)
    $entry = [ordered]@{
        wordBuild = (Get-Item -LiteralPath (Join-Path $word.Path 'WINWORD.EXE')).VersionInfo.FileVersion
        pages = $count
        tableFirstPage = $start.Information(3)
        tableLastPage = $finish.Information(3)
        tableRows = $table.Rows.Count
        pictureWidthPt = $picture.Width
        pictureHeightPt = $picture.Height
        pictureWrap = $picture.WrapFormat.Type
    }
    $doc.Close(0)
    $doc = $null
    $entry.sourceSha256 = (Get-FileHash -LiteralPath $source -Algorithm SHA256).Hash
    $data = $entry | ConvertTo-Json
    [IO.File]::WriteAllText($report, $data + [Environment]::NewLine, [Text.UTF8Encoding]::new($false))
    $data
} finally {
    try { if ($doc) { $doc.Close(0) } }
    finally { $word.Quit(0) }
}
