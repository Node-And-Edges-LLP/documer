# Compares Documer's predicted line counts with PowerPoint's own. Needs Windows PowerPoint.
# Run make_samples.py first, then: pwsh tools/text_fit/read_powerpoint.ps1
$folder = $PSScriptRoot
$samples = Get-Content "$folder\samples.json" -Raw -Encoding UTF8 | ConvertFrom-Json
$app = New-Object -ComObject PowerPoint.Application
$deck = $app.Presentations.Open("$folder\samples.pptx", -1, 0, 0)  # read-only, no window
try {
    $rows = foreach ($s in $samples) {
        $range = $deck.Slides.Item($s.sample).Shapes.Item("Sample $($s.sample)").TextFrame.TextRange
        [pscustomobject]@{
            sample = $s.sample; size = $s.size; bold = $s.bold; width = $s.width
            predicted = $s.predicted; powerpoint = $range.Lines().Count
            line_height = [math]::Round($range.BoundHeight / $range.Lines().Count / $s.size, 3)
        }
    }
} finally {
    $deck.Close()
    if ($app.Presentations.Count -eq 0) { $app.Quit() }  # leave the user's own decks open
}
$rows | Export-Csv "$folder\results.csv" -NoTypeInformation
$rows | Where-Object { $_.predicted -ne $_.powerpoint } | Format-Table
$same = @($rows | Where-Object { $_.predicted -eq $_.powerpoint }).Count
"Matched $same of $($rows.Count). The target is 95. Largest line height: " +
    ($rows | Measure-Object line_height -Maximum).Maximum + " (Documer assumes 1.2)"
