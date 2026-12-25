# Optional Windows-only preview capture. Requires Microsoft Excel.
# Creates a PNG of a demo label, not a PDF. Never changes the input workbook.
param([string]$WorkbookPath)
$ErrorActionPreference = 'Stop'
$projectRoot = Split-Path -Parent $PSScriptRoot
if (-not $WorkbookPath) {
    $demoFile = Get-ChildItem -LiteralPath (Join-Path $projectRoot 'demo-output') -Recurse -Filter '*.xlsx' |
        Where-Object { $_.Name -notlike '~$*' } | Sort-Object LastWriteTime -Descending | Select-Object -First 1
    if (-not $demoFile) { throw 'Run scripts/run_demo.py first.' }
    $WorkbookPath = $demoFile.FullName
}
$excel = $null
$book = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 3
    $book = $excel.Workbooks.Open([IO.Path]::GetFullPath($WorkbookPath), 0, $true)
    $sheet = $book.Worksheets.Item(1)
    $sheet.Activate()
    $pageCount = $excel.ExecuteExcel4Macro('GET.DOCUMENT(50)')
    if ($pageCount -ne 3) { throw "Expected 3 demo pages; got $pageCount." }
    $range = $sheet.Range('A263:H327')
    $range.CopyPicture(1, 2)
    $chart = $sheet.ChartObjects().Add(0, 0, $range.Width, $range.Height)
    $chart.Activate() | Out-Null
    $chart.Chart.Paste()
    $output = Join-Path $projectRoot 'docs/images/label-detail.png'
    if (-not $chart.Chart.Export($output, 'PNG')) { throw 'PNG export failed.' }
    Write-Output 'Excel normal open and 3-page print layout verified; captured fictional label PNG.'
} finally {
    if ($book) { $book.Close($false) }
    if ($excel) { $excel.Quit() }
    if ($book) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book) }
    if ($excel) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel) }
}
