param([Parameter(Mandatory=$true)][string]$Manifest)
$ErrorActionPreference='Stop'
$OutputEncoding=New-Object System.Text.UTF8Encoding($false)
[Console]::OutputEncoding=$OutputEncoding
$config=Get-Content -LiteralPath $Manifest -Raw -Encoding UTF8 | ConvertFrom-Json
$app=$null
$book=$null
try {
    $app=New-Object -ComObject Excel.Application
    $app.Visible=$false
    $app.DisplayAlerts=$false
    $app.AskToUpdateLinks=$false
    $app.AutomationSecurity=3
    $book=$app.Workbooks.Open($config.xlsx,0,$true)
    $app.CalculateFullRebuild()
    $book.ExportAsFixedFormat(0,$config.pdf,0,$true,$false)
} catch {
    [Console]::Error.WriteLine($_.Exception.Message)
    exit 1
} finally {
    if ($book) {$book.Close($false)}
    if ($app) {$app.Quit()}
    if ($book) {[void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($book)}
    if ($app) {[void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
}
