# Recalculate a workbook in real Excel, save it, and dump each DATA sheet's DISPLAYED text (cell .Text)
# to UTF-8 CSV for verify_display.py.
#   Run from the PowerShell tool (not via bash):
#   & "<skill>\scripts\excel_finalize.ps1" -Xlsx <path.xlsx> -CsvDir <dir> [-TimeoutSec 600]
# Runs Excel in a background job with a watchdog; on timeout the hidden Excel it started is killed.
# Never touches workbooks the user has open (separate instance; refuses if the file is open).
# Lessons baked in (see references/lessons.md):
#  * no Copy()/SaveAs-CSV: intermittently blocks on an invisible Excel prompt; read .Text instead
#  * columns are widened in memory before reading .Text (narrow columns display ####); not saved
#  * sheets addressed by index; `foreach` over COM collections can hang Windows PowerShell 5.1
#  * kill the hidden Excel BEFORE Stop-Job, otherwise Stop-Job blocks on the stuck COM call
#  * PowerShell variable names are case-insensitive ($s and $S are the same variable)
param([Parameter(Mandatory=$true)][string]$Xlsx, [Parameter(Mandatory=$true)][string]$CsvDir, [int]$TimeoutSec = 600)
$ErrorActionPreference = "Stop"
$Xlsx = (Resolve-Path $Xlsx).Path
New-Item -ItemType Directory -Force -Path $CsvDir | Out-Null
$CsvDir = (Resolve-Path $CsvDir).Path
$stem = [IO.Path]::GetFileNameWithoutExtension($Xlsx)
if (Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle -like "*$stem*" }) {
  Write-Output "LOCKED: '$stem' is open in Excel - ask the user to close it"; exit 3
}
$log = Join-Path $CsvDir "_finalize.log"; if (Test-Path $log) { Remove-Item $log -Force }
$before = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
$job = Start-Job -ArgumentList $Xlsx, $CsvDir, $log -ScriptBlock {
  param($Xlsx, $CsvDir, $log)
  function L($m) { ((Get-Date -Format "HH:mm:ss") + " " + $m) | Out-File $log -Append -Encoding utf8 }
  L "start $Xlsx"
  $xl = New-Object -ComObject Excel.Application
  $xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.AskToUpdateLinks = $false; $xl.ScreenUpdating = $false
  try {
    $book = $xl.Workbooks.Open($Xlsx, 0); L "opened"
    $xl.CalculateFull(); L "calculated"
    $book.Save(); L "saved (recalculated values stored)"
    $n = $book.Worksheets.Count
    for ($i = 1; $i -le $n; $i++) {
      $ws = $book.Worksheets.Item($i)
      $nm = $ws.Name
      if ($nm -eq "Summary" -or $nm -like "Monthly*") { continue }
      $ur = $ws.UsedRange
      $rows = $ur.Row + $ur.Rows.Count - 1; $cols = $ur.Column + $ur.Columns.Count - 1
      $ws.Range($ws.Cells.Item(1, 1), $ws.Cells.Item(1, $cols)).EntireColumn.ColumnWidth = 120   # in memory only
      $sb = New-Object System.Text.StringBuilder
      for ($r = 1; $r -le $rows; $r++) {
        $fields = New-Object System.Collections.Generic.List[string]
        for ($c = 1; $c -le $cols; $c++) { $fields.Add('"' + ([string]$ws.Cells.Item($r, $c).Text).Replace('"', '""') + '"') }
        [void]$sb.AppendLine([string]::Join(",", $fields))
        if ($r % 1000 -eq 0) { L "$nm row $r / $rows" }
      }
      $target = Join-Path $CsvDir ($nm + ".csv")
      [IO.File]::WriteAllText($target, $sb.ToString(), (New-Object System.Text.UTF8Encoding($true)))
      L "dumped $nm ($rows rows x $cols cols)"
      "exported $nm -> $target"
    }
    $book.Close($false); L "done"
    "OK recalculated and saved: $Xlsx"
  } finally { $xl.Quit(); [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null }
}
if (-not (Wait-Job $job -Timeout $TimeoutSec)) {
  if (Test-Path $log) { Get-Content $log }
  Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id -and $_.MainWindowTitle -eq "" } | Stop-Process -Force
  Stop-Job $job; Remove-Job $job -Force
  Write-Output "TIMEOUT after $TimeoutSec s - hidden Excel instance killed; outputs are NOT reliable"; exit 4
}
Receive-Job $job
$state = $job.State; Remove-Job $job -Force
if ($state -ne "Completed") { if (Test-Path $log) { Get-Content $log }; Write-Output "FAILED: job state $state"; exit 5 }
