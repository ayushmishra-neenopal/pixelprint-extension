# Dev tool: open each .xlsx read-only in a hidden Microsoft Excel and report OK / FAILED.
# FAILED = Excel would show "We found a problem with some content" (ExcelJS can write files its own
# reader accepts but Excel rejects; Phase 5a). Needs Excel installed. Run with Windows PowerShell 5.1:
#   powershell.exe -NoProfile -ExecutionPolicy Bypass -File scripts/excel-check.ps1 <file.xlsx> [...]
param([Parameter(ValueFromRemainingArguments = $true)][string[]]$Files)
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$m = [Reflection.Missing]::Value
try {
  foreach ($f in $Files) {
    try {
      # CorruptLoad 0 = normal load: a file that needs repair fails here instead of being fixed silently
      $wb = $excel.Workbooks.Open($f, 0, $true)
      $ws = $wb.Worksheets.Item(1)
      "OK      $([IO.Path]::GetFileName($f))  rows=$($ws.UsedRange.Rows.Count)"
      $wb.Close($false)
    } catch {
      "FAILED  $([IO.Path]::GetFileName($f))  $($_.Exception.Message)"
    }
  }
} finally {
  $excel.Quit()
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}
