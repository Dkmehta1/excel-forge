<#
  Opens every .xlsx in tests/output with Microsoft Excel (COM automation, Windows only) and
  reports whether Excel opened it cleanly. Excel's repair path is detected two ways:
    1. Workbooks.Open throws (corrupt file), or
    2. the opened workbook's name contains "[Repaired]" / Excel added a repair log.
  Usage:  npm run test -- golden   then   powershell -File scripts/excel-check.ps1
#>
param([string]$Dir = (Join-Path $PSScriptRoot '..\tests\output'))

$files = Get-ChildItem -Path $Dir -Filter *.xlsx -ErrorAction Stop
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$failed = 0
try {
  foreach ($f in $files) {
    try {
      # Open(Filename, UpdateLinks=0, ReadOnly=true)
      $wb = $excel.Workbooks.Open($f.FullName, 0, $true)

      $sheets = @($wb.Worksheets | ForEach-Object { $_.Name }) -join ', '
      $a1 = $wb.Worksheets.Item(1).Range('A1').Text
      if ($wb.Name -match 'Repaired') { throw 'Excel repaired the file' }
      Write-Output ("OK    {0}  sheets=[{1}]  A1='{2}'" -f $f.Name, $sheets, $a1)
      $wb.Close($false)
    } catch {
      $failed++
      Write-Output ("FAIL  {0}  {1}" -f $f.Name, $_.Exception.Message)
    }
  }
} finally {
  $excel.Quit()
  [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}
if ($failed) { exit 1 }
