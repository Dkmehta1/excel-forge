<#
  Deep check of generated templates in Microsoft Excel (COM, Windows only):
  formula errors after a full recalculation, tables (ListObjects), sheet/workbook protection,
  page setup, data validation and defined names, as Excel itself reports them.
  Usage: powershell -File scripts/excel-inspect.ps1 [-Dir examples/templates] [-MaxKB 2000]
#>
param([string]$Dir = (Join-Path $PSScriptRoot '..\examples\templates'), [int]$MaxKB = 2000)

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
try {
  foreach ($f in Get-ChildItem -Path $Dir -Filter *.xlsx | Where-Object { $_.Length -le $MaxKB * 1KB }) {
    $wb = $excel.Workbooks.Open($f.FullName, 0, $true)
    $excel.CalculateFull()
    $parts = @()
    $errors = @()
    foreach ($ws in $wb.Worksheets) {
      try {
        $bad = $ws.UsedRange.SpecialCells(-4123, 16)   # xlCellTypeFormulas, xlErrors
        foreach ($c in $bad.Cells) { $errors += ('{0}!{1}={2} [{3}]' -f $ws.Name, $c.Address($false, $false), $c.Text, $c.Formula) }
      } catch { }  # no error cells
      if ($ws.ListObjects.Count) { $parts += ('tables={0}:{1}' -f $ws.Name, (@($ws.ListObjects | ForEach-Object { $_.Name + '(' + $_.Range.Address($false, $false) + ')' }) -join ',')) }
      if ($ws.ProtectContents) { $parts += "protected=$($ws.Name)" }
      $dv = 0; try { $dv = $ws.UsedRange.SpecialCells(-4174).Count } catch { }   # xlCellTypeAllValidation
      if ($dv) { $parts += "validation=$($ws.Name):$dv cells" }
      if ($ws.PageSetup.Orientation -eq 2) { $parts += "landscape=$($ws.Name)" }
      if ($ws.PageSetup.PrintTitleRows) { $parts += "printTitles=$($ws.PageSetup.PrintTitleRows)" }
      if ($ws.HPageBreaks.Count) { $parts += "pageBreaks=$($ws.HPageBreaks.Count)" }
      $cf = $ws.Cells.FormatConditions.Count; if ($cf) { $parts += "conditionalFormats=$($ws.Name):$cf" }
      if ($ws.Comments.Count) { $parts += "notes=$($ws.Name):$($ws.Comments.Count)" }
      if ($ws.ChartObjects().Count) { $parts += "charts=$($ws.Name):$($ws.ChartObjects().Count)" }
      if ($ws.Shapes.Count) { $parts += "pictures=$($ws.Name):$($ws.Shapes.Count)" }
    }
    if ($wb.ProtectStructure) { $parts += 'workbookStructureLocked' }
    if ($wb.Names.Count) { $parts += "names=$($wb.Names.Count)" }
    $status = if ($errors.Count) { 'ERRORS' } else { 'clean ' }
    Write-Output ('{0} {1}  {2}' -f $status, $f.Name, ($parts -join '  '))
    foreach ($e in $errors | Select-Object -First 5) { Write-Output "        $e" }
    $wb.Close($false)
  }
} finally {
  $excel.Quit()
  [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}
