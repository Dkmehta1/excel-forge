# Builds tests/fixtures/formula-golden.xlsx with Microsoft Excel (COM): input data, defined names
# and the formulas listed in formula-golden.txt. Excel computes and stores the cached values that
# tests/formula-excel.test.ts compares the evaluator against.
#   powershell -NoProfile -ExecutionPolicy Bypass -File tests/fixtures/formula-golden.ps1
$ErrorActionPreference = 'Stop'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$out = Join-Path $here 'formula-golden.xlsx'
$lines = Get-Content -LiteralPath (Join-Path $here 'formula-golden.txt') -Encoding UTF8

function Set-Num($ws, [string]$addr, [double]$v) { $ws.Range($addr).Value2 = [double]$v }
function Set-Text($ws, [string]$addr, [string]$v) { $ws.Range($addr).Value2 = [string]$v }
function Set-Formula($ws, [string]$addr, [string]$f) { $ws.Range($addr).Formula = [string]$f }

$excel = $null; $wb = $null
try {
  $excel = New-Object -ComObject Excel.Application
  $excel.Visible = $false
  $excel.DisplayAlerts = $false
  $wb = $excel.Workbooks.Add()
  while ($wb.Worksheets.Count -lt 4) { [void]$wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) }
  $data = $wb.Worksheets.Item(1); $data.Name = 'Data'
  $my = $wb.Worksheets.Item(2); $my.Name = 'My Sheet'
  $chain = $wb.Worksheets.Item(3); $chain.Name = 'Chain'
  $f = $wb.Worksheets.Item(4); $f.Name = 'F'

  # ---- Data
  $nums = 10, 20, 30, 40, 50, 15, 25, 35, 45, 55
  $names = 'apple', 'Banana', 'cherry', 'date', 'Elder', 'fig', 'grape', 'apple', 'banana', 'kiwi'
  $dates = '2024-01-15', '2024-02-29', '2023-12-31', '2020-03-01', '2025-07-04', '1999-01-01', '2024-06-30', '2024-01-01', '2010-10-10', '2030-12-25'
  $grades = 'F', 'E', 'D', 'C', 'B', 'A', 'A+', 'S', 'SS', 'SSS'
  $regions = 'East', 'West', 'East', 'North', 'West', 'East', 'South', 'North', 'East', 'West'
  $amounts = 100, 200, 150, 50, 300, 250, 75, 125, 175, 225
  for ($i = 0; $i -lt 10; $i++) {
    $r = $i + 1
    Set-Num $data "A$r" $nums[$i]
    Set-Text $data "B$r" $names[$i]
    $serial = ([DateTime]::ParseExact($dates[$i], 'yyyy-MM-dd', $null)).ToOADate()
    Set-Num $data "D$r" $serial
    $data.Range("D$r").NumberFormat = 'yyyy-mm-dd'
    Set-Num $data "F$r" ($i * 10)
    Set-Text $data "G$r" $grades[$i]
    Set-Num $data "H$r" (100 - $i * 10)
    Set-Text $data "J$r" $regions[$i]
    Set-Num $data "K$r" $amounts[$i]
  }
  # C: mixed types (C4 blank, C9 = "")
  Set-Num $data 'C1' 1
  $data.Range('C2').NumberFormat = '@'; Set-Text $data 'C2' '2'
  $data.Range('C3').Value2 = [bool]$true
  Set-Text $data 'C5' 'x'
  Set-Num $data 'C6' 5
  Set-Num $data 'C7' (-3)
  Set-Num $data 'C8' 0
  Set-Formula $data 'C9' '=""'
  Set-Num $data 'C10' 7.5
  # E: errors and odds
  Set-Formula $data 'E1' '=1/0'
  Set-Formula $data 'E2' '=NA()'
  Set-Num $data 'E3' 5
  Set-Text $data 'E4' 'text'
  Set-Formula $data 'E6' '=SQRT(-1)'

  # ---- My Sheet
  for ($i = 1; $i -le 5; $i++) { Set-Num $my "A$i" $i }
  Set-Text $my 'B1' 'hello'
  Set-Num $my 'B2' 2.5

  # ---- Chain: A counts up (forward refs), B counts down (backward refs)
  Set-Num $chain 'A1' 1
  for ($i = 2; $i -le 500; $i++) { Set-Formula $chain "A$i" ("=A{0}+1" -f ($i - 1)) }
  Set-Num $chain 'B500' 1
  for ($i = 499; $i -ge 1; $i--) { Set-Formula $chain "B$i" ("=B{0}+1" -f ($i + 1)) }

  # ---- names
  [void]$wb.Names.Add('TaxRate', '=0.08')
  [void]$wb.Names.Add('Amounts', '=Data!$K$1:$K$10')
  [void]$f.Names.Add('LocalName', '=42')

  # ---- F: local chain in column D
  Set-Num $f 'D1' 5
  Set-Formula $f 'D2' '=D1*2'
  Set-Formula $f 'D3' '=D2+D1'
  Set-Formula $f 'D4' '=SUM(D1:D3)'
  Set-Formula $f 'D5' '=IF(D4>20,D4-D1,0)'
  Set-Formula $f 'D6' '=D5&"-"&D2'
  Set-Formula $f 'D7' '=SUM(D1:D5)/COUNT(D1:D5)'

  # ---- F: formula list (A = text, B = formula)
  $row = 1
  foreach ($line in $lines) {
    $t = $line.Trim()
    if ($t -eq '' -or $t.StartsWith('#')) { continue }
    $isArray = $t.StartsWith('ARRAY:')
    $formula = if ($isArray) { $t.Substring(6) } else { $t }
    Set-Text $f "A$row" ("'" + $t)
    try {
      if ($isArray) { $f.Range("B$row").FormulaArray = [string]$formula }
      else { Set-Formula $f "B$row" $formula }
    } catch {
      Write-Warning ("Excel rejected row {0}: {1}" -f $row, $formula)
    }
    $row++
  }

  $excel.CalculateFull()
  if (Test-Path -LiteralPath $out) { Remove-Item -LiteralPath $out -Force }
  $wb.SaveAs($out, 51)
  Write-Output ("Saved {0} ({1} formulas)" -f $out, ($row - 1))
} finally {
  if ($wb) { $wb.Close($false); [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb) }
  if ($excel) { $excel.Quit(); [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) }
  [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
