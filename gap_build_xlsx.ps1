# Builds the output workbook from gap_process.py's output, using Excel itself.
# Usage: pwsh gap_build_xlsx.ps1 <work folder with gap_data.tsv> <output .xlsx path>
param($work, $outFile)
$ErrorActionPreference = 'Stop'
# Excel resolves relative paths against its own folder, so make both absolute
$work = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($work)
$outFile = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($outFile)
if (Test-Path -LiteralPath $outFile) { throw "Output already exists, refusing to overwrite: $outFile" }
$types = Get-Content "$work\gap_coltypes.txt"
$head = (Get-Content "$work\gap_data.tsv" -TotalCount 1 -Encoding utf8).Split("`t")
$fi = New-Object 'object[]' $types.Count
for ($i = 0; $i -lt $types.Count; $i++) { $fi[$i] = [object[]]@(($i + 1), [math]::Min([int]$types[$i], 1 + [int]($types[$i] -eq '2'))) }
. "$PSScriptRoot\gap_summary_pivot.ps1"

function L($name) {  # whole-column reference of a header in the data sheet
  $n = [array]::IndexOf($head, $name) + 1
  if ($n -lt 1) { throw "missing column $name" }
  $s = ''; while ($n -gt 0) { $m = ($n - 1) % 26; $s = [char](65 + $m) + $s; $n = [math]::Floor(($n - $m) / 26) }
  "'GAP Analysis'!`$$s`:`$$s"
}
function Q($t) { '"' + $t + '"' }

$xl = New-Object -ComObject Excel.Application; $xl.Visible = $false; $xl.DisplayAlerts = $false
try {
  $xl.Workbooks.OpenText("$work\gap_data.tsv", 65001, 1, 1, 1, $false, $true, $false, $false, $false, $false, $null, $fi)
  $wb = $xl.ActiveWorkbook; $ws = $wb.Worksheets.Item(1); $ws.Name = 'GAP Analysis'
  for ($i = 0; $i -lt $types.Count; $i++) { if ($types[$i] -eq '3') { $ws.Columns.Item($i + 1).NumberFormat = 'dd-mm-yyyy hh:mm' } }
  $ws.Range('D:O').NumberFormat = '0.00'
  # header colours as in the 2022 file
  foreach ($hc in @(@('A1', 65535, 0), @('B1:C1', 5296274, 0), @('D1:O1', 192, 16777215), @('P1', 15773696, 16777215),
                   @('Q1', 5296274, 0), @('R1:S1', 12611584, 16777215), @('T1:U1', 255, 16777215), @('V1:W1', 10498160, 16777215))) {
    $ws.Range($hc[0]).Interior.Color = $hc[1]; $ws.Range($hc[0]).Font.Color = $hc[2]
  }
  $ws.Rows.Item(1).Font.Bold = $true
  $ws.Range('A1').AutoFilter() | Out-Null

  $months = @(Sort-Months @($ws.Range("A2:A$($ws.UsedRange.Rows.Count)").Value2 | Sort-Object -Unique | Where-Object { $_ }))
  # (PowerShell names are case-insensitive: never name a variable $m / $k next to $M / $K)
  $S = $wb.Worksheets.Add($ws); $S.Name = 'Summary'
  $M = L 'Month'; $K = L 'KPI2'; $SC = L 'In Summary Scope'; $SEC = L 'Final Section for Delay--2'; $GRP = L 'Final Standard Reason-2'
  $groups = [ordered]@{
    '01.Parts Delay'       = 'Part Supply Delay - Due to Courier','Part Supply Delay','Part  Supply Delay & Repair Delay','Part Supply & Courier Delay','Part  Supply Delay - Due to Courier & Repair Delay'
    '02.Operational Delay' = 'Part Allocated From MSL Stock- Closer Delay ','Repair Compeletion Delay','Part Order Delay & Part Supply Delay','Part Order Delay by Store PIC','Begin Repair Delay','ASC Created Delay Estimate','Allocation Delay'
    '03.Others'            = 'Product Exchange Delay','Delay due to customer - Estimate approval ','Newsis Delay'
  }
  $buckets = '5-7D','8-13D','>13D'
  $S.Cells.Item(2, 2).Value2 = Report-Title $months
  $r0 = 5; $col = 3
  $S.Cells.Item($r0 + 1, 2).Value2 = "Delay Reason's"
  $nRows = 0; foreach ($g in $groups.Keys) { $nRows += 1 + $groups[$g].Count }
  $rYTM = $r0 + 2 + $nRows; $rAll = $rYTM + 1; $rJobs = $rAll + 1; $rLose = $rJobs + 1; $rAch = $rLose + 1
  $S.Cells.Item($rYTM, 2).Value2 = (FY-Label $months) + ' YTM'
  $S.Cells.Item($rAll, 2).Value2 = 'Total >4D Jobs'
  $S.Cells.Item($rJobs, 2).Value2 = 'Total Jobs'
  $S.Cells.Item($rLose, 2).Value2 = 'TAT Lose >4D Jobs'
  $S.Cells.Item($rAch, 2).Value2 = 'TAT Achieve 1-4D (All Jobs)'
  foreach ($mon in $months) {
    $c0 = $col
    $base = "$M,$(Q $mon),$SC,$(Q 'Yes')"
    $jobs = "COUNTIFS($base)"
    foreach ($b in $buckets + 'Total') {
      $pc = $col + 4
      $S.Cells.Item($r0, $col).Value2 = "'$mon"; $S.Cells.Item($r0 + 1, $col).Value2 = $b
      $S.Cells.Item($r0, $pc).Value2 = "'$mon %"; $S.Cells.Item($r0 + 1, $pc).Value2 = $b
      # leading "=" forces an exact match (otherwise ">13D" means "greater than 13D")
      $kn = if ($b -eq 'Total') { ",$K,$(Q '<>1-4D')" } else { ",$K,$(Q ('=' + $b))" }
      $cells = @()
      $r = $r0 + 2
      foreach ($g in $groups.Keys) {
        $S.Cells.Item($r, 2).Value2 = $g; $S.Rows.Item($r).Font.Bold = $true
        $S.Cells.Item($r, $col).Formula = "=COUNTIFS($base,$GRP,$(Q $g)$kn)"; $cells += $r; $r++
        foreach ($sct in $groups[$g]) {
          $S.Cells.Item($r, 2).Value2 = "    $sct"
          $S.Cells.Item($r, $col).Formula = "=COUNTIFS($base,$SEC,$(Q $sct)$kn)"; $cells += $r; $r++
        }
      }
      $S.Cells.Item($rYTM, $col).Formula = "=COUNTIFS($base,$GRP,$(Q '<>')$kn)"; $cells += $rYTM
      $S.Cells.Item($rAll, $col).Formula = "=COUNTIFS($base$kn)"; $cells += $rAll
      foreach ($rr in $cells) { $S.Cells.Item($rr, $pc).Formula = "=IFERROR($($S.Cells.Item($rr, $col).Address(0,0))/$jobs,0)" }
      $col++
    }
    $tc = $c0 + 3; $tp = $c0 + 7
    $S.Cells.Item($rJobs, $tc).Formula = "=$jobs"
    $S.Cells.Item($rLose, $tc).Formula = "=$($S.Cells.Item($rYTM, $tp).Address(0,0))"
    $S.Cells.Item($rAch, $tc).Formula = "=IFERROR(COUNTIFS($base,$K,$(Q '1-4D'))/$jobs,0)"
    $S.Range($S.Cells.Item($r0 + 2, $c0 + 4), $S.Cells.Item($rAll, $c0 + 7)).NumberFormat = '0.0%'
    $S.Range($S.Cells.Item($rLose, $tc), $S.Cells.Item($rAch, $tc)).NumberFormat = '0.00%'
    $col += 4
  }
  $S.Range($S.Cells.Item($r0, 2), $S.Cells.Item($r0 + 1, $col - 1)).Font.Bold = $true
  $S.Range($S.Cells.Item($r0, 2), $S.Cells.Item($r0 + 1, $col - 1)).Interior.Color = 15773696
  $S.Range($S.Cells.Item($rYTM, 2), $S.Cells.Item($rAch, $col - 1)).Font.Bold = $true
  $S.Cells.Item(2, 2).Font.Bold = $true; $S.Cells.Item(2, 2).Font.Size = 14
  $S.Columns.Item(2).ColumnWidth = 58; $S.Range($S.Cells.Item(1, 3), $S.Cells.Item(1, $col)).EntireColumn.ColumnWidth = 11
  $S.Name = 'Summary (Formula)'
  Add-PivotSummary $xl $wb @('69', '70', '80', '81', '90', '91', '9B')
  $wb.SaveAs($outFile, 51)
  $wb.Close($false)
} catch {
  "ERROR line $($_.InvocationInfo.ScriptLineNumber): $($_.InvocationInfo.Line.Trim())"; throw
} finally { $xl.Quit(); [Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null }
"saved $outFile"



