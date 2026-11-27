# Adds a "Summary" sheet styled like the Apr22~May22 file: a real pivot table with the same
# filters, a percentage block beside it, TAT Lose / Achieve rows and slicers.
# Dot-sourced by gap_build_xlsx.ps1; call Add-PivotSummary $xl $wb $excludedRep.

function Month-Date($m) { [datetime]::ParseExact('01-' + $m, 'dd-MMM-yy', [Globalization.CultureInfo]::InvariantCulture) }
function Sort-Months($names) { @($names | Sort-Object { Month-Date $_ }) }
function FY-Label($months) {  # Apr22..Mar23 = FY22, as in the 2022 file
  $d = Month-Date @(Sort-Months $months)[0]; $y = if ($d.Month -ge 4) { $d.Year } else { $d.Year - 1 }
  'FY' + ($y % 100).ToString('00')
}
function Report-Title($months) {
  $ms = @(Sort-Months $months); $span = ($ms[0] -replace '-', '')
  if ($ms.Count -gt 1) { $span += '~' + ($ms[-1] -replace '-', '') }
  "TAT% LOSE ANALYSIS ::$(FY-Label $months) YTM ::$span"
}
function RGB($r, $g, $b) { $r + 256 * $g + 65536 * $b }
function Paint($rng, $fill, $font = $null, $bold = $false) {
  $rng.Interior.Color = $fill
  if ($null -ne $font) { $rng.Font.Color = $font }
  if ($bold) { $rng.Font.Bold = $true }
}
function Hide-Items($field, $names) {
  $pis = $field.PivotItems()
  for ($k = 1; $k -le $pis.Count; $k++) { $it = $pis.Item($k); if ($names -contains $it.Name) { $it.Visible = $false } }
}
function Keep-Items($field, $names) {
  $pis = $field.PivotItems()
  for ($k = 1; $k -le $pis.Count; $k++) { $it = $pis.Item($k); if (-not ($names -contains $it.Name)) { $it.Visible = $false } }
}

function Add-PivotSummary($xl, $wb, $excludedRep) {
  $NAVY = RGB 0 32 96; $BLUE = RGB 0 112 192; $OLIVE = RGB 55 86 35; $SLATE = RGB 68 84 106
  $GREY = RGB 217 217 217; $YELLOW = RGB 255 255 0; $ORANGE = RGB 255 192 0; $LGREEN = RGB 226 239 218
  $LYELLOW = RGB 255 242 204; $RED = RGB 192 0 0; $BROWN = RGB 132 60 12; $GREEN = RGB 0 176 80; $WHITE = RGB 255 255 255

  $data = $wb.Worksheets.Item('GAP Analysis')
  $S = $wb.Worksheets.Add($wb.Worksheets.Item(1)); $S.Name = 'Summary'
  $xl.ActiveWindow.DisplayGridlines = $false
  $src = "'GAP Analysis'!" + $data.UsedRange.Address($true, $true, -4150)
  $pc = $wb.PivotCaches().Create(1, $src, 6)

  # filters exactly as in the 2022 file (+ service type, confirmed by the user)
  $setFilters = {
    param($pt)
    $f = $pt.PivotFields('Sequence'); $f.Orientation = 3; $f.EnableMultiplePageItems = $true; Keep-Items $f @('1')
    $f = $pt.PivotFields('Rep'); $f.Orientation = 3; $f.EnableMultiplePageItems = $true; Hide-Items $f $excludedRep
    $f = $pt.PivotFields('Service Type'); $f.Orientation = 3; $f.EnableMultiplePageItems = $true; Keep-Items $f @('Home Service', 'Walk in Service')
  }

  # main pivot: reasons x month x bucket
  $pt = $pc.CreatePivotTable("Summary!R10C3", 'PT_Reasons', $true, 6)
  $pt.ManualUpdate = $true
  & $setFilters $pt
  $grpF = $pt.PivotFields('Final Standard Reason-2'); $grpF.Orientation = 1; $grpF.Position = 1
  $secF = $pt.PivotFields('Final Section for Delay--2'); $secF.Orientation = 1; $secF.Position = 2
  $monF = $pt.PivotFields('Month'); $monF.Orientation = 2; $monF.Position = 1
  $kf = $pt.PivotFields('KPI2'); $kf.Orientation = 2; $kf.Position = 2
  $null = $pt.AddDataField($pt.PivotFields('Job ID'), 'Count of jobs', -4112)
  $pt.ManualUpdate = $false
  foreach ($fld in $grpF, $secF) { try { Hide-Items $fld @('(blank)', '') } catch {} }
  Hide-Items $kf @('1-4D', '(blank)', '')
  $kf.PivotItems('5-7D').Position = 1; $kf.PivotItems('8-13D').Position = 2; $kf.PivotItems('>13D').Position = 3
  $secF.AutoSort(2, 'Count of jobs')
  $pt.CompactLayoutRowHeader = "Delay Reason's"
  $pt.CompactLayoutColumnHeader = ' '
  $months = @(); $pis = $monF.PivotItems(); for ($q = 1; $q -le $pis.Count; $q++) { $nm = $pis.Item($q).Name; if ($nm -and $nm -ne '(blank)') { $months += $nm } }
  $months = @(Sort-Months $months); $ytm = (FY-Label $months) + ' YTM'
  for ($q = 0; $q -lt $months.Count; $q++) { $monF.PivotItems($months[$q]).Position = $q + 1 }
  $pt.GrandTotalName = $ytm
  $pt.TableStyle2 = 'PivotStyleLight16'
  $pt.PreserveFormatting = $true
  $pt.HasAutoFormat = $false

  $T = $pt.TableRange1
  $top = $T.Row; $left = $T.Column; $ncol = $T.Columns.Count; $bottom = $T.Row + $T.Rows.Count - 1
  $rMonth = $top + 1; $rKpi = $top + 2; $rFirst = $top + 3
  $lastData = $left + $ncol - 1

  # denominator pivot (total jobs per month and bucket), placed to the right and hidden like 2022
  $pcol = $lastData + $ncol + 4
  $pt2 = $pc.CreatePivotTable("Summary!R10C$pcol", 'PT_TotalJobs', $true, 6)
  $pt2.ManualUpdate = $true
  & $setFilters $pt2
  $k2 = $pt2.PivotFields('KPI2'); $k2.Orientation = 1
  $m2 = $pt2.PivotFields('Month'); $m2.Orientation = 2
  $pt2.AddDataField($pt2.PivotFields('Job ID'), 'Jobs', -4112) | Out-Null
  $pt2.ManualUpdate = $false
  $pt2.GrandTotalName = $ytm
  $n = 1; foreach ($b in '1-4D', '5-7D', '8-13D', '>13D') { try { $k2.PivotItems($b).Position = $n; $n++ } catch {} }
  $p2 = $pt2.TableRange1.Cells.Item(1, 1).Address()

  # percentage block: same columns as the pivot, count / all jobs of that month
  $pc0 = $lastData + 2
  $rDen = $top; $S.Cells.Item($top, $lastData + 1).Value2 = 'Total Jobs'; $S.Cells.Item($top, $lastData + 1).Font.Italic = $true
  $month = ''
  for ($j = 1; $j -lt $ncol; $j++) {
    $dc = $left + $j; $tc = $pc0 + $j - 1
    $mh = [string]$S.Cells.Item($rMonth, $dc).Text; $kh = [string]$S.Cells.Item($rKpi, $dc).Text
    if ($mh -like '* Total') { $mon = $mh.Substring(0, $mh.Length - 6); $kind = 'mtot' }
    elseif ($mh -eq $ytm) { $mon = ''; $kind = 'ytm' }
    else { if ($mh) { $month = $mh }; $mon = $month; $kind = 'kpi' }
    $den = if ($mon) { "GETPIVOTDATA(`"Jobs`",$p2,`"Month`",`"$mon`")" } else { "GETPIVOTDATA(`"Jobs`",$p2)" }
    $S.Cells.Item($rDen, $tc).Formula = "=$den"
    $S.Cells.Item($rMonth, $tc).NumberFormat = '@'; $S.Cells.Item($rKpi, $tc).NumberFormat = '@'
    $S.Cells.Item($rMonth, $tc).Value2 = if ($kind -eq 'ytm') { $ytm } else { $mon }
    $S.Cells.Item($rKpi, $tc).Value2 = if ($kind -eq 'kpi') { $kh } elseif ($kind -eq 'mtot') { $mon } else { $ytm }
    $dcol = $S.Cells.Item($rFirst, $dc).Address(0, 0) -replace '\d', ''
    $tcol = $S.Cells.Item($rFirst, $tc).Address(0, 0) -replace '\d', ''
    for ($r = $rFirst; $r -le $bottom; $r++) {
      $S.Cells.Item($r, $tc).Formula = "=IF(ISNUMBER($dcol$r),$dcol$r/$tcol`$$rDen,`"`")"
    }
    $col = $S.Range($S.Cells.Item($rFirst, $tc), $S.Cells.Item($bottom, $tc))
    switch ($kind) { 'kpi' { Paint $col $LGREEN } 'mtot' { Paint $col $LYELLOW $null $true } 'ytm' { Paint $col $ORANGE $null $true } }
    $hdr = $S.Range($S.Cells.Item($rMonth, $tc), $S.Cells.Item($rKpi, $tc))
    switch ($kind) { 'kpi' { Paint $hdr $OLIVE $WHITE $true; Paint $S.Cells.Item($rKpi, $tc) $BLUE $YELLOW $true } 'mtot' { Paint $hdr $RED $WHITE $true } 'ytm' { Paint $hdr $YELLOW $null $true } }
    # pivot column colours
    $pcolR = $S.Range($S.Cells.Item($rFirst, $dc), $S.Cells.Item($bottom - 1, $dc))
    switch ($kind) { 'mtot' { Paint $pcolR $GREY $null $true } 'ytm' { Paint $pcolR $ORANGE $null $true } }
    $S.Cells.Item($bottom, $tc).Font.Bold = $true
  }
  $pctLast = $pc0 + $ncol - 2
  $S.Range($S.Cells.Item($rDen, $pc0), $S.Cells.Item($rDen, $pctLast)).NumberFormat = '#,##0'
  $S.Range($S.Cells.Item($rDen, $pc0), $S.Cells.Item($rDen, $pctLast)).Font.Italic = $true
  $S.Range($S.Cells.Item($rFirst, $pc0), $S.Cells.Item($bottom, $pctLast)).NumberFormat = '0.0%'
  $S.Range($S.Cells.Item($rFirst, $left + 1), $S.Cells.Item($bottom, $lastData)).NumberFormat = '#,##0'

  # pivot header / group / total row colours
  Paint $S.Range($S.Cells.Item($top, $left), $S.Cells.Item($rKpi, $lastData)) $NAVY $WHITE $true
  Paint $S.Range($S.Cells.Item($rKpi, $left + 1), $S.Cells.Item($rKpi, $lastData)) $OLIVE $WHITE $true
  Paint $S.Cells.Item($rKpi, $left) $BLUE $WHITE $true
  for ($r = $rFirst; $r -lt $bottom; $r++) {
    $lbl = [string]$S.Cells.Item($r, $left).Text
    if ($lbl -match '^\d\d\.') { Paint $S.Range($S.Cells.Item($r, $left), $S.Cells.Item($r, $pctLast)) $SLATE $WHITE $true }
    else { $S.Cells.Item($r, $left).Font.Italic = $true }
  }
  Paint $S.Range($S.Cells.Item($bottom, $left), $S.Cells.Item($bottom, $pctLast)) $BLUE $WHITE $true

  # TAT Lose / Achieve rows (2022 method), plus the true rate that also counts late jobs without a reason
  $r1 = $bottom + 1; $r2 = $bottom + 2; $r3 = $bottom + 3
  $S.Cells.Item($r1, $left).Value2 = 'TAT Lose >4D Jobs'
  $S.Cells.Item($r2, $left).Value2 = 'TAT Achieve 1-4D'
  $S.Cells.Item($r3, $left).Value2 = 'TAT Achieve 1-4D (All Jobs)'
  for ($j = 1; $j -lt $ncol; $j++) {
    $tc = $pc0 + $j - 1; $kh = [string]$S.Cells.Item($rKpi, $tc).Text
    if ($kh -match 'D$') { continue }
    $pct = $S.Cells.Item($bottom, $tc).Address(0, 0)
    $mon = if ($kh -eq $ytm) { '' } else { $kh }
    $S.Cells.Item($r1, $tc).Formula = "=$pct"
    $S.Cells.Item($r2, $tc).Formula = "=1-$pct"
    $one = if ($mon) { "GETPIVOTDATA(`"Jobs`",$p2,`"Month`",`"$mon`",`"KPI2`",`"1-4D`")" } else { "GETPIVOTDATA(`"Jobs`",$p2,`"KPI2`",`"1-4D`")" }
    $S.Cells.Item($r3, $tc).Formula = "=IFERROR($one/$($S.Cells.Item($rDen, $tc).Address(0,0)),0)"
    Paint $S.Range($S.Cells.Item($r1, $tc), $S.Cells.Item($r1, $tc)) $RED $WHITE $true
    Paint $S.Range($S.Cells.Item($r2, $tc), $S.Cells.Item($r3, $tc)) $GREEN $WHITE $true
  }
  Paint $S.Range($S.Cells.Item($r1, $left), $S.Cells.Item($r1, $lastData)) $BROWN $WHITE $true
  Paint $S.Range($S.Cells.Item($r2, $left), $S.Cells.Item($r3, $lastData)) $OLIVE $WHITE $true
  $S.Range($S.Cells.Item($r1, $pc0), $S.Cells.Item($r3, $pctLast)).NumberFormat = '0.00%'

  # title banner
  $tr = $pt.TableRange2.Row - 2; $title = $S.Range($S.Cells.Item($tr, $left), $S.Cells.Item($tr, $pctLast))
  $title.Merge(); $title.Value2 = Report-Title $months
  Paint $title $RED $WHITE $true; $title.Font.Size = 20; $title.Font.Italic = $true; $title.HorizontalAlignment = -4108
  $S.Rows.Item($tr).RowHeight = 34


  # borders, alignment, widths
  $all = $S.Range($S.Cells.Item($top, $left), $S.Cells.Item($r3, $pctLast))
  $all.Borders.LineStyle = 1; $all.Borders.Color = $WHITE
  $S.Range($S.Cells.Item($top, $left + 1), $S.Cells.Item($r3, $pctLast)).HorizontalAlignment = -4108
  $S.Columns.Item($left).ColumnWidth = 46
  $S.Range($S.Cells.Item(1, $left + 1), $S.Cells.Item(1, $pctLast)).EntireColumn.ColumnWidth = 9
  $S.Range($S.Cells.Item(1, $pcol), $S.Cells.Item(1, $pcol + 6)).EntireColumn.Hidden = $true

  # slicers (Branch is not in the new report, so ASC Name is used instead)
  $sx = $S.Cells.Item($tr, $pctLast + 2).Left; $sy = $S.Cells.Item($tr, 1).Top
  $i = 0
  foreach ($fname in 'Region', 'ASC Name', 'Product category name') {
    $sc = $wb.SlicerCaches.Add2($pt, $fname)
    $sc.PivotTables.AddPivotTable($pt2)
    $sl = $sc.Slicers.Add($S, [Type]::Missing, "Slicer_$($fname -replace ' ','_')", $fname, $sy, $sx + 190 * $i, 180, 300)
    $i++
  }
  $S.Activate(); $S.Range('A1').Select() | Out-Null
}






