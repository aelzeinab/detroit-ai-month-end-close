<#
Last build step: needs Windows with desktop Excel 2021 or Microsoft 365. No Python needed.
Adds two PivotTables and two slicers to "AP Aging and Spend", recalculates, checks every tab
for errors and saves. Works on the file you name; close it in Excel first.

  powershell -ExecutionPolicy Bypass -File scripts\finish_in_excel.ps1 output\2020-06_close.xlsx
#>
param([Parameter(Mandatory = $true)][string]$Workbook)
$ErrorActionPreference = "Stop"
$path = (Resolve-Path $Workbook).Path
# Excel takes a few seconds to exit, and a script started in that time can be handed the closing
# copy, whose Open returns nothing. So retry the open.
function Open-Book($path, $readOnly) {
    for ($try = 1; $try -le 5; $try++) {
        $script:excel = New-Object -ComObject Excel.Application
        $script:excel.DisplayAlerts = $false
        $script:book = $script:excel.Workbooks.Open($path, 0, $readOnly)
        if ($script:book) { return }
        Start-Sleep -Seconds 2
    }
    throw "Excel did not open $path. Close Excel and try again."
}
$excel = $null; $book = $null
try {
    Open-Book $path $false
    Write-Output "Excel version $($excel.Version), build $($excel.Build)"
    $excel.CalculateFullRebuild()

    $test = $book.Worksheets.Item("Vendors and Accounts").Range("B5")
    if ($test.Text -like "#NAME*") { throw "This Excel does not have XLOOKUP. It needs Excel 2021 or Microsoft 365." }

    $sheet = $book.Worksheets.Item("AP Aging and Spend")
    if ($sheet.PivotTables().Count -gt 0) {
        Write-Output "PivotTables already exist; refreshing them"
        $book.RefreshAll()
    }
    else {
        # Widen columns whose text was cut off, then refit row heights. Two extra points per row
        # keep the bottoms of letters from being clipped in print. Done before the pivots, which
        # share rows with the aging tables.
        $widths = [ordered]@{
            "AI Review Log"             = @{ B = 17; C = 50; D = 42; H = 40; I = 17; K = 16; L = 16; M = 14; O = 16; P = 15; Q = 19 }
            "AP Data"                   = @{ B = 62; C = 32; F = 14; G = 29; H = 54; I = 38; K = 15; M = 34 }
            "Vendors and Accounts"      = @{ A = 54 }
            "Bank Rec"                  = @{ B = 19; D = 62; F = 34; H = 22; J = 13; K = 17; O = 18; R = 17; T = 30; L = 32 }
            "Fixed Assets and Prepaids" = @{ B = 40 }
            "AP Aging and Spend"        = @{ A = 62; B = 48; G = 29; J = 15; N = 18; Q = 16; R = 14 }
            "Budget vs Actual"          = @{}
            "Journal Entries"           = @{}
        }
        foreach ($tab in $widths.Keys) {
            $ws = $book.Worksheets.Item($tab)
            foreach ($column in $widths[$tab].Keys) { $ws.Columns.Item($column).ColumnWidth = $widths[$tab][$column] }
            $rows = $ws.UsedRange.Rows
            if ($tab -eq "AI Review Log") {
                # Print wraps long text a little earlier than the screen does. Fit the rows with
                # columns 8% narrower, then restore the widths, so no last line is cut off.
                [double[]]$full = @(1..17 | ForEach-Object { $ws.Columns.Item($_).ColumnWidth })
                for ($i = 1; $i -le 17; $i++) { $ws.Columns.Item($i).ColumnWidth = [double]($full[$i - 1] * 0.92) }
                [void]$rows.AutoFit()
                for ($i = 1; $i -le 17; $i++) { $ws.Columns.Item($i).ColumnWidth = [double]$full[$i - 1] }
            }
            else { [void]$rows.AutoFit() }
            for ($r = 1; $r -le $rows.Count; $r++) { $rows.Item($r).RowHeight = $rows.Item($r).RowHeight + 2 }
        }
        foreach ($tab in "AI Review Log", "AP Data") { $book.Worksheets.Item($tab).PageSetup.PrintTitleRows = '$5:$5' }

        $xlDatabase = 1; $xlRow = 1; $xlColumn = 2; $xlSum = -4157; $xlDescending = 2
        $sheet.Range("T4").Value2 = "PivotTables: real City spend, June 2020"
        $sheet.Range("T4").Font.Bold = $true
        $sheet.Range("T4").Font.Name = "Arial"

        $cache = $book.PivotCaches().Create($xlDatabase, "tblAP")
        $spend = $cache.CreatePivotTable($sheet.Range("T12"), "pvtVendorSpend")
        $spend.PivotFields("Department").Orientation = $xlColumn
        $spend.PivotFields("Vendor").Orientation = $xlRow
        $field = $spend.AddDataField($spend.PivotFields("Amount"), "Spend by vendor", $xlSum)
        $field.NumberFormat = "#,##0;(#,##0);-"
        $spend.PivotFields("Vendor").AutoSort($xlDescending, "Spend by vendor")

        $account = $cache.CreatePivotTable($sheet.Range("Z12"), "pvtAccountSpend")
        $account.PivotFields("Department").Orientation = $xlColumn
        $account.PivotFields("Account name").Orientation = $xlRow
        $field = $account.AddDataField($account.PivotFields("Amount"), "Spend by account", $xlSum)
        $field.NumberFormat = "#,##0;(#,##0);-"
        $account.PivotFields("Account name").AutoSort($xlDescending, "Spend by account")

        # Slicers sit in rows 5 to 11, above the pivots, and are sized so every button shows.
        $top = $sheet.Range("T5").Top + 2
        $left = $sheet.Range("T5").Left
        $height = $sheet.Range("T12").Top - $top - 4
        $n = 0
        foreach ($item in @(@("Department", 1, 220), @("Account name", 5, 880))) {
            $slicers = $book.SlicerCaches.Add2($spend, $item[0])
            $slicers.PivotTables.AddPivotTable($account)
            $slicer = $slicers.Slicers.Add($sheet, [Type]::Missing, "slc$n", $item[0], $top, $left, $item[2], $height)
            $slicer.NumberOfColumns = $item[1]
            $slicer.RowHeight = 16
            $left += $item[2] + 10
            $n++
        }

        # Print the pivots on their own page so they do not shrink the schedules beside them.
        $last = [math]::Max($spend.TableRange2.Row + $spend.TableRange2.Rows.Count, $account.TableRange2.Row + $account.TableRange2.Rows.Count) - 1
        $right = $account.TableRange2.Column + $account.TableRange2.Columns.Count - 1
        $used = $sheet.UsedRange
        $end = $used.Row + $used.Rows.Count - 1
        $sheet.PageSetup.PrintArea = "A1:R$end," + $sheet.Range($sheet.Range("T4"), $sheet.Cells.Item($last, $right)).Address($false, $false)
    }
    $excel.CalculateFull()

    $bad = 0
    foreach ($ws in $book.Worksheets) {
        try { $cells = $ws.UsedRange.SpecialCells(-4123, 16) } catch { $cells = $null }
        if ($cells) { $bad += $cells.Count; Write-Output "ERRORS on $($ws.Name): $($cells.Address($false, $false))" }
    }
    Write-Output "Formula errors: $bad"

    $total = [math]::Round($sheet.PivotTables("pvtVendorSpend").GetPivotData("Spend by vendor").Value2, 2)
    $lines = [math]::Round($excel.WorksheetFunction.Sum($book.Worksheets.Item("AP Data").ListObjects.Item("tblAP").ListColumns.Item("Amount").DataBodyRange), 2)
    Write-Output "Pivot total $total; AP Data total $lines; agree: $($total -eq $lines)"

    $summary = $book.Worksheets.Item("Summary")
    Write-Output "Close status: $($summary.Range('B12').Text)"
    for ($r = 31; $r -le 42; $r++) { Write-Output ("  {0}: {1}" -f $summary.Cells.Item($r, 1).Text, $summary.Cells.Item($r, 4).Text) }
    $summary.Activate()
    $book.Save()
    Write-Output "Saved $path"
}
finally {
    if ($book) { $book.Close($false) }
    if ($excel) { $excel.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel) }
}
