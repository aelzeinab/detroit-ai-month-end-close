<#
Types a set of review decisions into the workbook, then checks the result.
The reviewer name is recorded as given, so the log always shows who decided.

  powershell -ExecutionPolicy Bypass -File scripts\apply_review.ps1 output\2020-06_close.xlsx work\2020-06 "Claude (AI)" 2026-12-23
#>
param([Parameter(Mandatory = $true)][string]$Workbook, [Parameter(Mandatory = $true)][string]$WorkFolder,
      [Parameter(Mandatory = $true)][string]$Reviewer, [Parameter(Mandatory = $true)][string]$Date)
$ErrorActionPreference = "Stop"
$path = (Resolve-Path $Workbook).Path
$decisions = Import-Csv (Join-Path $WorkFolder "review_decisions.csv") -Encoding UTF8
$notes = Import-Csv (Join-Path $WorkFolder "review_explanations.csv") -Encoding UTF8
$invariant = [Globalization.CultureInfo]::InvariantCulture
$day = [datetime]::ParseExact($Date, "yyyy-MM-dd", $invariant).ToOADate()
# PowerShell remembers the type first written to Value2 and then refuses a number after text, so set it directly.
function Set-Cell($cell, $value) { [void][System.__ComObject].InvokeMember("Value2", [Reflection.BindingFlags]::SetProperty, $null, $cell, @($value)) }
$excel = $null; $book = $null
try {
    for ($try = 1; $try -le 5 -and -not $book; $try++) {
        $excel = New-Object -ComObject Excel.Application
        $excel.DisplayAlerts = $false
        $book = $excel.Workbooks.Open($path)
        if (-not $book) { Start-Sleep -Seconds 2 }
    }
    if (-not $book) { throw "Excel did not open $path" }
    if ($book.ReadOnly) { throw "The workbook is open somewhere else. Close it and run this again." }

    $log = $book.Worksheets.Item("AI Review Log")
    $table = $log.ListObjects.Item("tblLog")
    $column = @{}
    foreach ($name in "ID", "Decision", "Override value", "Reviewer", "Review date", "Status") { $column[$name] = $table.ListColumns.Item($name).Range.Column }
    $row = @{}
    for ($r = $table.DataBodyRange.Row; $r -lt $table.DataBodyRange.Row + $table.ListRows.Count; $r++) { $row[$log.Cells.Item($r, $column["ID"]).Text] = $r }
    foreach ($d in $decisions) {
        if (-not $row.ContainsKey($d.id)) { throw "No row for $($d.id)" }
        if ($log.Cells.Item($row[$d.id], $column["Decision"]).Text) { throw "$($d.id) already has a decision; nothing was saved" }
    }
    foreach ($d in $decisions) {
        $r = $row[$d.id]
        Set-Cell $log.Cells.Item($r, $column["Decision"]) ($d.decision)
        if ($d.override) { Set-Cell $log.Cells.Item($r, $column["Override value"]) ([double]::Parse($d.override, $invariant)) }
        Set-Cell $log.Cells.Item($r, $column["Reviewer"]) ($Reviewer)
        Set-Cell $log.Cells.Item($r, $column["Review date"]) ($day)
    }

    $bva = $book.Worksheets.Item("Budget vs Actual")
    $t = $bva.ListObjects.Item("tblBVA")
    foreach ($n in $notes) {
        $found = $false
        for ($i = 1; $i -le $t.ListRows.Count; $i++) {
            $cells = $t.ListRows.Item($i).Range
            if ($cells.Item(1, 1).Text -eq $n.department -and $cells.Item(1, 2).Text -eq $n.account) {
                Set-Cell $cells.Item(1, $t.ListColumns.Item("Explanation").Index) ($n.explanation)
                Set-Cell $cells.Item(1, $t.ListColumns.Item("Actual when written").Index) ([double]::Parse($n.actual, $invariant))
                $cells.Item(1, $t.ListColumns.Item("Actual when written").Index).Font.Color = 16711680  # blue, like the other typed values
                [void]$cells.EntireRow.AutoFit()
                $cells.EntireRow.RowHeight = $cells.EntireRow.RowHeight + 4  # keeps the last line from being clipped in print
                $found = $true
            }
        }
        if (-not $found) { throw "No budget row for $($n.department) $($n.account)" }
    }

    # Tasks 8 to 12 are the review steps. Task 13, the final sign-off, is left for the owner.
    $list = $book.Worksheets.Item("Checklist").ListObjects.Item("tblTasks")
    foreach ($i in 8..12) {
        $cells = $list.ListRows.Item($i).Range
        Set-Cell $cells.Item(1, 4) ("Done")
        Set-Cell $cells.Item(1, 5) ($Reviewer)
        Set-Cell $cells.Item(1, 6) ($day)
    }

    $summary = $book.Worksheets.Item("Summary")
    $line = $summary.Range("A50:E50")
    $line.Merge()
    $line.WrapText = $true
    $line.VerticalAlignment = -4160
    $line.Font.Name = "Arial"; $line.Font.Size = 10; $line.Font.Bold = $true
    Set-Cell $summary.Range("A50") ("Review status: $Reviewer prepared these entries and also made the review decisions, at the owner's request. No person has reviewed them yet, so the final sign-off is open.")
    $summary.Rows.Item(50).RowHeight = 28

    $excel.CalculateFullRebuild()
    $book.RefreshAll()
    $excel.CalculateUntilAsyncQueriesDone()

    Write-Output "Close status: $($summary.Range('B12').Text); waiting: $($summary.Range('B13').Text); to explain: $($summary.Range('B15').Text); checklist: $($summary.Range('B16').Text)"
    $ok = $true
    for ($r = 31; $r -le 42; $r++) {
        $result = $summary.Cells.Item($r, 4).Text
        if ($result -ne "OK") { $ok = $false }
        Write-Output ("  {0}: {1}" -f $summary.Cells.Item($r, 1).Text, $result)
    }
    $tb = $book.Worksheets.Item("Trial Balance")
    for ($r = 6; $r -le 31; $r++) { Write-Output ("  TB {0} {1}: {2}" -f $tb.Cells.Item($r, 1).Text, $tb.Cells.Item($r, 2).Text, $tb.Cells.Item($r, 11).Text) }
    if (-not $ok) { throw "A tie-out is not OK, so nothing was saved" }
    $book.Save()
    Write-Output "Saved $path"
}
finally {
    if ($book) { $book.Close($false) }
    if ($excel) { $excel.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel) }
}
