<#
Exports every tab of a workbook to PNG, through Excel's PDF export and the Windows PDF renderer.
Opens the workbook read-only and never saves it.

  powershell -ExecutionPolicy Bypass -File scripts\export_screenshots.ps1 output\2020-06_close.xlsx docs\screenshots
#>
param([Parameter(Mandatory = $true)][string]$Workbook, [Parameter(Mandatory = $true)][string]$Folder)
$ErrorActionPreference = "Stop"
$path = (Resolve-Path $Workbook).Path
$out = (New-Item -ItemType Directory -Force $Folder).FullName
$tmp = Join-Path $env:TEMP ("close_pdf_" + [guid]::NewGuid().ToString("N"))
[void](New-Item -ItemType Directory $tmp)

Add-Type -AssemblyName System.Runtime.WindowsRuntime
[void][Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime]
[void][Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType = WindowsRuntime]
[void][Windows.Storage.Streams.InMemoryRandomAccessStream, Windows.Storage.Streams, ContentType = WindowsRuntime]
$ext = [System.WindowsRuntimeSystemExtensions].GetMethods()
$asTask = $ext | Where-Object { $_.Name -eq "AsTask" -and $_.IsGenericMethod -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq "IAsyncOperation``1" } | Select-Object -First 1
$asAction = $ext | Where-Object { $_.Name -eq "AsTask" -and -not $_.IsGenericMethod -and $_.GetParameters().Count -eq 1 } | Select-Object -First 1
function Wait-Result($op, $type) { $t = $asTask.MakeGenericMethod($type).Invoke($null, @($op)); $t.Wait(); $t.Result }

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
    Open-Book $path $true
    $n = 0
    foreach ($ws in $book.Worksheets) {
        $n++
        $name = "{0:00}_{1}" -f $n, ($ws.Name -replace "[^A-Za-z0-9]+", "_")
        $pdf = Join-Path $tmp "$name.pdf"
        [void]$ws.PageSetup.Pages.Count  # makes Excel work out the page breaks; without it a long tab is cut off after page 1
        $ws.ExportAsFixedFormat(0, $pdf)
        $file = Wait-Result ([Windows.Storage.StorageFile]::GetFileFromPathAsync($pdf)) ([Windows.Storage.StorageFile])
        $doc = Wait-Result ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($file)) ([Windows.Data.Pdf.PdfDocument])
        for ($p = 0; $p -lt $doc.PageCount; $p++) {
            $page = $doc.GetPage($p)
            $stream = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
            $options = New-Object Windows.Data.Pdf.PdfPageRenderOptions
            $options.DestinationWidth = 2200
            $asAction.Invoke($null, @($page.RenderToStreamAsync($stream, $options))).Wait()
            $suffix = if ($doc.PageCount -gt 1) { "_p$($p + 1)" } else { "" }
            $target = [IO.File]::Create((Join-Path $out "$name$suffix.png"))
            $source = [System.IO.WindowsRuntimeStreamExtensions]::AsStreamForRead($stream.GetInputStreamAt(0))
            $source.CopyTo($target)
            $target.Close(); $page.Dispose()
        }
        Write-Output "$name pages $($doc.PageCount)"
    }
}
finally {
    if ($book) { $book.Close($false) }
    if ($excel) { $excel.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel) }
}

Remove-Item $tmp -Recurse -Force
