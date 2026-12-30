<#
.SYNOPSIS
    Generates a clean, formatted Excel inventory template (.xlsm) pre-populated
    with sample_data\master_data.sample.csv (zero real production data).
.NOTES
    After running this script, open the generated workbook, press Alt+F11,
    and import excel\RfidInventoryLookup.bas (Excel Trust Center blocks
    programmatic VBA injection by default).
#>
$ErrorActionPreference = "Stop"

function Rgb([int]$r, [int]$g, [int]$b) {
    return $r + ($g * 256) + ($b * 65536)
}

$repoRoot = Split-Path -Parent $PSScriptRoot
$csvPath = Join-Path $repoRoot "sample_data\master_data.sample.csv"
$outputPath = Join-Path $repoRoot "excel\RFID_Inventory_Template.xlsm"

$csvRows = Import-Csv -LiteralPath $csvPath
$totalMasterRows = $csvRows.Count + 1
$masterArr = New-Object 'object[,]' $totalMasterRows, 4
$masterArr[0, 0] = "rfid"
$masterArr[0, 1] = "ion"
$masterArr[0, 2] = "schedule"
$masterArr[0, 3] = "customer"
for ($i = 0; $i -lt $csvRows.Count; $i++) {
    $masterArr[($i + 1), 0] = [string]$csvRows[$i].rfid
    $masterArr[($i + 1), 1] = [string]$csvRows[$i].ion
    $masterArr[($i + 1), 2] = [string]$csvRows[$i].schedule
    $masterArr[($i + 1), 3] = [string]$csvRows[$i].customer
}

$excel = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false

    $wb = $excel.Workbooks.Add()
    while ($wb.Worksheets.Count -gt 1) {
        $wb.Worksheets.Item($wb.Worksheets.Count).Delete()
    }

    $wsScan = $wb.Worksheets.Item(1)
    $wsScan.Name = "InventoryScan"
    $wsScan.Cells.Font.Name = "Calibri"
    $wsScan.Cells.Font.Size = 11

    $widths = @{ A = 30; B = 18; C = 15; D = 14; E = 18; F = 14; G = 16; H = 20 }
    foreach ($col in $widths.Keys) { $wsScan.Columns.Item($col).ColumnWidth = $widths[$col] }
    $wsScan.Rows.Item(1).RowHeight = 28
    $wsScan.Rows.Item(2).RowHeight = 20
    $wsScan.Rows.Item(3).RowHeight = 24
    $wsScan.Rows.Item(4).RowHeight = 24

    $banner = $wsScan.Range("A1:H1")
    $banner.Merge()
    $banner.Value = "RFID INVENTORY COUNT - MASTER DATA LOOKUP"
    $banner.Font.Bold = $true
    $banner.Font.Size = 13
    $banner.Font.Color = Rgb 255 255 255
    $banner.Interior.Color = Rgb 31 78 120
    $banner.HorizontalAlignment = -4108
    $banner.VerticalAlignment = -4108

    $kpiHeaders = @{ D2 = "Total Scanned"; E2 = "Matched (OK)"; F2 = "Duplicate"; G2 = "Not Found"; H2 = "Master Updated" }
    foreach ($k in $kpiHeaders.Keys) {
        $cell = $wsScan.Range($k)
        $cell.Value = $kpiHeaders[$k]
        $cell.Font.Bold = $true
        $cell.Font.Size = 9.5
        $cell.Font.Color = Rgb 64 64 64
        $cell.Interior.Color = Rgb 242 245 249
        $cell.HorizontalAlignment = -4108
        $cell.VerticalAlignment = -4108
    }

    $wsScan.Range("D3").Formula = "=COUNTA(A5:A100000)"
    $wsScan.Range("E3").Formula = '=COUNTIF(E5:E100000,"OK")'
    $wsScan.Range("F3").Formula = '=COUNTIF(E5:E100000,"Duplicate")'
    $wsScan.Range("G3").Formula = '=COUNTIF(E5:E100000,"Not Found")'
    $wsScan.Range("H3").NumberFormat = "@"
    $wsScan.Range("H3").Value = "Sample Data"

    $wsScan.Range("D3:H3").Font.Bold = $true
    $wsScan.Range("D3:H3").HorizontalAlignment = -4108
    $wsScan.Range("D3:H3").VerticalAlignment = -4108
    $wsScan.Range("D3:G3").NumberFormat = "#,##0"
    $wsScan.Range("D3").Font.Color = Rgb 31 78 120
    $wsScan.Range("E3").Font.Color = Rgb 16 124 65
    $wsScan.Range("F3").Font.Color = Rgb 156 101 0
    $wsScan.Range("G3").Font.Color = Rgb 192 0 0
    $wsScan.Range("H3").Font.Size = 9.5

    $kpiBox = $wsScan.Range("D2:H3")
    foreach ($edge in 7..12) {
        $kpiBox.Borders.Item($edge).LineStyle = 1
        $kpiBox.Borders.Item($edge).Color = Rgb 208 215 222
    }

    $headers = @{ A4 = "RFID (Scan Here)"; B4 = "ION"; C4 = "Schedule"; D4 = "Customer"; E4 = "Status" }
    foreach ($k in $headers.Keys) {
        $cell = $wsScan.Range($k)
        $cell.Value = $headers[$k]
        $cell.Font.Bold = $true
        $cell.Font.Color = Rgb 255 255 255
        $cell.Interior.Color = Rgb 47 85 151
        $cell.HorizontalAlignment = -4108
        $cell.VerticalAlignment = -4108
    }

    $wsScan.Range("A5:A1048576").NumberFormat = "@"
    $wsScan.Range("E5:E100000").HorizontalAlignment = -4108

    $statusRange = $wsScan.Range("E5:E100000")
    $fcOk = $statusRange.FormatConditions.Add(1, 3, '="OK"')
    $fcOk.Interior.Color = Rgb 226 239 218; $fcOk.Font.Color = Rgb 55 86 35; $fcOk.Font.Bold = $true
    $fcDup = $statusRange.FormatConditions.Add(1, 3, '="Duplicate"')
    $fcDup.Interior.Color = Rgb 255 242 204; $fcDup.Font.Color = Rgb 156 101 0; $fcDup.Font.Bold = $true
    $fcNf = $statusRange.FormatConditions.Add(1, 3, '="Not Found"')
    $fcNf.Interior.Color = Rgb 252 228 214; $fcNf.Font.Color = Rgb 192 0 0; $fcNf.Font.Bold = $true

    $topPos = $wsScan.Range("A2").Top + 4
    $btnHeight = $wsScan.Range("A2:A3").Height - 8

    $btn1 = $wsScan.Shapes.AddShape(5, $wsScan.Range("A2").Left + 4, $topPos, $wsScan.Range("A2:B2").Width - 10, $btnHeight)
    $btn1.Placement = 3; $btn1.Fill.ForeColor.RGB = Rgb 16 124 65; $btn1.Line.Visible = 0
    $btn1.TextFrame2.TextRange.Text = "Refresh & Lookup"; $btn1.TextFrame2.VerticalAnchor = 3
    $btn1.TextFrame2.TextRange.ParagraphFormat.Alignment = 2; $btn1.TextFrame2.TextRange.Font.Bold = -1
    $btn1.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = Rgb 255 255 255
    $btn1.OnAction = "RefreshAndLookup"

    $btn2 = $wsScan.Shapes.AddShape(5, $wsScan.Range("C2").Left + 3, $topPos, $wsScan.Range("C2").Width - 8, $btnHeight)
    $btn2.Placement = 3; $btn2.Fill.ForeColor.RGB = Rgb 196 49 75; $btn2.Line.Visible = 0
    $btn2.TextFrame2.TextRange.Text = "Clear Scan"; $btn2.TextFrame2.VerticalAnchor = 3
    $btn2.TextFrame2.TextRange.ParagraphFormat.Alignment = 2; $btn2.TextFrame2.TextRange.Font.Bold = -1
    $btn2.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = Rgb 255 255 255
    $btn2.OnAction = "ClearScannedData"

    $wsMaster = $wb.Worksheets.Add([System.Reflection.Missing]::Value, $wsScan)
    $wsMaster.Name = "MasterData"
    $wsMaster.Columns.Item("A:D").NumberFormat = "@"
    $wsMaster.Range("A1").Resize($totalMasterRows, 4).Value2 = $masterArr
    $wsMaster.Range("A1:D1").Font.Bold = $true
    $wsMaster.Range("A1:D1").Font.Color = Rgb 255 255 255
    $wsMaster.Range("A1:D1").Interior.Color = Rgb 31 78 120
    $wsMaster.Activate(); $wsMaster.Range("A2").Select() | Out-Null; $excel.ActiveWindow.FreezePanes = $true

    $wsScan.Activate(); $wsScan.Range("A5").Select() | Out-Null; $excel.ActiveWindow.FreezePanes = $true

    if (Test-Path -LiteralPath $outputPath) { Remove-Item -LiteralPath $outputPath -Force }
    $wb.SaveAs($outputPath, 52)
    $wb.Close($false)
    Write-Output "TEMPLATE_CREATED=$outputPath"
} finally {
    if ($excel) {
        $excel.Quit()
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
    }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
