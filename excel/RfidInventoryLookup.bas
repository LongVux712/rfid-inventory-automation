Attribute VB_Name = "modRfidInventory"
Option Explicit

' Update this path to your shared network folder (or local sample_data\master_data.sample.csv for testing)
Private Const MASTER_CSV_PATH As String = "\\fileserver\shared\rfid-inventory\master_data.csv"
Private Const SCAN_SHEET_NAME As String = "InventoryScan"
Private Const MASTER_SHEET_NAME As String = "MasterData"
Private Const DATA_START_ROW As Long = 5
Private Const NOT_FOUND_TEXT As String = "Not Found"

' Primary button: refresh MasterData from shared CSV and run VLOOKUP across all scanned RFIDs
Public Sub RefreshAndLookup()
    RefreshAndLookupCore True
End Sub

' Secondary button: clear scanned session data after confirmation
Public Sub ClearScannedData()
    Dim ans As VbMsgBoxResult
    ans = MsgBox("Clear all scanned RFID rows on " & SCAN_SHEET_NAME & "?", _
                 vbYesNo + vbQuestion + vbDefaultButton2, "Confirm Clear")
    If ans <> vbYes Then Exit Sub
    ClearScannedDataCore
End Sub

Public Sub ClearScannedDataCore()
    Dim wsScan As Worksheet
    Dim lastRow As Long

    Set wsScan = GetScanSheet()
    lastRow = Application.WorksheetFunction.Max( _
        wsScan.Cells(wsScan.Rows.Count, "A").End(xlUp).Row, _
        wsScan.Cells(wsScan.Rows.Count, "B").End(xlUp).Row, _
        wsScan.Cells(wsScan.Rows.Count, "E").End(xlUp).Row)

    If lastRow >= DATA_START_ROW Then
        wsScan.Range("A" & DATA_START_ROW & ":E" & lastRow).ClearContents
    End If

    wsScan.Range("A" & DATA_START_ROW & ":A1048576").NumberFormat = "@"
    wsScan.Activate
    wsScan.Cells(DATA_START_ROW, "A").Select
End Sub

Public Sub RefreshAndLookupCore(Optional ByVal showMessage As Boolean = True)
    Dim wsScan As Worksheet
    Dim wsMaster As Worksheet
    Dim lastMasterRow As Long
    Dim lastScanRow As Long
    Dim lastOldResultRow As Long
    Dim clearFromRow As Long
    Dim prevCalc As XlCalculation
    Dim csvUpdatedAt As Date
    Dim totalScanned As Long
    Dim countOk As Long
    Dim countDup As Long
    Dim countNotFound As Long

    Set wsScan = GetScanSheet()

    If Dir(MASTER_CSV_PATH) = "" Then
        If showMessage Then
            MsgBox "Master CSV not found at:" & vbCrLf & MASTER_CSV_PATH, vbCritical
        End If
        Exit Sub
    End If

    prevCalc = Application.Calculation
    On Error GoTo ErrHandler

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    Application.StatusBar = "Refreshing MasterData from host CSV..."

    ' 1) Load UTF-8 CSV into MasterData sheet without holding a file lock
    Set wsMaster = GetOrCreateSheet(MASTER_SHEET_NAME)
    lastMasterRow = LoadCsvToMasterSheet(MASTER_CSV_PATH, wsMaster)
    csvUpdatedAt = FileDateTime(MASTER_CSV_PATH)

    If lastMasterRow < 2 Then
        Err.Raise vbObjectError + 1001, , "Master CSV contains no data rows."
    End If

    wsScan.Range("H3").NumberFormat = "@"
    wsScan.Range("H3").Value = Format(csvUpdatedAt, "yyyy-mm-dd hh:nn")
    wsScan.Range("A" & DATA_START_ROW & ":A1048576").NumberFormat = "@"

    ' 2) Locate scanned rows and clear stale lookup rows below
    lastScanRow = wsScan.Cells(wsScan.Rows.Count, "A").End(xlUp).Row
    lastOldResultRow = Application.WorksheetFunction.Max( _
        wsScan.Cells(wsScan.Rows.Count, "B").End(xlUp).Row, _
        wsScan.Cells(wsScan.Rows.Count, "E").End(xlUp).Row)
    clearFromRow = Application.WorksheetFunction.Max(lastScanRow + 1, DATA_START_ROW)
    If lastOldResultRow >= clearFromRow Then
        wsScan.Range("B" & clearFromRow & ":E" & lastOldResultRow).ClearContents
    End If

    ' 3) Trim scanned RFIDs and populate VLOOKUP + duplicate detection formulas
    If lastScanRow >= DATA_START_ROW Then
        CleanScannedColumn wsScan, DATA_START_ROW, lastScanRow

        Dim lookupRange As String
        lookupRange = "'" & MASTER_SHEET_NAME & "'!$A$2:$D$" & lastMasterRow

        wsScan.Range("B" & DATA_START_ROW & ":E" & lastScanRow).NumberFormat = "General"

        wsScan.Range("B" & DATA_START_ROW & ":B" & lastScanRow).Formula = _
            "=IF(A" & DATA_START_ROW & "="""","""",IFERROR(VLOOKUP(A" & DATA_START_ROW & "," & lookupRange & ",2,FALSE),""" & NOT_FOUND_TEXT & """))"
        wsScan.Range("C" & DATA_START_ROW & ":C" & lastScanRow).Formula = _
            "=IF(A" & DATA_START_ROW & "="""","""",IFERROR(VLOOKUP(A" & DATA_START_ROW & "," & lookupRange & ",3,FALSE),""""))"
        wsScan.Range("D" & DATA_START_ROW & ":D" & lastScanRow).Formula = _
            "=IF(A" & DATA_START_ROW & "="""","""",IFERROR(VLOOKUP(A" & DATA_START_ROW & "," & lookupRange & ",4,FALSE),""""))"
        wsScan.Range("E" & DATA_START_ROW & ":E" & lastScanRow).Formula = _
            "=IF(A" & DATA_START_ROW & "="""","""",IF(COUNTIF($A$" & DATA_START_ROW & ":A" & DATA_START_ROW & ",A" & DATA_START_ROW & ")>1,""Duplicate"",IF(B" & DATA_START_ROW & "=""" & NOT_FOUND_TEXT & """,""" & NOT_FOUND_TEXT & """,""OK"")))"

        Application.Calculation = xlCalculationAutomatic
        wsScan.Calculate

        totalScanned = Application.WorksheetFunction.CountA(wsScan.Range("A" & DATA_START_ROW & ":A" & lastScanRow))
        countOk = Application.WorksheetFunction.CountIf(wsScan.Range("E" & DATA_START_ROW & ":E" & lastScanRow), "OK")
        countDup = Application.WorksheetFunction.CountIf(wsScan.Range("E" & DATA_START_ROW & ":E" & lastScanRow), "Duplicate")
        countNotFound = Application.WorksheetFunction.CountIf(wsScan.Range("E" & DATA_START_ROW & ":E" & lastScanRow), NOT_FOUND_TEXT)
    Else
        Application.Calculation = xlCalculationAutomatic
        wsScan.Calculate
    End If

    wsScan.Activate
    wsScan.Cells(Application.WorksheetFunction.Max(lastScanRow + 1, DATA_START_ROW), "A").Select

    Application.Calculation = prevCalc
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.StatusBar = False

    If showMessage Then
        MsgBox "Refresh & lookup complete!" & vbCrLf & _
               "- MasterData rows: " & (lastMasterRow - 1) & " (updated " & Format(csvUpdatedAt, "yyyy-mm-dd hh:nn:ss") & ")" & vbCrLf & _
               "- Total scanned: " & totalScanned & vbCrLf & _
               "  + Matched (OK): " & countOk & vbCrLf & _
               "  + Duplicate: " & countDup & vbCrLf & _
               "  + Not Found: " & countNotFound, vbInformation, "Inventory Summary"
    End If
    Exit Sub

ErrHandler:
    Application.Calculation = prevCalc
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.StatusBar = False
    If showMessage Then
        MsgBox "Refresh failed: " & Err.Description, vbCritical, "Error"
    Else
        Err.Raise Err.Number, Err.Source, Err.Description
    End If
End Sub

Private Sub CleanScannedColumn(ByVal ws As Worksheet, ByVal startRow As Long, ByVal endRow As Long)
    Dim rng As Range
    Dim vals As Variant
    Dim i As Long
    Dim s As String

    Set rng = ws.Range("A" & startRow & ":A" & endRow)
    If endRow = startRow Then
        s = Trim$(Replace(Replace(CStr(rng.Value), vbCr, ""), vbLf, ""))
        rng.NumberFormat = "@"
        rng.Value = s
        Exit Sub
    End If

    vals = rng.Value
    For i = 1 To UBound(vals, 1)
        If Not IsEmpty(vals(i, 1)) Then
            vals(i, 1) = Trim$(Replace(Replace(CStr(vals(i, 1)), vbCr, ""), vbLf, ""))
        End If
    Next i
    rng.NumberFormat = "@"
    rng.Value = vals
End Sub

Private Function GetScanSheet() As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SCAN_SHEET_NAME)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ActiveSheet
    End If
    Set GetScanSheet = ws
End Function

Private Function GetOrCreateSheet(ByVal sheetName As String) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = sheetName
    End If
    Set GetOrCreateSheet = ws
End Function

Private Function LoadCsvToMasterSheet(ByVal csvPath As String, ByVal wsMaster As Worksheet) As Long
    Dim stm As Object
    Dim rawText As String
    Dim lines() As String
    Dim i As Long, c As Long, rowCount As Long
    Dim cols() As String
    Dim dataArr() As Variant

    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2 ' adTypeText
    stm.Charset = "utf-8"
    stm.Open
    stm.LoadFromFile csvPath
    rawText = stm.ReadText(-1)
    stm.Close

    If Left$(rawText, 1) = ChrW(&HFEFF) Then
        rawText = Mid$(rawText, 2)
    End If

    rawText = Replace(rawText, vbCrLf, vbLf)
    rawText = Replace(rawText, vbCr, vbLf)
    lines = Split(rawText, vbLf)

    rowCount = 0
    For i = LBound(lines) To UBound(lines)
        If Len(Trim$(lines(i))) > 0 Then rowCount = rowCount + 1
    Next i
    If rowCount = 0 Then
        LoadCsvToMasterSheet = 0
        Exit Function
    End If

    ReDim dataArr(1 To rowCount, 1 To 4)
    rowCount = 0
    For i = LBound(lines) To UBound(lines)
        If Len(Trim$(lines(i))) > 0 Then
            rowCount = rowCount + 1
            cols = ParseCsvLine(lines(i), 4)
            For c = 1 To 4
                dataArr(rowCount, c) = cols(c)
            Next c
        End If
    Next i

    wsMaster.Cells.ClearContents
    wsMaster.Columns("A:D").NumberFormat = "@"
    wsMaster.Range("A1").Resize(rowCount, 4).Value = dataArr

    With wsMaster.Range("A1:D1")
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 78, 120)
    End With

    LoadCsvToMasterSheet = rowCount
End Function

Private Function ParseCsvLine(ByVal lineText As String, ByVal maxCols As Long) As String()
    Dim result() As String
    Dim colIdx As Long, i As Long, n As Long
    Dim ch As String, cur As String
    Dim inQuotes As Boolean

    ReDim result(1 To maxCols)
    colIdx = 1
    n = Len(lineText)
    i = 1

    Do While i <= n
        ch = Mid$(lineText, i, 1)
        If inQuotes Then
            If ch = """" Then
                If i < n And Mid$(lineText, i + 1, 1) = """" Then
                    cur = cur & """"
                    i = i + 1
                Else
                    inQuotes = False
                End If
            Else
                cur = cur & ch
            End If
        Else
            If ch = """" And Len(cur) = 0 Then
                inQuotes = True
            ElseIf ch = "," Then
                If colIdx <= maxCols Then result(colIdx) = cur
                colIdx = colIdx + 1
                cur = ""
            Else
                cur = cur & ch
            End If
        End If
        i = i + 1
    Loop

    If colIdx <= maxCols Then result(colIdx) = cur
    ParseCsvLine = result
End Function
