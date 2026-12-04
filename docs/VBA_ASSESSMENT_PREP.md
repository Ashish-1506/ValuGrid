# VBA Assessment Prep: Product Control

This guide is for timed quantitative and Product Control VBA assessments. The examples use neutral worksheet names and late-bound `Scripting.Dictionary` / `FileSystemObject` objects, so they do not require extra VBA references.

## Numerical note for ValuGrid

VBA and Excel are useful for fast workbook control tasks, but Excel cells are stored as binary floating-point numbers. `Currency` has a fixed four-decimal scale, while a `Variant/Decimal` value has a limited decimal range and is not a replacement for the project's full valuation engine. Use VBA arrays to avoid slow worksheet calls, avoid adding unnecessary rounding, and leave authoritative valuation arithmetic to ValuGrid's Python `Decimal` engine at precision 28.

## Top 10 Patterns

### 1. `Option Explicit` and explicit types

Put `Option Explicit` at the top of every standard and worksheet module. Declare every variable and use `Long` for worksheet row and column indexes. VBA's `Integer` overflows above 32,767, while a sheet can contain over a million rows.

```vb
Option Explicit

Public Sub CountPositions()
    Dim positionSheet As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long

    Set positionSheet = ThisWorkbook.Worksheets("Positions")
    lastRow = positionSheet.Cells(positionSheet.Rows.Count, 1).End(xlUp).Row
    For rowIndex = 2 To lastRow
        ' Process the position row.
    Next rowIndex
End Sub
```

Use `Double` for timers and large numeric measurements, `Date` for dates, `String` for identifiers, and `Variant` when receiving a range into an array. A `Variant` containing a `Decimal` is possible with `CDec`, but Excel-originated numbers have already passed through Excel's numeric representation.

### 2. Choose `For Each` versus indexed loops deliberately

Use `For Each` when the item itself is the work unit, such as a worksheet, dictionary key, or file. Use an indexed loop when row numbers matter, when reading a two-dimensional array, or when writing to a corresponding row.

```vb
Dim sheetItem As Worksheet
For Each sheetItem In ThisWorkbook.Worksheets
    Debug.Print sheetItem.Name
Next sheetItem

Dim rowIndex As Long
For rowIndex = 2 To UBound(values, 1)
    ' The row index is needed to address values(rowIndex, columnIndex).
Next rowIndex
```

### 3. Use a `Scripting.Dictionary` for O(N) reconciliation

Build an index once, then look up each key once. A nested scan is O(N x M); a dictionary-based reconciliation is O(N + M) on average. Set `CompareMode` before adding keys. Decide explicitly how to handle blank and duplicate IDs.

```vb
Dim positionsById As Object
Set positionsById = CreateObject("Scripting.Dictionary")
positionsById.CompareMode = vbTextCompare

positionsById.Add CStr(positionId), rowIndex
If positionsById.Exists(CStr(otherId)) Then
    ' Compare the corresponding row.
End If
```

Dictionary lookup is case-insensitive here, but the ID is otherwise preserved. Do not silently let duplicate keys overwrite an earlier trade.

### 4. Read and write 2D `Variant` arrays in bulk

Every COM call to a worksheet cell has overhead. Read one contiguous block using `.Value2`, calculate in memory, and write one contiguous result block. This is usually the largest performance improvement for 10,000+ rows.

```vb
Dim data As Variant
Dim results() As Variant
data = positionSheet.Range("A1").CurrentRegion.Value2
ReDim results(1 To UBound(data, 1) - 1, 1 To 1)

For rowIndex = 2 To UBound(data, 1)
    results(rowIndex - 1, 1) = data(rowIndex, 4)
Next rowIndex

positionSheet.Cells(1, 8).Value2 = "Result"
positionSheet.Cells(2, 8).Resize(UBound(results, 1), 1).Value2 = results
```

Use `.Value2` to avoid implicit currency/date conversions. Validate row and column counts before calling `UBound`; an empty range or single cell may not have the dimensions your code expects.

### 5. Filter and copy visible cells safely

`AutoFilter` can avoid manual loops for simple tabular filters. `SpecialCells(xlCellTypeVisible)` raises error 1004 when no data rows are visible, so isolate that call and test the returned range.

```vb
Dim tableRange As Range
Dim visibleRows As Range

Set tableRange = sourceSheet.Range("A1").CurrentRegion
tableRange.AutoFilter Field:=statusColumn, Criteria1:="RED"

If tableRange.Rows.Count > 1 Then
    On Error Resume Next
    Set visibleRows = tableRange.Offset(1, 0).Resize(tableRange.Rows.Count - 1) _
        .SpecialCells(xlCellTypeVisible)
    If Err.Number <> 0 Then
        Err.Clear
        Set visibleRows = Nothing
    End If
    On Error GoTo 0
End If

If Not visibleRows Is Nothing Then
    visibleRows.Copy Destination:=redSheet.Range("A2")
End If
If sourceSheet.AutoFilterMode Then sourceSheet.AutoFilterMode = False
```

For multiple desks or complex rules, dictionary grouping and one array write per output sheet are often easier to reason about and faster than repeatedly filtering.

### 6. Use structured error handling and restore Excel state

Capture the prior application state. Restore it on both success and failure. Do not leave `ScreenUpdating`, calculation, alerts, or events disabled if an error occurs.

```vb
Public Sub UpdateWorkbook()
    Dim previousScreenUpdating As Boolean
    Dim errorNumber As Long
    Dim errorDescription As String

    On Error GoTo ErrHandler
    previousScreenUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False

    ' Work goes here.

CleanExit:
    Application.ScreenUpdating = previousScreenUpdating
    Exit Sub

ErrHandler:
    errorNumber = Err.Number
    errorDescription = Err.Description
    On Error Resume Next
    Application.ScreenUpdating = previousScreenUpdating
    On Error GoTo 0
    MsgBox "Update failed (" & CStr(errorNumber) & "): " & errorDescription, vbCritical
End Sub
```

For functions that return a value, set the return value only on success and raise or report a clear error otherwise. Avoid a procedure-wide `On Error Resume Next`.

### 7. Handle worksheet and workbook events without recursion

Event procedures belong in the relevant worksheet or `ThisWorkbook` code module, not a standard `.bas` module. Changing a cell inside `Worksheet_Change` can retrigger the event; disable events briefly and restore the old state in cleanup.

```vb
Private Sub Worksheet_Change(ByVal Target As Range)
    Dim previousEvents As Boolean

    If Intersect(Target, Me.Range("rngPositionsPath")) Is Nothing Then Exit Sub
    On Error GoTo ErrHandler
    previousEvents = Application.EnableEvents
    Application.EnableEvents = False
    Me.Range("rngInputStatus").Value2 = "Input path changed"

CleanExit:
    Application.EnableEvents = previousEvents
    Exit Sub

ErrHandler:
    MsgBox "Input change handler failed: " & Err.Description, vbExclamation
    Resume CleanExit
End Sub
```

Keep event handlers short. Put validation and reusable work in ordinary procedures that can also be called from a button.

### 8. Normalize strings and dates at the boundary

Trim identifiers, compare case-insensitively only when the business key is case-insensitive, and parse dates using a known input format. `CDate("03/04/2026")` is locale-dependent. Prefer a documented ISO format such as `YYYY-MM-DD` and `DateSerial(year, month, day)`.

```vb
Private Function ParseIsoDate(ByVal textValue As String) As Date
    Dim parts As Variant
    parts = Split(Trim$(textValue), "-")
    If UBound(parts) <> 2 Then Err.Raise vbObjectError + 900, , "Expected YYYY-MM-DD."
    ParseIsoDate = DateSerial(CInt(parts(0)), CInt(parts(1)), CInt(parts(2)))
End Function
```

For timestamps, specify whether values are UTC or local time. Excel date serials do not carry a timezone. Avoid comparing a local `Now` value with a UTC timestamp without an explicit conversion policy.

### 9. Use `FileSystemObject` for reliable file discovery and checks

Late binding avoids a missing-reference compile error on another machine. Check that the folder exists, the file has the expected extension, and `Size > 0`. Close streams and release object references on all paths.

```vb
Dim fileSystem As Object
Dim inputFolder As Object
Dim candidate As Object
Set fileSystem = CreateObject("Scripting.FileSystemObject")
If Not fileSystem.FolderExists(folderPath) Then
    Err.Raise vbObjectError + 901, , "Input folder does not exist."
End If
Set inputFolder = fileSystem.GetFolder(folderPath)
For Each candidate In inputFolder.Files
    If LCase$(fileSystem.GetExtensionName(candidate.Name)) = "csv" Then
        If candidate.Size > 0 Then Debug.Print candidate.Path
    End If
Next candidate
```

Use a CSV-aware importer such as an Excel `QueryTable` for quoted CSV fields; `Split(line, ",")` is not a correct general CSV parser.

### 10. Qualify objects and avoid `Select`/`Activate`

Use `ThisWorkbook` for the workbook containing the macro, then qualify every worksheet and range. `ActiveWorkbook`, `ActiveSheet`, `Range`, and `Cells` can silently target the wrong object after a user clicks another workbook.

```vb
Dim controlSheet As Worksheet
Set controlSheet = ThisWorkbook.Worksheets("Control_Panel")
controlSheet.Range("A1").Value2 = "Ready"
lastRow = controlSheet.Cells(controlSheet.Rows.Count, 1).End(xlUp).Row
```

Use named ranges for controller inputs and configurable cells. Avoid selecting a range just to read or write it; direct object references are faster and more deterministic.

## Five 15-Minute Problems

### Problem 1: Reconcile two trade tabs by `Position_ID`

**Task:** Compare `Front_Office` and `Independent` worksheets. Highlight missing, duplicate, or mismatched positions in pale red. Compare `Quantity`, `Price`, `Currency`, and `Desk`. Assume headers are in row 1 and IDs should be unique, but report duplicates rather than overwriting them.

**Solution:** Build a dictionary for Front Office IDs, then scan the independent list once. Complexity is O(N + M) average time and O(N) additional memory. The row data is read once into arrays.

```vb
Option Explicit

Public Sub ReconcileTradeTabs()
    Dim frontSheet As Worksheet
    Dim independentSheet As Worksheet
    Dim frontData As Variant
    Dim independentData As Variant
    Dim frontIndex As Object
    Dim duplicateIds As Object
    Dim matchedIds As Object
    Dim compareHeaders As Variant
    Dim frontColumns(0 To 3) As Long
    Dim independentColumns(0 To 3) As Long
    Dim frontIdColumn As Long
    Dim independentIdColumn As Long
    Dim rowIndex As Long
    Dim fieldIndex As Long
    Dim frontRow As Long
    Dim key As String
    Dim breaks As Long
    Dim previousScreenUpdating As Boolean
    Dim errorDescription As String

    On Error GoTo ErrHandler
    previousScreenUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False

    Set frontSheet = ThisWorkbook.Worksheets("Front_Office")
    Set independentSheet = ThisWorkbook.Worksheets("Independent")
    frontData = frontSheet.Range("A1").CurrentRegion.Value2
    independentData = independentSheet.Range("A1").CurrentRegion.Value2
    If UBound(frontData, 1) < 2 Or UBound(independentData, 1) < 2 Then
        Err.Raise vbObjectError + 910, , "Both trade tabs must contain data rows."
    End If

    frontSheet.Range("A2").CurrentRegion.Interior.Pattern = xlNone
    independentSheet.Range("A2").CurrentRegion.Interior.Pattern = xlNone
    frontIdColumn = HeaderColumn(frontData, "Position_ID")
    independentIdColumn = HeaderColumn(independentData, "Position_ID")
    compareHeaders = Array("Quantity", "Price", "Currency", "Desk")
    For fieldIndex = LBound(compareHeaders) To UBound(compareHeaders)
        frontColumns(fieldIndex) = HeaderColumn(frontData, CStr(compareHeaders(fieldIndex)))
        independentColumns(fieldIndex) = HeaderColumn(independentData, CStr(compareHeaders(fieldIndex)))
    Next fieldIndex

    Set frontIndex = CreateObject("Scripting.Dictionary")
    frontIndex.CompareMode = vbTextCompare
    Set duplicateIds = CreateObject("Scripting.Dictionary")
    duplicateIds.CompareMode = vbTextCompare
    Set matchedIds = CreateObject("Scripting.Dictionary")
    matchedIds.CompareMode = vbTextCompare

    For rowIndex = 2 To UBound(frontData, 1)
        key = NormalizeId(frontData(rowIndex, frontIdColumn))
        If Len(key) = 0 Then
            MarkBreak frontSheet, rowIndex, UBound(frontData, 2)
            breaks = breaks + 1
        ElseIf frontIndex.Exists(key) Then
            duplicateIds(key) = True
            frontIndex(key) = 0
        Else
            frontIndex.Add key, rowIndex
        End If
    Next rowIndex

    For rowIndex = 2 To UBound(independentData, 1)
        key = NormalizeId(independentData(rowIndex, independentIdColumn))
        If Len(key) = 0 Or Not frontIndex.Exists(key) Then
            MarkBreak independentSheet, rowIndex, UBound(independentData, 2)
            breaks = breaks + 1
        ElseIf duplicateIds.Exists(key) Or CLng(frontIndex(key)) = 0 Or matchedIds.Exists(key) Then
            MarkBreak independentSheet, rowIndex, UBound(independentData, 2)
            breaks = breaks + 1
        Else
            frontRow = CLng(frontIndex(key))
            matchedIds.Add key, True
            If Not TradeRowsMatch(frontData, independentData, frontRow, rowIndex, _
                                  frontColumns, independentColumns) Then
                MarkBreak frontSheet, frontRow, UBound(frontData, 2)
                MarkBreak independentSheet, rowIndex, UBound(independentData, 2)
                breaks = breaks + 1
            End If
        End If
    Next rowIndex

    For rowIndex = 2 To UBound(frontData, 1)
        key = NormalizeId(frontData(rowIndex, frontIdColumn))
        If Len(key) > 0 Then
            If duplicateIds.Exists(key) Or Not matchedIds.Exists(key) Then
                MarkBreak frontSheet, rowIndex, UBound(frontData, 2)
                breaks = breaks + 1
            End If
        End If
    Next rowIndex

    Application.ScreenUpdating = previousScreenUpdating
    MsgBox CStr(breaks) & " reconciliation break row(s) highlighted.", vbInformation
    Exit Sub

ErrHandler:
    errorDescription = Err.Description
    On Error Resume Next
    Application.ScreenUpdating = previousScreenUpdating
    On Error GoTo 0
    MsgBox "Reconciliation failed: " & errorDescription, vbCritical
End Sub

Private Function HeaderColumn(ByRef data As Variant, ByVal headerName As String) As Long
    Dim columnIndex As Long
    For columnIndex = 1 To UBound(data, 2)
        If StrComp(Trim$(CStr(data(1, columnIndex))), headerName, vbTextCompare) = 0 Then
            HeaderColumn = columnIndex
            Exit Function
        End If
    Next columnIndex
    Err.Raise vbObjectError + 911, "HeaderColumn", "Missing header: " & headerName
End Function

Private Function NormalizeId(ByVal value As Variant) As String
    If Not IsError(value) And Not IsNull(value) Then NormalizeId = Trim$(CStr(value))
End Function

Private Sub MarkBreak(ByVal target As Worksheet, ByVal rowIndex As Long, ByVal columnCount As Long)
    target.Cells(rowIndex, 1).Resize(1, columnCount).Interior.Color = RGB(254, 226, 226)
End Sub

Private Function TradeRowsMatch(ByRef frontData As Variant, ByRef independentData As Variant, _
                                ByVal frontRow As Long, ByVal independentRow As Long, _
                                ByRef frontColumns() As Long, _
                                ByRef independentColumns() As Long) As Boolean
    Dim fieldIndex As Long
    Dim frontValue As Variant
    Dim independentValue As Variant

    TradeRowsMatch = True
    For fieldIndex = LBound(frontColumns) To UBound(frontColumns)
        frontValue = frontData(frontRow, frontColumns(fieldIndex))
        independentValue = independentData(independentRow, independentColumns(fieldIndex))
        If IsNumeric(frontValue) And IsNumeric(independentValue) Then
            If CDec(frontValue) <> CDec(independentValue) Then TradeRowsMatch = False
        ElseIf StrComp(Trim$(CStr(frontValue)), Trim$(CStr(independentValue)), vbTextCompare) <> 0 Then
            TradeRowsMatch = False
        End If
        If Not TradeRowsMatch Then Exit Function
    Next fieldIndex
End Function
```

**Assessment notes:** Blank IDs are breaks. Duplicate Front Office IDs invalidate that key instead of allowing an arbitrary match. The `breaks` counter counts highlighted rows, so a mismatch highlighted on both sides counts twice; change the counter policy if the assessment asks for unique positions rather than rows.

### Problem 2: Calculate Bid-Offer FVA for 10,000 rows

**Task:** On `Positions`, calculate `0.5 * Abs(Notional) * (Ask - Bid) * FX_Rate_To_USD` for every data row. Write the result to `Bid_Offer_FVA_USD` and print elapsed time. The target is under 0.1 seconds on a typical desktop for 10,000 rows, subject to Excel version, workbook load, and hardware.

**Solution:** Read the data once, compute into an in-memory array, and write once. Complexity is O(N) time and O(N) result memory. The code fails fast for invalid spreads instead of silently publishing an invalid reserve.

```vb
Option Explicit

Public Sub CalculateBidOfferFva()
    Dim target As Worksheet
    Dim data As Variant
    Dim statusResults() As Variant
    Dim reasonResults() As Variant
    Dim notionalColumn As Long
    Dim bidColumn As Long
    Dim askColumn As Long
    Dim fxColumn As Long
    Dim resultColumn As Long
    Dim rowIndex As Long
    Dim recordCount As Long
    Dim startTime As Double
    Dim elapsedSeconds As Double
    Dim previousScreenUpdating As Boolean
    Dim previousCalculation As XlCalculation
    Dim previousEvents As Boolean
    Dim errorDescription As String

    On Error GoTo ErrHandler
    previousScreenUpdating = Application.ScreenUpdating
    previousCalculation = Application.Calculation
    previousEvents = Application.EnableEvents
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    startTime = Timer

    Set target = ThisWorkbook.Worksheets("Positions")
    data = target.Range("A1").CurrentRegion.Value2
    If UBound(data, 1) < 2 Then Err.Raise vbObjectError + 920, , "No position rows found."
    notionalColumn = HeaderColumn(data, "Notional")
    bidColumn = HeaderColumn(data, "Bid_Price")
    askColumn = HeaderColumn(data, "Ask_Price")
    fxColumn = HeaderColumn(data, "FX_Rate_To_USD")
    resultColumn = HeaderColumnOptional(data, "Bid_Offer_FVA_USD")
    If resultColumn = 0 Then resultColumn = UBound(data, 2) + 1

    recordCount = UBound(data, 1) - 1
    ReDim results(1 To recordCount, 1 To 1)
    For rowIndex = 2 To UBound(data, 1)
        If Not IsNumeric(data(rowIndex, notionalColumn)) _
            Or Not IsNumeric(data(rowIndex, bidColumn)) _
            Or Not IsNumeric(data(rowIndex, askColumn)) _
            Or Not IsNumeric(data(rowIndex, fxColumn)) Then
            Err.Raise vbObjectError + 921, , "Non-numeric input at row " & CStr(rowIndex)
        End If
        If CDec(data(rowIndex, askColumn)) < CDec(data(rowIndex, bidColumn)) Then
            Err.Raise vbObjectError + 922, , "Ask is below bid at row " & CStr(rowIndex)
        End If
        results(rowIndex - 1, 1) = (CDec(1) / CDec(2)) * Abs(CDec(data(rowIndex, notionalColumn))) _
            * (CDec(data(rowIndex, askColumn)) - CDec(data(rowIndex, bidColumn))) _
            * CDec(data(rowIndex, fxColumn))
    Next rowIndex

    target.Cells(1, resultColumn).Value2 = "Bid_Offer_FVA_USD"
    target.Cells(2, resultColumn).Resize(recordCount, 1).Value = results
    elapsedSeconds = Timer - startTime
    If elapsedSeconds < 0 Then elapsedSeconds = elapsedSeconds + 86400
    Debug.Print "FVA rows=" & CStr(recordCount) & "; elapsed=" & Format$(elapsedSeconds, "0.000") & "s"

CleanExit:
    Application.ScreenUpdating = previousScreenUpdating
    Application.Calculation = previousCalculation
    Application.EnableEvents = previousEvents
    Exit Sub

ErrHandler:
    errorDescription = Err.Description
    On Error Resume Next
    Application.ScreenUpdating = previousScreenUpdating
    Application.Calculation = previousCalculation
    Application.EnableEvents = previousEvents
    On Error GoTo 0
    MsgBox "FVA calculation failed: " & errorDescription, vbCritical
End Sub

Private Function HeaderColumn(ByRef data As Variant, ByVal headerName As String) As Long
    Dim columnIndex As Long
    For columnIndex = 1 To UBound(data, 2)
        If StrComp(Trim$(CStr(data(1, columnIndex))), headerName, vbTextCompare) = 0 Then
            HeaderColumn = columnIndex
            Exit Function
        End If
    Next columnIndex
    Err.Raise vbObjectError + 923, "HeaderColumn", "Missing header: " & headerName
End Function

Private Function HeaderColumnOptional(ByRef data As Variant, ByVal headerName As String) As Long
    Dim columnIndex As Long
    For columnIndex = 1 To UBound(data, 2)
        If StrComp(Trim$(CStr(data(1, columnIndex))), headerName, vbTextCompare) = 0 Then
            HeaderColumnOptional = columnIndex
            Exit Function
        End If
    Next columnIndex
End Function
```

**Assessment notes:** The loop uses `CDec` to keep intermediate arithmetic decimal within VBA's supported range, but source values read from worksheet cells are Excel numerics. The stated timing is a benchmark, not a platform-independent guarantee. For repeated runs, measure with `Timer` around calculation and bulk I/O separately to identify bottlenecks.

### Problem 3: Split RED and AMBER breaks by desk

**Task:** Read the `Breaks` table, keep only `RED` and `AMBER` rows, and create one `Break_<Desk>` worksheet per desk. Re-running the macro should replace only tabs it created.

**Solution:** Group source row indexes with a dictionary, then allocate one output array per desk. Complexity is O(N + B x C), where N is all input rows, B is included break rows, and C is columns. Memory is O(B + B x C) for grouped indexes and output arrays.

```vb
Option Explicit

Public Sub SplitBreaksByDesk()
    Dim sourceSheet As Worksheet
    Dim outputSheet As Worksheet
    Dim sourceData As Variant
    Dim outputData() As Variant
    Dim groups As Object
    Dim groupedRows As Collection
    Dim deskKeys As Variant
    Dim deskName As String
    Dim safeName As String
    Dim statusColumn As Long
    Dim deskColumn As Long
    Dim rowIndex As Long
    Dim columnIndex As Long
    Dim outputRow As Long
    Dim columnCount As Long
    Dim previousScreenUpdating As Boolean
    Dim previousDisplayAlerts As Boolean
    Dim sheetKey As Variant
    Dim sourceRow As Long
    Dim errorDescription As String

    On Error GoTo ErrHandler
    previousScreenUpdating = Application.ScreenUpdating
    previousDisplayAlerts = Application.DisplayAlerts
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    Set sourceSheet = ThisWorkbook.Worksheets("Breaks")
    sourceData = sourceSheet.Range("A1").CurrentRegion.Value2
    If UBound(sourceData, 1) < 2 Then Err.Raise vbObjectError + 930, , "No break rows found."
    columnCount = UBound(sourceData, 2)
    deskColumn = HeaderColumn(sourceData, "Desk_Name")
    statusColumn = HeaderColumn(sourceData, "RAG_Status")

    For rowIndex = ThisWorkbook.Worksheets.Count To 1 Step -1
        If Left$(ThisWorkbook.Worksheets(rowIndex).Name, 6) = "Break_" Then
            ThisWorkbook.Worksheets(rowIndex).Delete
        End If
    Next rowIndex
    Application.DisplayAlerts = previousDisplayAlerts

    Set groups = CreateObject("Scripting.Dictionary")
    groups.CompareMode = vbTextCompare
    For rowIndex = 2 To UBound(sourceData, 1)
        If UCase$(Trim$(CStr(sourceData(rowIndex, statusColumn)))) = "RED" _
            Or UCase$(Trim$(CStr(sourceData(rowIndex, statusColumn)))) = "AMBER" Then
            deskName = Trim$(CStr(sourceData(rowIndex, deskColumn)))
            If Len(deskName) = 0 Then deskName = "Unassigned"
            If Not groups.Exists(deskName) Then
                Set groupedRows = New Collection
                groups.Add deskName, groupedRows
            End If
            Set groupedRows = groups(deskName)
            groupedRows.Add rowIndex
        End If
    Next rowIndex

    If groups.Count = 0 Then GoTo CleanExit
    deskKeys = groups.Keys
    For Each sheetKey In deskKeys
        Set groupedRows = groups(CStr(sheetKey))
        ReDim outputData(1 To groupedRows.Count + 1, 1 To columnCount)
        For columnIndex = 1 To columnCount
            outputData(1, columnIndex) = sourceData(1, columnIndex)
        Next columnIndex
        For outputRow = 1 To groupedRows.Count
            sourceRow = CLng(groupedRows(outputRow))
            For columnIndex = 1 To columnCount
                outputData(outputRow + 1, columnIndex) = sourceData(sourceRow, columnIndex)
            Next columnIndex
        Next outputRow

        safeName = UniqueBreakSheetName("Break_" & CStr(sheetKey))
        Set outputSheet = ThisWorkbook.Worksheets.Add( _
            After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        outputSheet.Name = safeName
        outputSheet.Cells(1, 1).Resize(UBound(outputData, 1), columnCount).Value2 = outputData
        outputSheet.Rows(1).Font.Bold = True
        outputSheet.Range("A1").CurrentRegion.AutoFilter
        outputSheet.Columns.AutoFit
    Next sheetKey

CleanExit:
    Application.DisplayAlerts = previousDisplayAlerts
    Application.ScreenUpdating = previousScreenUpdating
    Exit Sub

ErrHandler:
    errorDescription = Err.Description
    On Error Resume Next
    Application.DisplayAlerts = previousDisplayAlerts
    Application.ScreenUpdating = previousScreenUpdating
    On Error GoTo 0
    MsgBox "Break splitting failed: " & errorDescription, vbCritical
End Sub

Private Function HeaderColumn(ByRef data As Variant, ByVal headerName As String) As Long
    Dim columnIndex As Long
    For columnIndex = 1 To UBound(data, 2)
        If StrComp(Trim$(CStr(data(1, columnIndex))), headerName, vbTextCompare) = 0 Then
            HeaderColumn = columnIndex
            Exit Function
        End If
    Next columnIndex
    Err.Raise vbObjectError + 931, "HeaderColumn", "Missing header: " & headerName
End Function

Private Function UniqueBreakSheetName(ByVal requestedName As String) As String
    Dim baseName As String
    Dim candidate As String
    Dim suffix As String
    Dim index As Long

    baseName = requestedName
    baseName = Replace(baseName, "[", "_")
    baseName = Replace(baseName, "]", "_")
    baseName = Replace(baseName, ":", "_")
    baseName = Replace(baseName, "*", "_")
    baseName = Replace(baseName, "?", "_")
    baseName = Replace(baseName, "/", "_")
    baseName = Replace(baseName, "\", "_")
    baseName = Replace(baseName, "'", "_")
    baseName = Left$(baseName, 31)
    candidate = baseName
    index = 1
    Do While SheetExists(candidate)
        suffix = "_" & CStr(index)
        candidate = Left$(baseName, 31 - Len(suffix)) & suffix
        index = index + 1
    Loop
    UniqueBreakSheetName = candidate
End Function

Private Function SheetExists(ByVal sheetName As String) As Boolean
    Dim target As Worksheet
    On Error Resume Next
    Set target = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0
    SheetExists = Not target Is Nothing
End Function
```

**Assessment notes:** The macro deletes only sheets with the `Break_` prefix. In a shared workbook, reserve that prefix for generated sheets or track generated names in a dedicated manifest. `SpecialCells` is not needed here because dictionary grouping is one pass and produces clean output arrays.

### Problem 4: Flag missing and stale quotes

**Task:** Compare `Positions.Instrument_ID` to `Quotes.Instrument_ID`. Use the latest quote timestamp per instrument and a configured maximum quote age. Write `RAG_Status` and `Exception_Reason` in bulk. A missing quote is RED; a stale quote is AMBER; a future-dated quote is RED.

**Solution:** Build one timestamp dictionary and scan the positions once. Complexity is O(Q + P), where Q is quote rows and P is position rows. This example assumes timestamps are UTC and either Excel date serials or ISO-8601 text; timezone offsets are deliberately discarded after parsing because the exercise compares UTC wall-clock values.

```vb
Option Explicit

Public Sub FlagStaleQuotes()
    Dim positionSheet As Worksheet
    Dim quoteSheet As Worksheet
    Dim positionData As Variant
    Dim quoteData As Variant
    Dim results() As Variant
    Dim quoteTimes As Object
    Dim positionIdColumn As Long
    Dim quoteIdColumn As Long
    Dim quoteTimeColumn As Long
    Dim statusColumn As Long
    Dim reasonColumn As Long
    Dim maxAgeHours As Double
    Dim asOf As Date
    Dim rowIndex As Long
    Dim recordCount As Long
    Dim instrumentId As String
    Dim quoteTime As Date
    Dim ageHours As Double
    Dim previousEvents As Boolean
    Dim previousScreenUpdating As Boolean
    Dim errorDescription As String

    On Error GoTo ErrHandler
    previousEvents = Application.EnableEvents
    previousScreenUpdating = Application.ScreenUpdating
    Application.EnableEvents = False
    Application.ScreenUpdating = False

    Set positionSheet = ThisWorkbook.Worksheets("Positions")
    Set quoteSheet = ThisWorkbook.Worksheets("Quotes")
    positionData = positionSheet.Range("A1").CurrentRegion.Value2
    quoteData = quoteSheet.Range("A1").CurrentRegion.Value2
    positionIdColumn = HeaderColumn(positionData, "Instrument_ID")
    quoteIdColumn = HeaderColumn(quoteData, "Instrument_ID")
    quoteTimeColumn = HeaderColumn(quoteData, "Quote_Timestamp")
    statusColumn = HeaderColumnOptional(positionData, "RAG_Status")
    If statusColumn = 0 Then statusColumn = UBound(positionData, 2) + 1
    reasonColumn = HeaderColumnOptional(positionData, "Exception_Reason")
    If reasonColumn = 0 Then reasonColumn = statusColumn + 1
    maxAgeHours = CDbl(ThisWorkbook.Names("rngMaxQuoteAgeHours").RefersToRange.Value2)
    asOf = ParseAssessmentTimestamp(ThisWorkbook.Names("rngAsOfTimestamp").RefersToRange.Value2)

    Set quoteTimes = CreateObject("Scripting.Dictionary")
    quoteTimes.CompareMode = vbTextCompare
    For rowIndex = 2 To UBound(quoteData, 1)
        instrumentId = Trim$(CStr(quoteData(rowIndex, quoteIdColumn)))
        quoteTime = ParseAssessmentTimestamp(quoteData(rowIndex, quoteTimeColumn))
        If Not quoteTimes.Exists(instrumentId) Then
            quoteTimes.Add instrumentId, quoteTime
        ElseIf quoteTime > CDate(quoteTimes(instrumentId)) Then
            quoteTimes(instrumentId) = quoteTime
        End If
    Next rowIndex

    recordCount = UBound(positionData, 1) - 1
    ReDim statusResults(1 To recordCount, 1 To 1)
    ReDim reasonResults(1 To recordCount, 1 To 1)
    For rowIndex = 2 To UBound(positionData, 1)
        instrumentId = Trim$(CStr(positionData(rowIndex, positionIdColumn)))
        If Not quoteTimes.Exists(instrumentId) Then
            statusResults(rowIndex - 1, 1) = "RED"
            reasonResults(rowIndex - 1, 1) = "MISSING_MARKET_QUOTE"
        Else
            quoteTime = CDate(quoteTimes(instrumentId))
            ageHours = (CDbl(asOf) - CDbl(quoteTime)) * 24#
            If ageHours < 0 Then
                statusResults(rowIndex - 1, 1) = "RED"
                reasonResults(rowIndex - 1, 1) = "FUTURE_MARKET_QUOTE"
            ElseIf ageHours > maxAgeHours Then
                statusResults(rowIndex - 1, 1) = "AMBER"
                reasonResults(rowIndex - 1, 1) = "STALE_MARKET_QUOTE"
            Else
                statusResults(rowIndex - 1, 1) = "GREEN"
                reasonResults(rowIndex - 1, 1) = vbNullString
            End If
        End If
    Next rowIndex

    positionSheet.Cells(1, statusColumn).Value2 = "RAG_Status"
    positionSheet.Cells(1, reasonColumn).Value2 = "Exception_Reason"
    positionSheet.Cells(2, statusColumn).Resize(recordCount, 1).Value2 = statusResults
    positionSheet.Cells(2, reasonColumn).Resize(recordCount, 1).Value2 = reasonResults
    ApplyRagColors positionSheet, statusColumn, recordCount + 1

CleanExit:
    Application.EnableEvents = previousEvents
    Application.ScreenUpdating = previousScreenUpdating
    Exit Sub

ErrHandler:
    errorDescription = Err.Description
    On Error Resume Next
    Application.EnableEvents = previousEvents
    Application.ScreenUpdating = previousScreenUpdating
    On Error GoTo 0
    MsgBox "Quote-age control failed: " & errorDescription, vbCritical
End Sub

Private Function HeaderColumn(ByRef data As Variant, ByVal headerName As String) As Long
    Dim columnIndex As Long
    For columnIndex = 1 To UBound(data, 2)
        If StrComp(Trim$(CStr(data(1, columnIndex))), headerName, vbTextCompare) = 0 Then
            HeaderColumn = columnIndex
            Exit Function
        End If
    Next columnIndex
    Err.Raise vbObjectError + 940, "HeaderColumn", "Missing header: " & headerName
End Function

Private Function HeaderColumnOptional(ByRef data As Variant, ByVal headerName As String) As Long
    Dim columnIndex As Long
    For columnIndex = 1 To UBound(data, 2)
        If StrComp(Trim$(CStr(data(1, columnIndex))), headerName, vbTextCompare) = 0 Then
            HeaderColumnOptional = columnIndex
            Exit Function
        End If
    Next columnIndex
End Function

Private Function ParseAssessmentTimestamp(ByVal value As Variant) As Date
    Dim textValue As String
    Dim datePart As String
    Dim timePart As String
    Dim parts As Variant
    Dim timePieces As Variant

    If IsNumeric(value) Then
        ParseAssessmentTimestamp = CDate(value)
        Exit Function
    End If
    textValue = Trim$(CStr(value))
    datePart = Left$(textValue, 10)
    timePart = Mid$(textValue, 12, 8)
    If Len(timePart) < 8 Then timePart = "00:00:00"
    parts = Split(datePart, "-")
    timePieces = Split(timePart, ":")
    If UBound(parts) <> 2 Or UBound(timePieces) <> 2 Then _
        Err.Raise vbObjectError + 941, "ParseAssessmentTimestamp", "Expected ISO-8601 timestamp."
    ParseAssessmentTimestamp = DateSerial(CInt(parts(0)), CInt(parts(1)), CInt(parts(2))) _
        + TimeSerial(CInt(timePieces(0)), CInt(timePieces(1)), CInt(timePieces(2)))
End Function

Private Sub ApplyRagColors(ByVal target As Worksheet, ByVal statusColumn As Long, ByVal lastRow As Long)
    Dim rowIndex As Long
    Dim status As String
    For rowIndex = 2 To lastRow
        status = UCase$(CStr(target.Cells(rowIndex, statusColumn).Value2))
        Select Case status
            Case "RED": target.Cells(rowIndex, statusColumn).Interior.Color = RGB(254, 226, 226)
            Case "AMBER": target.Cells(rowIndex, statusColumn).Interior.Color = RGB(254, 243, 199)
            Case "GREEN": target.Cells(rowIndex, statusColumn).Interior.Color = RGB(220, 252, 231)
        End Select
    Next rowIndex
End Sub
```

**Assessment notes:** The newest quote wins when there are duplicates. A production workflow should normally select the latest quote at or before the valuation as-of timestamp and should preserve timezone offsets instead of dropping them. The code above makes the simpler assessment assumption explicit.

### Problem 5: Find and import the newest non-empty CSV drop

**Task:** Use `FileSystemObject` to locate the newest non-empty `.csv` in `rngInputFolder`, import it to `Staging`, and reject the file if `Position_ID` is absent. Use Excel's CSV parser so quoted commas are handled correctly.

**Solution:** Enumerating F files costs O(F); the import and validation cost O(N x C). The file is selected by `DateLastModified`; it is not opened and parsed one line at a time.

```vb
Option Explicit

Public Sub ImportLatestPositionDrop()
    Dim fileSystem As Object
    Dim inputFolder As Object
    Dim candidate As Object
    Dim latestFile As Object
    Dim target As Worksheet
    Dim query As QueryTable
    Dim importedRange As Range
    Dim importedValues As Variant
    Dim folderPath As String
    Dim latestModified As Date
    Dim rowCount As Long
    Dim columnCount As Long
    Dim previousScreenUpdating As Boolean
    Dim errorDescription As String

    On Error GoTo ErrHandler
    previousScreenUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False
    folderPath = CStr(ThisWorkbook.Names("rngInputFolder").RefersToRange.Value2)
    Set fileSystem = CreateObject("Scripting.FileSystemObject")
    If Not fileSystem.FolderExists(folderPath) Then
        Err.Raise vbObjectError + 950, , "Input folder does not exist: " & folderPath
    End If
    Set inputFolder = fileSystem.GetFolder(folderPath)
    For Each candidate In inputFolder.Files
        If LCase$(fileSystem.GetExtensionName(candidate.Name)) = "csv" Then
            If candidate.Size > 0 Then
                If latestFile Is Nothing Or candidate.DateLastModified > latestModified Then
                    Set latestFile = candidate
                    latestModified = candidate.DateLastModified
                End If
            End If
        End If
    Next candidate
    If latestFile Is Nothing Then Err.Raise vbObjectError + 951, , "No non-empty CSV file found."

    Set target = ThisWorkbook.Worksheets("Staging")
    target.Unprotect Password:=""
    target.Cells.Clear
    Set query = target.QueryTables.Add( _
        Connection:="TEXT;" & latestFile.Path, Destination:=target.Range("A1"))
    With query
        .TextFilePlatform = 65001
        .TextFileParseType = xlDelimited
        .TextFileCommaDelimiter = True
        .TextFileTextQualifier = xlTextQualifierDoubleQuote
        .TextFilePromptOnRefresh = False
        .Refresh BackgroundQuery:=False
        Set importedRange = .ResultRange
        rowCount = importedRange.Rows.Count
        columnCount = importedRange.Columns.Count
        importedValues = importedRange.Value2
        .Delete
    End With
    target.Range("A1").Resize(rowCount, columnCount).Value2 = importedValues
    If HeaderColumn(importedValues, "Position_ID") = 0 Then _
        Err.Raise vbObjectError + 952, , "CSV header Position_ID is required."
    target.Columns.AutoFit
    Debug.Print "Imported " & latestFile.Name & " (" & CStr(rowCount - 1) & " rows)."

CleanExit:
    Application.ScreenUpdating = previousScreenUpdating
    Exit Sub

ErrHandler:
    errorDescription = Err.Description
    On Error Resume Next
    Application.ScreenUpdating = previousScreenUpdating
    On Error GoTo 0
    MsgBox "CSV import failed: " & errorDescription, vbCritical
End Sub

Private Function HeaderColumn(ByRef data As Variant, ByVal headerName As String) As Long
    Dim columnIndex As Long
    For columnIndex = 1 To UBound(data, 2)
        If StrComp(Trim$(CStr(data(1, columnIndex))), headerName, vbTextCompare) = 0 Then
            HeaderColumn = columnIndex
            Exit Function
        End If
    Next columnIndex
End Function
```

**Assessment notes:** A CSV containing only a header is imported but has zero data rows; add a row-count check if that is invalid for the specific task. `FileSystemObject` is late-bound, while `QueryTable` is used for CSV parsing.

## Ten Common Grading Traps

1. **Using `Integer` for rows.** It overflows at 32,767. Use `Long` for rows, columns, and counts.
2. **Using `ActiveSheet` or `ActiveWorkbook`.** The grader may activate another sheet or workbook before invoking the macro. Qualify with `ThisWorkbook.Worksheets("...")`.
3. **Leaving `Range` or `Cells` unqualified.** `Range("A1")` can target the active sheet. Use `targetSheet.Range("A1")` and `targetSheet.Cells(...)`.
4. **Forgetting to restore `Application.ScreenUpdating`.** Store its previous value and restore in both normal and error paths. Do the same for `Calculation`, `EnableEvents`, and `DisplayAlerts`.
5. **Assuming `SpecialCells(xlCellTypeVisible)` always returns cells.** No visible data rows raises error 1004. Isolate that call and check whether the resulting object is `Nothing`.
6. **Using `On Error Resume Next` broadly.** It hides data and object errors. If needed for one expected operation, scope it to a few lines, inspect the result, then restore `On Error GoTo ErrHandler`.
7. **Relying on `End(xlDown)` or `CurrentRegion` without checking shape.** Blank rows split a region; a single-cell region can yield a scalar rather than a 2D array. Find the last row from the bottom and validate `UBound` before looping.
8. **Ignoring duplicate or blank dictionary keys.** `.Add` raises on duplicates, while assigning `dict(key) = value` silently overwrites. Normalize IDs, set `CompareMode` before adding, and define duplicate policy.
9. **Parsing dates with locale-dependent strings.** `CDate("04/05/2026")` differs by locale. Require ISO input or documented Excel serial dates; specify timezone handling for timestamps.
10. **Using the wrong numeric type or rounding too early.** `Integer` overflows, `Currency` rounds to four decimal places, and `Double` is binary floating-point. Do not round intermediate reserves to cents; round only for display/reconciliation. ValuGrid's authoritative valuation remains Python `Decimal` at precision 28.

## Final 15-Minute Checklist

- Confirm worksheet names, header row, ID uniqueness, and whether blank rows are possible.
- Declare variables and use `Long` for row indexes.
- Qualify every workbook, sheet, range, and cell reference.
- Choose arrays and dictionaries for row-scale work; avoid cell-by-cell loops.
- Validate missing files, empty inputs, blank identifiers, duplicates, and no-result filters.
- Preserve and restore every changed `Application` setting on all paths.
- Keep financial calculations unrounded until the presentation boundary.
- Test empty, one-row, duplicate-key, all-filtered, and large-row-count cases.
- Report a concise success count and a useful error message; do not silently swallow exceptions.