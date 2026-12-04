Attribute VB_Name = "modMainController"
Option Explicit

Private mRefreshSucceeded As Boolean
Private mLastRunId As String

Public Sub RunValuGridPipeline()
	Dim shell As Object
	Dim command As String
	Dim pythonPath As String
	Dim positionsPath As String
	Dim quotesPath As String
	Dim tolerancesPath As String
	Dim outputDb As String
	Dim outputWorkbook As String
	Dim actor As String
	Dim exitCode As Long
	Dim startTime As Double
	Dim elapsedSeconds As Double
	Dim redCount As Long
	Dim amberCount As Long

	On Error GoTo ErrHandler
	If Not ValidateBeforeRun() Then Exit Sub

	pythonPath = ResolveProjectPath(GetControlPanelValue("rngPythonExe"))
	positionsPath = ResolveProjectPath(GetControlPanelValue("rngPositionsPath"))
	quotesPath = ResolveProjectPath(GetControlPanelValue("rngQuotesPath"))
	tolerancesPath = ResolveProjectPath(GetControlPanelValue("rngTolerancesPath"))
	outputDb = ResolveProjectPath("outputs\valugrid.db")
	outputWorkbook = ResolveProjectPath("outputs\ValuGrid_Control_Report.xlsx")
	actor = Application.UserName

	command = QuoteCommandLineArgument(pythonPath) & " -m valugrid run" & _
			  " --positions " & QuoteCommandLineArgument(positionsPath) & _
			  " --quotes " & QuoteCommandLineArgument(quotesPath) & _
			  " --tolerances " & QuoteCommandLineArgument(tolerancesPath) & _
			  " --db " & QuoteCommandLineArgument(outputDb) & _
			  " --out " & QuoteCommandLineArgument(outputWorkbook) & _
			  " --actor " & QuoteCommandLineArgument(actor)

	Set shell = CreateValuGridShell()
	startTime = Timer
	' Run waits synchronously and returns the Python process exit code.
	exitCode = shell.Run(command, 0, True)
	elapsedSeconds = Timer - startTime
	If elapsedSeconds < 0 Then elapsedSeconds = elapsedSeconds + 86400
	If exitCode <> 0 Then
		MsgBox "ValuGrid exited with code " & CStr(exitCode) & ". Check the input files and Python environment.", _
			   vbCritical, "ValuGrid Run Failed"
		Exit Sub
	End If

	RefreshControlTables
	If Not mRefreshSucceeded Then Exit Sub
	mLastRunId = ReadLatestRunId()
	Call TrySetControlPanelValue("rngRunId", mLastRunId)
	CountRagBreaks redCount, amberCount
	MsgBox "ValuGrid run completed." & vbCrLf & _
		   "Run ID: " & mLastRunId & vbCrLf & _
		   "Duration: " & Format$(elapsedSeconds, "0.0") & " seconds" & vbCrLf & _
		   "RED breaks: " & CStr(redCount) & vbCrLf & _
		   "AMBER breaks: " & CStr(amberCount), vbInformation, "ValuGrid Control"
	Exit Sub

ErrHandler:
	MsgBox "ValuGrid pipeline failed: " & Err.Description, vbCritical, "ValuGrid"
End Sub

Public Sub RefreshControlTables()
	Dim exceptionSheet As Worksheet
	Dim summarySheet As Worksheet
	Dim exceptionsPath As String
	Dim summaryPath As String
	Dim summaryText As String

	On Error GoTo ErrHandler
	mRefreshSucceeded = False
	exceptionsPath = ResolveProjectPath("outputs\exceptions_feed.csv")
	summaryPath = ResolveProjectPath("outputs\latest_run_summary.json")
	Set exceptionSheet = ThisWorkbook.Worksheets("Exceptions")
	Set summarySheet = ThisWorkbook.Worksheets("Desk_Summary")

	PrepareImportSheet exceptionSheet
	PrepareImportSheet summarySheet
	ImportCsv exceptionsPath, exceptionSheet
	summaryText = ReadTextFile(summaryPath)
	ImportSummaryJson summaryText, summarySheet
	ApplyRagFormatting exceptionSheet
	ApplyRagFormatting summarySheet
	exceptionSheet.Columns.AutoFit
	summarySheet.Columns.AutoFit
	mRefreshSucceeded = True
	Exit Sub

ErrHandler:
	MsgBox "Could not refresh control tables: " & Err.Description, vbCritical, "ValuGrid"
End Sub

Public Function ReadLatestRunId() As String
	Dim summaryPath As String
	Dim summaryText As String

	On Error GoTo ErrHandler
	summaryPath = ResolveProjectPath("outputs\latest_run_summary.json")
	summaryText = ReadTextFile(summaryPath)
	ReadLatestRunId = ReadJsonScalarProperty(summaryText, "run_id")
	Exit Function

ErrHandler:
	Err.Raise Err.Number, "modMainController.ReadLatestRunId", Err.Description
End Function

Private Sub PrepareImportSheet(ByVal target As Worksheet)
	Dim queryIndex As Long

	On Error GoTo ErrHandler
	target.Unprotect Password:=""
	For queryIndex = target.QueryTables.Count To 1 Step -1
		target.QueryTables(queryIndex).Delete
	Next queryIndex
	target.Cells.Clear
	Exit Sub

ErrHandler:
	Err.Raise Err.Number, "modMainController.PrepareImportSheet", Err.Description
End Sub

Private Sub ImportCsv(ByVal filePath As String, ByVal target As Worksheet)
	Dim query As QueryTable
	Dim importedRange As Range
	Dim importedValues As Variant
	Dim importedRows As Long
	Dim importedColumns As Long

	On Error GoTo ErrHandler
	Set query = target.QueryTables.Add(Connection:="TEXT;" & filePath, Destination:=target.Range("A1"))
	With query
		.TextFilePlatform = 65001
		.TextFileParseType = xlDelimited
		.TextFileCommaDelimiter = True
		.TextFileTextQualifier = xlTextQualifierDoubleQuote
		.TextFilePromptOnRefresh = False
		.RefreshStyle = xlOverwriteCells
		.AdjustColumnWidth = False
		.Refresh BackgroundQuery:=False
		Set importedRange = .ResultRange
		importedRows = importedRange.Rows.Count
		importedColumns = importedRange.Columns.Count
		importedValues = importedRange.Value2
		.Delete
	End With
	target.Range("A1").Resize(importedRows, importedColumns).Value2 = importedValues
	Exit Sub

ErrHandler:
	Err.Raise Err.Number, "modMainController.ImportCsv", Err.Description
End Sub

Private Sub ImportSummaryJson(ByVal jsonText As String, ByVal target As Worksheet)
	Dim summaryObjects As Collection
	Dim summaryRow As Object
	Dim totals As Object
	Dim headers As Variant
	Dim rowIndex As Long
	Dim columnIndex As Long
	Dim totalRow As Long
	Dim key As Variant

	On Error GoTo ErrHandler
	Set summaryObjects = ParseJsonObjectArray( _
		ExtractJsonContainer(jsonText, "desk_summaries", "[", "]"))
	Set totals = ParseFlatJsonObject( _
		"{" & ExtractJsonContainer(jsonText, "totals", "{", "}") & "}")
	If summaryObjects.Count = 0 Then
		target.Cells(1, 1).Value2 = "No desk summaries"
		Exit Sub
	End If

	Set summaryRow = summaryObjects(1)
	headers = summaryRow.Keys
	For columnIndex = LBound(headers) To UBound(headers)
		target.Cells(1, columnIndex + 1).Value2 = headers(columnIndex)
	Next columnIndex
	For rowIndex = 1 To summaryObjects.Count
		Set summaryRow = summaryObjects(rowIndex)
		For columnIndex = LBound(headers) To UBound(headers)
			target.Cells(rowIndex + 1, columnIndex + 1).Value2 = _
				summaryRow(CStr(headers(columnIndex)))
		Next columnIndex
	Next rowIndex

	totalRow = summaryObjects.Count + 2
	For columnIndex = LBound(headers) To UBound(headers)
		key = CStr(headers(columnIndex))
		If StrComp(CStr(key), "run_id", vbTextCompare) = 0 Then
			target.Cells(totalRow, columnIndex + 1).Value2 = ReadJsonScalarProperty(jsonText, "run_id")
		ElseIf StrComp(CStr(key), "desk_name", vbTextCompare) = 0 Then
			target.Cells(totalRow, columnIndex + 1).Value2 = "TOTAL"
		ElseIf totals.Exists(CStr(key)) Then
			target.Cells(totalRow, columnIndex + 1).Value2 = totals(CStr(key))
		End If
	Next columnIndex
	target.Rows(totalRow).Font.Bold = True
	Exit Sub

ErrHandler:
	Err.Raise Err.Number, "modMainController.ImportSummaryJson", Err.Description
End Sub

Private Sub ApplyRagFormatting(ByVal target As Worksheet)
	Dim columnIndex As Long
	Dim rowIndex As Long
	Dim lastColumn As Long
	Dim lastRow As Long
	Dim columnName As String
	Dim cell As Range

	On Error GoTo ErrHandler
	lastColumn = target.Cells(1, target.Columns.Count).End(xlToLeft).Column
	lastRow = target.Cells(target.Rows.Count, 1).End(xlUp).Row
	For columnIndex = 1 To lastColumn
		columnName = LCase$(Trim$(CStr(target.Cells(1, columnIndex).Value2)))
		For rowIndex = 2 To lastRow
			Set cell = target.Cells(rowIndex, columnIndex)
			Select Case columnName
				Case "rag_status"
					ApplyRagFill cell, UCase$(Trim$(CStr(cell.Value2)))
				Case "red_count"
					ApplyRagFill cell, "RED"
				Case "amber_count"
					ApplyRagFill cell, "AMBER"
				Case "green_count"
					ApplyRagFill cell, "GREEN"
			End Select
		Next rowIndex
	Next columnIndex
	Exit Sub

ErrHandler:
	Err.Raise Err.Number, "modMainController.ApplyRagFormatting", Err.Description
End Sub

Private Sub ApplyRagFill(ByVal target As Range, ByVal ragStatus As String)
	On Error GoTo ErrHandler
	Select Case ragStatus
		Case "RED"
			target.Interior.Color = RGB(254, 226, 226)
		Case "AMBER"
			target.Interior.Color = RGB(254, 243, 199)
		Case "GREEN"
			target.Interior.Color = RGB(220, 252, 231)
	End Select
	Exit Sub

ErrHandler:
	Err.Raise Err.Number, "modMainController.ApplyRagFill", Err.Description
End Sub

Private Sub CountRagBreaks(ByRef redCount As Long, ByRef amberCount As Long)
	Dim target As Worksheet
	Dim statusColumn As Long
	Dim lastColumn As Long
	Dim lastRow As Long
	Dim columnIndex As Long
	Dim rowIndex As Long
	Dim status As String

	On Error GoTo ErrHandler
	Set target = ThisWorkbook.Worksheets("Exceptions")
	lastColumn = target.Cells(1, target.Columns.Count).End(xlToLeft).Column
	For columnIndex = 1 To lastColumn
		If LCase$(Trim$(CStr(target.Cells(1, columnIndex).Value2))) = "rag_status" Then
			statusColumn = columnIndex
			Exit For
		End If
	Next columnIndex
	If statusColumn = 0 Then Exit Sub

	lastRow = target.Cells(target.Rows.Count, statusColumn).End(xlUp).Row
	For rowIndex = 2 To lastRow
		status = UCase$(Trim$(CStr(target.Cells(rowIndex, statusColumn).Value2)))
		If status = "RED" Then redCount = redCount + 1
		If status = "AMBER" Then amberCount = amberCount + 1
	Next rowIndex
	Exit Sub

ErrHandler:
	Err.Raise Err.Number, "modMainController.CountRagBreaks", Err.Description
End Sub

Private Function ReadTextFile(ByVal filePath As String) As String
	Dim fileNumber As Integer
	Dim errorNumber As Long
	Dim errorDescription As String

	On Error GoTo ErrHandler
	fileNumber = FreeFile
	Open filePath For Binary Access Read As #fileNumber
	ReadTextFile = Space$(LOF(fileNumber))
	Get #fileNumber, , ReadTextFile
	Close #fileNumber
	Exit Function

ErrHandler:
	errorNumber = Err.Number
	errorDescription = Err.Description
	On Error Resume Next
	Close #fileNumber
	On Error GoTo 0
	Err.Raise errorNumber, "modMainController.ReadTextFile", errorDescription
End Function

Private Function ReadJsonScalarProperty(ByVal jsonText As String, ByVal propertyName As String) As String
	Dim token As String
	Dim propertyPosition As Long
	Dim valuePosition As Long
	Dim endPosition As Long

	On Error GoTo ErrHandler
	token = Chr$(34) & propertyName & Chr$(34)
	propertyPosition = InStr(1, jsonText, token, vbBinaryCompare)
	If propertyPosition = 0 Then Err.Raise vbObjectError + 710, , "JSON property not found: " & propertyName
	valuePosition = InStr(propertyPosition + Len(token), jsonText, ":", vbBinaryCompare) + 1
	SkipJsonWhitespace jsonText, valuePosition
	If Mid$(jsonText, valuePosition, 1) = Chr$(34) Then
		ReadJsonScalarProperty = ReadJsonString(jsonText, valuePosition)
	Else
		endPosition = valuePosition
		Do While endPosition <= Len(jsonText) And Mid$(jsonText, endPosition, 1) <> "," _
				And Mid$(jsonText, endPosition, 1) <> "}"
			endPosition = endPosition + 1
		Loop
		ReadJsonScalarProperty = Trim$(Mid$(jsonText, valuePosition, endPosition - valuePosition))
	End If
	Exit Function

ErrHandler:
	Err.Raise Err.Number, "modMainController.ReadJsonScalarProperty", Err.Description
End Function

Private Function ExtractJsonContainer(ByVal jsonText As String, ByVal propertyName As String, _
									  ByVal opening As String, ByVal closing As String) As String
	Dim token As String
	Dim propertyPosition As Long
	Dim valuePosition As Long
	Dim containerText As String

	On Error GoTo ErrHandler
	token = Chr$(34) & propertyName & Chr$(34)
	propertyPosition = InStr(1, jsonText, token, vbBinaryCompare)
	If propertyPosition = 0 Then Err.Raise vbObjectError + 711, , "JSON property not found: " & propertyName
	valuePosition = InStr(propertyPosition + Len(token), jsonText, ":", vbBinaryCompare) + 1
	SkipJsonWhitespace jsonText, valuePosition
	If Mid$(jsonText, valuePosition, 1) <> opening Then _
		Err.Raise vbObjectError + 712, , "JSON property is not the expected container: " & propertyName
	containerText = ReadBalancedContainer(jsonText, valuePosition, opening, closing)
	ExtractJsonContainer = Mid$(containerText, 2, Len(containerText) - 2)
	Exit Function

ErrHandler:
	Err.Raise Err.Number, "modMainController.ExtractJsonContainer", Err.Description
End Function

Private Function ParseJsonObjectArray(ByVal arrayContent As String) As Collection
	Dim objects As New Collection
	Dim objectText As String
	Dim fields As Object
	Dim index As Long

	On Error GoTo ErrHandler
	index = 1
	Do While index <= Len(arrayContent)
		SkipJsonWhitespace arrayContent, index
		If Mid$(arrayContent, index, 1) = "," Then
			index = index + 1
		ElseIf Mid$(arrayContent, index, 1) = "{" Then
			objectText = ReadBalancedContainer(arrayContent, index, "{", "}")
			Set fields = ParseFlatJsonObject(objectText)
			objects.Add fields
		Else
			index = index + 1
		End If
	Loop
	Set ParseJsonObjectArray = objects
	Exit Function

ErrHandler:
	Err.Raise Err.Number, "modMainController.ParseJsonObjectArray", Err.Description
End Function

Private Function ParseFlatJsonObject(ByVal objectText As String) As Object
	Dim fields As Object
	Dim index As Long
	Dim propertyName As String
	Dim propertyValue As String
	Dim valueStart As Long

	On Error GoTo ErrHandler
	Set fields = CreateObject("Scripting.Dictionary")
	fields.CompareMode = vbTextCompare
	index = 2
	Do While index < Len(objectText)
		SkipJsonWhitespace objectText, index
		If Mid$(objectText, index, 1) = "}" Then Exit Do
		If Mid$(objectText, index, 1) = "," Then index = index + 1
		SkipJsonWhitespace objectText, index
		propertyName = ReadJsonString(objectText, index)
		SkipJsonWhitespace objectText, index
		If Mid$(objectText, index, 1) <> ":" Then Err.Raise vbObjectError + 713, , "Invalid JSON object."
		index = index + 1
		SkipJsonWhitespace objectText, index
		If Mid$(objectText, index, 1) = Chr$(34) Then
			propertyValue = ReadJsonString(objectText, index)
		Else
			valueStart = index
			Do While index < Len(objectText) And Mid$(objectText, index, 1) <> "," _
					And Mid$(objectText, index, 1) <> "}"
				index = index + 1
			Loop
			propertyValue = Trim$(Mid$(objectText, valueStart, index - valueStart))
		End If
		fields(propertyName) = propertyValue
	Loop
	Set ParseFlatJsonObject = fields
	Exit Function

ErrHandler:
	Err.Raise Err.Number, "modMainController.ParseFlatJsonObject", Err.Description
End Function

Private Function ReadBalancedContainer(ByVal jsonText As String, ByRef index As Long, _
										ByVal opening As String, ByVal closing As String) As String
	Dim startPosition As Long
	Dim nesting As Long
	Dim inString As Boolean
	Dim escaped As Boolean
	Dim character As String

	On Error GoTo ErrHandler
	startPosition = index
	For index = startPosition To Len(jsonText)
		character = Mid$(jsonText, index, 1)
		If inString Then
			If escaped Then
				escaped = False
			ElseIf character = "\" Then
				escaped = True
			ElseIf character = Chr$(34) Then
				inString = False
			End If
		ElseIf character = Chr$(34) Then
			inString = True
		ElseIf character = opening Then
			nesting = nesting + 1
		ElseIf character = closing Then
			nesting = nesting - 1
			If nesting = 0 Then
				ReadBalancedContainer = Mid$(jsonText, startPosition, index - startPosition + 1)
				index = index + 1
				Exit Function
			End If
		End If
	Next index
	Err.Raise vbObjectError + 714, , "Unterminated JSON container."
	Exit Function

ErrHandler:
	Err.Raise Err.Number, "modMainController.ReadBalancedContainer", Err.Description
End Function

Private Function ReadJsonString(ByVal jsonText As String, ByRef index As Long) As String
	Dim result As String
	Dim character As String
	Dim escapedCharacter As String
	Dim unicodeValue As String

	On Error GoTo ErrHandler
	If Mid$(jsonText, index, 1) <> Chr$(34) Then Err.Raise vbObjectError + 715, , "Expected JSON string."
	index = index + 1
	Do While index <= Len(jsonText)
		character = Mid$(jsonText, index, 1)
		index = index + 1
		If character = Chr$(34) Then
			ReadJsonString = result
			Exit Function
		ElseIf character = "\" Then
			escapedCharacter = Mid$(jsonText, index, 1)
			index = index + 1
			Select Case escapedCharacter
				Case Chr$(34), "\", "/"
					result = result & escapedCharacter
				Case "b"
					result = result & Chr$(8)
				Case "f"
					result = result & Chr$(12)
				Case "n"
					result = result & vbLf
				Case "r"
					result = result & vbCr
				Case "t"
					result = result & vbTab
				Case "u"
					unicodeValue = Mid$(jsonText, index, 4)
					result = result & ChrW(CLng("&H" & unicodeValue))
					index = index + 4
				Case Else
					Err.Raise vbObjectError + 716, , "Invalid JSON escape sequence."
			End Select
		Else
			result = result & character
		End If
	Loop
	Err.Raise vbObjectError + 717, , "Unterminated JSON string."
	Exit Function

ErrHandler:
	Err.Raise Err.Number, "modMainController.ReadJsonString", Err.Description
End Function

Private Sub SkipJsonWhitespace(ByVal jsonText As String, ByRef index As Long)
	On Error GoTo ErrHandler
	Do While index <= Len(jsonText)
		Select Case Mid$(jsonText, index, 1)
			Case " ", vbTab, vbCr, vbLf
				index = index + 1
			Case Else
				Exit Do
		End Select
	Loop
	Exit Sub

ErrHandler:
	Err.Raise Err.Number, "modMainController.SkipJsonWhitespace", Err.Description
End Sub