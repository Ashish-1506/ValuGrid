Attribute VB_Name = "modDBBridge"
Option Explicit

' Workbook and filesystem helpers shared by the controller and sign-off modules.
Public Function TryGetControlPanelRange(ByVal rangeName As String, ByRef target As Range) As Boolean
	Dim definedName As Name
	Dim shortName As String
	Dim controlSheet As Worksheet

	On Error GoTo ErrHandler
	Set target = Nothing

	On Error Resume Next
	Set target = ThisWorkbook.Names(rangeName).RefersToRange
	On Error GoTo ErrHandler
	If Not target Is Nothing Then
		TryGetControlPanelRange = True
		Exit Function
	End If

	For Each definedName In ThisWorkbook.Names
		shortName = definedName.Name
		If InStrRev(shortName, "!") > 0 Then
			shortName = Mid$(shortName, InStrRev(shortName, "!") + 1)
		End If
		If StrComp(shortName, rangeName, vbTextCompare) = 0 Then
			On Error Resume Next
			Set target = definedName.RefersToRange
			On Error GoTo ErrHandler
			If Not target Is Nothing Then
				TryGetControlPanelRange = True
				Exit Function
			End If
		End If
	Next definedName

	On Error Resume Next
	Set controlSheet = ThisWorkbook.Worksheets("Control_Panel")
	If Not controlSheet Is Nothing Then Set target = controlSheet.Range(rangeName)
	On Error GoTo ErrHandler
	TryGetControlPanelRange = Not target Is Nothing
	Exit Function

ErrHandler:
	TryGetControlPanelRange = False
	Set target = Nothing
End Function

Public Function GetControlPanelValue(ByVal rangeName As String) As String
	Dim target As Range

	On Error GoTo ErrHandler
	If Not TryGetControlPanelRange(rangeName, target) Then
		Err.Raise vbObjectError + 701, "modDBBridge.GetControlPanelValue", _
				  "Required named range '" & rangeName & "' was not found."
	End If
	GetControlPanelValue = Trim$(CStr(target.Value2))
	Exit Function

ErrHandler:
	Err.Raise Err.Number, "modDBBridge.GetControlPanelValue", Err.Description
End Function

Public Function TrySetControlPanelValue(ByVal rangeName As String, ByVal value As String) As Boolean
	Dim target As Range

	On Error GoTo ErrHandler
	If TryGetControlPanelRange(rangeName, target) Then
		target.Value2 = value
		TrySetControlPanelValue = True
	End If
	Exit Function

ErrHandler:
	TrySetControlPanelValue = False
End Function

Public Function ResolveProjectPath(ByVal pathText As String) As String
	Dim normalizedPath As String

	On Error GoTo ErrHandler
	normalizedPath = Trim$(Replace(pathText, "/", "\"))
	If Len(normalizedPath) = 0 Then
		Err.Raise vbObjectError + 702, "modDBBridge.ResolveProjectPath", "A path is required."
	End If
	If Len(ThisWorkbook.Path) = 0 Then
		Err.Raise vbObjectError + 703, "modDBBridge.ResolveProjectPath", _
				  "Save the control workbook before running project commands."
	End If

	If Left$(normalizedPath, 2) = "\" Or Mid$(normalizedPath, 2, 2) = ":\" Then
		ResolveProjectPath = normalizedPath
	Else
		ResolveProjectPath = ThisWorkbook.Path & "\" & normalizedPath
	End If
	Exit Function

ErrHandler:
	Err.Raise Err.Number, "modDBBridge.ResolveProjectPath", Err.Description
End Function

Public Function QuoteCommandLineArgument(ByVal argument As String) As String
	Dim result As String
	Dim character As String
	Dim backslashCount As Long
	Dim index As Long

	On Error GoTo ErrHandler
	result = Chr$(34)
	For index = 1 To Len(argument)
		character = Mid$(argument, index, 1)
		If character = "\" Then
			backslashCount = backslashCount + 1
		ElseIf character = Chr$(34) Then
			result = result & String$(backslashCount * 2 + 1, "\") & Chr$(34)
			backslashCount = 0
		Else
			If backslashCount > 0 Then result = result & String$(backslashCount, "\")
			result = result & character
			backslashCount = 0
		End If
	Next index
	If backslashCount > 0 Then result = result & String$(backslashCount * 2, "\")
	QuoteCommandLineArgument = result & Chr$(34)
	Exit Function

ErrHandler:
	Err.Raise Err.Number, "modDBBridge.QuoteCommandLineArgument", Err.Description
End Function

Public Function CreateValuGridShell() As Object
	Dim shell As Object
	Dim processEnvironment As Object
	Dim existingPythonPath As String
	Dim sourcePath As String

	On Error GoTo ErrHandler
	If Len(ThisWorkbook.Path) = 0 Then
		Err.Raise vbObjectError + 704, "modDBBridge.CreateValuGridShell", _
				  "Save the control workbook before running project commands."
	End If

	Set shell = CreateObject("WScript.Shell")
	shell.CurrentDirectory = ThisWorkbook.Path
	Set processEnvironment = shell.Environment("PROCESS")
	sourcePath = ThisWorkbook.Path & "\src"
	existingPythonPath = processEnvironment("PYTHONPATH")
	If Len(existingPythonPath) > 0 Then sourcePath = sourcePath & ";" & existingPythonPath
	processEnvironment("PYTHONPATH") = sourcePath
	Set CreateValuGridShell = shell
	Exit Function

ErrHandler:
	Err.Raise Err.Number, "modDBBridge.CreateValuGridShell", Err.Description
End Function

Public Function ValidateBeforeRun() As Boolean
	Dim failures As String

	On Error GoTo ErrHandler
	ValidateNamedFile "rngPositionsPath", ".csv", failures
	ValidateNamedFile "rngQuotesPath", ".csv", failures
	ValidateNamedFile "rngTolerancesPath", ".json", failures
	ValidateNamedFile "rngPythonExe", ".exe", failures

	If Len(failures) > 0 Then
		MsgBox "ValuGrid cannot start:" & vbCrLf & failures, vbExclamation, "ValuGrid Input Check"
		ValidateBeforeRun = False
	Else
		ValidateBeforeRun = True
	End If
	Exit Function

ErrHandler:
	MsgBox "Input validation failed: " & Err.Description, vbCritical, "ValuGrid"
	ValidateBeforeRun = False
End Function

Private Sub ValidateNamedFile(ByVal rangeName As String, ByVal expectedExtension As String, _
							   ByRef failures As String)
	Dim target As Range
	Dim filePath As String
	Dim fileAttributes As Long
	Dim problem As String

	On Error GoTo ErrHandler
	If Not TryGetControlPanelRange(rangeName, target) Then
		failures = failures & "Missing named range: " & rangeName & vbCrLf
		Exit Sub
	End If

	target.Interior.Pattern = xlNone
	filePath = ResolveProjectPath(CStr(target.Value2))
	If LCase$(Right$(filePath, Len(expectedExtension))) <> expectedExtension Then
		problem = "Expected a " & expectedExtension & " file."
	ElseIf Len(Dir$(filePath, vbNormal Or vbHidden Or vbSystem)) = 0 Then
		problem = "File not found: " & filePath
	Else
		fileAttributes = GetAttr(filePath)
		If (fileAttributes And vbDirectory) = vbDirectory Then
			problem = "The selected path is a folder: " & filePath
		ElseIf FileLen(filePath) = 0 Then
			problem = "File is empty: " & filePath
		End If
	End If

	If Len(problem) > 0 Then
		target.Interior.Color = RGB(254, 226, 226)
		failures = failures & rangeName & ": " & problem & vbCrLf
	End If
	Exit Sub

ErrHandler:
	If Not target Is Nothing Then target.Interior.Color = RGB(254, 226, 226)
	failures = failures & rangeName & ": " & Err.Description & vbCrLf
End Sub

Public Sub ExportExceptionPackPDF()
	Dim outputFolder As String
	Dim outputPath As String
	Dim previousScreenUpdating As Boolean
	Dim errorNumber As Long
	Dim errorDescription As String

	On Error GoTo ErrHandler
	previousScreenUpdating = Application.ScreenUpdating
	Application.ScreenUpdating = False
	outputFolder = ResolveProjectPath("outputs")
	If Len(Dir$(outputFolder, vbDirectory)) = 0 Then MkDir outputFolder
	outputPath = outputFolder & "\ValuGrid_SignOff_Pack.pdf"

	ThisWorkbook.Worksheets(Array("Desk_Summary", "Exceptions")).Select
	ActiveSheet.ExportAsFixedFormat Type:=xlTypePDF, _
									Filename:=outputPath, _
									Quality:=xlQualityStandard, _
									IncludeDocProperties:=True, _
									IgnorePrintAreas:=False, _
									OpenAfterPublish:=False
	ThisWorkbook.Worksheets("Control_Panel").Select
	Application.ScreenUpdating = previousScreenUpdating
	MsgBox "Sign-off pack exported to:" & vbCrLf & outputPath, vbInformation, "ValuGrid"
	Exit Sub

ErrHandler:
	errorNumber = Err.Number
	errorDescription = Err.Description
	On Error Resume Next
	ThisWorkbook.Worksheets("Control_Panel").Select
	Application.ScreenUpdating = previousScreenUpdating
	On Error GoTo 0
	MsgBox "PDF export failed: " & errorDescription, vbCritical, "ValuGrid"
End Sub