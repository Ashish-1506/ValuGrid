Attribute VB_Name = "modAuditSignOff"
Option Explicit

Public Sub SubmitControllerSignOff()
	Dim controllerComment As String
	Dim runId As String
	Dim pythonPath As String
	Dim databasePath As String
	Dim actor As String
	Dim command As String
	Dim shell As Object
	Dim statusCell As Range
	Dim statusLabel As Range
	Dim exitCode As Long

	On Error GoTo ErrHandler
	controllerComment = Trim$(InputBox( _
		"Enter your controller sign-off comments:", "ValuGrid Controller Sign-Off"))
	If Len(controllerComment) = 0 Then
		MsgBox "A non-empty sign-off comment is required.", vbExclamation, "ValuGrid"
		Exit Sub
	End If

	If TryGetControlPanelRange("rngRunId", statusCell) Then
		runId = Trim$(CStr(statusCell.Value2))
	End If
	If Len(runId) = 0 Then runId = ReadLatestRunId()
	If Len(runId) = 0 Then Err.Raise vbObjectError + 801, , "No completed run is available to sign off."
	If Not TryGetControlPanelRange("rngRunStatus", statusCell) Then
		Set statusLabel = ThisWorkbook.Worksheets("Control_Panel").Cells.Find( _
			What:="Run Status", LookIn:=xlValues, LookAt:=xlWhole)
		If statusLabel Is Nothing Then
			Err.Raise vbObjectError + 802, , _
					  "Define rngRunStatus or add a 'Run Status' label to Control_Panel."
		End If
		Set statusCell = statusLabel.Offset(0, 1)
	End If

	pythonPath = ResolveProjectPath(GetControlPanelValue("rngPythonExe"))
	databasePath = ResolveProjectPath("outputs\valugrid.db")
	actor = Trim$(Application.UserName)
	If Len(actor) = 0 Then actor = Environ$("USERNAME")
	If Len(actor) = 0 Then Err.Raise vbObjectError + 803, , "Could not determine the controller name."

	command = QuoteCommandLineArgument(pythonPath) & " -m valugrid sign-off" & _
			  " --db " & QuoteCommandLineArgument(databasePath) & _
			  " --run-id " & QuoteCommandLineArgument(runId) & _
			  " --actor " & QuoteCommandLineArgument(actor) & _
			  " --comment " & QuoteCommandLineArgument(controllerComment)
	Set shell = CreateValuGridShell()
	exitCode = shell.Run(command, 0, True)
	If exitCode <> 0 Then
		MsgBox "Sign-off was not recorded. Python exited with code " & CStr(exitCode) & ".", _
			   vbCritical, "ValuGrid Sign-Off Failed"
		Exit Sub
	End If

	statusCell.Value2 = "SIGNED OFF"
	ProtectControllerSheets
	MsgBox "Sign-off recorded for run " & runId & ".", vbInformation, "ValuGrid"
	Exit Sub

ErrHandler:
	MsgBox "Controller sign-off failed: " & Err.Description, vbCritical, "ValuGrid"
End Sub

Private Sub ProtectControllerSheets()
	Dim sheetNames As Variant
	Dim sheetName As Variant
	Dim target As Worksheet

	On Error GoTo ErrHandler
	sheetNames = Array("Control_Panel", "Desk_Summary", "Exceptions")
	For Each sheetName In sheetNames
		Set target = ThisWorkbook.Worksheets(CStr(sheetName))
		target.Protect Password:="", DrawingObjects:=True, Contents:=True, _
					   Scenarios:=True, UserInterfaceOnly:=True, _
					   AllowFiltering:=True, AllowSorting:=True
	Next sheetName
	Exit Sub

ErrHandler:
	Err.Raise Err.Number, "modAuditSignOff.ProtectControllerSheets", Err.Description
End Sub