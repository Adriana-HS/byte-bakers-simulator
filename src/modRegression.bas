Attribute VB_Name = "modRegression"
Option Explicit

Private Const REPORT_SHEET As String = "Tests"
Private Const FIRST_RESULT As Long = 6
Private Const MAX_CATALOG_STEPS As Long = 512
Private suiteRunning As Boolean

Private Type TTestCounts
    Passed As Long
    Failed As Long
    Skipped As Long
End Type

' Run this macro from the desktop Excel macro list, in a working copy.
Public Sub Test_RunAll()
    Dim failures As Long
    failures = RunRegressionSuite()
End Sub

' From Immediate, ? RunRegressionSuite(True) adds one deliberate failure.
' The return value counts failed cases, including unexpected runtime errors.
Public Function RunRegressionSuite(Optional ByVal injectFailure As Boolean = False) As Long
    Dim ws As Worksheet, totals As TTestCounts
    Dim oldEvents As Boolean, oldScreen As Boolean, oldDelay As Long, oldPolicy As Integer
    Dim test As Variant, index As Integer, oldStatus As Variant

    If suiteRunning Or RunFlag Then
        Debug.Print "Test_RunAll: stop the active run before starting a suite."
        RunRegressionSuite = 1
        Exit Function
    End If

    suiteRunning = True
    oldEvents = Application.EnableEvents
    oldScreen = Application.ScreenUpdating
    oldDelay = AnimDelay
    oldPolicy = ReplacePolicy
    oldStatus = Application.StatusBar
    On Error GoTo Failed
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    AnimDelay = 0
    Set ws = BeginReport()

    For Each test In Array("Test_CPU", "Test_ALU", "Test_Bus", "Test_ControlWord", _
                           "Test_ControlUnit", "Test_WritebackPhases")
        RunCountedTest ws, totals, "CPU / buses", CStr(test)
    Next test
    For Each test In Array("Test_PageTable", "Test_Translate", "Test_PageFault", "Test_VMem", _
                           "Test_MemAccess", "Test_CacheL1I", "Test_CacheL1D", "Test_CacheL2")
        RunCountedTest ws, totals, "Memory / cache", CStr(test)
    Next test
    For Each test In Array("Test_IO", "Test_Keyboard", "Test_LCD", "Test_Assembler", "Test_SourceTrace")
        RunCountedTest ws, totals, "I/O / editor", CStr(test)
    Next test

    For index = 1 To 3
        RunCatalogChecks ws, totals, index
    Next index

    AddResult ws, totals, "Manual", "Test_DevTools", "SKIP", "Reimports VBA; use a separate disposable copy."
    AddResult ws, totals, "Manual", "Test_Loader", "SKIP", "Creates saved programs; use a disposable catalog."
    For Each test In Array("Test_ISA", "Test_State", "Test_Stats")
        AddResult ws, totals, "Manual", CStr(test), "SKIP", "Legacy Immediate-only output; inspect the assertions manually."
    Next test
    For Each test In Array("Test_Animate", "Test_Dashboard", "Test_Log", "Test_PanelCPU", "Test_PanelStyle", "Test_UI", _
            "Test_BuildMemoryPanel", "Test_RefreshMemoryPanel", "Test_ShowTranslation", "Test_PageFaultAnim", _
            "Test_LineFillAnim", "Test_PolicySelector", "Test_PageTableClick", "Test_ViewFormat", "Test_RamEdit", "Test_MiniMemory")
        AddResult ws, totals, "Manual", CStr(test), "SKIP", "Run independently to verify layout, log style or interaction."
    Next test
    If injectFailure Then
        CountAssertions ws, totals, "Runner", "Injected failure", 1
    End If

    FinishReport ws, totals
    ws.Activate
    GoTo Clean

Failed:
    Debug.Print "Test_RunAll ERROR: " & Err.Number & " " & Err.Description
    On Error Resume Next
    If ws Is Nothing Then
        totals.Failed = totals.Failed + 1
    Else
        AddResult ws, totals, "Runner", "Suite setup or reporting", "FAIL", "The suite stopped before completion."
        FinishReport ws, totals
    End If
    If totals.Failed = 0 Then totals.Failed = 1

Clean:
    On Error Resume Next
    AnimDelay = oldDelay
    ReplacePolicy = oldPolicy
    Application.StatusBar = oldStatus
    Application.EnableEvents = oldEvents
    Application.ScreenUpdating = oldScreen
    suiteRunning = False
    RunRegressionSuite = totals.Failed
End Function

Private Sub RunCountedTest(ByVal ws As Worksheet, ByRef totals As TTestCounts, _
        ByVal area As String, ByVal testName As String)
    Dim result As Variant
    On Error GoTo Failed
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    AnimDelay = 0
    Application.StatusBar = "Byte Bakers tests: " & testName
    result = Application.Run("'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & testName)
    If VarType(result) <> vbLong Then
        AddResult ws, totals, area, testName, "FAIL", "The test did not return a Long failure count."
    Else
        CountAssertions ws, totals, area, testName, CLng(result)
    End If
    Exit Sub

Failed:
    AddResult ws, totals, area, testName, "FAIL", "Error " & Err.Number & ": " & Err.Description
End Sub

Private Sub RunCatalogChecks(ByVal ws As Worksheet, ByRef totals As TTestCounts, ByVal index As Integer)
    Dim files As Variant, names As Variant, label As String, fileName As String
    Dim code As Variant, catalogOk As Boolean
    files = Array("program1_multiply.asm", "program2_keyboard_echo.asm", "program3_page_fault.asm")
    names = Array("1 - Multiply", "2 - Keyboard echo", "3 - Page faults")
    label = names(index - 1)
    fileName = files(index - 1)

    catalogOk = CheckCatalogAssembly(ws, totals, index, label, code)
    CheckRepositoryAssembly ws, totals, fileName, catalogOk, code
    If catalogOk Then
        CheckCatalogExecution ws, totals, index, label, code
    Else
        AddResult ws, totals, "Catalog execution", label, "SKIP", "Catalog assembly failed."
    End If
End Sub

Private Function CheckCatalogAssembly(ByVal ws As Worksheet, ByRef totals As TTestCounts, _
        ByVal index As Integer, ByVal label As String, ByRef code As Variant) As Boolean
    On Error GoTo Failed
    code = AssembleCatalogExample(index)
    If Not IsArray(code) Or AsmErrors.Count <> 0 Then Err.Raise 5, , "The example did not assemble."
    AddResult ws, totals, "Catalog assembly", label, "PASS", (UBound(code) - LBound(code) + 1) & " bytes assembled."
    CheckCatalogAssembly = True
    Exit Function

Failed:
    AddResult ws, totals, "Catalog assembly", label, "FAIL", "Error " & Err.Number & ": " & Err.Description
End Function

Private Sub CheckRepositoryAssembly(ByVal ws As Worksheet, ByRef totals As TTestCounts, _
        ByVal fileName As String, ByVal catalogOk As Boolean, ByRef catalogCode As Variant)
    Dim path As String, lines() As String, code As Variant
    Dim handle As Integer, lineCount As Long, i As Long, failure As String
    On Error GoTo Failed
    If Len(ThisWorkbook.Path) > 0 Then
        path = ThisWorkbook.Path & "\..\programs\" & fileName
    End If
    If Len(path) = 0 Then GoTo Missing
    If Len(Dir$(path)) = 0 Then GoTo Missing
    If Not catalogOk Then
        AddResult ws, totals, "Repository assembly", fileName, "SKIP", "Catalog assembly failed; byte comparison unavailable."
        Exit Sub
    End If

    handle = FreeFile
    Open path For Input As #handle
    Do While Not EOF(handle)
        ReDim Preserve lines(0 To lineCount)
        Line Input #handle, lines(lineCount)
        lineCount = lineCount + 1
    Loop
    Close #handle
    handle = 0
    If lineCount = 0 Then Err.Raise 5, , "The ASM file is empty."
    code = Assemble(lines)
    If Not IsArray(code) Or AsmErrors.Count <> 0 Then Err.Raise 5, , "The ASM file did not assemble."
    If UBound(code) <> UBound(catalogCode) Then Err.Raise 5, , "Byte length differs from the workbook catalog."
    For i = LBound(code) To UBound(code)
        If code(i) <> catalogCode(i) Then Err.Raise 5, , "Catalog differs at byte " & i & "."
    Next i
    AddResult ws, totals, "Repository assembly", fileName, "PASS", "Assembles to the same bytes as the workbook catalog."
    Exit Sub

Missing:
    AddResult ws, totals, "Repository assembly", fileName, "SKIP", "File not found beside the workbook's excel folder."
    Exit Sub

Failed:
    failure = "Error " & Err.Number & ": " & Err.Description
    If handle <> 0 Then Close #handle
    AddResult ws, totals, "Repository assembly", fileName, "FAIL", failure
End Sub

Private Sub CheckCatalogExecution(ByVal ws As Worksheet, ByRef totals As TTestCounts, _
        ByVal index As Integer, ByVal label As String, ByRef code As Variant)
    Const KEYS As String = "BYTEBAKE"
    Dim i As Long, tick As Long, op As Integer, reg As Integer, operand As Integer
    Dim detail As String, result As Integer
    On Error GoTo Failed
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    AnimDelay = 0
    Application.StatusBar = "Byte Bakers catalog execution: " & label
    ReplacePolicy = POLICY_FIFO
    OpenCatalog index
    LoadEditor
    If Clock <> 0 Or CPU.Halted Or AsmErrors.Count <> 0 Then Err.Raise 5, , "The editor did not load a fresh program."
    For i = LBound(code) To UBound(code)
        If VMem(i) <> code(i) Then Err.Raise 5, , "Loaded bytes differ from the catalog."
    Next i

    If index = 2 Then
        For i = 1 To Len(KEYS)
            If Not KbdPush(Asc(Mid$(KEYS, i, 1))) Then Err.Raise 5, , "Could not seed the keyboard queue."
        Next i
    End If
    Do While Not CPU.Halted And tick < MAX_CATALOG_STEPS
        StepMicroForRegression
        tick = tick + 1
    Loop
    Decode CPU.IR, op, reg, operand
    If Not CPU.Halted Or op <> OP_HLT Then Err.Raise 5, , "Did not reach HLT within the step limit."

    Select Case index
        Case 1
            result = MemRead(&H80, False)
            If GetReg(R_DX) <> 35 Or result <> 35 Then Err.Raise 5, , "Expected DX and M[080h] to equal 35."
            detail = "DX and M[080h] = 35."
        Case 2
            For i = 1 To Len(KEYS)
                If RAM(LCD_BASE + i - 1) <> Asc(Mid$(KEYS, i, 1)) Then Err.Raise 5, , "LCD text differs."
            Next i
            If RAM(KBD_COUNT) <> 0 Then Err.Raise 5, , "The keyboard queue was not drained."
            detail = "LCD = BYTEBAKE; input queue empty."
        Case 3
            If Stats.PageFaults <= NUM_FRAMES - 1 Or Not PageTable(IO_VPAGE).Present _
                Or PageTable(IO_VPAGE).pfn <> IO_FRAME Then Err.Raise 5, , "Expected page replacement and pinned I/O."
            detail = Stats.PageFaults & " FIFO page faults; I/O page remains mapped."
    End Select
    RefreshAll
    AddResult ws, totals, "Catalog execution", label, "PASS", "HLT after " & tick & " micro-steps. " & detail
    Exit Sub

Failed:
    AddResult ws, totals, "Catalog execution", label, "FAIL", "Error " & Err.Number & ": " & Err.Description
End Sub

Private Sub CountAssertions(ByVal ws As Worksheet, ByRef totals As TTestCounts, _
        ByVal area As String, ByVal testName As String, ByVal failures As Long)
    If failures = 0 Then
        AddResult ws, totals, area, testName, "PASS", "All assertions passed."
    Else
        AddResult ws, totals, area, testName, "FAIL", failures & " failing assertion(s). See Immediate for test output."
    End If
End Sub

Private Sub AddResult(ByVal ws As Worksheet, ByRef totals As TTestCounts, ByVal area As String, _
        ByVal testName As String, ByVal state As String, ByVal detail As String)
    Dim row As Long, statusColor As Long
    row = FIRST_RESULT + totals.Passed + totals.Failed + totals.Skipped
    Select Case state
        Case "PASS": totals.Passed = totals.Passed + 1: statusColor = CLR_HIT
        Case "SKIP": totals.Skipped = totals.Skipped + 1: statusColor = CLR_LOAD
        Case Else: totals.Failed = totals.Failed + 1: statusColor = CLR_FAULT
    End Select
    ws.Cells(row, 1).Value2 = area
    ws.Cells(row, 2).Value2 = testName
    ws.Cells(row, 3).Value2 = state
    ws.Cells(row, 4).Value2 = detail
    ws.Cells(row, 3).Interior.Color = statusColor
    ws.Cells(row, 3).Font.Color = IIf(state = "FAIL", CLR_TEXT, CLR_BG)
    Debug.Print state & " | " & area & " | " & testName & " | " & detail
End Sub

Private Function BeginReport() As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(REPORT_SHEET)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = REPORT_SHEET
    End If

    If Len(CStr(ws.Range("A1").Value2)) > 0 And ws.Range("A1").Value2 <> _
            "Byte Bakers | Workbook regression tests" Then Err.Raise 5, , "The Tests sheet belongs to other data."
    ws.Range("A1:D100").UnMerge
    ws.Range("A1:D100").Clear
    ws.Range("A1:D100").Font.Name = "Calibri"
    ws.Columns("A").ColumnWidth = 24
    ws.Columns("B").ColumnWidth = 39
    ws.Columns("C").ColumnWidth = 12
    ws.Columns("D").ColumnWidth = 69
    ws.Range("A1:D1").Merge
    ws.Range("B2:D2").Merge
    ws.Range("A3:D3").Merge
    ws.Range("A1").Value2 = "Byte Bakers | Workbook regression tests"
    ws.Range("A1:D1").Interior.Color = CLR_BG
    ws.Range("A1:D1").Font.Color = CLR_TEXT
    ws.Range("A1:D1").Font.Bold = True
    ws.Range("A2").Value2 = "RUNNING"
    ws.Range("A3").Value2 = "Working-copy tests replace the active program and simulator state."
    ws.Range("A5").Value2 = "Area"
    ws.Range("B5").Value2 = "Test"
    ws.Range("C5").Value2 = "Status"
    ws.Range("D5").Value2 = "Evidence / reason"
    ws.Range("A5:D5").Font.Bold = True
    Set BeginReport = ws
End Function

Private Sub FinishReport(ByVal ws As Worksheet, ByRef totals As TTestCounts)
    Dim status As String, color As Long, lastRow As Long
    If totals.Failed > 0 Or totals.Passed = 0 Then
        status = "FAIL": color = CLR_FAULT
    ElseIf totals.Skipped > 0 Then
        status = "PASS WITH SKIPS": color = CLR_LOAD
    Else
        status = "ALL OK": color = CLR_HIT
    End If
    ws.Range("A2").Value2 = status
    ws.Range("A2").Interior.Color = color
    ws.Range("A2").Font.Color = IIf(status = "FAIL", CLR_TEXT, CLR_BG)
    ws.Range("A2").Font.Bold = True
    ws.Range("B2").Value2 = "Executed: " & (totals.Passed + totals.Failed) & " | Passed: " & totals.Passed & _
        " | Failed: " & totals.Failed & " | Skipped: " & totals.Skipped
    lastRow = FIRST_RESULT + totals.Passed + totals.Failed + totals.Skipped - 1
    If lastRow >= FIRST_RESULT Then
        ws.Range("D" & FIRST_RESULT & ":D" & lastRow).WrapText = True
        ws.Rows(FIRST_RESULT & ":" & lastRow).AutoFit
    End If
    Debug.Print "Test_RunAll: " & status & " | " & ws.Range("B2").Value2
End Sub
