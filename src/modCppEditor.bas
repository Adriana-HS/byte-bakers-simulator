Attribute VB_Name = "modCppEditor"
Option Explicit

' A C++ draft and an ASM draft share the existing ASM editor as a preview.
Private Const ASM_EDITOR As String = "B12:B80"
Private Const CPP_EDITOR As String = "D12:E23"
Private Const CPP_CONTROL As String = "cppSourceBox"
Private Const MODE_PICKER As String = "E9"
Private Const MODE_CHOICES As String = "CT5:CT6"
Private Const ACTIVE_MODE As String = "CT9"
Private Const ASM_DRAFT As String = "CT12:CT80"
Private Const MODE_ASM As String = "ASM"
Private Const MODE_CPP As String = "C++"
Private updatingPreview As Boolean
Private gccDraft As String
Private gccOutput As Variant
Private gccSourceMap As Variant
Private gccMessage As String
Private gccHint As String

' Run once after importing the modules. The worksheet event is saved with the workbook.
Public Sub InstallCppEditor()
    Dim ws As Worksheet
    Dim editor As OLEObject
    Dim code As Object
    BuildProgramsSheet
    Set ws = ThisWorkbook.Worksheets(SH_PROG)
    Set editor = CppControl(ws)
    If editor Is Nothing Then
        Set editor = ws.OLEObjects.Add(ClassType:="Forms.TextBox.1", _
            Left:=ws.Range(CPP_EDITOR).Left, Top:=ws.Range(CPP_EDITOR).Top, _
            Width:=ws.Range(CPP_EDITOR).Width, Height:=ws.Range(CPP_EDITOR).Height)
        editor.Name = CPP_CONTROL
    End If
    PlaceCppControl ws, editor
    With editor.Object
        .MultiLine = True
        .EnterKeyBehavior = True
        .TabKeyBehavior = True
        .WordWrap = False
        .ScrollBars = 3 ' fmScrollBarsBoth
        .SpecialEffect = 0 ' fmSpecialEffectFlat
        .BorderStyle = 1 ' fmBorderStyleSingle
        .BorderColor = CLR_BORDER
        .BackColor = CLR_TEXT
        .ForeColor = CLR_BG
        .Font.Name = "Consolas"
        .Font.Size = 12
    End With
    Set code = ThisWorkbook.VBProject.VBComponents(ws.CodeName).CodeModule
    ConnectEditorEvent code, "Worksheet_Change", "ByVal Target As Range", "OnCppEditorChange Target"
    ConnectEditorEvent code, CPP_CONTROL & "_Change", "", "OnCppTextChange"
    UpdateEditor ws, IsCppEditorActive(ws)
End Sub

Private Sub ConnectEditorEvent(ByVal code As Object, ByVal eventName As String, _
        ByVal parameters As String, ByVal callback As String)
    Dim handler As Long
    On Error Resume Next
    handler = code.ProcStartLine(eventName, 0)
    On Error GoTo 0

    If handler = 0 Then
        code.InsertLines code.CountOfLines + 1, vbCrLf & _
            "Private Sub " & eventName & "(" & parameters & ")" & vbCrLf & _
            "    " & callback & vbCrLf & "End Sub"
    ElseIf InStr(1, code.Lines(handler, code.ProcCountLines(eventName, 0)), callback, vbTextCompare) = 0 Then
        Err.Raise vbObjectError + 566, "InstallCppEditor", _
            "Add " & callback & " to the existing Programs " & eventName & " event."
    End If
End Sub

Public Sub BuildCppEditor(ByVal ws As Worksheet)
    Dim editor As OLEObject
    ws.Columns("D").ColumnWidth = 6
    ws.Columns("E").ColumnWidth = 61
    ws.Range(ACTIVE_MODE).EntireColumn.Hidden = True
    ws.Range(MODE_CHOICES).Cells(1, 1).Value2 = MODE_ASM
    ws.Range(MODE_CHOICES).Cells(2, 1).Value2 = MODE_CPP
    ws.Range("D6:E6").Interior.Color = CLR_TEXT
    With ws.Range("D5:E5")
        .Font.Bold = True
        .Font.Color = CLR_TEXT
        .Interior.Color = CLR_BG
    End With
    ws.Range("E5").Value2 = "SOURCE AND LOAD"
    ws.Range("D9").Value2 = "Mode"
    With ws.Range(MODE_PICKER)
        .NumberFormat = "@"
        .Interior.Color = CLR_TEXT
        .Borders.Color = CLR_BORDER
        .Validation.Delete
        .Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
            Formula1:="=" & ws.Range(MODE_CHOICES).Address
        .Validation.IgnoreBlank = False
        .Validation.InCellDropdown = True
        .Validation.ShowError = True
        If IsEmpty(.Value2) Then .Value2 = MODE_ASM
    End With
    ws.Range("E10").Value2 = "int / float: + - * /  |  float in 0.25 steps"
    ws.Range("E10").Font.Size = 10
    With ws.Range("D11:E11")
        .Font.Bold = True
        .Font.Color = CLR_TEXT
        .Interior.Color = CLR_BG
    End With
    ws.Range("E11").Value2 = "C++ SOURCE"
    ws.Range(CPP_EDITOR).Interior.Color = CLR_TEXT
    Set editor = CppControl(ws)
    If Not editor Is Nothing Then PlaceCppControl ws, editor
End Sub

Private Function CppControl(ByVal ws As Worksheet) As OLEObject
    On Error Resume Next
    Set CppControl = ws.OLEObjects(CPP_CONTROL)
    On Error GoTo 0
End Function

Private Sub PlaceCppControl(ByVal ws As Worksheet, ByVal editor As OLEObject)
    With ws.Range(CPP_EDITOR)
        editor.Left = .Left
        editor.Top = .Top
        editor.Width = .Width
        editor.Height = .Height
    End With
End Sub

Public Sub OnCppEditorChange(ByVal Target As Range)
    If Intersect(Target, Target.Worksheet.Range(MODE_PICKER)) Is Nothing Then Exit Sub
    UpdateEditor Target.Worksheet, IsCppEditorActive(Target.Worksheet)
End Sub

Public Sub OnCppTextChange()
    gccDraft = vbNullString
    UpdateEditor ThisWorkbook.Worksheets(SH_PROG), True
End Sub

Private Sub UpdateEditor(ByVal ws As Worksheet, ByVal cpp As Boolean)
    Dim preview As Variant
    Dim eventsWereEnabled As Boolean
    Dim problem As String
    If updatingPreview Then Exit Sub
    updatingPreview = True
    eventsWereEnabled = Application.EnableEvents
    On Error GoTo Failed
    Application.EnableEvents = False
    If cpp Then
        ws.Range(MODE_PICKER).Value2 = MODE_CPP
        PrepareCppSource ws, preview
    Else
        UseAsmEditor ws
        ws.Range("B11").Value2 = "Edit ASM here, or choose a program above."
        PaintCppStatus ws, "NOT VERIFIED", "Load checks ASM before sending it to Simulator.", False
    End If
Finished:
    Application.EnableEvents = eventsWereEnabled
    updatingPreview = False
    If Len(problem) > 0 Then PaintCppStatus ws, "C++ PREVIEW ERROR", problem, True
    Exit Sub
Failed:
    problem = Err.Description
    Resume Finished
End Sub

Public Function IsCppEditorActive(ByVal ws As Worksheet) As Boolean
    IsCppEditorActive = (ws.Range(MODE_PICKER).Value2 = MODE_CPP)
End Function

Public Sub UseAsmEditor(ByVal ws As Worksheet)
    SetSourceMode ws, MODE_ASM
End Sub

Public Sub ClearCppEditor(ByVal ws As Worksheet)
    Dim editor As OLEObject
    gccDraft = vbNullString
    Set editor = CppControl(ws)
    If Not editor Is Nothing Then editor.Object.Text = vbNullString
    UpdateEditor ws, True
End Sub

Public Sub BtnCompileCppGcc()
    Dim ws As Worksheet, editor As OLEObject, preview As Variant
    Set ws = ThisWorkbook.Worksheets(SH_PROG)
    If Not IsCppEditorActive(ws) Then Exit Sub
    Set editor = CppControl(ws)
    If editor Is Nothing Then Exit Sub
    gccDraft = CStr(editor.Object.Text)
    gccOutput = Empty
    gccSourceMap = Empty
    If Len(Trim$(gccDraft)) = 0 Then
        gccDraft = vbNullString
    Else
        PaintCppStatus ws, "COMPILING WITH GCC", "Generating Byte Bakers ASM from GCC output.", False
        If CompileCppWithGcc(gccDraft, ws.Range(ASM_EDITOR).Rows.Count, gccOutput, gccSourceMap, gccMessage, gccHint) Then
            gccMessage = vbNullString
        End If
    End If
    PrepareCppSource ws, preview
End Sub

' Load calls this too so even an edit made with events disabled is validated.
Public Function PrepareCppSource(ByVal ws As Worksheet, ByRef preview As Variant) As Boolean
    Dim editor As OLEObject
    Dim asm As Range
    Dim output As Variant
    Dim issue As String, numericHint As String, source As String
    Dim badLine As Long

    If Not IsCppEditorActive(ws) Then
        SetSourceMode ws, MODE_ASM
        PrepareCppSource = True
        Exit Function
    End If
    Set editor = CppControl(ws)
    If editor Is Nothing Then
        PaintCppStatus ws, "C++ EDITOR SETUP", "Run InstallCppEditor once after importing the modules.", False
        Exit Function
    End If
    SetSourceMode ws, MODE_CPP
    Set asm = ws.Range(ASM_EDITOR)
    asm.Interior.Color = CLR_TEXT
    asm.Font.Bold = False
    source = CStr(editor.Object.Text)
    If Len(gccDraft) > 0 And StrComp(source, gccDraft, vbBinaryCompare) = 0 Then
        If IsEmpty(gccOutput) Then
            asm.ClearContents
            ws.Range("B11").Value2 = "Fix the GCC error, then compile again."
            PaintCppStatus ws, "GCC COMPILE ERROR", gccMessage, True
        Else
            asm.Value2 = gccOutput
            preview = gccSourceMap
            ws.Range("B11").Value2 = "GCC -> Byte Bakers ASM"
            If Len(gccHint) = 0 Then gccHint = "Load to Simulator uses this GCC result."
            PaintCppStatus ws, "GCC ASM READY", gccHint, False
            PrepareCppSource = True
        End If
        Exit Function
    End If
    If TranslateCpp(source, asm.Rows.Count, output, preview, issue, badLine, numericHint) Then
        asm.Value2 = output
        ws.Range("B11").Value2 = "Generated from C++"
        If Len(numericHint) = 0 Then numericHint = "Load to Simulator checks the generated ASM."
        PaintCppStatus ws, "ASM PREVIEW READY", numericHint, False
        PrepareCppSource = True
    Else
        asm.ClearContents
        If badLine > 0 Then
            ws.Range("B11").Value2 = "Fix the C++ error to preview ASM."
            PaintCppStatus ws, "C++ ERROR", issue, True
        Else
            ws.Range("B11").Value2 = "Waiting for C++ source."
            PaintCppStatus ws, "C++ EDITOR EMPTY", issue, False
        End If
    End If
End Function

Private Sub SetSourceMode(ByVal ws As Worksheet, ByVal mode As String)
    Dim wasCpp As Boolean
    wasCpp = (ws.Range(ACTIVE_MODE).Value2 = MODE_CPP)
    If mode = MODE_CPP And Not wasCpp Then
        ws.Range(ASM_DRAFT).NumberFormat = "@"
        ws.Range(ASM_DRAFT).Value2 = ws.Range(ASM_EDITOR).Value2
        ws.Range(ACTIVE_MODE).Value2 = MODE_CPP
        ws.Range("B9").ClearContents
    ElseIf mode = MODE_ASM And wasCpp Then
        ws.Range(ASM_EDITOR).Value2 = ws.Range(ASM_DRAFT).Value2
        ws.Range(ASM_DRAFT).ClearContents
        ws.Range(ACTIVE_MODE).ClearContents
    End If
    If ws.Range(MODE_PICKER).Value2 <> mode Then ws.Range(MODE_PICKER).Value2 = mode
    On Error Resume Next
    ws.Shapes("btn_LGcc").Visible = IIf(mode = MODE_CPP, msoTrue, msoFalse)
    On Error GoTo 0
End Sub

Private Sub PaintCppStatus(ByVal ws As Worksheet, ByVal title As String, _
        ByVal detail As String, ByVal isError As Boolean)
    AsmStatusText = title
    ws.Range("B2").Value2 = title
    ws.Range("B3").Value2 = detail
    With ws.Range("B2:F3")
        .Interior.Color = CLR_TEXT
        .Font.Color = IIf(isError, CLR_FAULT, CLR_BG)
        .Borders(xlEdgeLeft).Color = IIf(isError, CLR_MISS, CLR_BORDER)
    End With
End Sub
