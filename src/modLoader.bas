Attribute VB_Name = "modLoader"
' =====================================================================
' modLoader - program catalog, editor and loader (M8 / #31)
' Owner: Misael
'
' The Programs sheet keeps the assembler status strip on rows 2-3.
' Load verifies the editor first. Successful loads write VMem at
' address 0 and leave pages 0-14 absent.
' =====================================================================
Option Explicit

Private Const ED_ROW As Long = 12
Private Const ED_ROWS As Long = 69
Private Const CAT_ROW As Long = 6
Private Const STORE_COL As Long = 27       ' AA: name, then one column per source line.
Private Const STORE_FIRST As Long = 12
Private Const STORE_VERSION As String = "BB-PROGRAMS-1"
Private Const PICKER_COL As Long = STORE_COL + ED_ROWS + 1
Private Const EXAMPLE_PREFIX As String = "Example - "
Private Const SAVED_PREFIX As String = "Saved - "
Private loadedSourceMap As Variant
Private loadedCppSource As Variant

Public Sub BuildProgramsSheet()
    Dim ws As Worksheet
    Dim i As Integer
    Dim band As Range
    Dim previousScreen As Boolean
    Dim buildError As Long
    Dim buildDescription As String
    Dim actionLeft As Single
    Dim cppPreview As Variant
    previousScreen = Application.ScreenUpdating
    On Error GoTo Failed
    Set ws = ProgSheet()
    Application.ScreenUpdating = False
    ws.Visible = xlSheetVisible
    On Error Resume Next
    ws.Tab.Color = CLR_ACTIVE
    On Error GoTo Failed

    ws.Cells.Font.Name = "Consolas"
    ws.Cells.Font.Size = 11
    ws.Cells.Font.Color = CLR_BG
    ws.Columns("A").ColumnWidth = 18
    ws.Columns("B").ColumnWidth = 78
    ws.Columns("C").ColumnWidth = 4
    ws.Range("A1").Value = "Assembler"
    ws.Range("A1").Font.Name = "Segoe UI"
    ws.Range("A1").Font.Size = 12
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Color = CLR_BG
    ws.Range("A1").Interior.Color = CLR_TEXT
    ws.Columns("A").Hidden = False
    ws.Columns("B").Hidden = False
    ws.Columns(26).Hidden = True

    Set band = ws.Range("A5:B5")
    band.Value = ""
    ws.Range("A5").Value = "1   CATALOG"
    band.Font.Bold = True
    band.Font.Color = CLR_TEXT
    band.Font.Size = 12
    band.Interior.Color = CLR_BG
    ws.Rows(5).RowHeight = 22

    For i = 1 To 3
        ws.Rows(CAT_ROW + i - 1).RowHeight = 24
        ws.Cells(CAT_ROW + i - 1, 1).Value = CatalogName(i)
        ws.Cells(CAT_ROW + i - 1, 2).Value = CatalogBlurb(i)
        ws.Cells(CAT_ROW + i - 1, 1).Font.Color = CLR_BG
        ws.Cells(CAT_ROW + i - 1, 2).Font.Color = CLR_BG
        ws.Cells(CAT_ROW + i - 1, 1).Font.Bold = True
        ws.Cells(CAT_ROW + i - 1, 1).Interior.Color = CLR_TEXT
        ws.Cells(CAT_ROW + i - 1, 2).Interior.Color = CLR_TEXT
    Next i

    EnsureSavedStore ws
    RefreshSavedPicker ws, CStr(ws.Range("B9").Value2)

    ' Existing workbook layouts may still have the three catalog buttons.
    On Error Resume Next
    For i = 1 To 3
        ws.Shapes("btn_Use" & i).Delete
    Next i
    ws.Shapes("btn_LVerify").Delete
    ws.Shapes("btn_LGcc").Delete
    On Error GoTo Failed
    ws.Rows(10).RowHeight = 34
    ws.Range("A10:D10").Interior.ColorIndex = xlNone
    ws.Range("A10:B10").Interior.Color = CLR_TEXT
    actionLeft = ws.Columns("B").Left + 4
    AddLoaderButton ws, "btn_LSaved", actionLeft, ws.Rows(10).Top + 6, "Open", "BtnOpenProgram", CLR_BG
    AddLoaderButton ws, "btn_LNew", actionLeft + 80, ws.Rows(10).Top + 6, "New", "BtnNewSaved", CLR_TEXT
    AddLoaderButton ws, "btn_LSave", actionLeft + 160, ws.Rows(10).Top + 6, "Save", "BtnSave", CLR_TEXT
    AddLoaderButton ws, "btn_LDelete", actionLeft + 240, ws.Rows(10).Top + 6, "Delete saved", "BtnDeleteSaved", CLR_TEXT, 90

    ws.Range("A11").Value = "2   ASM EDITOR"
    LibraryMessage ws, "Choose a program above, then Open."
    ws.Range("A11:B11").Font.Bold = True
    ws.Range("A11:B11").Font.Color = CLR_TEXT
    ws.Range("A11:B11").Font.Size = 12
    ws.Range("A11:B11").Interior.Color = CLR_BG
    ws.Rows(11).RowHeight = 22

    PaintEditorChrome ws
    ' Clear the previous load card from workbooks that already have Programs.
    ws.Range("C12:C16").ClearContents
    ws.Range("C12:C16").Interior.ColorIndex = xlNone
    BuildCppEditor ws
    actionLeft = ws.Columns("E").Left + 4
    AddLoaderButton ws, "btn_LLoad", actionLeft, ws.Rows(6).Top + 1, "Compile & Load", "BtnLoad", CLR_BG, 105
    If IsCppEditorActive(ws) Then
        PrepareCppSource ws, cppPreview
    ElseIf Application.CountA(ws.Range("B" & ED_ROW).Resize(ED_ROWS, 1)) = 0 Then
        OpenCatalog 1
    End If
    ws.Activate
    On Error Resume Next
    ActiveWindow.Zoom = 100
    ws.Range("A1").Select
    ActiveWindow.ScrollRow = 1
    ActiveWindow.ScrollColumn = 1
    On Error GoTo 0
    Application.ScreenUpdating = previousScreen
    Exit Sub
Failed:
    buildError = Err.Number
    buildDescription = Err.Description
    Application.ScreenUpdating = previousScreen
    Err.Raise buildError, "BuildProgramsSheet", buildDescription
End Sub

Public Sub BtnUse1()
    OpenCatalog 1
End Sub

Public Sub BtnUse2()
    OpenCatalog 2
End Sub

Public Sub BtnUse3()
    OpenCatalog 3
End Sub

Public Sub BtnVerify()
    VerifyEditor
End Sub

Public Sub BtnLoad()
    Dim previousScreen As Boolean, loadError As Long, loadDescription As String
    previousScreen = Application.ScreenUpdating
    On Error GoTo Failed
    Application.ScreenUpdating = False
    LoadEditor True
    Application.ScreenUpdating = previousScreen
    Exit Sub
Failed:
    loadError = Err.Number
    loadDescription = Err.Description
    Application.ScreenUpdating = previousScreen
    Err.Raise loadError, "BtnLoad", loadDescription
End Sub

Public Sub BtnSave()
    Dim ws As Worksheet
    Dim nm As String
    Set ws = ProgSheet()
    EnsureSavedStore ws
    nm = InputBox("Name for this program", "Byte Bakers", SelectedSavedName(ws))
    If Len(Trim$(nm)) = 0 Then Exit Sub
    SaveProgram nm
End Sub

Public Function AssembleCatalogExample(ByVal index As Integer) As Variant
    Dim lines As Variant
    If index < 1 Or index > 3 Then Err.Raise 5, , "Invalid catalog example."
    lines = CatalogLines(index)
    AssembleCatalogExample = Assemble(lines)
End Function

Public Sub OpenCatalog(ByVal index As Integer)
    Dim ws As Worksheet
    Dim lines As Variant
    Dim i As Long
    Set ws = ProgSheet()
    If index < 1 Or index > 3 Then Exit Sub
    UseAsmEditor ws
    MarkCatalog ws, index
    If ws.Cells(9, STORE_COL).Value2 = STORE_VERSION Then ws.Range("B9").Value2 = EXAMPLE_PREFIX & CatalogName(index)
    LibraryMessage ws, "Opened """ & CatalogName(index) & """. Use Load to send it to Simulator."
    lines = CatalogLines(index)
    ClearEditor ws
    For i = LBound(lines) To UBound(lines)
        ws.Cells(ED_ROW + i - LBound(lines), 2).Value = CStr(lines(i))
    Next i
    ResetEditorStatus ws
End Sub

Public Sub BtnOpenProgram()
    Dim ws As Worksheet
    Dim selection As String
    Dim i As Integer
    Set ws = ProgSheet()
    EnsureSavedStore ws
    selection = CStr(ws.Range("B9").Value2)
    For i = 1 To 3
        If StrComp(selection, EXAMPLE_PREFIX & CatalogName(i), vbTextCompare) = 0 Then
            OpenCatalog i
            Exit Sub
        End If
    Next i
    BtnUseSaved
End Sub

Public Sub VerifyEditor()
    Dim lines As Variant
    Dim cppPreview As Variant
    Dim ws As Worksheet
    Set ws = ProgSheet()
    If Not PrepareCppSource(ws, cppPreview) Then Exit Sub
    ClearMarks ws
    lines = EditorLines(ws)
    On Error GoTo Failed
    Assemble lines
    On Error GoTo 0
    PaintEditorErrors ws
    Exit Sub
Failed:
    ShowAssemblyProblem ws, Err.Number, Err.Description
End Sub

Private Sub PaintEditorErrors(ByVal ws As Worksheet)
    Dim i As Long
    Dim msg As String
    Dim lineNo As Long
    If AsmErrors Is Nothing Then Exit Sub
    For i = 1 To AsmErrors.Count
        msg = CStr(AsmErrors(i))
        lineNo = LineNoOf(msg)
        If lineNo > 0 Then
            ws.Cells(ED_ROW + lineNo - 1, 2).Interior.Color = CLR_MISS
            ws.Cells(ED_ROW + lineNo - 1, 2).Font.Color = CLR_BG
            ws.Cells(ED_ROW + lineNo - 1, 2).Font.Bold = True
        End If
    Next i
End Sub

Public Sub LoadEditor(Optional ByVal fromProgramsButton As Boolean = False)
    Dim lines As Variant
    Dim raw As Variant
    Dim sourceMap As Variant
    Dim cppPreview As Variant
    Dim bytes() As Integer
    Dim i As Long
    Dim n As Long
    Dim ws As Worksheet
    Set ws = ProgSheet()
    If Not PrepareCppSource(ws, cppPreview, fromProgramsButton) Then Exit Sub
    ClearMarks ws
    lines = EditorLines(ws)
    On Error GoTo Failed
    raw = Assemble(lines, sourceMap)
    On Error GoTo 0
    If Not AsmErrors Is Nothing Then
        If AsmErrors.Count > 0 Then
            PaintEditorErrors ws
            Exit Sub
        End If
    End If
    If IsEmpty(raw) Then Exit Sub
    On Error Resume Next
    n = UBound(raw) - LBound(raw) + 1
    If Err.Number <> 0 Or n <= 0 Then
        Err.Clear
        Exit Sub
    End If
    On Error GoTo 0
    ReDim bytes(LBound(raw) To UBound(raw))
    For i = LBound(raw) To UBound(raw)
        bytes(i) = CInt(raw(i)) And BYTE_MAX
    Next i
    ClearVMem
    VMemWriteBlock 0, bytes
    ResetMachine
    ResetControlUnit
    ClearLogSheet
    DemandPaging
    loadedSourceMap = sourceMap
    loadedCppSource = cppPreview
    RefreshAll
    If fromProgramsButton Then
        ShowProgramLoaded ws
        ws.Activate
    Else
        ThisWorkbook.Worksheets(SH_SIM).Activate
    End If
    Exit Sub
Failed:
    ShowAssemblyProblem ws, Err.Number, Err.Description
End Sub

Private Sub ShowAssemblyProblem(ByVal ws As Worksheet, ByVal errorNumber As Long, ByVal description As String)
    If errorNumber = 9 Then
        AsmStatusText = "Nothing to assemble"
        description = "Enter at least one ASM instruction."
    Else
        AsmStatusText = "Assembly error"
    End If
    ws.Range("B2").Value2 = AsmStatusText
    ws.Range("B3").Value2 = description
    With ws.Range("B2:F3")
        .Font.Color = CLR_BG
        .Interior.Color = CLR_TEXT
        .Borders(xlEdgeLeft).Color = CLR_MISS
    End With
End Sub

Public Function LoadedSourceText(ByVal address As Integer) As String
    Dim lineNo As Long
    If Not IsArray(loadedSourceMap) Then Exit Function
    If address < 0 Or address > UBound(loadedSourceMap, 1) Then Exit Function
    If IsEmpty(loadedSourceMap(address, 0)) Then Exit Function
    lineNo = loadedSourceMap(address, 0)
    If IsArray(loadedCppSource) Then
        If Not IsEmpty(loadedCppSource(lineNo, 1)) Then
            LoadedSourceText = "[C++ L" & loadedCppSource(lineNo, 1) & " PC=" & _
                Right$("000" & Hex$(address), 3) & "h] " & loadedCppSource(lineNo, 2) & _
                " -> " & loadedSourceMap(address, 1)
            Exit Function
        End If
    End If
    LoadedSourceText = "[Line " & lineNo & "] " & loadedSourceMap(address, 1)
End Function

Public Sub SaveProgram(ByVal nm As String)
    Dim ws As Worksheet
    Dim source As Variant
    Dim row As Long
    Dim storedName As String
    Dim count As Long
    Dim cppPreview As Variant
    Set ws = ProgSheet()
    nm = Trim$(nm)
    If Len(nm) = 0 Or InStr(nm, vbCr) > 0 Or InStr(nm, vbLf) > 0 Then
        LibraryMessage ws, "Enter a program name on one line."
        Exit Sub
    End If
    If Not PrepareCppSource(ws, cppPreview) Then Exit Sub
    source = ws.Cells(ED_ROW, 2).Resize(ED_ROWS, 1).Value2
    For row = 1 To ED_ROWS
        If Len(Trim$(CStr(source(row, 1)))) > 0 Then count = count + 1
    Next row
    If count = 0 Then
        LibraryMessage ws, "Enter a program in the editor before saving."
        Exit Sub
    End If

    EnsureSavedStore ws
    row = SavedProgramRow(ws, nm)
    If row > 0 Then
        storedName = CStr(ws.Cells(row, STORE_COL).Value2)
        If MsgBox("Overwrite """ & storedName & """ with the editor contents?", _
                vbQuestion Or vbYesNo Or vbDefaultButton2, "Byte Bakers") <> vbYes Then Exit Sub
        nm = storedName
    Else
        row = LastSavedProgramRow(ws) + 1
        If row < STORE_FIRST Then row = STORE_FIRST
    End If
    WriteSavedProgram ws, row, nm, source
    MarkCatalog ws, 0
    RefreshSavedPicker ws, SAVED_PREFIX & nm
    ResetEditorStatus ws
    LibraryMessage ws, "Saved """ & nm & """. Save the workbook to keep changes."
End Sub

Public Sub BtnUseSaved()
    Dim ws As Worksheet
    Dim row As Long
    Dim i As Long
    Dim source As Variant
    Dim editor(1 To ED_ROWS, 1 To 1) As Variant
    Set ws = ProgSheet()
    EnsureSavedStore ws
    row = SavedProgramRow(ws, SelectedSavedName(ws))
    If row = 0 Then
        LibraryMessage ws, "Choose a saved program in the list before opening it."
        Exit Sub
    End If
    source = ws.Cells(row, STORE_COL + 1).Resize(1, ED_ROWS).Value2
    For i = 1 To ED_ROWS
        editor(i, 1) = source(1, i)
    Next i
    UseAsmEditor ws
    ClearEditor ws
    ws.Cells(ED_ROW, 2).Resize(ED_ROWS, 1).Value2 = editor
    MarkCatalog ws, 0
    ResetEditorStatus ws
    LibraryMessage ws, "Opened """ & ws.Cells(row, STORE_COL).Value2 & """. Use Load to send it to Simulator."
End Sub

Public Sub BtnNewSaved()
    Dim ws As Worksheet
    Set ws = ProgSheet()
    EnsureSavedStore ws
    MarkCatalog ws, 0
    RefreshSavedPicker ws, ""
    If IsCppEditorActive(ws) Then
        ClearCppEditor ws
        Exit Sub
    End If
    UseAsmEditor ws
    ClearEditor ws
    ResetEditorStatus ws
    LibraryMessage ws, "Enter a program, then Save it with a new name."
End Sub

Public Sub BtnDeleteSaved()
    Dim ws As Worksheet
    Dim row As Long
    Dim nm As String
    Set ws = ProgSheet()
    EnsureSavedStore ws
    row = SavedProgramRow(ws, SelectedSavedName(ws))
    If row = 0 Then
        LibraryMessage ws, "Choose a Saved program in the list before deleting it."
        Exit Sub
    End If
    nm = CStr(ws.Cells(row, STORE_COL).Value2)
    If MsgBox("Delete saved program """ & nm & """?", _
            vbQuestion Or vbYesNo Or vbDefaultButton2, "Byte Bakers") <> vbYes Then Exit Sub
    ws.Cells(row, STORE_COL).Resize(1, ED_ROWS + 1).Delete Shift:=xlShiftUp
    RefreshSavedPicker ws, ""
    LibraryMessage ws, "Deleted """ & nm & """. Save the workbook to keep changes."
End Sub

Private Sub EnsureSavedStore(ByVal ws As Worksheet)
    Dim legacySource As Range
    Dim nm As String
    Dim row As Long
    If ws.Cells(9, STORE_COL).Value2 = STORE_VERSION Then Exit Sub
    Set legacySource = ws.Range("Z12:Z80")
    If Application.CountA(legacySource) > 0 Then
        nm = Trim$(CStr(ws.Range("A9").Value2))
        If Len(nm) = 0 Or StrComp(nm, "saved", vbTextCompare) = 0 Then nm = "Legacy program"
        If SavedProgramRow(ws, nm) = 0 Then
            row = LastSavedProgramRow(ws) + 1
            If row < STORE_FIRST Then row = STORE_FIRST
            WriteSavedProgram ws, row, nm, legacySource.Value2
        End If
    End If
    ws.Cells(9, STORE_COL).Value2 = STORE_VERSION
    If Len(nm) > 0 Then nm = SAVED_PREFIX & nm
    RefreshSavedPicker ws, nm
End Sub

Private Sub RefreshSavedPicker(ByVal ws As Worksheet, ByVal selection As String)
    Dim last As Long
    Dim listRows As Long
    Dim oldLast As Long
    Dim row As Long
    Dim index As Long
    Dim picker As Range
    Dim entries() As Variant
    Dim choices As Range
    ws.Range(ws.Cells(1, STORE_COL), ws.Cells(1, PICKER_COL)).EntireColumn.Hidden = True
    ws.Rows(9).RowHeight = 20
    With ws.Range("A9")
        .Value2 = "  CHOOSE PROGRAM"
        .Font.Bold = True
        .Font.Color = CLR_TEXT
        .Interior.Color = CLR_BG
    End With
    Set picker = ws.Range("B9")
    picker.NumberFormat = "@"
    picker.Font.Color = CLR_BG
    picker.Interior.Color = CLR_TEXT
    picker.Borders.Color = CLR_BORDER
    picker.Validation.Delete

    last = LastSavedProgramRow(ws)
    listRows = 3
    If last >= STORE_FIRST Then listRows = listRows + last - STORE_FIRST + 1
    ReDim entries(1 To listRows, 1 To 1)
    For index = 1 To 3
        entries(index, 1) = EXAMPLE_PREFIX & CatalogName(CInt(index))
    Next index
    For row = STORE_FIRST To last
        entries(row - STORE_FIRST + 4, 1) = SAVED_PREFIX & ws.Cells(row, STORE_COL).Value2
    Next row
    oldLast = ws.Cells(ws.Rows.Count, PICKER_COL).End(xlUp).Row
    If oldLast >= STORE_FIRST Then
        ws.Range(ws.Cells(STORE_FIRST, PICKER_COL), ws.Cells(oldLast, PICKER_COL)).ClearContents
    End If
    Set choices = ws.Cells(STORE_FIRST, PICKER_COL).Resize(listRows, 1)
    choices.Value2 = entries
    With picker.Validation
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="=" & choices.Address
        .InCellDropdown = True
        .ShowError = True
        .ErrorTitle = "Programs"
        .ErrorMessage = "Choose a program from the list."
    End With
    picker.ClearContents
    For index = 1 To listRows
        If StrComp(selection, CStr(entries(index, 1)), vbTextCompare) = 0 Then
            picker.Value2 = entries(index, 1)
            Exit For
        End If
    Next index
End Sub

Private Function SelectedSavedName(ByVal ws As Worksheet) As String
    Dim selection As String
    selection = CStr(ws.Range("B9").Value2)
    If StrComp(Left$(selection, Len(SAVED_PREFIX)), SAVED_PREFIX, vbTextCompare) = 0 Then
        SelectedSavedName = Mid$(selection, Len(SAVED_PREFIX) + 1)
    End If
End Function

Private Sub WriteSavedProgram(ByVal ws As Worksheet, ByVal row As Long, ByVal nm As String, ByVal source As Variant)
    Dim data(1 To 1, 1 To ED_ROWS + 1) As Variant
    Dim i As Long
    data(1, 1) = nm
    For i = 1 To ED_ROWS
        data(1, i + 1) = source(i, 1)
    Next i
    With ws.Cells(row, STORE_COL).Resize(1, ED_ROWS + 1)
        .NumberFormat = "@"
        .Value2 = data
    End With
End Sub

Private Function LastSavedProgramRow(ByVal ws As Worksheet) As Long
    LastSavedProgramRow = ws.Cells(ws.Rows.Count, STORE_COL).End(xlUp).Row
End Function

Private Function SavedProgramRow(ByVal ws As Worksheet, ByVal nm As String) As Long
    Dim row As Long
    If Len(Trim$(nm)) = 0 Then Exit Function
    For row = STORE_FIRST To LastSavedProgramRow(ws)
        If StrComp(CStr(ws.Cells(row, STORE_COL).Value2), Trim$(nm), vbTextCompare) = 0 Then
            SavedProgramRow = row
            Exit Function
        End If
    Next row
End Function

Private Sub LibraryMessage(ByVal ws As Worksheet, ByVal message As String)
    ws.Range("B11").Value2 = message
End Sub

Private Sub ResetEditorStatus(ByVal ws As Worksheet)
    AsmStatusText = "NOT VERIFIED"
    ws.Range("B2").Value2 = AsmStatusText
    ws.Range("B3").Value2 = "Load checks ASM before sending it to Simulator."
    With ws.Range("B2:F3")
        .Font.Color = CLR_BG
        .Interior.Color = CLR_TEXT
        .Borders(xlEdgeLeft).Color = CLR_BORDER
    End With
End Sub

Public Function Test_Loader() As Long
    Dim fails As Long
    Dim ws As Worksheet
    Dim i As Integer
    Dim absent As Boolean
    Dim firstName As String
    Dim secondName As String
    Dim suffix As Long

    BuildProgramsSheet
    Set ws = ProgSheet()
    fails = fails + LdCheck("three names", _
        ws.Cells(6, 1).Value = "Multiply" And _
        ws.Cells(7, 1).Value = "Keyboard echo" And _
        ws.Cells(8, 1).Value = "Page faults")
    fails = fails + LdCheck("three blurbs", _
        Len(CStr(ws.Cells(6, 2).Value)) > 0 And _
        Len(CStr(ws.Cells(7, 2).Value)) > 0 And _
        Len(CStr(ws.Cells(8, 2).Value)) > 0)

    OpenCatalog 1
    fails = fails + LdCheck("editor got program 1", InStr(CStr(ws.Cells(ED_ROW, 2).Value), "MOV AX, 0") = 1)

    ws.Cells(ED_ROW, 2).Value = "NOPE AX, 1"
    VerifyEditor
    fails = fails + LdCheck("bad line is red", ws.Cells(ED_ROW, 2).Interior.Color = CLR_MISS)
    fails = fails + LdCheck("bad line has a message", Not AsmErrors Is Nothing And AsmErrors.Count > 0)
    fails = fails + LdCheck("message is on the sheet", InStr(CStr(ws.Range("B3").Value), "Line ") = 1)

    OpenCatalog 2
    LoadEditor
    absent = True
    For i = 0 To NUM_VPAGES - 1
        If i <> IO_VPAGE Then
            If PageTable(i).Present Then absent = False
        End If
    Next i
    fails = fails + LdCheck("pages 0-14 are absent", absent)
    fails = fails + LdCheck("VMem holds the first opcode", VMem(0) <> 0 Or VMem(1) <> 0)

    suffix = LastSavedProgramRow(ws) + 1
    Do
        firstName = "Loader test A " & suffix
        secondName = "Loader test B " & suffix
        suffix = suffix + 1
    Loop While SavedProgramRow(ws, firstName) > 0 Or SavedProgramRow(ws, secondName) > 0

    BtnNewSaved
    ws.Cells(ED_ROW, 2).Value2 = "MOV AX, 9"
    ws.Cells(ED_ROW + 2, 2).Value2 = "HLT"
    SaveProgram firstName
    ws.Cells(ED_ROW, 2).Value2 = "MOV AX, 23"
    SaveProgram secondName
    fails = fails + LdCheck("saved programs get distinct records", _
        SavedProgramRow(ws, firstName) <> SavedProgramRow(ws, secondName))
    ws.Range("B9").Value2 = SAVED_PREFIX & firstName
    BtnOpenProgram
    fails = fails + LdCheck("first program reopens with its blank row", _
        ws.Cells(ED_ROW, 2).Value2 = "MOV AX, 9" And IsEmpty(ws.Cells(ED_ROW + 1, 2).Value2) _
        And ws.Cells(ED_ROW + 2, 2).Value2 = "HLT")
    ws.Range("B9").Value2 = SAVED_PREFIX & secondName
    BtnOpenProgram
    fails = fails + LdCheck("second program reopens independently", ws.Cells(ED_ROW, 2).Value2 = "MOV AX, 23")

    Debug.Print IIf(fails = 0, "Test_Loader: ALL OK", "Test_Loader: " & fails & " FAIL(S)")
    Test_Loader = fails
End Function

' Exercise the real Programs and Simulator entry points in a disposable copy.
Public Function Test_SourceTrace() As Long
    Dim ws As Worksheet
    Dim banner As Shape
    Dim fails As Long
    Dim previousDelay As Long
    Dim previousEvents As Boolean
    Dim stepSource As String
    Dim jumpClock As Long

    previousDelay = AnimDelay
    previousEvents = Application.EnableEvents
    On Error GoTo Failed
    AnimDelay = 0
    Application.EnableEvents = False
    Set ws = ProgSheet()
    Set banner = ThisWorkbook.Worksheets(SH_SIM).Shapes("lbl_Clock")
    UseAsmEditor ws
    ClearEditor ws
    ws.Cells(ED_ROW, 2).Value = "; Loop trace"
    ws.Cells(ED_ROW + 1, 2).Value = "MOV AX, 2"
    ws.Cells(ED_ROW + 3, 2).Value = "loop:"
    ws.Cells(ED_ROW + 4, 2).Value = "; Jump target"
    ws.Cells(ED_ROW + 5, 2).Value = "DEC AX"
    ws.Cells(ED_ROW + 6, 2).Value = "JNZ loop"
    ws.Cells(ED_ROW + 7, 2).Value = "HLT"
    BtnLoad

    fails = fails + LdCheck("map skips blank, comment, and label-only rows", _
        LoadedSourceText(0) = "[Line 2] MOV AX, 2" And LoadedSourceText(2) = "[Line 6] DEC AX" _
        And Len(LoadedSourceText(1)) = 0)
    Do Until InstructionIndex = 3 And MicroStep = 7
        If CPU.Halted Or Clock >= 40 Then Err.Raise 5, , "JNZ was not reached"
        BtnStep
    Loop
    fails = fails + LdCheck("banner identifies the jump source", _
        InStr(1, banner.TextFrame2.TextRange.Text, "[Line 7] JNZ loop") = 1)
    BtnStep
    fails = fails + LdCheck("JNZ branches back to byte address 2", CPU.PC = 2 And GetReg(R_AX) = 1)
    BtnStep
    fails = fails + LdCheck("banner returns to the target source when fetch starts", _
        InStr(1, banner.TextFrame2.TextRange.Text, "[Line 6] DEC AX    |    FETCH") = 1)

    jumpClock = Clock
    ws.Cells(ED_ROW + 5, 2).Value = "NOPE AX"
    BtnLoad
    fails = fails + LdCheck("invalid load keeps the active trace and running program", _
        AsmErrors.Count > 0 And CurrentSourceText() = "[Line 6] DEC AX" And Clock = jumpClock)
    ClearEditor ws
    BtnLoad
    fails = fails + LdCheck("empty load keeps the active trace", _
        CurrentSourceText() = "[Line 6] DEC AX" And Clock = jumpClock)

    BtnReset
    SetPC 6
    BtnStep
    stepSource = CurrentSourceText()
    BtnRun
    fails = fails + LdCheck("Step and Run show the same source for PC 6", _
        stepSource = "[Line 8] HLT" And CurrentSourceText() = stepSource _
        And CPU.Halted And InStr(1, banner.TextFrame2.TextRange.Text, stepSource) = 1)

    ws.Cells(ED_ROW + 2, 2).Value = "done: HLT"
    BtnLoad
    BtnStep
    fails = fails + LdCheck("a valid reload replaces the map and removes the old addresses", _
        CurrentSourceText() = "[Line 3] HLT" And Len(LoadedSourceText(6)) = 0)
    GoTo Done
Failed:
    fails = fails + LdCheck("source trace runs without an error (" & Err.Description & ")", False)
Done:
    Application.EnableEvents = previousEvents
    AnimDelay = previousDelay
    Debug.Print IIf(fails = 0, "Test_SourceTrace: ALL OK", "Test_SourceTrace: " & fails & " FAIL(S)")
    Test_SourceTrace = fails
End Function

' Read a catalog .asm next to the workbook (excel\..\programs) and assemble it.
Public Function Test_Programs() As Long
    Dim fails As Long
    fails = fails + ProgFile("program1_multiply.asm", 18)
    fails = fails + ProgFile("program2_keyboard_echo.asm", 16)
    Debug.Print IIf(fails = 0, "Test_Programs: ALL OK", "Test_Programs: " & fails & " FAIL(S)")
    Test_Programs = fails
End Function

Private Function ProgFile(ByVal fileName As String, ByVal expectBytes As Long) As Long
    Dim path As String
    Dim f As Integer
    Dim ln As String
    Dim src() As String
    Dim n As Long
    Dim code As Variant
    Dim nBytes As Long
    path = ThisWorkbook.Path & "\..\programs\" & fileName
    If Dir$(path) = "" Then
        Debug.Print "  FAIL  missing " & fileName
        ProgFile = 1
        Exit Function
    End If
    f = FreeFile
    Open path For Input As #f
    Do While Not EOF(f)
        Line Input #f, ln
        ReDim Preserve src(0 To n)
        src(n) = ln
        n = n + 1
    Loop
    Close #f
    code = Assemble(src)
    If AsmErrors Is Nothing Or AsmErrors.Count > 0 Then
        Debug.Print "  FAIL  " & fileName & " did not assemble"
        ProgFile = 1
        Exit Function
    End If
    nBytes = UBound(code) - LBound(code) + 1
    If nBytes <> expectBytes Then
        Debug.Print "  FAIL  " & fileName & " expected " & expectBytes & " bytes, got " & nBytes
        ProgFile = 1
        Exit Function
    End If
    Debug.Print "  OK    " & fileName & " " & nBytes & " bytes"
    ProgFile = 0
End Function

Private Sub DemandPaging()
    Dim i As Integer
    For i = 0 To NUM_VPAGES - 1
        If i <> IO_VPAGE Then PageTable(i).Present = False
    Next i
End Sub

Private Sub MarkCatalog(ByVal ws As Worksheet, ByVal index As Integer)
    Dim i As Integer
    For i = 1 To 3
        ws.Cells(CAT_ROW + i - 1, 1).Interior.Color = CLR_TEXT
        ws.Cells(CAT_ROW + i - 1, 2).Interior.Color = CLR_TEXT
    Next i
    If index < 1 Or index > 3 Then Exit Sub
    ws.Cells(CAT_ROW + index - 1, 1).Interior.Color = CLR_HIGHZ
    ws.Cells(CAT_ROW + index - 1, 2).Interior.Color = CLR_HIGHZ
End Sub

Private Sub ClearEditor(ByVal ws As Worksheet)
    ws.Range(ws.Cells(ED_ROW, 2), ws.Cells(ED_ROW + ED_ROWS - 1, 2)).ClearContents
    ClearMarks ws
End Sub

Private Sub PaintEditorChrome(ByVal ws As Worksheet)
    Dim i As Long
    Dim rng As Range
    Set rng = ws.Range(ws.Cells(ED_ROW, 1), ws.Cells(ED_ROW + ED_ROWS - 1, 2))
    rng.Interior.Color = CLR_TEXT
    rng.Font.Name = "Consolas"
    rng.Font.Size = 12
    rng.Font.Color = CLR_BG
    rng.Font.Bold = False
    rng.Columns(2).NumberFormat = "@"
    For i = 1 To ED_ROWS
        ws.Rows(ED_ROW + i - 1).RowHeight = 20
        ws.Cells(ED_ROW + i - 1, 1).Value = Right$("0" & CStr(i), 2)
        ws.Cells(ED_ROW + i - 1, 1).HorizontalAlignment = xlRight
    Next i
End Sub

Private Sub ClearMarks(ByVal ws As Worksheet)
    PaintEditorChrome ws
End Sub

Private Function EditorLines(ByVal ws As Worksheet) As Variant
    Dim buf() As String
    Dim n As Long
    Dim i As Long
    Dim last As Long
    last = ED_ROW
    For i = ED_ROW To ED_ROW + ED_ROWS - 1
        If Len(Trim$(CStr(ws.Cells(i, 2).Value))) > 0 Then last = i
    Next i
    n = last - ED_ROW
    ReDim buf(0 To n)
    For i = 0 To n
        buf(i) = CStr(ws.Cells(ED_ROW + i, 2).Value)
    Next i
    EditorLines = buf
End Function

Private Function LineNoOf(ByVal msg As String) As Long
    Dim rest As String
    Dim p As Long
    If Left$(msg, 5) <> "Line " Then Exit Function
    rest = Mid$(msg, 6)
    p = InStr(rest, ":")
    If p < 2 Then Exit Function
    On Error Resume Next
    LineNoOf = CLng(Left$(rest, p - 1))
    On Error GoTo 0
End Function

Private Function ProgSheet() As Worksheet
    On Error Resume Next
    Set ProgSheet = ThisWorkbook.Worksheets(SH_PROG)
    On Error GoTo 0
    If ProgSheet Is Nothing Then
        Set ProgSheet = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ProgSheet.Name = SH_PROG
    End If
End Function

Private Sub AddLoaderButton(ByVal ws As Worksheet, ByVal nm As String, _
        ByVal l As Single, ByVal t As Single, ByVal txt As String, ByVal macro As String, _
        ByVal fill As Long, Optional ByVal width As Single = 72)
    Dim s As Shape
    On Error Resume Next
    ws.Shapes(nm).Delete
    On Error GoTo 0
    Set s = UI_AddBox(ws, nm, l, t, width, 22, txt, fill)
    s.Line.Visible = msoTrue
    s.Line.ForeColor.RGB = CLR_BORDER
    s.Line.Weight = 0.75
    s.TextFrame2.TextRange.Font.Name = "Segoe UI"
    s.TextFrame2.TextRange.Font.Size = 9
    s.TextFrame2.TextRange.Font.Bold = msoTrue
    s.OnAction = "'" & ThisWorkbook.Name & "'!" & macro
End Sub

Private Function CatalogName(ByVal index As Integer) As String
    Select Case index
        Case 1: CatalogName = "Multiply"
        Case 2: CatalogName = "Keyboard echo"
        Case 3: CatalogName = "Page faults"
    End Select
End Function

Private Function CatalogBlurb(ByVal index As Integer) As String
    Select Case index
        Case 1: CatalogBlurb = "7 x 5 in AX by repeated addition. Result stored at 0x080."
        Case 2: CatalogBlurb = "Read 8 keys and show each one on the LCD."
        Case 3: CatalogBlurb = "FIFO demo: follow 2Bh through RAM, swap and back into DX."
    End Select
End Function

Private Function CatalogLines(ByVal index As Integer) As Variant
    Select Case index
        Case 1
            CatalogLines = Array( _
                "MOV AX, 0          ; accumulator starts at 0", _
                "MOV BX, 7          ; multiplicand", _
                "MOV CX, 5          ; add BX this many times", _
                "mult: ADD AX, BX   ; AX = AX + 7", _
                "DEC CX             ; one pass done", _
                "JNZ mult           ; repeat while CX is not 0", _
                "MOV DX, AX         ; DX holds 35", _
                "STORE [0x080], DX  ; keep the result at 0x080", _
                "HLT                ; stop")
        Case 2
            CatalogLines = Array( _
                "MOV CX, 8          ; eight LCD positions", _
                "read: IN AX, [KBD] ; take the next key", _
                "CMP AX, 0          ; is the queue empty?", _
                "JZ read            ; yes: wait for a key", _
                "OUT [LCD], AX      ; show the character", _
                "DEC CX             ; one position filled", _
                "JNZ read           ; repeat until CX is 0", _
                "HLT                ; stop")
        Case 3
            CatalogLines = Array( _
                "MOV   AX, 0x2B      ; prepare the value to track", _
                "STORE [0x0A5], AX   ; P5 offset 05h: RAM = 2Bh, Dirty = 1, swap still 00h", _
                "LOAD  BX, [0x020]   ; P1", _
                "LOAD  BX, [0x040]   ; P2", _
                "LOAD  BX, [0x060]   ; P3", _
                "LOAD  BX, [0x080]   ; P4", _
                "LOAD  BX, [0x0C0]   ; P6", _
                "LOAD  BX, [0x0E0]   ; P7: memory pressure can evict the code page", _
                "LOAD  BX, [0x100]   ; P8: ensure P5 is evicted and swap contains 2Bh", _
                "LOAD  DX, [0x0A5]   ; fault on P5: reload 2Bh at offset 05h and copy it to DX", _
                "HLT                 ; DX = 2Bh")
    End Select
End Function

Private Function LdCheck(ByVal what As String, ByVal passed As Boolean) As Long
    Debug.Print IIf(passed, "  OK    ", "  FAIL  ") & what
    LdCheck = IIf(passed, 0, 1)
End Function
