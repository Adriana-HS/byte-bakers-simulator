Attribute VB_Name = "modCppGcc"
Option Explicit

' GCC parses a canonical form of the supported C++ subset. Byte Bakers lowers its
' GIMPLE assignments to our ISA and restores the original editor line mappings.
Public Function CompileCppForLoad(ByVal source As String, ByVal capacity As Long, _
        ByRef output As Variant, ByRef preview As Variant, ByRef issue As String, ByRef badLine As Long, _
        ByRef numericHint As String, ByRef usedGcc As Boolean) As Boolean
    Dim statements As Collection, disk As Object, writer As Object, shell As Object, floatLiteral As Object
    Dim compiler As String, folder As String, programPath As String, dumpPath As String, hostPath As String
    Dim command As String, program As String, dump As String, translated As String, exitCode As Long
    Dim localInfo As Variant, i As Long, expression As String, validSource As Boolean

    On Error GoTo Failed
    output = Empty
    preview = Empty
    validSource = TranslateCpp(source, capacity, output, preview, issue, badLine, numericHint, statements)
    usedGcc = Not statements Is Nothing
    If Not validSource Then GoTo Finished
    If Not usedGcc Then
        ' The existing uint8_t fragment already has its final ASM.
        CompileCppForLoad = True
        GoTo Finished
    End If
    Set disk = CreateObject("Scripting.FileSystemObject")
    compiler = FindGcc(disk)
    If Len(compiler) = 0 Then
        issue = "GCC was not found. Add gcc.exe to PATH and restart Excel."
        GoTo Finished
    End If

    program = "int main() {" & vbCrLf
    Set floatLiteral = CreateObject("VBScript.RegExp")
    floatLiteral.Pattern = "(?:[0-9]+[.][0-9]*|[.][0-9]+)[fF]?"
    floatLiteral.Global = True
    For Each localInfo In statements
        expression = localInfo(2)
        ' These exact quarter values use the float form even when the editor literal omits f.
        If localInfo(0) = "float" Then expression = UseFloatLiterals(expression, floatLiteral)
        program = program & CppDeclaration(localInfo, expression) & vbCrLf
    Next localInfo
    program = program & "return 0;" & vbCrLf & "}" & vbCrLf
    Set writer = disk.CreateFolder(disk.BuildPath(disk.GetSpecialFolder(2).Path, disk.GetTempName()))
    folder = writer.Path
    programPath = disk.BuildPath(folder, "source.cpp")
    dumpPath = disk.BuildPath(folder, "source.gimple")
    hostPath = disk.BuildPath(folder, "host.s")
    If InStr(folder, "%") > 0 Then Err.Raise 5, , "The temporary path contains a percent sign."
    Set writer = disk.CreateTextFile(programPath, False)
    writer.Write program
    writer.Close

    command = QuoteGccArg(compiler) & " -std=c++17 -pedantic-errors -O0 -S " & _
        QuoteGccArg("-fdump-tree-gimple-lineno=" & dumpPath) & " -o " & QuoteGccArg(hostPath) & " " & QuoteGccArg(programPath)
    Set shell = CreateObject("WScript.Shell")
    exitCode = shell.Run(command, 0, True)
    If exitCode <> 0 Then
        issue = "GCC rejected the C++ source (exit " & exitCode & "). Check declarations and C++ names."
        GoTo Finished
    End If
    If Not disk.FileExists(dumpPath) Then
        issue = "GCC did not produce the GIMPLE file needed for Byte Bakers ASM."
        GoTo Finished
    End If
    Set writer = disk.OpenTextFile(dumpPath)
    dump = writer.ReadAll
    writer.Close
    If Not ReadGimple(dump, statements, translated, issue) Then GoTo Finished
    If Not TranslateCpp(translated, capacity, output, preview, issue, badLine, numericHint) Then
        If badLine >= 2 And badLine <= statements.Count + 1 Then
            localInfo = statements(badLine - 1)
            issue = "C++ line " & localInfo(3) & Mid$(issue, InStr(issue, ":"))
        End If
        GoTo Finished
    End If

    For i = 1 To UBound(preview, 1)
        If Not IsEmpty(preview(i, 1)) Then
            localInfo = statements(preview(i, 1) - 1)
            preview(i, 1) = localInfo(3)
            preview(i, 2) = localInfo(4)
        End If
    Next i
    CompileCppForLoad = True
Finished:
    If Not CompileCppForLoad Then
        output = Empty
        preview = Empty
        numericHint = vbNullString
    End If
    On Error Resume Next
    If Not writer Is Nothing Then writer.Close
    If Len(programPath) > 0 Then Kill programPath
    If Len(dumpPath) > 0 Then Kill dumpPath
    If Len(hostPath) > 0 Then Kill hostPath
    If Len(folder) > 0 Then RmDir folder
    On Error GoTo 0
    Exit Function
Failed:
    issue = "GCC could not finish: " & Err.Description
    Resume Finished
End Function

Private Function FindGcc(ByVal disk As Object) As String
    Dim entry As Variant, directory As String, fullPath As String
    For Each entry In Split(Environ$("PATH") & ";" & Environ$("SystemDrive") & "\msys64\ucrt64\bin", ";")
        directory = Replace(Trim$(CStr(entry)), Chr$(34), "")
        If Mid$(directory, 2, 2) = ":\" And InStr(directory, "%") = 0 Then
            fullPath = disk.BuildPath(directory, "gcc.exe")
            If disk.FileExists(fullPath) Then
                FindGcc = fullPath
                Exit Function
            End If
        End If
    Next entry
End Function

Private Function QuoteGccArg(ByVal argument As String) As String
    QuoteGccArg = Chr$(34) & argument & Chr$(34)
End Function

Private Function CppDeclaration(ByVal localInfo As Variant, ByVal expression As String) As String
    CppDeclaration = localInfo(0) & " " & localInfo(1) & " = " & expression & ";"
End Function

Private Function UseFloatLiterals(ByVal expression As String, ByVal pattern As Object) As String
    Dim matches As Object, match As Object, i As Long, endAt As Long
    Set matches = pattern.Execute(expression)
    For i = matches.Count - 1 To 0 Step -1
        Set match = matches(i)
        If LCase$(Right$(match.Value, 1)) <> "f" Then
            endAt = match.FirstIndex + match.Length
            expression = Left$(expression, endAt) & "f" & Mid$(expression, endAt + 1)
        End If
    Next i
    UseFloatLiterals = expression
End Function

Private Function ReadGimple(ByVal dump As String, ByVal statements As Collection, _
        ByRef translated As String, ByRef issue As String) As Boolean
    Dim assignment As Object, numericLiteral As Object, negatedLocal As Object, matches As Object
    Dim line As Variant, localInfo As Variant, expressions() As String
    Dim slot As Long, i As Long, expression As String

    Set assignment = CreateObject("VBScript.RegExp")
    assignment.Pattern = "^ *\[.*:([0-9]+):[0-9]+\] +([A-Za-z_][A-Za-z0-9_]*) = (.+);$"
    Set numericLiteral = CreateObject("VBScript.RegExp")
    numericLiteral.Pattern = "-?[0-9]+[.][0-9]+[eE][+-][0-9]+"
    numericLiteral.Global = True
    Set negatedLocal = CreateObject("VBScript.RegExp")
    negatedLocal.Pattern = "^-[A-Za-z_][A-Za-z0-9_]*$"
    ReDim expressions(1 To statements.Count)
    For Each line In Split(Replace(dump, vbCr, vbNullString), vbLf)
        Set matches = assignment.Execute(Trim$(CStr(line)))
        If matches.Count > 0 Then
            slot = CLng(matches(0).SubMatches(0)) - 1
            If slot >= 1 And slot <= statements.Count Then
                localInfo = statements(slot)
                If matches(0).SubMatches(1) = localInfo(1) Then
                    If Len(expressions(slot)) > 0 Then
                        issue = "C++ line " & localInfo(3) & ": GCC produced more than one assignment for this local."
                        Exit Function
                    End If
                    expression = matches(0).SubMatches(2)
                    expressions(slot) = NormalizeGimpleExpression(expression, numericLiteral, negatedLocal)
                End If
            End If
        End If
    Next line

    translated = "int main() {" & vbLf
    For i = 1 To statements.Count
        localInfo = statements(i)
        If Len(expressions(i)) = 0 Then
            issue = "C++ line " & localInfo(3) & ": GCC did not emit a supported assignment."
            Exit Function
        End If
        translated = translated & CppDeclaration(localInfo, expressions(i)) & vbLf
    Next i
    translated = translated & "}" & vbLf
    ReadGimple = True
End Function

Private Function NormalizeGimpleExpression(ByVal expression As String, ByVal numericLiteral As Object, _
        ByVal negatedLocal As Object) As String
    Dim matches As Object, match As Object, i As Long
    Set matches = numericLiteral.Execute(expression)
    For i = matches.Count - 1 To 0 Step -1
        Set match = matches(i)
        expression = Left$(expression, match.FirstIndex) & Trim$(Str$(Val(match.Value))) & _
            Mid$(expression, match.FirstIndex + match.Length + 1)
    Next i
    If negatedLocal.Test(expression) Then expression = "0 - " & Mid$(expression, 2)
    NormalizeGimpleExpression = expression
End Function
