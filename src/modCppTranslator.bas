Attribute VB_Name = "modCppTranslator"
Option Explicit

Private Const CPP_NAME As String = "[A-Za-z_][A-Za-z0-9_]*"
Private Const CPP_LITERAL As String = "0[xX][0-9A-Fa-f]+|0|[1-9][0-9]*"

' The preview map is indexed by ASM row, so a single source statement may own several instructions.
Public Function TranslateCpp(ByVal source As String, ByVal capacity As Long, ByRef output As Variant, _
        ByRef preview As Variant, ByRef issue As String, ByRef badLine As Long) As Boolean
    Dim lines As Variant, code() As Variant, sourceMap() As Variant
    Dim lineNo As Long, count As Long, commentAt As Long
    Dim firstStatement As String

    lines = Split(Replace(Replace(source, vbCrLf, vbLf), vbCr, vbLf) & vbLf, vbLf)
    For lineNo = 0 To UBound(lines) - 1
        lines(lineNo) = Replace(lines(lineNo), vbTab, " ")
        commentAt = InStr(lines(lineNo), "//")
        If commentAt > 0 Then lines(lineNo) = Left$(lines(lineNo), commentAt - 1)
        lines(lineNo) = Trim$(lines(lineNo))
        If Len(firstStatement) = 0 Then firstStatement = lines(lineNo)
    Next lineNo
    If Len(firstStatement) = 0 Then
        issue = "Paste a uint8_t fragment or an int main() example."
        Exit Function
    End If

    ReDim code(1 To capacity, 1 To 1)
    ReDim sourceMap(1 To capacity, 1 To 2)
    If Left$(firstStatement, 4) = "int " Then
        If Not TranslateIntMain(lines, code, sourceMap, count, issue, badLine) Then GoTo InvalidSource
    Else
        If Not TranslateByteFragment(lines, code, sourceMap, count, issue, badLine) Then GoTo InvalidSource
    End If
    code(count + 1, 1) = "HLT"
    output = code
    preview = sourceMap
    issue = vbNullString
    badLine = 0
    TranslateCpp = True
    Exit Function
InvalidSource:
    issue = "C++ line " & badLine & ": " & issue
End Function

Private Function TranslateByteFragment(ByVal lines As Variant, ByRef code() As Variant, _
        ByRef sourceMap() As Variant, ByRef count As Long, ByRef issue As String, ByRef badLine As Long) As Boolean
    Dim declaration As Object, amendment As Object, matches As Object
    Dim lineNo As Long
    Dim statement As String, variable As String, literal As String, mnemonic As String
    Dim value As Integer

    Set declaration = CppPattern("^uint8_t +(" & CPP_NAME & ") *= *(" & CPP_LITERAL & ") *;$")
    Set amendment = CppPattern("^(" & CPP_NAME & ") *([+-])= *(" & CPP_LITERAL & ") *;$")
    For lineNo = 1 To UBound(lines)
        statement = lines(lineNo - 1)
        If Len(statement) > 0 Then
            If count >= UBound(code, 1) - 1 Then
                issue = "The translated program no longer fits in the ASM editor."
                GoTo InvalidSource
            End If
            If count = 0 Then
                Set matches = declaration.Execute(statement)
                If matches.Count = 0 Then
                    issue = "Start with uint8_t name = literal;"
                    GoTo InvalidSource
                End If
                variable = matches(0).SubMatches(0)
                literal = matches(0).SubMatches(1)
                mnemonic = "MOV"
            Else
                Set matches = amendment.Execute(statement)
                If matches.Count = 0 Then
                    issue = "Use " & variable & " += literal; or " & variable & " -= literal;"
                    GoTo InvalidSource
                End If
                If matches(0).SubMatches(0) <> variable Then
                    issue = "Use the same accumulator: " & variable & "."
                    GoTo InvalidSource
                End If
                mnemonic = IIf(matches(0).SubMatches(1) = "+", "ADD", "SUB")
                literal = matches(0).SubMatches(2)
            End If
            If Not ReadByteLiteral(literal, value) Then
                issue = "Use a literal from 0 to 255."
                GoTo InvalidSource
            End If
            EmitCppInstruction code, sourceMap, count, mnemonic & " AX, " & value, lineNo, statement
        End If
    Next lineNo
    TranslateByteFragment = True
    Exit Function
InvalidSource:
    badLine = lineNo
End Function

' The int demo keeps each local in one register only while its value fits exactly.
Private Function TranslateIntMain(ByVal lines As Variant, ByRef code() As Variant, _
        ByRef sourceMap() As Variant, ByRef count As Long, ByRef issue As String, ByRef badLine As Long) As Boolean
    Dim tokens As Collection, variables As Object
    Dim signature As Object, declaration As Object, literal As Object, arithmetic As Object, returnZero As Object, matches As Object
    Dim token As Variant
    Dim statement As String, variable As String, expression As String, destination As String, operand As String
    Dim value As Integer, i As Long

    Set tokens = IntMainTokens(lines)
    Set signature = CppPattern("^int +main *[(] *[)]$")
    token = tokens(1)
    badLine = token(1)
    issue = "Start with int main() followed by { and } enclosing the declarations."
    If Not signature.Test(token(0)) Or tokens.Count < 3 Then Exit Function
    token = tokens(2)
    badLine = token(1)
    If token(0) <> "{" Then Exit Function
    token = tokens(tokens.Count)
    badLine = token(1)
    If token(0) <> "}" Then
        issue = "End int main() with }."
        Exit Function
    End If

    Set variables = CreateObject("Scripting.Dictionary")
    Set declaration = CppPattern("^int +(" & CPP_NAME & ") *= *([^;]+);$")
    Set literal = CppPattern("^(" & CPP_LITERAL & ")$")
    operand = "(" & CPP_NAME & "|" & CPP_LITERAL & ")"
    Set arithmetic = CppPattern("^" & operand & "(?: *([+*-]) *" & operand & ")?$")
    Set returnZero = CppPattern("^return +0 *;$")
    For i = 3 To tokens.Count - 1
        token = tokens(i)
        statement = token(0)
        badLine = token(1)
        If i = tokens.Count - 1 And returnZero.Test(statement) Then Exit For

        Set matches = declaration.Execute(statement)
        issue = "Use int name = value; with a literal, a variable, or two operands joined by +, - or *."
        If matches.Count = 0 Then Exit Function
        variable = matches(0).SubMatches(0)
        expression = Trim$(matches(0).SubMatches(1))
        If variables.Exists(variable) Then
            issue = "The variable " & variable & " is already declared."
            Exit Function
        End If
        If variables.Count >= NUM_REGS Then
            issue = "This example can keep up to " & NUM_REGS & " variables in the CPU registers."
            Exit Function
        End If
        destination = RegName(CInt(variables.Count))

        Set matches = arithmetic.Execute(expression)
        If matches.Count = 0 Then Exit Function
        If Not EmitIntExpression(matches(0), literal, variables, destination, code, sourceMap, count, _
                badLine, statement, value, issue) Then Exit Function
        variables.Add variable, Array(destination, value)
    Next i
    If variables.Count = 0 Then
        issue = "Declare at least one int inside main()."
        Exit Function
    End If
    TranslateIntMain = True
End Function

Private Function EmitIntExpression(ByVal expression As Object, ByVal literal As Object, ByVal variables As Object, _
        ByVal destination As String, ByRef code() As Variant, ByRef sourceMap() As Variant, ByRef count As Long, _
        ByVal lineNo As Long, ByVal statement As String, ByRef value As Integer, ByRef issue As String) As Boolean
    Dim leftValue As Integer, rightValue As Integer, result As Long, repeats As Long, i As Long
    Dim initialOperand As String, arithmeticOperand As String, operation As String, mnemonic As String

    If Not ResolveIntOperand(expression.SubMatches(0), literal, variables, initialOperand, leftValue, issue) Then Exit Function
    operation = expression.SubMatches(1)
    If Len(operation) > 0 Then
        If Not ResolveIntOperand(expression.SubMatches(2), literal, variables, arithmeticOperand, rightValue, issue) Then Exit Function
    End If

    Select Case operation
        Case "+"
            result = leftValue + rightValue
            mnemonic = "ADD"
            repeats = 1
        Case "-"
            result = leftValue - rightValue
            mnemonic = "SUB"
            repeats = 1
        Case "*"
            result = CLng(leftValue) * rightValue
            mnemonic = "ADD"
            ' Each declaration has a known byte value. Use the smaller factor to bound the instruction count.
            If result = 0 Then
                initialOperand = "0"
            ElseIf leftValue <= rightValue Then
                initialOperand = arithmeticOperand
                repeats = leftValue - 1
            Else
                repeats = rightValue - 1
            End If
            arithmeticOperand = initialOperand
        Case Else
            result = leftValue
    End Select

    If result < 0 Then
        issue = "The int result is below 0. This demo accepts values from 0 to 255."
        Exit Function
    End If
    If result > BYTE_MAX Then
        issue = "The int result exceeds 255 and needs more than one byte."
        Exit Function
    End If
    If count + 1 + repeats >= UBound(code, 1) Then
        issue = "The translated program no longer fits in the ASM editor."
        Exit Function
    End If
    EmitCppInstruction code, sourceMap, count, "MOV " & destination & ", " & initialOperand, lineNo, statement
    For i = 1 To repeats
        EmitCppInstruction code, sourceMap, count, mnemonic & " " & destination & ", " & arithmeticOperand, lineNo, statement
    Next i
    value = CInt(result)
    EmitIntExpression = True
End Function

Private Function ResolveIntOperand(ByVal operand As String, ByVal literal As Object, ByVal variables As Object, _
        ByRef asm As String, ByRef value As Integer, ByRef issue As String) As Boolean
    Dim variableInfo As Variant
    If literal.Test(operand) Then
        If Not ReadByteLiteral(operand, value) Then
            issue = "The int value must fit in one byte (0 to 255)."
            Exit Function
        End If
        asm = CStr(value)
    ElseIf variables.Exists(operand) Then
        variableInfo = variables(operand)
        asm = variableInfo(0)
        value = variableInfo(1)
    Else
        issue = "Declare " & operand & " before using it."
        Exit Function
    End If
    ResolveIntOperand = True
End Function

Private Function IntMainTokens(ByVal lines As Variant) As Collection
    Dim tokens As New Collection
    Dim tokenizer As Object, part As Object
    Dim lineNo As Long, statement As String
    Set tokenizer = CppPattern("[^{};]+;?|[{};]")
    tokenizer.Global = True
    For lineNo = 1 To UBound(lines)
        For Each part In tokenizer.Execute(lines(lineNo - 1))
            statement = Trim$(part.Value)
            If Len(statement) > 0 Then tokens.Add Array(statement, lineNo)
        Next part
    Next lineNo
    Set IntMainTokens = tokens
End Function

Private Function CppPattern(ByVal syntax As String) As Object
    Set CppPattern = CreateObject("VBScript.RegExp")
    CppPattern.Pattern = syntax
End Function

Private Sub EmitCppInstruction(ByRef code() As Variant, ByRef sourceMap() As Variant, _
        ByRef count As Long, ByVal asm As String, ByVal lineNo As Long, ByVal statement As String)
    count = count + 1
    code(count, 1) = asm
    sourceMap(count, 1) = lineNo
    sourceMap(count, 2) = statement
End Sub

Private Function ReadByteLiteral(ByVal literal As String, ByRef value As Integer) As Boolean
    Dim radix As Integer, first As Long, i As Long, digit As Integer
    value = 0
    radix = 10
    first = 1
    If LCase$(Left$(literal, 2)) = "0x" Then
        radix = 16
        first = 3
    End If
    For i = first To Len(literal)
        digit = InStr(1, "0123456789ABCDEF", UCase$(Mid$(literal, i, 1)), vbBinaryCompare) - 1
        value = value * radix + digit
        If value > BYTE_MAX Then Exit Function
    Next i
    ReadByteLiteral = True
End Function
