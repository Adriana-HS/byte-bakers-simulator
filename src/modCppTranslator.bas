Attribute VB_Name = "modCppTranslator"
Option Explicit

Private Const CPP_NAME As String = "[A-Za-z_][A-Za-z0-9_]*"
Private Const CPP_LITERAL As String = "0[xX][0-9A-Fa-f]+|0|[1-9][0-9]*"
Private Const CPP_DECIMAL As String = "(?:[0-9]+[.][0-9]*|[.][0-9]+)[fF]?"
Private Const FLOAT_SCALE As Long = 4
Private Const SIGNED_MIN As Long = -128
Private Const SIGNED_MAX As Long = 127
Private Const DIVISION_SPILL As String = "[0x1DF]"

' The preview map is indexed by ASM row, so a single source statement may own several instructions.
Public Function TranslateCpp(ByVal source As String, ByVal capacity As Long, ByRef output As Variant, _
        ByRef preview As Variant, ByRef issue As String, ByRef badLine As Long, _
        Optional ByRef numericHint As String, Optional ByRef gccStatements As Collection) As Boolean
    Dim lines As Variant, code() As Variant, sourceMap() As Variant
    Dim lineNo As Long, count As Long, commentAt As Long
    Dim firstStatement As String

    numericHint = vbNullString
    Set gccStatements = Nothing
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
        Set gccStatements = New Collection
        If Not TranslateMain(lines, code, sourceMap, count, issue, badLine, numericHint, gccStatements) Then GoTo InvalidSource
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

' Each local has a known value for diagnostics and a register for actual execution.
Private Function TranslateMain(ByVal lines As Variant, ByRef code() As Variant, _
        ByRef sourceMap() As Variant, ByRef count As Long, ByRef issue As String, ByRef badLine As Long, _
        ByRef numericHint As String, ByVal gccStatements As Collection) As Boolean
    Dim tokens As Collection, variables As Object
    Dim signature As Object, declaration As Object, arithmetic As Object, returnZero As Object, matches As Object
    Dim token As Variant
    Dim statement As String, variable As String, expression As String, destination As String, operand As String, typeName As String
    Dim item As Variant, instructions As Collection, value As Long, unitsPerWhole As Long, i As Long
    Dim signedHint As String, floatHint As String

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
    Set declaration = CppPattern("^(int|float) +(" & CPP_NAME & ") *= *([^;]+);$")
    operand = "(" & CPP_NAME & "|-?(?:" & CPP_DECIMAL & "|" & CPP_LITERAL & "))"
    Set arithmetic = CppPattern("^" & operand & "(?: *([+*/-]) *" & operand & ")?$")
    Set returnZero = CppPattern("^return +0 *;$")
    For i = 3 To tokens.Count - 1
        token = tokens(i)
        statement = token(0)
        badLine = token(1)
        If i = tokens.Count - 1 And returnZero.Test(statement) Then Exit For

        Set matches = declaration.Execute(statement)
        issue = "Use an int or float declaration with a literal, a variable, or two operands joined by +, -, * or /."
        If matches.Count = 0 Then Exit Function
        typeName = matches(0).SubMatches(0)
        unitsPerWhole = IIf(typeName = "float", FLOAT_SCALE, 1)
        variable = matches(0).SubMatches(1)
        expression = Trim$(matches(0).SubMatches(2))
        If InStr(expression, "--") > 0 Then Exit Function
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
        Set instructions = New Collection
        If Not CompileCppExpression(matches(0), variables, destination, unitsPerWhole, count, instructions, value, issue) Then Exit Function
        If count + instructions.Count >= UBound(code, 1) Then
            issue = "The translated program no longer fits in the ASM editor."
            Exit Function
        End If
        For Each item In instructions
            EmitCppInstruction code, sourceMap, count, CStr(item), badLine, statement
        Next item
        variables.Add variable, Array(destination, value, unitsPerWhole)
        gccStatements.Add Array(typeName, variable, expression, badLine, statement)
        If unitsPerWhole = FLOAT_SCALE Then
            floatHint = variable & " = " & ByteHex(value) & " (" & CStr(value / FLOAT_SCALE) & ")"
        ElseIf value < 0 Then
            signedHint = variable & " = " & ByteHex(value) & " (" & value & ")"
        End If
    Next i
    If variables.Count = 0 Then
        issue = "Declare at least one int or float inside main()."
        Exit Function
    End If
    If Len(signedHint) > 0 Then numericHint = "Signed byte: " & signedHint
    If Len(floatHint) > 0 Then
        If Len(numericHint) > 0 Then numericHint = numericHint & "  |  "
        numericHint = numericHint & "Signed quarters: " & floatHint
    End If
    TranslateMain = True
End Function

Private Function CompileCppExpression(ByVal expression As Object, ByVal variables As Object, _
        ByVal destination As String, ByVal unitsPerWhole As Long, ByVal offset As Long, ByVal instructions As Collection, _
        ByRef value As Long, ByRef issue As String) As Boolean
    Dim leftValue As Long, rightValue As Long, numerator As Long
    Dim leftAsm As String, rightAsm As String, operation As String

    If Not ResolveCppOperand(expression.SubMatches(0), variables, unitsPerWhole, leftAsm, leftValue, issue) Then Exit Function
    operation = expression.SubMatches(1)
    If Len(operation) > 0 Then
        If Not ResolveCppOperand(expression.SubMatches(2), variables, unitsPerWhole, rightAsm, rightValue, issue) Then Exit Function
    End If

    Select Case operation
        Case "+"
            value = leftValue + rightValue
        Case "-"
            value = leftValue - rightValue
        Case "*"
            numerator = leftValue * rightValue
            If numerator Mod unitsPerWhole <> 0 Then
                issue = "The float result must be an exact multiple of 0.25."
                Exit Function
            End If
            value = numerator \ unitsPerWhole
        Case "/"
            If rightValue = 0 Then
                issue = "Division by zero."
                Exit Function
            End If
            numerator = leftValue * unitsPerWhole
            If unitsPerWhole > 1 And numerator Mod rightValue <> 0 Then
                issue = "The float result must be an exact multiple of 0.25."
                Exit Function
            End If
            value = numerator \ rightValue
        Case Else
            value = leftValue
    End Select

    If Not FitsCppByte(value, unitsPerWhole, issue) Then Exit Function
    Select Case operation
        Case "*"
            CompileCppProduct instructions, destination, leftAsm, rightAsm, leftValue, rightValue, unitsPerWhole
        Case "/"
            CompileCppDivision instructions, destination, leftAsm, leftValue, rightValue, unitsPerWhole, offset
        Case Else
            instructions.Add "MOV " & destination & ", " & leftAsm
            If operation = "+" Then instructions.Add "ADD " & destination & ", " & rightAsm
            If operation = "-" Then instructions.Add "SUB " & destination & ", " & rightAsm
    End Select
    CompileCppExpression = True
End Function

Private Sub CompileCppProduct(ByVal instructions As Collection, ByVal destination As String, _
        ByVal leftAsm As String, ByVal rightAsm As String, ByVal leftValue As Long, _
        ByVal rightValue As Long, ByVal unitsPerWhole As Long)
    Dim factor As Long, operand As String, mnemonic As String, i As Long
    If leftValue = 0 Or rightValue = 0 Then
        instructions.Add "MOV " & destination & ", 0"
        Exit Sub
    End If
    ' Exact fixed-point products let us divide two powers of two out of the factors.
    Do While unitsPerWhole > 1
        If leftValue Mod 2 = 0 Then
            leftValue = leftValue \ 2
            leftAsm = CStr(leftValue And BYTE_MAX)
        Else
            rightValue = rightValue \ 2
            rightAsm = CStr(rightValue And BYTE_MAX)
        End If
        unitsPerWhole = unitsPerWhole \ 2
    Loop
    If Abs(leftValue) <= Abs(rightValue) Then
        factor = leftValue
        operand = rightAsm
    Else
        factor = rightValue
        operand = leftAsm
    End If
    If factor > 0 Then
        instructions.Add "MOV " & destination & ", " & operand
        mnemonic = "ADD"
        factor = factor - 1
    Else
        instructions.Add "MOV " & destination & ", 0"
        mnemonic = "SUB"
    End If
    For i = 1 To Abs(factor)
        instructions.Add mnemonic & " " & destination & ", " & operand
    Next i
End Sub

Private Sub CompileCppDivision(ByVal instructions As Collection, ByVal destination As String, _
        ByVal dividendAsm As String, ByVal dividend As Long, ByVal divisor As Long, _
        ByVal unitsPerWhole As Long, ByVal offset As Long)
    Dim remainder As String, labelPrefix As String, entryLabel As String, nextLabel As String, mnemonic As String
    Dim stepSize As Long, magnitude As Long, multiple As Long, weight As Long, negative As Boolean, spill As Boolean
    negative = (dividend < 0) Xor (divisor < 0)
    magnitude = Abs(divisor)
    stepSize = unitsPerWhole
    ' Cancel common powers of two before the loop. Exact quarter results still fit one byte.
    Do While stepSize > 1 And magnitude Mod 2 = 0
        stepSize = stepSize \ 2
        magnitude = magnitude \ 2
    Loop
    If magnitude = 1 And stepSize = 1 And divisor > 0 Then
        instructions.Add "MOV " & destination & ", " & dividendAsm
        Exit Sub
    End If

    remainder = RegName(NUM_REGS - 1)
    spill = (destination = remainder)
    If spill Then
        remainder = RegName(0)
        instructions.Add "STORE " & DIVISION_SPILL & ", " & remainder
    End If
    instructions.Add "MOV " & remainder & ", " & dividendAsm
    instructions.Add "MOV " & destination & ", 0"
    If dividend < 0 Then
        instructions.Add "SUB " & destination & ", " & remainder
        instructions.Add "MOV " & remainder & ", " & destination
        instructions.Add "MOV " & destination & ", 0"
    End If
    ' Test descending powers-of-two multiples of the divisor, as in binary long division.
    multiple = magnitude
    weight = stepSize
    Do While multiple * 2 <= Abs(dividend)
        multiple = multiple * 2
        weight = weight * 2
    Loop
    labelPrefix = "cpp_div_" & offset & "_"
    mnemonic = IIf(negative, "SUB ", "ADD ")
    Do While multiple >= magnitude
        nextLabel = labelPrefix & weight
        instructions.Add entryLabel & "CMP " & remainder & ", " & multiple
        instructions.Add "JC " & nextLabel
        instructions.Add "SUB " & remainder & ", " & multiple
        instructions.Add mnemonic & destination & ", " & weight
        entryLabel = nextLabel & ": "
        multiple = multiple \ 2
        weight = weight \ 2
    Loop
    If spill Then
        instructions.Add entryLabel & "LOAD " & remainder & ", " & DIVISION_SPILL
    Else
        instructions.Add entryLabel & "MOV " & remainder & ", 0"
    End If
End Sub

Private Function ResolveCppOperand(ByVal operand As String, ByVal variables As Object, ByVal unitsPerWhole As Long, _
        ByRef asm As String, ByRef value As Long, ByRef issue As String) As Boolean
    Dim variableInfo As Variant
    If variables.Exists(operand) Then
        variableInfo = variables(operand)
        If variableInfo(2) <> unitsPerWhole Then
            issue = "Use variables of the declared type in this expression."
            Exit Function
        End If
        asm = variableInfo(0)
        value = variableInfo(1)
    ElseIf CppPattern("^" & CPP_NAME & "$").Test(operand) Then
        issue = "Declare " & operand & " before using it."
        Exit Function
    Else
        If Not ReadCppNumber(operand, unitsPerWhole, value, issue) Then Exit Function
        asm = CStr(value And BYTE_MAX)
    End If
    ResolveCppOperand = True
End Function

Private Function ReadCppNumber(ByVal inputText As String, ByVal unitsPerWhole As Long, ByRef value As Long, _
        ByRef issue As String) As Boolean
    Dim magnitude As String, fraction As String, pieces As Variant
    Dim whole As Integer, quarters As Long, negative As Boolean
    negative = (Left$(inputText, 1) = "-")
    magnitude = IIf(negative, Mid$(inputText, 2), inputText)
    If InStr(magnitude, ".") > 0 Then
        If unitsPerWhole = 1 Then
            issue = "Use an integer operand in an int declaration."
            Exit Function
        End If
        If LCase$(Right$(magnitude, 1)) = "f" Then magnitude = Left$(magnitude, Len(magnitude) - 1)
        pieces = Split(magnitude, ".")
        magnitude = pieces(0)
        fraction = pieces(1)
        Do While Right$(fraction, 1) = "0"
            fraction = Left$(fraction, Len(fraction) - 1)
        Loop
        Select Case fraction
            Case "": quarters = 0
            Case "25": quarters = 1
            Case "5": quarters = 2
            Case "75": quarters = 3
            Case Else
                issue = "The float literal must be an exact multiple of 0.25."
                Exit Function
        End Select
    End If
    If Len(magnitude) = 0 Then magnitude = "0"
    If Not ReadByteLiteral(magnitude, whole) Then
        issue = "The literal exceeds 255 and needs more than one byte."
        Exit Function
    End If
    value = CLng(whole) * unitsPerWhole + quarters
    If negative Then value = -value
    ReadCppNumber = FitsCppByte(value, unitsPerWhole, issue)
End Function

Private Function FitsCppByte(ByVal value As Long, ByVal unitsPerWhole As Long, ByRef issue As String) As Boolean
    If unitsPerWhole = FLOAT_SCALE And (value < SIGNED_MIN Or value > SIGNED_MAX) Then
        issue = "The float must fit between -32.00 and 31.75 in quarter units."
        Exit Function
    End If
    If value < SIGNED_MIN Then
        issue = "The int result is below -128 and needs more than one byte."
        Exit Function
    End If
    If value > BYTE_MAX Then
        issue = "The int result exceeds 255 and needs more than one byte."
        Exit Function
    End If
    FitsCppByte = True
End Function

Private Function ByteHex(ByVal value As Long) As String
    ByteHex = Right$("0" & Hex$(value And BYTE_MAX), 2) & "h"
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
