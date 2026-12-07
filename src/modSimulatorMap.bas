Attribute VB_Name = "modSimulatorMap"
Option Explicit

Private Const HEADER_ROWS As Long = 7
Private Const BODY_SHIFT As Single = 86
Private Const MAP_WIDTH As Single = 1296
Private Const ROUTE_PREFIX As String = "anim_map_"
Private Const DATA_RAIL_Y As Single = 282
Private Const DATA_BRIDGE_X As Single = 672
Private Const MDR_DATA_TAP_X As Single = 321

Private lastRoute As String
Private lastCacheResults As String

Public Sub BuildSimulatorMap(ByVal ws As Worksheet)
    Dim item As Shape, names As Variant, captions As Variant, i As Long
    Dim keys As Variant

    ' The machine panels use point coordinates; the byte grids use worksheet cells.
    For Each item In ws.Shapes
        item.Placement = xlFreeFloating
        If item.Name <> "img_Logo" Then item.Top = item.Top + BODY_SHIFT
    Next item
    ws.Rows("1:53").RowHeight = 16
    ws.Rows("1:" & HEADER_ROWS).RowHeight = 17

    Place ws.Shapes("img_Logo"), 20, 5, 31, 31
    Place ws.Shapes("lbl_Title"), 62, 5, 285, 30
    UI_SetText "lbl_Title", "BYTE BAKERS   /   Simulator"
    Place ws.Shapes("lbl_Clock"), 21, 39, MAP_WIDTH, 25
    ws.Shapes("lbl_Clock").TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignLeft
    names = Array("Step", "Run", "Pause", "Reset", "Demo", "Present")
    For i = 0 To UBound(names)
        Place ws.Shapes("btn_" & names(i)), 360 + 83 * i, 7, 76, 27
    Next i
    names = Array("Slow", "Normal", "Fast", "Instant")
    For i = 0 To UBound(names)
        Place ws.Shapes("spd_" & names(i)), 879 + 69 * i, 7, 63, 27
    Next i
    ' F1-F6 and E1-E3 keep their existing identities and phase logic.
    For i = 1 To 6
        Place ws.Shapes("tl_F" & i), 21 + (i - 1) * 37, 67, 32, 20
    Next i
    For i = 1 To 3
        Place ws.Shapes("tl_E" & i), 252 + (i - 1) * 37, 67, 32, 20
    Next i
    Place ws.Shapes("phs_Now"), 374, 67, 90, 20
    Card ws, "map_step", 479, 66, 839, 22, "Press STEP to follow the first transfer.", CLR_SURFACE
    names = Array("CPU", "Cache", "RAM", "VMem", "IO", "Programs", "Log", "ISA")
    captions = Array("Processor", "Cache lines", "Physical RAM", "Virtual memory", "Input / Output", "Programs", "Log", "ISA")
    For i = 0 To UBound(names)
        LinkCard ws, "map_nav_" & names(i), 21 + 106 * i, 91, 98, 19, CStr(captions(i)), "NavigateSimulatorMap"
    Next i
    Card ws, "map_focus", 878, 91, 258, 19, "Select a component to inspect it.", CLR_SURFACE
    Card ws, "map_format_label", 1142, 91, 41, 19, "Bytes", CLR_BG
    names = Array("HEX", "DEC", "BIN")
    For i = 0 To UBound(names)
        LinkCard ws, "map_format_" & names(i), 1187 + 44 * i, 91, 42, 19, _
            CStr(names(i)), "SetSimulatorByteFormat"
    Next i
    PaintSimulatorFormatButtons

    UI_SetText "hdr_MEM", "MMU / MEMORY"
    ws.Shapes("hdr_MEM").Width = 132
    UI_SetText "hdr_CTRL", "TRANSFER DETAILS"
    ws.Shapes("hdr_CTRL").Width = 158
    UI_SetText "mini_title", "RAM frames / 8 x 32 B  |  Amber: active frame  /  Gray outline: selected"
    ' Place the hierarchy above the existing frame overview.
    Place ws.Shapes("mini_title"), 699, 307, 587, 18
    For i = 0 To NUM_FRAMES - 1
        ws.Shapes("mini_" & i).Top = 327 + (i \ 4) * 46
        ws.Shapes("mini_" & i).Height = 38
    Next i
    Place ws.Shapes("mini_info"), 698, 421, 221, 26
    names = Array("L1I", "L1D", "L2")
    For i = 0 To UBound(names)
        Set item = Card(ws, "map_cache_result_" & names(i), 925 + 55 * i, 421, 52, 26, _
            CStr(names(i)) & " --", CLR_SURFACE)
        With item.TextFrame2
            .MarginLeft = 2
            .MarginRight = 2
            .TextRange.Font.Size = 9
            .TextRange.ParagraphFormat.Alignment = msoAlignCenter
        End With
    Next i
    LinkCard ws, "map_policy_FIFO", 1095, 421, 94, 26, "FIFO", "SetSimulatorReplacementPolicy"
    LinkCard ws, "map_policy_LRU", 1199, 421, 94, 26, "LRU", "SetSimulatorReplacementPolicy"
    MapNode ws, "MMU", 698, 180, 130, "MMU", "9-bit VA to 8-bit PA"
    MapNode ws, "L1I", 856, 153, 106, "L1I / 8 B", "Instructions"
    MapNode ws, "L1D", 856, 207, 106, "L1D / 8 B", "Data"
    MapNode ws, "L2", 1001, 180, 109, "L2 / 32 B", "Shared cache"
    MapNode ws, "MappedIO", 698, 234, 130, "Mapped I/O", "P15 / F7, uncached"
    MapWire ws, "mapped_io", 763, 222, 763, 234
    MapNode ws, "RAM", 1153, 180, 140, "RAM", "256 bytes"
    MapNode ws, "Swap", 1153, 234, 140, "VMem / swap", "512 bytes"
    MapWire ws, "l1_branch", 828, 201, 840, 201, False
    MapWire ws, "l1_top", 840, 201, 840, 174, False
    MapWire ws, "l1_bottom", 840, 201, 840, 228, False
    MapWire ws, "l1i", 840, 174, 856, 174
    MapWire ws, "l1d", 840, 228, 856, 228
    MapWire ws, "l1i_out", 962, 174, 980, 174, False
    MapWire ws, "l1d_out", 962, 228, 980, 228, False
    MapWire ws, "l2_top", 980, 174, 980, 201, False
    MapWire ws, "l2_bottom", 980, 228, 980, 201, False
    MapWire ws, "l2_in", 980, 201, 1001, 201
    MapWire ws, "cache_ram", 1110, 201, 1153, 201
    MapWire ws, "swap_write", 1268, 222, 1268, 234
    MapWire ws, "swap_ram", 1223, 234, 1223, 222
    MapJunction ws, "l1", 840, 201
    MapJunction ws, "l2", 980, 201
    BuildVirtualAddressPath ws
    BuildExternalMemoryBuses ws

    Card ws, "map_lanes", 698, 518, 600, 46, "", CLR_BG
    Card ws, "map_memory", 698, 573, 600, 46, "", CLR_BG
    Card ws, "map_signals", 698, 628, 600, 38, "", CLR_BG
    LinkCard ws, "map_collision", 698, 681, 174, 23, "Bus collision demo", "ExplainSimulatorCollision"
    keys = Array("idle", "active", "load", "hit", "miss", "fault")
    For i = 0 To UBound(keys)
        ws.Shapes("leg_sw_" & keys(i)).Top = 717
        ws.Shapes("leg_" & keys(i)).Top = 714
    Next i
    Place ws.Shapes("lbl_Speed"), 698, 744, 200, 22
    Place ws.Shapes("scr_Speed"), 906, 747, 382, 14
    UI_SetText "hdr_IO", "INPUT / OUTPUT"
    Card ws, "map_output_label", 468, 509, 178, 18, "OUTPUT  /  LCD", CLR_BG
    MapWire ws, "io_boundary", 454, 525, 454, 802, False

    keys = Array("AX", "BX", "CX", "DX", "PC", "IR", "MAR", "MDR", "PADDR", "TA", "TB", "ALU")
    For i = 0 To UBound(keys)
        ws.Shapes(PFX_REG & keys(i)).OnAction = "InspectSimulatorComponent"
    Next i
    keys = Array("INT_ADDR", "ADDR", "INT_DATA", "DATA")
    For i = 0 To UBound(keys)
        ws.Shapes(PFX_WIRE & keys(i)).OnAction = "InspectSimulatorComponent"
    Next i
    BuildAluMap ws
    BuildRegisterConnections ws
    GroupControlSignals ws
    lastRoute = vbNullString
    lastCacheResults = vbNullString
End Sub

Public Sub PaintSimulatorFormatButtons()
    Dim formatName As Variant, selectedFormat As String
    selectedFormat = SimulatorByteFormat()
    For Each formatName In Array("HEX", "DEC", "BIN")
        UI_SetFill "map_format_" & formatName, IIf(formatName = selectedFormat, CLR_LOAD, CLR_SURFACE)
    Next formatName
End Sub

Private Sub BuildVirtualAddressPath(ByVal ws As Worksheet)
    Dim mar As Shape, y As Single
    Set mar = ws.Shapes(PFX_REG & "MAR")
    y = mar.Top + mar.Height / 2
    Card ws, "map_va_label", 516, 149, 143, 17, "MAR -> MMU / VA [9]", CLR_SURFACE
    MapWire ws, "mar_out", mar.Left + mar.Width, y, 294, y, False
    MapWire ws, "mar_up", 294, y, 294, 170, False
    MapWire ws, "virtual_addr", 294, 170, 656, 170, False
    MapWire ws, "mmu_down", 656, 170, 656, 201, False
    MapWire ws, "mmu_out_cpu", 656, 201, 660, 201, False
    MapWire ws, "mmu_gap", 660, 201, 680, 201, False
    MapWire ws, "mmu_in", 680, 201, 698, 201
End Sub

Private Sub BuildExternalMemoryBuses(ByVal ws As Worksheet)
    Dim target As Variant, x As Single, y As Single, tap As Single, rightmost As Single
    Dim wire As Shape, mdr As Shape, busY As Single, crossY As Single, segmentY As Single
    Card ws, "map_addr_lane", 1001, 151, 292, 20, "", CLR_BG
    Card ws, "map_data_lane", 698, 287, 595, 19, "", CLR_BG

    For Each target In Array("I/O", "L1I", "L1D", "L2", "RAM")
        MemoryDataPort ws, CStr(target), x, y, tap
        If x <> tap Then MapWire ws, "data_port_" & target, x, y, tap, y, False
        If target = "L1I" Then
            ' This tap crosses L2's address inlet without connecting to it.
            crossY = ws.Shapes("map_connection_l2_in").Top
            MapWire ws, "data_tap_upper", tap, y, tap, crossY - 4, False
            y = crossY + 4
        End If
        MapWire ws, "data_tap_" & target, tap, y, tap, DATA_RAIL_Y, False
        If tap > rightmost Then rightmost = tap
    Next target

    MapWire ws, "data_rail", 681, DATA_RAIL_Y, rightmost, DATA_RAIL_Y, False
    MapWire ws, "data_rail_gap", DATA_BRIDGE_X, DATA_RAIL_Y, 681, DATA_RAIL_Y, False
    For Each target In Array("I/O", "L1I", "L1D", "L2", "RAM")
        MemoryDataPort ws, CStr(target), x, y, tap
        MapJunction ws, "data_" & target, tap, DATA_RAIL_Y, CLR_HIGHZ
    Next target

    Set wire = ws.Shapes(PFX_WIRE & "DATA")
    Set mdr = ws.Shapes(PFX_REG & "MDR")
    busY = wire.Top + wire.Height / 2
    y = mdr.Top + mdr.Height - 4
    MapWire ws, "data_bridge", DATA_BRIDGE_X, DATA_RAIL_Y, DATA_BRIDGE_X, busY, False
    MapWire ws, "data_cpu_gap", 660, busY, DATA_BRIDGE_X, busY, False
    MapWire ws, "data_cpu", wire.Left + wire.Width, busY, 660, busY, False
    MapWire ws, "data_mdr", mdr.Left + mdr.Width, y, MDR_DATA_TAP_X, y, False
    segmentY = y
    For Each target In Array("INT_ADDR", "ADDR", "INT_DATA")
        crossY = ws.Shapes(PFX_WIRE & target).Top
        MapWire ws, "data_mdr_before_" & target, MDR_DATA_TAP_X, segmentY, MDR_DATA_TAP_X, crossY - 3, False
        segmentY = crossY + 3
    Next target
    MapWire ws, "data_mdr_tap", MDR_DATA_TAP_X, segmentY, MDR_DATA_TAP_X, busY, False
    MapJunction ws, "data_mdr", MDR_DATA_TAP_X, busY, CLR_HIGHZ
End Sub

Private Sub BuildAluMap(ByVal ws As Worksheet)
    Place ws.Shapes(PFX_REG & "TA"), 368, 207, 48, 26
    Place ws.Shapes(PFX_BUF & "TA"), 418, 211, 14, 17
    Place ws.Shapes(PFX_REG & "TB"), 434, 207, 48, 26
    Place ws.Shapes(PFX_BUF & "TB"), 484, 211, 14, 17
    Place ws.Shapes(PFX_REG & "ALU"), 373, 259, 101, 34
    Place ws.Shapes(PFX_BUF & "ALU"), 478, 267, 18, 18
    With ws.Shapes(PFX_REG & "ALU")
        .AutoShapeType = msoShapeChevron
        .Line.Visible = msoTrue
        .Line.ForeColor.RGB = CLR_BORDER
        .TextFrame2.MarginLeft = 9
        .TextFrame2.MarginRight = 9
    End With
    MapWire ws, "operand_a", 394, 233, 397, 259
    MapWire ws, "operand_b", 457, 233, 449, 259
    MapWire ws, "alu_flags", 425, 293, 421, 313
End Sub

Private Sub BuildRegisterConnections(ByVal ws As Worksheet)
    Dim key As Variant, item As Shape, y As Single, topPort As Single, busY As Single
    For Each key In Array("AX", "BX", "CX", "DX")
        Set item = ws.Shapes(PFX_BUF & key)
        y = item.Top + item.Height / 2
        If topPort = 0 Then topPort = y
        MapWire ws, "reg_" & key, item.Left + item.Width, y, 140, y, False
    Next key
    busY = ws.Shapes(PFX_WIRE & "INT_DATA").Top
    MapWire ws, "register_data", 140, topPort, 140, busY, False
    MapJunction ws, "register_data", 140, busY
End Sub

Private Sub GroupControlSignals(ByVal ws As Worksheet)
    Dim groups As Variant, titles As Variant, bits As Variant, i As Long, j As Long, x As Single
    groups = Array(Array(0, 1, 2, 3, 4, 5, 6, 7), Array(8, 9, 10, 11, 12, 13, 14, 15), _
                   Array(16, 17, 18, 19, 26), Array(20, 21, 22, 23, 24, 25))
    titles = Array("Fetch / address", "Registers", "ALU / FLAGS", "Memory / I/O")
    Place ws.Shapes(PFX_SIG & "CLK"), 207, 430, 32, 12
    For i = 0 To UBound(groups)
        x = 29 + i * 151
        Card ws, "map_signal_group_" & i, x, 443, 141, 11, CStr(titles(i)), CLR_BG
        With ws.Shapes("map_signal_group_" & i).TextFrame2
            .MarginTop = 0
            .MarginBottom = 0
            .TextRange.Font.Size = 9
        End With
        bits = groups(i)
        For j = 0 To UBound(bits)
            Place ws.Shapes(PFX_SIG & SignalName(CInt(bits(j)))), x + (j Mod 4) * 34, 455 + (j \ 4) * 12, 31, 11
        Next j
    Next i
End Sub

Public Sub ExplainSimulatorCollision()
    Dim cw As Long, description As String
    If RunFlag Then Exit Sub
    cw = SIG_EN_AX Or SIG_EN_BX
    description = ValidateControlWord(cw)
    If Len(description) = 0 Then Exit Sub
    UI_ShowCollision PFX_BUF & "AX", PFX_BUF & "BX", PFX_WIRE & "INT_DATA"
    UI_SetFill PFX_WIRE & "INT_DATA", CLR_FAULT
    UI_SetText "map_signals", "INT_DATA contention  /  " & description
    UI_SetText "map_focus", "Demo  /  Two sources enabled on INT_DATA: AX and BX."
    lastRoute = vbNullString
End Sub

Private Sub Place(ByVal item As Shape, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single)
    item.Placement = xlFreeFloating
    item.Left = x
    item.Top = y
    item.Width = w
    item.Height = h
End Sub

Private Function Card(ByVal ws As Worksheet, ByVal name As String, ByVal x As Single, ByVal y As Single, _
        ByVal w As Single, ByVal h As Single, ByVal caption As String, ByVal color As Long) As Shape
    Set Card = UI_AddBox(ws, name, x, y, w, h, caption, color)
    With Card
        .Placement = xlFreeFloating
        .TextFrame2.TextRange.Font.Name = "Consolas"
        .TextFrame2.TextRange.Font.Size = 10
        .TextFrame2.TextRange.Font.Fill.ForeColor.RGB = CLR_TEXT
        .TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignLeft
        .TextFrame2.MarginTop = 2
        .TextFrame2.MarginBottom = 2
        .TextFrame2.MarginLeft = 6
    End With
End Function

Private Sub LinkCard(ByVal ws As Worksheet, ByVal name As String, ByVal x As Single, ByVal y As Single, _
        ByVal w As Single, ByVal h As Single, ByVal caption As String, ByVal macro As String)
    Dim item As Shape
    Set item = Card(ws, name, x, y, w, h, caption, CLR_SURFACE)
    item.OnAction = macro
    item.TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
End Sub

Private Sub MapNode(ByVal ws As Worksheet, ByVal key As String, ByVal x As Single, ByVal y As Single, _
        ByVal w As Single, ByVal caption As String, ByVal detail As String)
    LinkCard ws, "map_node_" & key, x, y, w, 42, caption & vbLf & detail, "InspectSimulatorComponent"
    With ws.Shapes("map_node_" & key).Line
        .Visible = msoTrue
        .ForeColor.RGB = CLR_BORDER
    End With
End Sub

Private Sub MapWire(ByVal ws As Worksheet, ByVal key As String, ByVal x1 As Single, ByVal y1 As Single, _
        ByVal x2 As Single, ByVal y2 As Single, Optional ByVal arrow As Boolean = True)
    Dim item As Shape
    Set item = UI_AddWire(ws, "map_connection_" & key, x1, y1, x2, y2, 1.25)
    item.Placement = xlFreeFloating
    If arrow Then item.Line.EndArrowheadStyle = msoArrowheadTriangle
End Sub

Private Sub MapJunction(ByVal ws As Worksheet, ByVal key As String, ByVal x As Single, ByVal y As Single, _
        Optional ByVal color As Long = CLR_LOAD)
    With ws.Shapes.AddShape(msoShapeOval, x - 2, y - 2, 4, 4)
        .Name = "map_junction_" & key
        .Placement = xlFreeFloating
        .Fill.ForeColor.RGB = color
        .Line.Visible = msoFalse
    End With
End Sub

Public Sub FreezeSimulatorHeader()
    With ActiveWindow
        .FreezePanes = False
        .ScrollRow = 1
        .ScrollColumn = 1
        .SplitColumn = 0
        .SplitRow = HEADER_ROWS
        .FreezePanes = True
        .Panes(.Panes.Count).ScrollRow = HEADER_ROWS + 1
    End With
End Sub

Public Sub NavigateSimulatorMap(Optional ByVal target As String = "")
    Dim row As Long
    If Len(target) = 0 Then
        If TypeName(Application.Caller) <> "String" Then Exit Sub
        target = Replace(CStr(Application.Caller), "map_nav_", "")
    End If
    Select Case target
        Case "Programs": ThisWorkbook.Worksheets(SH_PROG).Activate: Exit Sub
        Case "Log": ThisWorkbook.Worksheets(SH_LOG).Activate: Exit Sub
        Case "ISA": ThisWorkbook.Worksheets(SH_ISA).Activate: Exit Sub
        Case "IO": row = 31
        Case "Cache", "RAM", "VMem": row = SimulatorMemorySectionRow(target)
        Case Else: row = HEADER_ROWS + 1
    End Select
    ActiveWindow.Panes(ActiveWindow.Panes.Count).ScrollRow = row
End Sub

Public Sub InspectSimulatorComponent()
    Dim key As String, detail As String, vaddr As Integer, paddr As Integer, value As Integer, target As String
    If TypeName(Application.Caller) <> "String" Then Exit Sub
    key = CStr(Application.Caller)
    key = Replace(Replace(Replace(key, "map_node_", ""), PFX_REG, ""), PFX_WIRE, "")
    Select Case key
        Case "AX", "BX", "CX", "DX": detail = key & " = " & MapHex(GetReg(InStr(1, "ABCD", Left$(key, 1)) - 1), 2)
        Case "PC": detail = "PC = " & MapHex(CPU.PC, 3) & "  /  Next instruction address"
        Case "IR": detail = "IR = " & MapHex(CPU.IR, 4) & "  /  Instruction word"
        Case "MAR": detail = "MAR = " & MapHex(CPU.MAR, 3) & "  /  Virtual address"
        Case "MDR": detail = "MDR = " & MapHex(CPU.MDR, 2) & "  /  Memory data"
        Case "PADDR": detail = "PADDR = " & MapHex(CPU.PADDR, 2) & "  /  Physical address"
        Case "ALU", "TA", "TB": detail = "ALU operands   TA " & MapHex(CPU.TA, 2) & "   TB " & MapHex(CPU.TB, 2)
        Case "INT_ADDR"
            detail = "INT_ADDR [9]  " & MapHex(Bus.IntAddr, 3) & "  |  PC or IR -> MAR / PC"
        Case "ADDR"
            detail = "ADDR [8]  " & MapHex(Bus.ExtAddr, 2) & "  |  MMU -> cache, RAM or mapped I/O"
        Case "INT_DATA", "DATA"
            value = HIGH_Z
            If Bus.Internal = (key = "INT_DATA") Then value = Bus.Data
            detail = key & " [8]  " & MapHex(value, 2)
            If key = "INT_DATA" Then
                detail = detail & "  |  Registers, IR/MDR and ALU"
            Else
                detail = detail & "  |  CPU <-> cache, RAM or I/O"
            End If
        Case "MMU", "Swap", "MappedIO"
            NavigateSimulatorMap "VMem"
            If ReadSimulatorMemoryAccess(vaddr, paddr, value, target) Then
                detail = "MMU  /  Last access " & MapHex(vaddr, 3) & " -> " & MapHex(paddr, 2) & "  /  " & target
            Else
                detail = "MMU  /  Select a virtual page to inspect its mapping."
            End If
        Case "RAM"
            NavigateSimulatorMap "RAM"
            detail = "RAM  /  8 frames x 32 bytes"
        Case "L1I", "L1D", "L2"
            NavigateSimulatorMap "Cache"
            detail = key & "  /  Live tags, line bytes and hit/miss counters"
    End Select
    UI_SetText "map_focus", detail
End Sub

Public Sub SetSimulatorReplacementPolicy()
    If RunFlag Or TypeName(Application.Caller) <> "String" Then Exit Sub
    Select Case CStr(Application.Caller)
        Case "map_policy_FIFO": SetPolicyFIFO
        Case "map_policy_LRU": SetPolicyLRU
        Case Else: Exit Sub
    End Select
    RefreshMemoryPanel
    RefreshSimulatorMap
End Sub

Public Function HasSimulatorMemoryMap() As Boolean
    Dim memoryNode As Shape
    On Error Resume Next
    Set memoryNode = ThisWorkbook.Worksheets(SH_SIM).Shapes("map_node_MMU")
    HasSimulatorMemoryMap = Not memoryNode Is Nothing
End Function

Public Sub RefreshSimulatorMap()
    Dim ws As Worksheet, brief As String, stepText As String, lanes As String, memoryText As String, fault As String
    Dim vaddr As Integer, paddr As Integer, value As Integer, internalData As Integer, externalData As Integer
    Dim target As String, sourceNode As String, receiver As String, stepId As String
    Dim item As Shape, writing As Boolean, memoryAddressActive As Boolean

    Set ws = ThisWorkbook.Worksheets(SH_SIM)
    On Error Resume Next
    Set item = ws.Shapes("map_step")
    On Error GoTo 0
    If item Is Nothing Then Exit Sub

    UI_SetFill "map_policy_FIFO", IIf(ReplacePolicy = POLICY_FIFO, CLR_LOAD, CLR_SURFACE)
    UI_SetFill "map_policy_LRU", IIf(ReplacePolicy = POLICY_LRU, CLR_LOAD, CLR_SURFACE)
    internalData = HIGH_Z: externalData = HIGH_Z
    If Bus.Internal Then internalData = Bus.Data Else externalData = Bus.Data
    lanes = "INT_ADDR [9] " & MapHex(Bus.IntAddr, 3) & "    ADDR [8] " & MapHex(Bus.ExtAddr, 2) & vbLf & _
        "INT_DATA [8] " & MapHex(internalData, 2) & "    DATA [8] " & MapHex(externalData, 2)
    UI_SetText "map_lanes", lanes
    fault = SimulatorPageFaultText()
    memoryText = "MMU / cache / RAM  |  Waiting for a memory access."
    If ReadSimulatorMemoryAccess(vaddr, paddr, value, target) Then
        memoryText = "MMU  P" & (vaddr \ PAGE_SIZE) & " -> F" & (paddr \ PAGE_SIZE) & _
            "  |  " & MapHex(vaddr, 3) & " -> " & MapHex(paddr, 2) & "  |  " & PhysicalAddressSum(vaddr, paddr) & _
            "  |  " & target & "  " & MapHex(value, 2)
        If Not SimulatorMemoryAccessIsCurrent() Then memoryText = "Last access  |  " & memoryText
    End If
    If Len(fault) > 0 Then memoryText = memoryText & vbLf & fault
    UI_SetText "map_memory", memoryText
    RefreshMemoryNodeColors target, Len(fault) > 0
    PaintMapCacheResults
    writing = (Bus.Ctrl And SIG_MEM_W) <> 0
    memoryAddressActive = SimulatorMemoryAccessIsCurrent() And Bus.ExtAddr <> HIGH_Z And Len(target) > 0
    RefreshExternalMemoryBuses target, memoryAddressActive, writing
    UI_SetText "map_signals", "Control signals  /  " & ActiveSignals(Bus.Ctrl)
    stepText = CurrentTransferText()
    brief = DescribeMapStep(stepText)
    If Len(fault) > 0 Then brief = brief & "  |  Page fault serviced"
    UI_SetText "map_step", brief

    stepId = Clock & ":" & stepText & ":" & lanes & ":" & target & ":" & fault
    If lastRoute = stepId Then Exit Sub
    lastRoute = stepId
    ClearMapRoutes ws
    If InStr(1, CurrentMicroText(), "FAULT", vbTextCompare) = 1 Then
        ShowMapFault stepText
        Exit Sub
    End If


    If Bus.IntAddr <> HIGH_Z Then DrawMapRoute "address_internal", DriverShape(Bus.Ctrl), ReceiverShape(Bus.Ctrl), "INT_ADDR", CLR_LOAD
    If memoryAddressActive Then ShowMapAddressPath ws, target
    If Bus.Data <> HIGH_Z Then
        sourceNode = DriverShape(Bus.Ctrl)
        receiver = ReceiverShape(Bus.Ctrl)
        If memoryAddressActive And (Bus.Ctrl And (SIG_MEM_R Or SIG_MEM_W)) <> 0 Then
            DrawMemoryDataPath ws, target, writing
        Else
            DrawMapRoute "data", sourceNode, receiver, IIf(Bus.Internal, "INT_DATA", "DATA"), CLR_ACTIVE
        End If
        If (Bus.Ctrl And SIG_EN_KBD) <> 0 And Bus.Data <> 0 Then
            DrawMapRoute "keyboard", PFX_KBD & "q" & ((RAM(KBD_HEAD) + IO_BUF_SIZE - 1) Mod IO_BUF_SIZE), _
                sourceNode, vbNullString, CLR_LOAD
        End If
        If (Bus.Ctrl And SIG_LD_LCD) <> 0 Then
            DrawMapRoute "lcd", receiver, "lcd_c" & ((RAM(LCD_CURSOR) + IO_BUF_SIZE - IIf(Bus.Data = 8, 0, 1)) Mod IO_BUF_SIZE), _
                vbNullString, CLR_LOAD
        End If
    End If
    If (Bus.Ctrl And SIG_LD_FLAGS) <> 0 Then DrawMapRoute "flags", PFX_REG & "ALU", "flg_ZF", vbNullString, CLR_LOAD
    If Len(fault) > 0 Then
        DrawMapRoute "page_reload", "map_node_Swap", "map_node_RAM", vbNullString, CLR_LOAD
        If SimulatorDirtyPageVictim() >= 0 Then LightMapWires ws, Array("swap_write")
    End If
End Sub

Private Sub PaintMapCacheResults()
    Dim outcomes As Variant, levels As Variant, i As Long, key As String, name As String
    outcomes = Array(SimulatorCacheResult(SIM_CACHE_L1I), SimulatorCacheResult(SIM_CACHE_L1D), _
        SimulatorCacheResult(SIM_CACHE_L2))
    key = Join(outcomes, "|")
    If key = lastCacheResults Then Exit Sub
    lastCacheResults = key
    levels = Array("L1I", "L1D", "L2")
    For i = 0 To UBound(levels)
        name = "map_cache_result_" & levels(i)
        UI_SetText name, levels(i) & " " & IIf(Len(outcomes(i)) = 0, "--", outcomes(i))
        UI_SetFill name, SimulatorCacheResultColor(CStr(outcomes(i)))
    Next i
End Sub

Private Sub RefreshExternalMemoryBuses(ByVal target As String, ByVal addressActive As Boolean, ByVal writing As Boolean, _
        Optional ByVal showData As Boolean = True)
    Dim addrCaption As String, dataCaption As String, operation As String
    Dim dataActive As Boolean
    addrCaption = "ADDR [8]   MMU -> memory"
    dataCaption = "DATA [8]   LOAD: memory -> MDR  |  STORE: MDR -> memory"
    dataActive = showData And addressActive And Bus.Data <> HIGH_Z And (Bus.Ctrl And (SIG_MEM_R Or SIG_MEM_W)) <> 0
    If Not showData Then
        dataCaption = "DATA [8]   Address stage"
        If Not addressActive Then addrCaption = "ADDR [8]   Waiting for MMU translation"
    End If
    If addressActive Then addrCaption = "ADDR [8]   " & MapHex(Bus.ExtAddr, 2) & "   MMU -> " & target
    If dataActive Then
        If writing Then
            dataCaption = "DATA [8]   " & MapHex(Bus.Data, 2) & "   STORE: MDR -> " & target
        Else
            operation = IIf(SimulatorMemoryAccessKind() = "FETCH", "FETCH", "LOAD")
            dataCaption = "DATA [8]   " & MapHex(Bus.Data, 2) & "   " & operation & ": " & target & " -> MDR"
        End If
    End If
    UI_SetText "map_addr_lane", addrCaption
    UI_SetText "map_data_lane", dataCaption
    UI_SetFill "map_addr_lane", IIf(addressActive, CLR_LOAD, CLR_BG)
    UI_SetFill "map_data_lane", IIf(dataActive, CLR_ACTIVE, CLR_BG)
End Sub

Private Sub DrawMemoryDataPath(ByVal ws As Worksheet, ByVal target As String, ByVal writing As Boolean)
    Dim xs() As Single, ys() As Single, arrowX(0 To 1) As Single, arrowY(0 To 1) As Single
    Dim route As Shape, midX As Single, railStart As Long, span As Single
    MapMemoryDataPoints ws, target, writing, xs, ys
    Set route = UI_ShowArrowAlongPoints(ws, "map_data", xs, ys, CLR_ACTIVE)
    route.Line.DashStyle = msoLineSolid
    railStart = IIf(writing, UBound(xs) - 3, 2)
    midX = (xs(railStart) + xs(railStart + 1)) / 2
    span = IIf(writing, 13, -13)
    arrowX(0) = midX - span: arrowX(1) = midX + span
    arrowY(0) = DATA_RAIL_Y: arrowY(1) = DATA_RAIL_Y
    Set route = UI_ShowArrowAlongPoints(ws, "map_data_direction", arrowX, arrowY, CLR_ACTIVE)
    route.Line.DashStyle = msoLineSolid
End Sub

Private Sub RefreshMemoryNodeColors(ByVal target As String, ByVal pageMoved As Boolean)
    Dim level As Variant, current As Boolean
    current = SimulatorMemoryAccessIsCurrent()
    UI_SetFill "map_node_MMU", IIf(current, CLR_LOAD, CLR_SURFACE)
    UI_SetFill "map_node_RAM", IIf(pageMoved Or (current And target = "RAM"), CLR_LOAD, CLR_SURFACE)
    UI_SetFill "map_node_MappedIO", IIf(current And target = "I/O", CLR_LOAD, CLR_SURFACE)
    UI_SetFill "map_node_Swap", IIf(pageMoved, CLR_LOAD, CLR_SURFACE)
    For Each level In Array("L1I", "L1D", "L2")
        UI_SetFill "map_node_" & level, SimulatorCacheColor(CStr(level))
    Next level
End Sub

Private Sub ShowMapAddressPath(ByVal ws As Worksheet, ByVal target As String)
    LightMapWires ws, VirtualAddressWires()
    LightMapWires ws, PhysicalAddressWires(target, SimulatorMemoryAccessKind() = "FETCH")
End Sub

Private Function VirtualAddressWires() As Variant
    VirtualAddressWires = Array("mar_out", "mar_up", "virtual_addr", "mmu_down", "mmu_out_cpu", "mmu_gap", "mmu_in")
End Function

Private Function PhysicalAddressWires(ByVal target As String, ByVal instruction As Boolean) As Variant
    Dim l1In As String, l1Node As String, l1Out As String, l2Entry As String
    l1In = IIf(instruction, "l1_top", "l1_bottom")
    l1Node = IIf(instruction, "l1i", "l1d")
    l1Out = IIf(instruction, "l1i_out", "l1d_out")
    l2Entry = IIf(instruction, "l2_top", "l2_bottom")
    Select Case target
        Case "I/O": PhysicalAddressWires = Array("mapped_io")
        Case "L1I", "L1D": PhysicalAddressWires = Array("l1_branch", l1In, l1Node)
        Case "L2": PhysicalAddressWires = Array("l1_branch", l1In, l1Node, l1Out, l2Entry, "l2_in")
        Case "RAM": PhysicalAddressWires = Array("l1_branch", l1In, l1Node, l1Out, l2Entry, "l2_in", "cache_ram")
    End Select
End Function

Private Sub LightMapWires(ByVal ws As Worksheet, ByVal keys As Variant)
    Dim key As Variant, wire As Shape, highlight As Shape
    For Each key In keys
        Set wire = ws.Shapes("map_connection_" & key)
        Set highlight = wire.Duplicate
        highlight.Name = ROUTE_PREFIX & "address_" & key
        highlight.Left = wire.Left
        highlight.Top = wire.Top
        highlight.Line.ForeColor.RGB = CLR_LOAD
        highlight.Line.Weight = 2
    Next key
End Sub

Public Sub AnimateSimulatorMemoryAccess()
    Dim ws As Worksheet, vaddr As Integer, paddr As Integer, value As Integer, target As String
    Dim dataX() As Single, dataY() As Single, victim As Integer
    Dim stepClock As Long, arrivalMs As Long, wasRunning As Boolean, writing As Boolean
    Dim physicalWires As Variant, brief As String

    If AnimDelay <= 0 Or Bus.ExtAddr = HIGH_Z Then Exit Sub
    If Not HasSimulatorMemoryMap() Or Not SimulatorMemoryAccessIsCurrent() Then Exit Sub
    If Not ReadSimulatorMemoryAccess(vaddr, paddr, value, target) Then Exit Sub
    Set ws = ThisWorkbook.Worksheets(SH_SIM)
    If Not ActiveSheet Is ws Then Exit Sub
    stepClock = Clock
    wasRunning = RunFlag
    writing = (Bus.Ctrl And SIG_MEM_W) <> 0
    physicalWires = PhysicalAddressWires(target, SimulatorMemoryAccessKind() = "FETCH")
    brief = ws.Shapes("map_step").TextFrame2.TextRange.Text

    On Error GoTo Finish
    ShowMemoryAnimationStage ws, physicalWires, target, writing, False, False
    UI_SetText "map_step", "VA " & MapHex(vaddr, 3) & "  |  P" & (vaddr \ PAGE_SIZE) & _
        "  offset " & MapHex(vaddr Mod PAGE_SIZE, 2) & "  |  MAR -> MMU"
    MoveMapToken ws, "virtual", "VA " & MapHex(vaddr, 3), VirtualAddressWires()
    If MemoryAnimationInterrupted(stepClock, wasRunning) Then GoTo Finish

    If Len(SimulatorPageFaultText()) > 0 Then
        victim = SimulatorDirtyPageVictim()
        If victim >= 0 Then MoveMapToken ws, "writeback", "P" & victim, Array("swap_write")
        If MemoryAnimationInterrupted(stepClock, wasRunning) Then GoTo Finish
        UI_MoveTokenViaBus "map_value_reload", "map_node_Swap", "map_node_RAM", vbNullString, _
            "P" & (vaddr \ PAGE_SIZE), CLR_LOAD, True
        If MemoryAnimationInterrupted(stepClock, wasRunning) Then GoTo Finish
    End If

    ShowMemoryAnimationStage ws, physicalWires, target, writing, True, False
    UI_SetText "map_step", "ADDR [8]  |  " & PhysicalAddressSum(vaddr, paddr) & "  |  MMU -> " & target
    arrivalMs = AnimDelay + 100
    If arrivalMs > 350 Then arrivalMs = 350
    MoveMapToken ws, "physical", "PA " & MapHex(paddr, 2), physicalWires, arrivalMs
    If MemoryAnimationInterrupted(stepClock, wasRunning) Or Bus.Data = HIGH_Z Then GoTo Finish

    ShowMemoryAnimationStage ws, physicalWires, target, writing, True, True
    UI_SetText "map_step", brief
    MapMemoryDataPoints ws, target, writing, dataX, dataY
    UI_MoveTokenAlongPoints ws, "map_value_data", MapHex(value, 2), CLR_ACTIVE, dataX, dataY

Finish:
    On Error Resume Next
    If Clock = stepClock Then
        ShowMemoryAnimationStage ws, physicalWires, target, writing, True, True
        UI_SetText "map_step", brief
    End If
End Sub

Private Sub ShowMemoryAnimationStage(ByVal ws As Worksheet, ByVal keys As Variant, ByVal target As String, _
        ByVal writing As Boolean, ByVal physicalVisible As Boolean, ByVal dataVisible As Boolean)
    Dim key As Variant
    On Error Resume Next
    For Each key In keys
        ws.Shapes(ROUTE_PREFIX & "address_" & key).Visible = IIf(physicalVisible, msoTrue, msoFalse)
    Next key
    ws.Shapes(ROUTE_PREFIX & "data").Visible = IIf(dataVisible, msoTrue, msoFalse)
    ws.Shapes(ROUTE_PREFIX & "data_direction").Visible = IIf(dataVisible, msoTrue, msoFalse)
    UI_SetFill PFX_WIRE & "ADDR", IIf(physicalVisible, CLR_LOAD, CLR_HIGHZ)
    UI_SetFill PFX_WIRE & "DATA", IIf(dataVisible And Bus.Data <> HIGH_Z, CLR_ACTIVE, CLR_HIGHZ)
    UI_SetText "val_EXT_ADDR", "ADDR " & IIf(physicalVisible, MapHex(Bus.ExtAddr, 2), "wait")
    UI_SetText "val_DATA", "DATA " & IIf(dataVisible, MapHex(Bus.Data, 2), "wait")
    RefreshExternalMemoryBuses target, physicalVisible, writing, dataVisible
End Sub

Private Function PhysicalAddressSum(ByVal vaddr As Integer, ByVal paddr As Integer) As String
    PhysicalAddressSum = MapHex((paddr \ PAGE_SIZE) * PAGE_SIZE, 2) & " + " & _
        MapHex(vaddr Mod PAGE_SIZE, 2) & " = " & MapHex(paddr, 2)
End Function

' The passive diagram, active arrow and animation all use the same ports.
Private Sub MemoryDataPort(ByVal ws As Worksheet, ByVal target As String, _
        ByRef x As Single, ByRef y As Single, ByRef tap As Single)
    Dim node As Shape
    Set node = ws.Shapes("map_node_" & IIf(target = "I/O", "MappedIO", target))
    x = node.Left + node.Width / 2
    y = node.Top + node.Height
    tap = x
    Select Case target
        Case "RAM"
            x = node.Left + node.Width
            y = node.Top + node.Height / 2
            tap = x + 12
        Case "L1I"
            x = node.Left + node.Width
            y = node.Top + 11
            tap = 990
    End Select
End Sub

Private Sub MapMemoryDataPoints(ByVal ws As Worksheet, ByVal target As String, ByVal writing As Boolean, _
        ByRef xs() As Single, ByRef ys() As Single)
    Dim mdr As Shape, wire As Shape
    Dim x As Single, y As Single, tap As Single, busY As Single, regY As Single
    Dim px As Variant, py As Variant, i As Long, stepIndex As Long

    MemoryDataPort ws, target, x, y, tap
    Set mdr = ws.Shapes(PFX_REG & "MDR")
    Set wire = ws.Shapes(PFX_WIRE & "DATA")
    busY = wire.Top + wire.Height / 2
    regY = mdr.Top + mdr.Height - 4
    px = Array(x, tap, tap, DATA_BRIDGE_X, DATA_BRIDGE_X, MDR_DATA_TAP_X, MDR_DATA_TAP_X, mdr.Left + mdr.Width)
    py = Array(y, y, DATA_RAIL_Y, DATA_RAIL_Y, busY, busY, regY, regY)
    ReDim xs(0 To UBound(px))
    ReDim ys(0 To UBound(py))
    For i = 0 To UBound(px)
        stepIndex = IIf(writing, UBound(px) - i, i)
        xs(i) = px(stepIndex)
        ys(i) = py(stepIndex)
    Next i
End Sub

Private Function MemoryAnimationInterrupted(ByVal stepClock As Long, ByVal wasRunning As Boolean) As Boolean
    MemoryAnimationInterrupted = Clock <> stepClock Or (wasRunning And Not RunFlag)
End Function

' Follow the same ordered connectors that the current address arrow highlights.
Private Sub MoveMapToken(ByVal ws As Worksheet, ByVal name As String, ByVal caption As String, ByVal keys As Variant, _
        Optional ByVal arrivalMs As Long = 0)
    Dim xs() As Single, ys() As Single, wire As Shape, key As Variant
    Dim point As Long, x1 As Single, y1 As Single, x2 As Single, y2 As Single, reverse As Boolean

    ReDim xs(0 To 2 * (UBound(keys) + 1) - 1)
    ReDim ys(0 To UBound(xs))
    For Each key In keys
        Set wire = ws.Shapes("map_connection_" & key)
        x1 = wire.Left: y1 = wire.Top
        x2 = x1 + wire.Width: y2 = y1 + wire.Height
        reverse = False
        If point > 0 Then
            reverse = Abs(xs(point - 1) - x2) + Abs(ys(point - 1) - y2) < _
                Abs(xs(point - 1) - x1) + Abs(ys(point - 1) - y1)
        End If
        xs(point) = IIf(reverse, x2, x1): ys(point) = IIf(reverse, y2, y1)
        xs(point + 1) = IIf(reverse, x1, x2): ys(point + 1) = IIf(reverse, y1, y2)
        point = point + 2
    Next key
    UI_MoveTokenAlongPoints ws, "map_value_" & name, caption, CLR_LOAD, xs, ys, arrivalMs
End Sub

Private Function DescribeMapStep(ByVal transfer As String) As String
    Dim suffix As String
    If Len(transfer) = 0 Then
        DescribeMapStep = "Press STEP to follow the first transfer."
        Exit Function
    End If
    If InStr(1, CurrentMicroText(), "FAULT", vbTextCompare) = 1 Then
        DescribeMapStep = "FAULT  /  " & transfer
        Exit Function
    End If
    Select Case CompletedMicroStep()
        Case 1: suffix = "Copy the instruction address to MAR."
        Case 2: suffix = "Read the high byte of the instruction."
        Case 3: suffix = "Latch the high byte in IR and advance PC."
        Case 4: suffix = "Copy the address of the second byte to MAR."
        Case 5: suffix = "Read the low byte of the instruction."
        Case 6: suffix = "Latch the low byte, advance PC and decode."
        Case Else
            If (Bus.Ctrl And SIG_EN_IR_A) <> 0 And (Bus.Ctrl And SIG_LD_MAR) <> 0 Then suffix = "Use the address encoded in IR."
            If (Bus.Ctrl And SIG_MEM_R) <> 0 Then suffix = "Read through the MMU and memory hierarchy."
            If (Bus.Ctrl And SIG_EN_MDR) <> 0 And CurrentPhaseText() = "WRITEBACK" Then suffix = "Latch the memory byte in the destination register."
            If (Bus.Ctrl And SIG_LD_TA) <> 0 Then suffix = "Latch the first ALU operand."
            If (Bus.Ctrl And SIG_LD_TB) <> 0 Then suffix = "Latch the second ALU operand."
            If (Bus.Ctrl And SIG_LD_FLAGS) <> 0 Then suffix = "Update FLAGS from the ALU result."
            If (Bus.Ctrl And SIG_MEM_W) <> 0 Then suffix = "Write the byte to physical memory."
            If (Bus.Ctrl And SIG_IO_R) <> 0 Then suffix = "Read the head of the keyboard queue."
            If (Bus.Ctrl And SIG_IO_W) <> 0 Then suffix = "Write the byte to the LCD."
            If (Bus.Ctrl And (SIG_IO_R Or SIG_IO_W)) <> 0 And Bus.Data >= 32 And Bus.Data <= 126 Then
                suffix = suffix & " ASCII '" & Chr$(Bus.Data) & "'."
            End If
    End Select
    DescribeMapStep = transfer
    If Bus.Data <> HIGH_Z Then DescribeMapStep = DescribeMapStep & "  /  " & MapHex(Bus.Data, 2)
    If Bus.IntAddr <> HIGH_Z Then DescribeMapStep = DescribeMapStep & "  /  " & MapHex(Bus.IntAddr, 3)
    If Len(suffix) > 0 Then DescribeMapStep = DescribeMapStep & "  /  " & suffix
End Function

Private Function ActiveSignals(ByVal cw As Long) As String
    Dim bit As Integer
    For bit = 0 To NUM_SIGNALS - 1
        If (cw And CLng(2 ^ bit)) <> 0 Then
            If Len(ActiveSignals) > 0 Then ActiveSignals = ActiveSignals & "  "
            ActiveSignals = ActiveSignals & SignalName(bit)
        End If
    Next bit
    If Len(ActiveSignals) = 0 Then ActiveSignals = "idle"
End Function

Private Sub ShowMapFault(ByVal message As String)
    UI_SetText "map_signals", message
    If InStr(1, message, "INT_ADDR", vbTextCompare) > 0 Then UI_SetFill PFX_WIRE & "INT_ADDR", CLR_FAULT
    If InStr(1, message, "INT_DATA", vbTextCompare) > 0 Then UI_SetFill PFX_WIRE & "INT_DATA", CLR_FAULT
End Sub

Private Sub ClearMapRoutes(ByVal ws As Worksheet)
    Dim i As Long, name As String
    For i = ws.Shapes.Count To 1 Step -1
        name = ws.Shapes(i).Name
        If Left$(name, Len(ROUTE_PREFIX)) = ROUTE_PREFIX Or name = "anim_arrow" Or name = "anim_arrow2" Then ws.Shapes(i).Delete
    Next i
End Sub

Private Sub DrawMapRoute(ByVal name As String, ByVal source As String, ByVal destination As String, _
        ByVal lane As String, ByVal color As Long)
    Dim item As Shape, wire As String
    If Len(source) = 0 Or Len(destination) = 0 Then Exit Sub
    If Len(lane) > 0 Then wire = PFX_WIRE & lane
    Set item = UI_ShowArrow("map_" & name, source, destination, wire, color)
    If Not item Is Nothing Then item.Line.DashStyle = msoLineSolid
End Sub

Private Function MapHex(ByVal value As Long, ByVal digits As Integer) As String
    If value = HIGH_Z Then
        MapHex = "High-Z"
    Else
        MapHex = Right$(String$(digits, "0") & Hex$(value), digits) & "h"
    End If
End Function
