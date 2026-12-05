Attribute VB_Name = "modSimulatorMemory"
Option Explicit

' Keep the grids below the dashboard shapes and reuse the existing cell widths.
Private Const RAM_TITLE As Long = 54
Private Const RAM_FIRST As Long = 57
Private Const FRAME_STRIDE As Long = 7
Private Const FRAME_COLS As Long = 8
Private Const RAM_INSPECT As Long = RAM_FIRST - 1
Private Const SWAP_TITLE As Long = 86
Private Const SWAP_FIRST As Long = 89
Private Const SWAP_COL As Long = 6
Private Const SWAP_COLS As Long = 16
Private Const LAST_COL As Long = 21
Private Const CACHE_TITLE As Long = 123
Private Const CACHE_HEADER As Long = 125
Private Const CACHE_FIRST As Long = 126
Private Const CACHE_BYTES As Long = 6
Private Const CACHE_LAST As Long = CACHE_FIRST + 1 + L2_LINES
Private Const STATS_FIRST As Long = 15

Private shownRam(0 To RAM_SIZE - 1) As Integer
Private shownSwap(0 To VMEM_SIZE - 1) As Integer
Private shownPage(0 To NUM_VPAGES - 1) As String
Private shownFrame(0 To NUM_FRAMES - 1) As String
Private rendered As Boolean
Private selectedPage As Integer       ' VPN + 1; 0 means no page selected.
Private paintedFrame As Integer       ' PFN + 1; 0 means no frame highlighted.
Private paintedPage As Integer
Private paintedRam As Long            ' Address + 1; 0 means no byte highlighted.
Private paintedSwap As Long
Private shownAccess As String
Private inspectedRam As Long          ' Address + 1; 0 means no byte inspected.
Private shownRamInspector As String
Private accessPending As Boolean
Private accessVirtual As Integer
Private accessPhysical As Integer
Private accessValue As Integer
Private accessKind As String
Private accessTarget As String
Private faultClock As Long
Private faultDescription As String
Private faultDirtyVictim As Integer

Public Sub ResetSimulatorMemoryView()
    selectedPage = 0
    inspectedRam = 0
    accessPending = False
    faultDescription = vbNullString
End Sub

Public Function SimulatorMemorySectionRow(ByVal section As String) As Long
    Select Case section
        Case "RAM": SimulatorMemorySectionRow = RAM_TITLE
        Case "VMem": SimulatorMemorySectionRow = SWAP_TITLE
        Case "Cache": SimulatorMemorySectionRow = CACHE_TITLE
    End Select
End Function

Public Function SimulatorMemoryAccessKind() As String
    If accessPending Then SimulatorMemoryAccessKind = accessKind
End Function

Public Function ReadSimulatorMemoryAccess(ByRef vaddr As Integer, ByRef paddr As Integer, _
        ByRef value As Integer, ByRef target As String) As Boolean
    If Not accessPending Then Exit Function
    vaddr = accessVirtual
    paddr = accessPhysical
    value = accessValue
    target = accessTarget
    ReadSimulatorMemoryAccess = True
End Function

Public Sub RecordSimulatorPageFault(ByVal vpn As Integer, ByVal pfn As Integer, _
        ByVal victim As Integer, ByVal wroteBack As Boolean)
    faultClock = Clock
    faultDirtyVictim = -1
    If wroteBack Then faultDirtyVictim = victim
    faultDescription = "Reload P" & vpn & " -> F" & pfn & "; resume access."
    If victim >= 0 Then
        If wroteBack Then
            faultDescription = "Write back dirty P" & victim & " to swap. " & faultDescription
        Else
            faultDescription = "Evict P" & victim & ". " & faultDescription
        End If
    End If
End Sub

Public Function SimulatorPageFaultText() As String
    If faultClock = Clock Then SimulatorPageFaultText = faultDescription
End Function

Public Function SimulatorDirtyPageVictim() As Integer
    SimulatorDirtyPageVictim = -1
    If Len(SimulatorPageFaultText()) > 0 Then SimulatorDirtyPageVictim = faultDirtyVictim
End Function

Public Sub RecordSimulatorMemoryAccess(ByVal vaddr As Integer, ByVal paddr As Integer, _
        ByVal value As Integer, ByVal operation As String, ByVal target As String)
    accessPending = True
    accessVirtual = vaddr
    accessPhysical = paddr
    accessValue = value
    accessKind = operation
    accessTarget = target
End Sub

Public Sub OpenSimulatorMemory()
    If Not PageTable(IO_VPAGE).Pinned Then ResetMachine
    RefreshSimulatorMemory
End Sub

Public Sub RefreshSimulatorMemory()
    Dim ws As Worksheet, eventsWereEnabled As Boolean
    Dim pfn As Integer, vpn As Integer, selectedFrame As Integer
    Dim ramMark As Long, swapMark As Long, caption As String
    Dim failure As Long, detail As String

    Set ws = ThisWorkbook.Worksheets(SH_SIM)
    eventsWereEnabled = Application.EnableEvents
    On Error GoTo failed
    Application.EnableEvents = False

    If Not rendered Or ws.Cells(RAM_TITLE, 1).Interior.Color <> CLR_SURFACE Then
        BuildMemoryGrids ws
    End If

    For pfn = 0 To NUM_FRAMES - 1
        PaintFrame ws, pfn
    Next pfn
    For vpn = 0 To NUM_VPAGES - 1
        PaintVirtualPage ws, vpn
    Next vpn

    selectedFrame = SelectedFrameNumber() + 1
    If paintedFrame <> selectedFrame Then
        If paintedFrame > 0 Then PaintFrameSelection ws, paintedFrame - 1, False
        If selectedFrame > 0 Then PaintFrameSelection ws, selectedFrame - 1, True
        paintedFrame = selectedFrame
        If paintedRam > 0 Then RamCell(ws, paintedRam - 1).Interior.Color = CLR_ACTIVE
    End If
    If paintedPage <> selectedPage Then
        If paintedPage > 0 Then PaintSelection PageLabels(ws, paintedPage - 1), False
        If selectedPage > 0 Then PaintSelection PageLabels(ws, selectedPage - 1), True
        paintedPage = selectedPage
    End If

    caption = "Last access: --"
    If accessPending Then
        caption = "Last access: " & accessKind & "  " & HexLabel(accessVirtual, 3) & " -> " & _
            HexLabel(accessPhysical, 2) & "  |  " & HexLabel(accessValue, 2) & "  |  " & accessTarget
        swapMark = CLng(accessVirtual) + 1
        If accessTarget = "RAM" Or accessTarget = "I/O" Then ramMark = CLng(accessPhysical) + 1
    End If
    If shownAccess <> caption Then
        ws.Cells(RAM_TITLE + 1, 1).Value2 = caption
        shownAccess = caption
    End If

    If paintedRam <> ramMark Then
        If paintedRam > 0 Then RamCell(ws, paintedRam - 1).Interior.Color = RamBackground(paintedRam - 1, selectedFrame)
        If ramMark > 0 Then RamCell(ws, ramMark - 1).Interior.Color = CLR_ACTIVE
        paintedRam = ramMark
    End If
    If paintedSwap <> swapMark Then
        If paintedSwap > 0 Then SwapCell(ws, paintedSwap - 1).Interior.Color = CLR_BG
        If swapMark > 0 Then SwapCell(ws, swapMark - 1).Interior.Color = CLR_ACTIVE
        paintedSwap = swapMark
    End If
    PaintRamInspector ws
    PaintCacheDetails ws
    rendered = True
    Application.EnableEvents = eventsWereEnabled
    Exit Sub

failed:
    failure = Err.Number
    detail = Err.Description
    rendered = False
    Application.EnableEvents = eventsWereEnabled
    Err.Raise failure, "RefreshSimulatorMemory", detail
End Sub

Public Sub OnSimulatorMemorySelection(ByVal Target As Range)
    If Not rendered Then Exit Sub
    If Target.CountLarge <> 1 Then Exit Sub
    Dim ws As Worksheet, grid As Range, pageLabelsArea As Range
    Dim pfn As Integer, vpn As Integer, detail As String
    Set ws = Target.Worksheet
    Set pageLabelsArea = ws.Cells(SWAP_FIRST, 1).Resize(NUM_VPAGES * 2, SWAP_COL - 1)
    If Not Intersect(Target, pageLabelsArea) Is Nothing Then
        vpn = (Target.Row - SWAP_FIRST) \ 2
        selectedPage = vpn + 1
        pfn = SelectedFrameNumber()
        detail = "P" & vpn & " / VA " & HexLabel(vpn * PAGE_SIZE, 3)
        If pfn >= 0 Then
            detail = detail & " -> PA " & HexLabel(pfn * PAGE_SIZE, 2) & " / F" & pfn
        Else
            detail = detail & " / absent"
        End If
        UI_SetText "map_focus", detail
        RefreshSimulatorMemory
        Exit Sub
    End If

    For pfn = 0 To NUM_FRAMES - 1
        Set grid = RamGrid(ws, pfn)
        If Not Intersect(Target, grid) Is Nothing Then
            inspectedRam = 1 + pfn * PAGE_SIZE + (Target.Row - grid.Row) * FRAME_COLS + Target.Column - grid.Column
            RefreshSimulatorMemory
            Exit Sub
        End If
    Next pfn
End Sub

Public Sub OnSimulatorMemoryEdit(ByVal Target As Range)
    Dim ws As Worksheet, pfn As Integer, selectedFrame As Integer
    Dim addr As Integer, edits As Range, cell As Range, grid As Range
    Dim changed As Boolean, dataCells As Double
    Dim eventsWereEnabled As Boolean
    If Not rendered Then Exit Sub
    Set ws = Target.Worksheet
    Set edits = Intersect(Target, ws.Range(ws.Cells(RAM_TITLE, 1), ws.Cells(CACHE_LAST, LAST_COL)))
    If edits Is Nothing Then Exit Sub

    eventsWereEnabled = Application.EnableEvents
    On Error GoTo failed
    Application.EnableEvents = False
    selectedFrame = SelectedFrameNumber()
    For pfn = 0 To NUM_FRAMES - 1
        Set grid = RamGrid(ws, pfn)
        Set edits = Intersect(Target, grid)
        If Not edits Is Nothing Then
            dataCells = dataCells + edits.CountLarge
            For Each cell In edits.Cells
                addr = pfn * PAGE_SIZE + (cell.Row - grid.Row) * FRAME_COLS + cell.Column - grid.Column
                If pfn = selectedFrame And pfn <> IO_FRAME And Not RunFlag Then
                    If Not cell.HasFormula Then
                        If TryEditRamByte(addr, cell.Value2) Then changed = True
                    End If
                End If
                cell.Value2 = HexDigits(RAM(addr), 2)
                shownRam(addr) = RAM(addr)
            Next cell
        End If
    Next pfn

    ' Restore edits to virtual data, headers and page-table cells from model state.
    If dataCells <> Target.CountLarge Then rendered = False

    RefreshSimulatorMemory
    If changed Then
        RefreshMemoryPanel
        RefreshPageTableView
    End If
    Application.EnableEvents = eventsWereEnabled
    Exit Sub

failed:
    rendered = False
    Application.EnableEvents = eventsWereEnabled
    Debug.Print "OnSimulatorMemoryEdit: " & Err.Description
End Sub

Private Function SelectedFrameNumber() As Integer
    Dim vpn As Integer, pfn As Integer
    SelectedFrameNumber = -1
    If selectedPage = 0 Then Exit Function
    vpn = selectedPage - 1
    If Not PageTable(vpn).Present Then Exit Function
    pfn = PageTable(vpn).pfn
    If pfn < 0 Or pfn >= NUM_FRAMES Then Exit Function
    If FrameOwner(pfn) = vpn Then SelectedFrameNumber = pfn
End Function

Private Sub BuildMemoryGrids(ByVal ws As Worksheet)
    Dim pfn As Integer, vpn As Integer, col As Long, row As Long, offset As Long
    Dim headers As Variant, i As Long, frameRow As Long
    Dim area As Range

    Set area = ws.Range(ws.Cells(RAM_TITLE, 1), ws.Cells(CACHE_LAST, LAST_COL))
    With area
        .ClearContents
        .NumberFormat = "@"
        .Font.Name = "Consolas"
        .Font.Size = 10
        .Font.Color = CLR_TEXT
        .Interior.Color = CLR_BG
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With

    MemoryBand ws.Range(ws.Cells(RAM_TITLE, 1), ws.Cells(RAM_TITLE, LAST_COL)), "PHYSICAL RAM  |  256 bytes"
    MemoryBand ws.Range(ws.Cells(RAM_TITLE + 1, 1), ws.Cells(RAM_TITLE + 1, LAST_COL)), ""
    MemoryBand ws.Cells(RAM_INSPECT, 1).Resize(1, LAST_COL), ""
    shownRamInspector = vbNullString
    MemoryBand ws.Range(ws.Cells(SWAP_TITLE, 1), ws.Cells(SWAP_TITLE, LAST_COL)), "VIRTUAL MEMORY  |  512 bytes of backing store"
    MemoryBand ws.Range(ws.Cells(SWAP_TITLE + 1, 1), ws.Cells(SWAP_TITLE + 1, LAST_COL)), _
        "Select a page below to mark its frame. Edit hex in the selected data frame while paused."

    For pfn = 0 To NUM_FRAMES - 1
        Set area = FrameHeader(ws, pfn)
        MemoryBand area, ""
        row = area.Row + 1
        col = area.Column
        For offset = 0 To FRAME_COLS - 1
            ws.Cells(row, col + offset).Value2 = "+" & HexDigits(offset, 2)
        Next offset
        For frameRow = 0 To PAGE_SIZE \ FRAME_COLS - 1
            ws.Cells(row + 1 + frameRow, col + FRAME_COLS).Value2 = "+" & HexDigits(frameRow * FRAME_COLS, 2)
        Next frameRow
        With RamGrid(ws, pfn).Borders
            .LineStyle = xlContinuous
            .Color = CLR_SURFACE
        End With
    Next pfn

    headers = Array("VPN/base", "Present", "PFN", "Dirty", "Ref")
    For i = LBound(headers) To UBound(headers)
        ws.Cells(SWAP_FIRST - 1, i + 1).Value2 = headers(i)
    Next i
    For offset = 0 To SWAP_COLS - 1
        ws.Cells(SWAP_FIRST - 1, SWAP_COL + offset).Value2 = "+" & HexDigits(offset, 2)
    Next offset
    ws.Range(ws.Cells(SWAP_FIRST - 1, 1), ws.Cells(SWAP_FIRST - 1, LAST_COL)).Interior.Color = CLR_SURFACE

    For vpn = 0 To NUM_VPAGES - 1
        PageLabels(ws, vpn).Interior.Color = CLR_SURFACE
        With SwapGrid(ws, vpn).Borders
            .LineStyle = xlContinuous
            .Color = CLR_SURFACE
        End With
    Next vpn
    BuildCacheDetails ws
    paintedFrame = 0
    paintedPage = 0
    paintedRam = 0
    paintedSwap = 0
    shownAccess = ""
    rendered = False
End Sub

Private Sub PaintRamInspector(ByVal ws As Worksheet)
    Dim caption As String, addr As Long, value As Integer
    caption = "Select a byte to see its hex, binary and decimal values."
    If inspectedRam > 0 Then
        addr = inspectedRam - 1
        value = RAM(addr)
        caption = "PA " & HexLabel(addr, 2) & "  |  HEX " & HexLabel(value, 2) & _
            "  BIN " & Application.WorksheetFunction.Dec2Bin(value, DATA_BITS) & "  DEC " & value
    End If
    If caption <> shownRamInspector Then
        ws.Cells(RAM_INSPECT, 1).Value2 = caption
        shownRamInspector = caption
    End If
End Sub

Private Sub BuildCacheDetails(ByVal ws As Worksheet)
    Dim offset As Long
    MemoryBand ws.Cells(CACHE_TITLE, 1).Resize(1, LAST_COL), "CACHE LINES  |  L1I instruction fetch  /  L1D data  /  L2 shared"
    MemoryBand ws.cells(CACHE_TITLE + 1, 1).Resize(1, LAST_COL), "Physical byte offsets in hex. Highlight = byte served by the indicated cache on the last memory access."
    ws.Cells(CACHE_HEADER, 1).Resize(1, 5).Value2 = Array("Line", "Valid", "Tag", "Base PA", "Last CLK")
    For offset = 0 To LINE_SIZE - 1
        ws.Cells(CACHE_HEADER, CACHE_BYTES + offset).Value2 = "+" & HexDigits(offset, 2)
    Next offset
    ws.Cells(CACHE_HEADER, 1).Resize(1, CACHE_BYTES + LINE_SIZE - 1).Interior.Color = CLR_SURFACE
    ws.Cells(CACHE_HEADER, STATS_FIRST).Resize(1, 4).Value2 = Array("Cache", "Hits", "Misses", "Hit rate")
    ws.Cells(CACHE_HEADER, STATS_FIRST).Resize(1, 4).Interior.Color = CLR_SURFACE
    With ws.Cells(CACHE_FIRST, 1).Resize(CACHE_LAST - CACHE_FIRST + 1, CACHE_BYTES + LINE_SIZE - 1).Borders
        .LineStyle = xlContinuous
        .Color = CLR_BORDER
    End With
End Sub

Private Sub PaintCacheDetails(ByVal ws As Worksheet)
    Dim i As Integer
    PaintCacheLine ws, CACHE_FIRST, "L1I", "L1I", L1I
    PaintCacheLine ws, CACHE_FIRST + 1, "L1D", "L1D", L1D
    For i = 0 To L2_LINES - 1
        PaintCacheLine ws, CACHE_FIRST + 2 + i, "L2-" & i, "L2", L2(i)
    Next i
    PaintCacheStats ws, CACHE_FIRST, "L1I", Stats.L1IHit, Stats.L1IMiss
    PaintCacheStats ws, CACHE_FIRST + 1, "L1D", Stats.L1DHit, Stats.L1DMiss
    PaintCacheStats ws, CACHE_FIRST + 2, "L2", Stats.L2Hit, Stats.L2Miss
    ws.Cells(CACHE_FIRST + 3, STATS_FIRST + 1).Value2 = Stats.PageFaults
    ws.Cells(CACHE_FIRST + 3, STATS_FIRST).Value2 = "Faults"
End Sub

Private Sub PaintCacheLine(ByVal ws As Worksheet, ByVal row As Long, ByVal label As String, _
        ByVal level As String, ByRef line As TCacheLine)
    Dim values(1 To 1, 1 To CACHE_BYTES + LINE_SIZE - 1) As Variant
    Dim offset As Long, Data As Range, base As Integer
    values(1, 1) = label
    values(1, 2) = IIf(line.Valid, "1", "0")
    values(1, 3) = "--": values(1, 4) = "--": values(1, 5) = "--"
    If line.Valid Then
        base = line.Tag * LINE_SIZE
        values(1, 3) = HexLabel(line.Tag, 2)
        values(1, 4) = HexLabel(base, 2)
        values(1, 5) = CStr(line.LastUse)
    End If
    For offset = 0 To LINE_SIZE - 1
        values(1, CACHE_BYTES + offset) = IIf(line.Valid, HexDigits(line.Data(offset), 2), "--")
    Next offset
    ws.Cells(row, 1).Resize(1, CACHE_BYTES + LINE_SIZE - 1).Value2 = values
    Set data = ws.Cells(row, CACHE_BYTES).Resize(1, LINE_SIZE)
    Data.Interior.color = CLR_BG
    If Not line.Valid Or Not accessPending Or accessTarget <> level Then Exit Sub
    If accessPhysical \ LINE_SIZE = line.Tag Then
        Data.cells(1, 1 + accessPhysical Mod LINE_SIZE).Interior.color = CLR_ACTIVE
    End If
End Sub

Private Sub PaintCacheStats(ByVal ws As Worksheet, ByVal row As Long, ByVal label As String, _
        ByVal hits As Long, ByVal misses As Long)
    ws.Cells(row, STATS_FIRST).Resize(1, 4).Value2 = Array(label, hits, misses, RateText(hits, misses))
End Sub

Private Sub MemoryBand(ByVal area As Range, ByVal caption As String)
    If Not area.MergeCells Then area.Merge
    area.Cells(1, 1).Value2 = caption
    area.HorizontalAlignment = xlLeft
    area.Font.Bold = True
    area.Interior.Color = CLR_SURFACE
    area.Font.Color = CLR_TEXT
End Sub

Private Sub PaintSelection(ByVal cells As Range, ByVal active As Boolean)
    cells.Interior.Color = IIf(active, CLR_LOAD, CLR_SURFACE)
    cells.Font.Color = IIf(active, CLR_BG, CLR_TEXT)
End Sub

Private Sub PaintFrameSelection(ByVal ws As Worksheet, ByVal pfn As Integer, ByVal active As Boolean)
    PaintSelection FrameHeader(ws, pfn), active
    RamGrid(ws, pfn).Interior.Color = IIf(active, CLR_SURFACE, CLR_BG)
End Sub

Private Function RamBackground(ByVal addr As Long, ByVal selectedFrame As Integer) As Long
    RamBackground = IIf(addr \ PAGE_SIZE + 1 = selectedFrame, CLR_SURFACE, CLR_BG)
End Function

Private Sub PaintFrame(ByVal ws As Worksheet, ByVal pfn As Integer)
    Dim caption As String, owner As Integer, base As Integer, offset As Integer, addr As Integer
    Dim data(1 To PAGE_SIZE \ FRAME_COLS, 1 To FRAME_COLS) As Variant
    Dim dirty As Boolean

    owner = FrameOwner(pfn)
    base = pfn * PAGE_SIZE
    caption = "F" & pfn & "  " & HexLabel(base, 2) & "-" & HexLabel(base + PAGE_SIZE - 1, 2)
    If pfn = IO_FRAME Then
        caption = caption & "  |  I/O reserved"
    ElseIf owner >= 0 Then
        caption = caption & "  |  P" & owner
    Else
        caption = caption & "  |  free"
    End If
    If Not rendered Or shownFrame(pfn) <> caption Then
        FrameHeader(ws, pfn).Cells(1, 1).Value2 = caption
        shownFrame(pfn) = caption
    End If

    dirty = Not rendered
    For offset = 0 To PAGE_SIZE - 1
        addr = base + offset
        If shownRam(addr) <> RAM(addr) Then dirty = True
    Next offset
    If Not dirty Then Exit Sub
    For offset = 0 To PAGE_SIZE - 1
        addr = base + offset
        data(1 + offset \ FRAME_COLS, 1 + offset Mod FRAME_COLS) = HexDigits(RAM(addr), 2)
        shownRam(addr) = RAM(addr)
    Next offset
    RamGrid(ws, pfn).Value2 = data
End Sub

Private Sub PaintVirtualPage(ByVal ws As Worksheet, ByVal vpn As Integer)
    Dim row As Long, base As Integer, offset As Integer, addr As Integer
    Dim state As String, frameLabel As String, pageLabel As String, caption As String
    Dim data(1 To 2, 1 To SWAP_COLS) As Variant, labels(1 To 1, 1 To 5) As Variant
    Dim dirty As Boolean

    row = SWAP_FIRST + 2 * vpn
    base = vpn * PAGE_SIZE
    pageLabel = "P" & HexDigits(vpn, 2) & " " & HexLabel(base, 3)
    state = "Absent"
    frameLabel = "--"
    If PageTable(vpn).Present Then
        state = "Present"
        frameLabel = "F" & PageTable(vpn).pfn
    End If
    If vpn = IO_VPAGE Then state = "I/O"
    caption = state & frameLabel & PageTable(vpn).Dirty & PageTable(vpn).Ref
    If Not rendered Or shownPage(vpn) <> caption Then
        labels(1, 1) = pageLabel
        labels(1, 2) = state
        labels(1, 3) = frameLabel
        labels(1, 4) = IIf(PageTable(vpn).Dirty, "1", "0")
        labels(1, 5) = IIf(PageTable(vpn).Ref, "1", "0")
        ws.Range(ws.Cells(row, 1), ws.Cells(row, 5)).Value2 = labels
        ws.Range(ws.Cells(row + 1, 1), ws.Cells(row + 1, 5)).ClearContents
        ws.Cells(row + 1, 1).Value2 = HexLabel(base + SWAP_COLS, 3)
        ws.Cells(row + 1, 2).Value2 = "+10h..1Fh"
        shownPage(vpn) = caption
    End If

    dirty = Not rendered
    For offset = 0 To PAGE_SIZE - 1
        addr = base + offset
        If shownSwap(addr) <> VMem(addr) Then dirty = True
    Next offset
    If Not dirty Then Exit Sub
    For offset = 0 To PAGE_SIZE - 1
        addr = base + offset
        data(1 + offset \ SWAP_COLS, 1 + offset Mod SWAP_COLS) = HexDigits(VMem(addr), 2)
        shownSwap(addr) = VMem(addr)
    Next offset
    SwapGrid(ws, vpn).Value2 = data
End Sub

Private Function FrameHeader(ByVal ws As Worksheet, ByVal pfn As Integer) As Range
    Dim row As Long, col As Long
    row = RAM_FIRST + (pfn \ 2) * FRAME_STRIDE
    col = 1 + (pfn Mod 2) * 10
    Set FrameHeader = ws.Cells(row, col).Resize(1, FRAME_COLS)
End Function

Private Function RamGrid(ByVal ws As Worksheet, ByVal pfn As Integer) As Range
    Set RamGrid = FrameHeader(ws, pfn).Cells(1, 1).Offset(2, 0).Resize(PAGE_SIZE \ FRAME_COLS, FRAME_COLS)
End Function

Private Function RamCell(ByVal ws As Worksheet, ByVal addr As Long) As Range
    Dim offset As Integer
    offset = addr Mod PAGE_SIZE
    Set RamCell = RamGrid(ws, CInt(addr \ PAGE_SIZE)).Cells(1 + offset \ FRAME_COLS, 1 + offset Mod FRAME_COLS)
End Function

Private Function PageLabels(ByVal ws As Worksheet, ByVal vpn As Integer) As Range
    Set PageLabels = ws.Cells(SWAP_FIRST + 2 * vpn, 1).Resize(2, SWAP_COL - 1)
End Function

Private Function SwapGrid(ByVal ws As Worksheet, ByVal vpn As Integer) As Range
    Set SwapGrid = ws.Cells(SWAP_FIRST + 2 * vpn, SWAP_COL).Resize(2, SWAP_COLS)
End Function

Private Function SwapCell(ByVal ws As Worksheet, ByVal addr As Long) As Range
    Dim offset As Integer
    offset = addr Mod PAGE_SIZE
    Set SwapCell = SwapGrid(ws, CInt(addr \ PAGE_SIZE)).Cells(1 + offset \ SWAP_COLS, 1 + offset Mod SWAP_COLS)
End Function

Private Function HexDigits(ByVal value As Long, ByVal digits As Integer) As String
    HexDigits = Right$(String$(digits, "0") & Hex$(value), digits)
End Function

Private Function HexLabel(ByVal value As Long, ByVal digits As Integer) As String
    HexLabel = HexDigits(value, digits) & "h"
End Function
