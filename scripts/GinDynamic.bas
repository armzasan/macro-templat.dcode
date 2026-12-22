Attribute VB_Name = "GinDynamic"
Option Explicit

Private Const SH As String = "macro"

Private Function FindCfgCol(ws As Worksheet) As Long
    Dim c As Long
    For c = 20 To 40
        If CStr(ws.Cells(1, c).Value) = "MacroConfig (auto)" Then
            FindCfgCol = c
            Exit Function
        End If
    Next c
    FindCfgCol = 0
End Function

Private Function CfgStr(ws As Worksheet, rowIdx As Long, fallback As String) As String
    Dim c As Long, v As String
    c = FindCfgCol(ws)
    If c > 0 Then
        v = Trim$(CStr(ws.Cells(rowIdx, c).Value))
        If v <> "" Then
            CfgStr = v
            Exit Function
        End If
    End If
    CfgStr = fallback
End Function

Private Function ColNum(ws As Worksheet, colLet As String) As Long
    ColNum = ws.Range(colLet & "1").Column
End Function

Sub btnSortGIN_Click()
    Dim wb As Workbook, ws As Worksheet, wsSeq As Worksheet
    Dim lastRow As Long, i As Long, j As Long, n As Long, t As Long, srcRow As Long
    Dim nMissSI As Long, nMissPM As Long, nMissSeq As Long
    Dim gArr As Variant, cArr As Variant, bArr As Variant
    Dim buArr As Variant, catArr As Variant, brArr As Variant
    Dim skuArr As Variant, descArr As Variant
    Dim k0() As Long, kS() As Long, k1() As Long, k2() As Long, k3() As Long, k4() As String
    Dim idx() As Long
    Dim msgSI As String, msgPM As String
    Dim seqCodes As Variant, seqN As Long, lastRowSeq As Long
    Dim stepTag As String
    Dim skuCol As String, seqCol As String, descCol As String
    Dim buCol As String, catCol As String, brCol As String, reasonCol As String
    Dim cSeq As Long, cBu As Long, cCat As Long, cBr As Long, cReason As Long, c As Long
    Dim fullData As Variant, outCol As Variant

    stepTag = "init"
    Set wb = ActiveWorkbook
    Set ws = wb.Worksheets(SH)

    skuCol = CfgStr(ws, 2, "E")
    seqCol = CfgStr(ws, 3, "A")
    descCol = CfgStr(ws, 4, "C")
    buCol = CfgStr(ws, 5, "Q")
    catCol = CfgStr(ws, 6, "R")
    brCol = CfgStr(ws, 7, "S")
    reasonCol = CfgStr(ws, 10, "P")

    cSeq = ColNum(ws, seqCol)
    cBu = ColNum(ws, buCol)
    cCat = ColNum(ws, catCol)
    cBr = ColNum(ws, brCol)
    cReason = ColNum(ws, reasonCol)

    lastRow = ws.Cells(ws.Rows.Count, skuCol).End(xlUp).Row
    If lastRow < 6 Then Exit Sub
    n = lastRow - 4

    gArr = Array("HOME CARE", "BEAUTY & WELLBEING", "PERSONAL CARE", _
                 "FOODS & ICE CREAM", "NON UNILEVER PRODUCTS")
    cArr = Array("FABRIC CLEANING", "FABRIC ENHANCERS", "HOME & HYGIENE", _
                 "HAIR CARE", "SKIN CARE", "COLOUR COSMETICS", _
                 "DEODORANTS & FRAGRANCES", "ORAL CARE", "SKIN CLEANSING", _
                 "COOKING AIDS", "MINI MEALS", "CONDIMENTS", "OTHER FOODS")
    bArr = Array("BREEZE", "OMO", "COMFORT", "SUNLIGHT", "VIM", "PROMAX", _
                 "SUNSILK", "CLEAR", "CLEAR MEN", "DOVE", "DOVE MEN+CARE", _
                 "TRESEMME", "VITAKERATIN", "POND'S", "POND'S MEN", "ST. IVES", _
                 "VASELINE", "VASELINE MEN", "CITRA", "AURA", "AXE", _
                 "REXONA", "REXONA MEN", "LUX", "LOVE BEAUTY AND PLANET", _
                 "LIFEBUOY", "CLOSE UP", "FLUOCARIL", "KNORR", "BESTFOODS")

    On Error GoTo Cleanup
    Application.ScreenUpdating = False
    stepTag = "calculate"
    Application.Calculate

    stepTag = "read columns"
    buArr = ws.Range(buCol & "5:" & buCol & lastRow).Value
    catArr = ws.Range(catCol & "5:" & catCol & lastRow).Value
    brArr = ws.Range(brCol & "5:" & brCol & lastRow).Value
    skuArr = ws.Range(skuCol & "5:" & skuCol & lastRow).Value
    descArr = ws.Range(descCol & "5:" & descCol & lastRow).Value
    fullData = ws.Range("A5:S" & lastRow).Value
    msgSI = CStr(ws.Range("AA1").Value)
    msgPM = CStr(ws.Range("AA2").Value)

    stepTag = "load Product Sequence HPC"
    Set wsSeq = Nothing
    For j = 1 To wb.Worksheets.Count
        If Trim$(wb.Worksheets(j).Name) = "Product Sequence HPC" Then
            Set wsSeq = wb.Worksheets(j)
            Exit For
        End If
    Next j
    seqN = 0
    If Not wsSeq Is Nothing Then
        lastRowSeq = wsSeq.Cells(wsSeq.Rows.Count, "A").End(xlUp).Row
        If lastRowSeq >= 2 Then
            seqCodes = wsSeq.Range("A2:A" & lastRowSeq).Value
            seqN = UBound(seqCodes, 1)
        End If
    End If

    stepTag = "build keys"
    ReDim k0(1 To n): ReDim kS(1 To n)
    ReDim k1(1 To n): ReDim k2(1 To n): ReDim k3(1 To n)
    ReDim k4(1 To n): ReDim idx(1 To n)
    For i = 1 To n
        k1(i) = RankOf(buArr(i, 1), gArr)
        k2(i) = RankOf(catArr(i, 1), cArr)
        k3(i) = RankOf(brArr(i, 1), bArr)
        k4(i) = UCase$(CStr(descArr(i, 1)))
        kS(i) = SeqRankOf(skuArr(i, 1), seqCodes, seqN)
        If Len(Trim$(CStr(skuArr(i, 1)))) = 0 Then
            k0(i) = 3
        ElseIf kS(i) < 2147483647 Then
            k0(i) = 0
        ElseIf k1(i) = 9999 And k2(i) = 9999 And k3(i) = 9999 Then
            k0(i) = 2
        Else
            k0(i) = 1
            nMissSeq = nMissSeq + 1
        End If
        idx(i) = i
    Next i

    stepTag = "sort"
    For i = 2 To n
        t = idx(i)
        j = i - 1
        Do While j >= 1
            If GIN_IsBefore(t, idx(j), k0, kS, k1, k2, k3, k4) Then
                idx(j + 1) = idx(j)
                j = j - 1
            Else
                Exit Do
            End If
        Loop
        idx(j + 1) = t
    Next i

    stepTag = "write sorted data columns"
    ReDim outCol(1 To n, 1 To 1)
    For c = 1 To 19
        ' Skip sequence & formula columns (BU/Category/Brand stay as live formulas)
        If c <> cSeq And c <> cBu And c <> cCat And c <> cBr Then
            For i = 1 To n
                srcRow = idx(i)
                outCol(i, 1) = fullData(srcRow, c)
                If c = cReason And Len(Trim$(CStr(skuArr(srcRow, 1)))) > 0 Then
                    If Len(Trim$(CStr(outCol(i, 1)))) = 0 Then
                        If Len(Trim$(CStr(catArr(srcRow, 1)))) = 0 Then
                            outCol(i, 1) = msgSI
                            nMissSI = nMissSI + 1
                        ElseIf InStr(CStr(buArr(srcRow, 1)), "Product master") > 0 Then
                            outCol(i, 1) = msgPM
                            nMissPM = nMissPM + 1
                        End If
                    End If
                End If
            Next i
            ws.Range(ws.Cells(5, c), ws.Cells(lastRow, c)).Value = outCol
        End If
    Next c

    stepTag = "build custom view sheet"
    Dim wsView As Worksheet, vCols As Long, vSumRow As Long
    Set wsView = BuildGinViewSheet(ActiveWorkbook, ws, lastRow, vCols, vSumRow)
    If Not wsView Is Nothing Then wsView.Activate

    stepTag = "done"
    Application.ScreenUpdating = True
    If nMissSI + nMissPM > 0 Then
        MsgBox "GIN sort finished, but some items have incomplete data:" & vbCrLf & _
               "- Not found in Stock Inquiry ll : " & nMissSI & " item(s)" & vbCrLf & _
               "- BU not found in Product master : " & nMissPM & " item(s)" & vbCrLf & _
               "- Not found in Product Sequence HPC : " & nMissSeq & " item(s)" & vbCrLf & vbCrLf & _
               "These rows are placed at the bottom.", _
               vbExclamation, "Data check"
    End If
    Exit Sub
Cleanup:
    Application.ScreenUpdating = True
    If Err.Number <> 0 Then
        MsgBox "Error " & Err.Number & " at step [" & stepTag & "]: " & Err.Description, _
               vbCritical, "btnSortGIN"
    End If
End Sub

Private Function SeqRankOf(v As Variant, seqCodes As Variant, seqN As Long) As Long
    Dim s As String, i As Long
    SeqRankOf = 2147483647
    If seqN < 1 Then Exit Function
    s = NormCode(v)
    If s = "" Then Exit Function
    For i = 1 To seqN
        If NormCode(seqCodes(i, 1)) = s Then
            SeqRankOf = i
            Exit Function
        End If
    Next i
End Function

Private Function NormCode(v As Variant) As String
    Dim s As String, p As Long
    s = Trim$(CStr(v))
    If s = "" Then NormCode = "": Exit Function
    p = InStr(s, "-")
    If p > 1 Then s = Left$(s, p - 1)
    Do While Left$(s, 1) = "0" And Len(s) > 1
        s = Mid$(s, 2)
    Loop
    NormCode = UCase$(Trim$(s))
End Function

Private Function GIN_IsBefore(a As Long, b As Long, k0() As Long, kS() As Long, _
                              k1() As Long, k2() As Long, k3() As Long, k4() As String) As Boolean
    If k0(a) <> k0(b) Then GIN_IsBefore = (k0(a) < k0(b)): Exit Function
    If k0(a) = 3 Then GIN_IsBefore = False: Exit Function
    If k0(a) = 0 Then
        If kS(a) <> kS(b) Then GIN_IsBefore = (kS(a) < kS(b)): Exit Function
        GIN_IsBefore = (StrComp(k4(a), k4(b), vbTextCompare) < 0)
        Exit Function
    End If
    If k1(a) <> k1(b) Then GIN_IsBefore = (k1(a) < k1(b)): Exit Function
    If k2(a) <> k2(b) Then GIN_IsBefore = (k2(a) < k2(b)): Exit Function
    If k3(a) <> k3(b) Then GIN_IsBefore = (k3(a) < k3(b)): Exit Function
    GIN_IsBefore = (StrComp(k4(a), k4(b), vbTextCompare) < 0)
End Function

Private Function RankOf(v As Variant, arr As Variant) As Long
    Dim k As Long, s As String
    s = UCase$(Trim$(CStr(v)))
    If s = "" Then RankOf = 9999: Exit Function
    For k = LBound(arr) To UBound(arr)
        If s = UCase$(arr(k)) Then
            RankOf = k + 1
            Exit Function
        End If
    Next k
    RankOf = 9999
End Function

Private Function BuildGinViewSheet(wb As Workbook, ws As Worksheet, ByVal lastRow As Long, _
                                   ByRef outDstCol As Long, ByRef outSumRow As Long) As Worksheet
    Const VIEW_SH As String = "GIN_Print"
    Dim wsP As Worksheet
    Dim descCol As String, orient As String, printColsStr As String, printWidthsStr As String
    Dim colParts() As String, wParts() As String
    Dim i As Long, dstCol As Long, labelCol As Long, dataRows As Long, sumRow As Long
    Dim srcL As String, lastDstL As String, wVal As Double
    Dim nBreaks As Long, natPages As Long, lastBreakRow As Long
    Dim rowsLast As Long, rowsAvg As Double
    Dim shp As Shape

    descCol = CfgStr(ws, 4, "C")
    orient = LCase$(CfgStr(ws, 9, "portrait"))
    printColsStr = CfgStr(ws, 14, "A,B,C,D,G,E,K,L,M")
    printWidthsStr = CfgStr(ws, 15, "")
    colParts = Split(printColsStr, ",")
    If printWidthsStr <> "" Then wParts = Split(printWidthsStr, ",")
    dataRows = lastRow - 4
    sumRow = lastRow + 2

    On Error Resume Next
    Set wsP = wb.Worksheets(VIEW_SH)
    On Error GoTo 0
    If wsP Is Nothing Then
        Set wsP = wb.Worksheets.Add(After:=ws)
        wsP.Name = VIEW_SH
    Else
        wsP.Cells.Clear
    End If

    ' Keep rows 1..3 for the Print A4 button (copied from macro sheet so original Thai button & color stay intact)
    wsP.Rows(1).RowHeight = ws.Rows(1).RowHeight
    wsP.Rows(2).RowHeight = ws.Rows(2).RowHeight
    wsP.Rows(3).RowHeight = 8
    If wsP.Shapes.Count = 0 Then
        On Error Resume Next
        For Each shp In ws.Shapes
            If InStr(1, shp.OnAction, "Print", vbTextCompare) > 0 Then
                shp.Copy
                wsP.Paste Destination:=wsP.Range("B1")
                Exit For
            End If
        Next shp
        Err.Clear
        On Error GoTo 0
    End If

    dstCol = 0
    labelCol = 0
    For i = LBound(colParts) To UBound(colParts)
        srcL = UCase$(Trim$(colParts(i)))
        If srcL <> "" Then
            dstCol = dstCol + 1
            ' Paste values + formats so calculated BU/Category/Brand values and colors are preserved cleanly
            ws.Range(srcL & "4:" & srcL & lastRow).Copy
            wsP.Cells(4, dstCol).PasteSpecial Paste:=xlPasteValuesAndNumberFormats
            wsP.Cells(4, dstCol).PasteSpecial Paste:=xlPasteFormats
            If srcL = descCol Or (labelCol = 0 And srcL <> "A") Then labelCol = dstCol
            wVal = 0
            If printWidthsStr <> "" Then
                If i <= UBound(wParts) Then
                    If IsNumeric(Trim$(wParts(i))) Then wVal = CDbl(Trim$(wParts(i)))
                End If
            End If
            If wVal >= 4 And wVal <= 80 Then
                wsP.Columns(dstCol).ColumnWidth = wVal
            Else
                wsP.Columns(dstCol).ColumnWidth = ws.Columns(srcL).ColumnWidth
            End If
        End If
    Next i
    Application.CutCopyMode = False
    If dstCol = 0 Then Exit Function
    If labelCol = 0 Then labelCol = 1

    wsP.Rows(4).RowHeight = ws.Rows(4).RowHeight
    For i = 5 To lastRow
        wsP.Rows(i).RowHeight = ws.Rows(i).RowHeight
    Next i

    ' Totals row (sum ลัง K / แพ็ค L / ชิ้น M directly into whichever column they were placed in)
    wsP.Cells(sumRow, labelCol).Value = CStr(ws.Range("AA5").Value)
    dstCol = 0
    For i = LBound(colParts) To UBound(colParts)
        srcL = UCase$(Trim$(colParts(i)))
        If srcL <> "" Then
            dstCol = dstCol + 1
            If srcL = "K" Or srcL = "L" Or srcL = "M" Then
                wsP.Cells(sumRow, dstCol).Value = Application.WorksheetFunction.Sum(ws.Range(srcL & "5:" & srcL & lastRow))
                wsP.Cells(sumRow, dstCol).HorizontalAlignment = xlCenter
            End If
        End If
    Next i

    With wsP.Range(wsP.Cells(sumRow, 1), wsP.Cells(sumRow, dstCol))
        .Font.Bold = True
        .Borders(xlEdgeTop).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).LineStyle = xlDouble
    End With

    lastDstL = Split(wsP.Cells(4, dstCol).Address(True, False), "$")(0)
    wsP.ResetAllPageBreaks
    wsP.PageSetup.PrintArea = ""
    With wsP.PageSetup
        .PrintArea = "$A$4:$" & lastDstL & "$" & sumRow
        If orient = "landscape" Then
            .Orientation = xlLandscape
        Else
            .Orientation = xlPortrait
        End If
        .PaperSize = xlPaperA4
        .PrintTitleRows = "$4:$4"
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .CenterHorizontally = True
        .PrintGridlines = False
    End With

    nBreaks = wsP.HPageBreaks.Count
    natPages = nBreaks + 1
    If natPages > 1 Then
        lastBreakRow = wsP.HPageBreaks(nBreaks).Location.Row
        rowsLast = sumRow - lastBreakRow + 1
        rowsAvg = (sumRow - 3) / natPages
        If rowsLast < rowsAvg * 0.5 Then
            wsP.PageSetup.FitToPagesTall = natPages - 1
        End If
    End If

    outDstCol = dstCol
    outSumRow = sumRow
    Set BuildGinViewSheet = wsP
End Function

Sub btnPrintA4_Click()
    Dim wb As Workbook, ws As Worksheet, wsP As Worksheet
    Dim lastRow As Long, rSku As Long, rDesc As Long
    Dim dstCol As Long, sumRow As Long
    Dim skuCol As String, descCol As String

    Set wb = ActiveWorkbook
    Set ws = wb.Worksheets(SH)
    skuCol = CfgStr(ws, 2, "E")
    descCol = CfgStr(ws, 4, "C")

    rSku = ws.Cells(ws.Rows.Count, skuCol).End(xlUp).Row
    rDesc = ws.Cells(ws.Rows.Count, descCol).End(xlUp).Row
    lastRow = IIf(rSku > rDesc, rSku, rDesc)
    If lastRow < 5 Then
#If Mac Then
        MsgBox "No GIN data to print.", vbExclamation
#Else
        MsgBox CStr(ws.Range("AA6").Value), vbExclamation
#End If
        Exit Sub
    End If

    On Error GoTo Cleanup
    Application.ScreenUpdating = False
    Application.Calculate

    Set wsP = BuildGinViewSheet(wb, ws, lastRow, dstCol, sumRow)
    If wsP Is Nothing Then GoTo Cleanup
    wsP.Activate
    Application.ScreenUpdating = True
    Application.Dialogs(xlDialogPrint).Show

Cleanup:
    Application.ScreenUpdating = True
    If Err.Number <> 0 Then
        MsgBox "Error: " & Err.Description, vbCritical
    End If
End Sub
