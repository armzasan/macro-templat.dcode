Attribute VB_Name = "MacroStockDynamic"
Option Explicit
Private Const F_STOCK As String = "DataExtract.xlsx|DataExtract.xls|Stock in Dcode.xlsx"
Private Const F_INV   As String = "data.xlsx|data.xls|Inventory Summary Listing.xlsx"
Private Const F_SKU   As String = "List of SKU Huasuer.xlsx"
Private Const F_TPL   As String = "Template in LE.xlsx"
Private Const F_SEQ   As String = "Product Sequence HPC.xlsx"
Private Const SH_STOCK As String = "DataExtract"
Private Const SH_INV   As String = "Export"
Private Const SEQ_CODE_COL As Long = 1
Private Const SEQ_START_ROW As Long = 2
Private Const DC_CATEGORY As Long = 1
Private Const DC_BRAND    As Long = 2
Private Const DC_CODE     As Long = 3
Private Const DC_NAME     As Long = 4
Private Const DC_TYPE     As Long = 7
Private Const DC_MOVAVG   As Long = 8
Private Const DC_VALUE    As Long = 10
Private Const DC_RCV_CS   As Long = 14
Private Const DC_RCV_SH   As Long = 15
Private Const DC_RCV_PC   As Long = 16
Private Const DC_OPEN_CS  As Long = 23
Private Const DC_OPEN_SH  As Long = 24
Private Const DC_OPEN_PC  As Long = 25
Private Const DC_ALLOC_CS As Long = 20
Private Const DC_ALLOC_SH As Long = 21
Private Const DC_ALLOC_PC As Long = 22
Private Const DC_IN_CS    As Long = 29
Private Const DC_IN_SH    As Long = 30
Private Const DC_IN_PC    As Long = 31
Private Const INV_CODE_COL As Long = 14
Private Const INV_CF_COL As Long = 16
Private Const INV_IN_CS As Long = 26
Private Const INV_IN_SH As Long = 27
Private Const INV_IN_PC As Long = 28
Private Const INV_PSTAT_COL As Long = 33
Private Const INV_MAP_COL   As Long = 34
Private Const ADD_STOCK_IN As Boolean = True
Private Const ADD_INV_TRANSIT As Boolean = False
Private Const RED_ONLY_KNOWN_SKU As Boolean = True
Private Const RED_FILL As Long = 13551615
Private Const RED_FONT As Long = 393372
Private Const C_LOC    As Long = 1
Private Const C_BRAND  As Long = 2
Private Const C_ART    As Long = 3
Private Const C_DESC   As Long = 4
Private Const C_PACK   As Long = 5
Private Const C_SCS    As Long = 6
Private Const C_SSH    As Long = 7
Private Const C_SPC    As Long = 8
Private Const C_SVAL   As Long = 9
Private Const C_PO     As Long = 10
Private Const C_SO     As Long = 11
Private Const C_BCS    As Long = 12
Private Const C_BSH    As Long = 13
Private Const C_BPC    As Long = 14
Private Const C_PRICE  As Long = 15
Private Const C_STATUS As Long = 16
Private Const C_CAT    As Long = 17
Private Const C_PSTAT  As Long = 18   ' Product Status (from Inventory AG)
Private Const C_MAP    As Long = 19   ' Mapp / Un-mapp (from Inventory AH)
Private Const C_LAST   As Long = 19

Private Type SCols
    ProductCode As Long
    ProductName As Long
    Brand As Long
    StockType As Long
    OpenCS As Long
    OpenSH As Long
    OpenPC As Long
    StockValue As Long
    inCS As Long
    inSH As Long
    inPC As Long
    AllocCS As Long
    AllocSH As Long
    AllocPC As Long
    MovAvg As Long
    Category As Long
End Type

Private Type ICols
    Code As Long
    Name As Long
    Brand As Long
    Category As Long
    Loc As Long
    Price As Long
End Type

Sub Create_Huasuer_Template()
    Dim wbStock As Workbook, wbSKU As Workbook
    Dim wbInv As Workbook, wbNew As Workbook, wbSeq As Workbook
    Dim wsStock As Worksheet, wsSKU As Worksheet, wsSeq As Worksheet
    Dim wsInv As Worksheet, wsNew As Worksheet, wsMaster As Worksheet, wsSortMaster As Worksheet
    Dim s As SCols, iv As ICols
    Dim DictUsedSKU As Collection, DictPacksize As Collection
    Dim DictSKUPack As Collection
    Dim StockIndex As Collection, InvIndex As Collection
    Dim MasterDict As Collection, AllSKUs As Collection, SeqDict As Collection
    Dim sortArray() As String
    Dim sortCount As Long
    Dim sortLastRow As Long
    Dim Category As String, Brand As String, ProductName As String
    Dim lKey As String, mOrder As String, Vol As Double
    Dim LastRowStock As Long, LastRowSKU As Long
    Dim LastRowInv As Long, LastRowMaster As Long, LastRowNew As Long
    Dim Packsize As Long
    Dim MasterProductCode As Long, MasterPacksize As Long
    Dim SKU As String, psStr As String, sStatus As String
    Dim i As Long, j As Long, k As Long, OutputRow As Long
    Dim rowList As Variant, existing As String
    Dim SaveFile As String, folderPath As String, sep As String
    Dim RedCount As Long, NoPackCount As Long, invRow As Long
    Dim lastFoundSKU As String, tempLastStock As Long
    Dim InvStatusCol As Long, mapCol As Long, cfCol As Long, prevRow As Long
    Dim locKey As String, invRowLoc As Long
    Dim fillSKU As String, fillName As String
    Dim fillBrand As Variant, fillCategory As Variant
    Dim curSKU As String, curType As String
    Dim stepName As String, errShown As Boolean
    Dim oldCalc As Long
    Dim hasUserLayout As Boolean, layoutArr As Variant
    Dim macroWb As Workbook

    On Error GoTo ErrHandler
    stepName = "Start"
    Set macroWb = ActiveWorkbook
    oldCalc = Application.Calculation
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    Application.StatusBar = "Huasuer: starting..."
    If macroWb.Path = "" Then
        errShown = True
        Application.ScreenUpdating = True
        MsgBox "Please save this macro workbook first so it has a valid path.", vbCritical
        GoTo CleanExit
    End If
    sep = Application.PathSeparator
    folderPath = macroWb.Path & sep
    stepName = "Open Stock file (" & F_STOCK & ")"
    Application.StatusBar = "Huasuer: " & stepName
    Set wbStock = OpenWBAny(folderPath, F_STOCK)
    If wbStock Is Nothing Then errShown = True: GoTo CleanExit
    stepName = "Open SKU file (" & F_SKU & ")"
    Application.StatusBar = "Huasuer: " & stepName
    Set wbSKU = OpenWB(folderPath & F_SKU)
    If wbSKU Is Nothing Then errShown = True: GoTo CleanExit
    stepName = "Open Inventory file (" & F_INV & ")"
    Application.StatusBar = "Huasuer: " & stepName
    Set wbInv = OpenWBAny(folderPath, F_INV)
    If wbInv Is Nothing Then errShown = True: GoTo CleanExit
    stepName = "Open Template file (" & F_TPL & ")"
    Application.StatusBar = "Huasuer: " & stepName
    Set wbNew = OpenWB(folderPath & F_TPL)
    If wbNew Is Nothing Then errShown = True: GoTo CleanExit
    stepName = "Open Sequence file (" & F_SEQ & ")"
    Application.StatusBar = "Huasuer: " & stepName
    Set wbSeq = OpenWB(folderPath & F_SEQ)
    If wbSeq Is Nothing Then errShown = True: GoTo CleanExit
    stepName = "Find sheets"
    Application.StatusBar = "Huasuer: " & stepName
    Set wsStock = GetSheetAny(wbStock, SH_STOCK)
    Set wsSKU = wbSKU.Sheets(1)
    Set wsInv = GetSheetAny(wbInv, SH_INV)
    Set wsNew = wbNew.Sheets(1)
    Set wsSeq = wbSeq.Sheets(1)
    stepName = "Find sheet 'Master Product' in " & F_SKU
    Set wsMaster = wbSKU.Sheets("Master Product")
    On Error Resume Next
    Set wsSortMaster = wbSKU.Sheets("Product master")
    Err.Clear
    On Error GoTo ErrHandler

    ' Read custom column layout from Template in LE.xlsx (Z1:AC20) before BuildHeaders clears Sheet1
    If CStr(wsNew.Range("Z1").Value) = "StockLayout (auto)" Then
        hasUserLayout = True
        layoutArr = wsNew.Range("Z2:AC20").Value
    End If

    stepName = "Build headers"
    BuildHeaders wsNew
    s.ProductCode = DC_CODE
    s.ProductName = DC_NAME
    s.Brand = DC_BRAND
    s.StockType = DC_TYPE
    s.OpenCS = DC_OPEN_CS
    s.OpenSH = DC_OPEN_SH
    s.OpenPC = DC_OPEN_PC
    s.StockValue = DC_VALUE
    s.inCS = DC_IN_CS
    s.inSH = DC_IN_SH
    s.inPC = DC_IN_PC
    s.AllocCS = DC_ALLOC_CS
    s.AllocSH = DC_ALLOC_SH
    s.AllocPC = DC_ALLOC_PC
    s.MovAvg = DC_MOVAVG
    s.Category = DC_CATEGORY
    stepName = "Find columns"
    Packsize = FindColumn(wsSKU, "Packsize")
    MasterProductCode = FindColumnAny(wsMaster, "Item Code|Article|SKU")
    MasterPacksize = FindColumnAny(wsMaster, "Packsize")
    iv.Code = INV_CODE_COL
    iv.Brand = FindColumnAny(wsInv, "Brand")
    iv.Category = FindColumnAny(wsInv, "Category|CATEGORY DESC")
    iv.Loc = FindColumnAny(wsInv, "Stock Type|Storage Location")
    InvStatusCol = FindColumnAny(wsInv, "Product Status|Status")
    If InvStatusCol = 0 Then InvStatusCol = INV_PSTAT_COL
    mapCol = FindColumnAny(wsInv, "Mapp / Un-mapp|Mapp/Un-mapp|Mapp / Unmapp|Mapped|Mapping")
    If mapCol = 0 Then mapCol = INV_MAP_COL
    cfCol = FindColumnAny(wsInv, "Conversion Factor")
    If cfCol = 0 Then cfCol = INV_CF_COL
    stepName = "Fill blank SKU rows in Stock"
    Application.StatusBar = "Huasuer: " & stepName
    If s.ProductCode > 0 And s.StockType > 0 Then
        tempLastStock = wsStock.Cells(wsStock.Rows.Count, s.StockType).End(xlUp).Row
        fillSKU = ""
        For j = 2 To tempLastStock
            curSKU = Trim$(CStr(wsStock.Cells(j, s.ProductCode).Value))
            curType = Trim$(CStr(wsStock.Cells(j, s.StockType).Value))
            If curType <> "" Then
                If curSKU <> "" Then
                    fillSKU = curSKU
                    If s.ProductName > 0 Then fillName = Trim$(CStr(wsStock.Cells(j, s.ProductName).Value))
                    If s.Brand > 0 Then fillBrand = wsStock.Cells(j, s.Brand).Value
                    If s.Category > 0 Then fillCategory = wsStock.Cells(j, s.Category).Value
                ElseIf fillSKU <> "" Then
                    wsStock.Cells(j, s.ProductCode).Value = fillSKU
                    If s.ProductName > 0 Then wsStock.Cells(j, s.ProductName).Value = fillName
                    If s.Brand > 0 Then wsStock.Cells(j, s.Brand).Value = fillBrand
                    If s.Category > 0 Then wsStock.Cells(j, s.Category).Value = fillCategory
                End If
            End If
        Next j
    End If
    stepName = "Read Master Product packsize"
    Application.StatusBar = "Huasuer: " & stepName
    Set DictPacksize = New Collection
    If MasterProductCode > 0 Then
        LastRowMaster = wsMaster.Cells(wsMaster.Rows.Count, MasterProductCode).End(xlUp).Row
        For i = 2 To LastRowMaster
            SKU = Trim$(CStr(wsMaster.Cells(i, MasterProductCode).Value))
            If SKU <> "" And MasterPacksize > 0 Then
                If Not KeyExists(DictPacksize, SKU) Then _
                    DictPacksize.Add CStr(wsMaster.Cells(i, MasterPacksize).Value), SKU
            End If
        Next i
    End If
    stepName = "Read Product Sequence HPC"
    Application.StatusBar = "Huasuer: " & stepName
    Set SeqDict = New Collection
    sortLastRow = wsSeq.Cells(wsSeq.Rows.Count, SEQ_CODE_COL).End(xlUp).Row
    For i = SEQ_START_ROW To sortLastRow
        SKU = Trim$(CStr(wsSeq.Cells(i, SEQ_CODE_COL).Value))
        If SKU <> "" Then
            If Not KeyExists(SeqDict, SKU) Then SeqDict.Add "A" & Format$(i, "0000000"), SKU
        End If
    Next i
    stepName = "Read Product master"
    Set MasterDict = New Collection
    If Not wsSortMaster Is Nothing Then
        sortLastRow = wsSortMaster.Cells(wsSortMaster.Rows.Count, 2).End(xlUp).Row
        For i = 2 To sortLastRow
            Category = Trim$(UCase$(CStr(wsSortMaster.Cells(i, 2).Value)))
            Brand = Trim$(UCase$(CStr(wsSortMaster.Cells(i, 3).Value)))
            lKey = Category & "|" & Brand
            If Not KeyExists(MasterDict, lKey) Then MasterDict.Add Format$(i, "0000000"), lKey
            If Not KeyExists(MasterDict, Category & "|") Then MasterDict.Add Format$(i, "0000000"), Category & "|"
        Next i
    End If
    stepName = "Read SKU packsize"
    Set DictSKUPack = New Collection
    LastRowSKU = wsSKU.Cells(wsSKU.Rows.Count, 1).End(xlUp).Row
    For i = 2 To LastRowSKU
        SKU = Trim$(CStr(wsSKU.Cells(i, 1).Value))
        If SKU <> "" Then
            If Packsize > 0 And Not KeyExists(DictSKUPack, SKU) Then _
                DictSKUPack.Add CStr(wsSKU.Cells(i, Packsize).Value), SKU
        End If
    Next i
    stepName = "Index Stock rows"
    Application.StatusBar = "Huasuer: " & stepName
    LastRowStock = wsStock.Cells(wsStock.Rows.Count, s.ProductCode).End(xlUp).Row
    If s.StockType > 0 Then
        tempLastStock = wsStock.Cells(wsStock.Rows.Count, s.StockType).End(xlUp).Row
        If tempLastStock > LastRowStock Then LastRowStock = tempLastStock
    End If
    Set StockIndex = New Collection
    lastFoundSKU = ""
    For j = 2 To LastRowStock
        If s.StockType > 0 Then
            If Trim$(CStr(wsStock.Cells(j, s.StockType).Value)) = "" Then GoTo SkipStockRow
        End If
        SKU = Trim$(CStr(wsStock.Cells(j, s.ProductCode).Value))
        If SKU <> "" Then
            lastFoundSKU = SKU
        Else
            SKU = lastFoundSKU
        End If
        If SKU <> "" Then
            If KeyExists(StockIndex, SKU) Then
                existing = CStr(StockIndex.Item(SKU))
                StockIndex.Remove SKU
                StockIndex.Add existing & "|" & j, SKU
            Else
                StockIndex.Add CStr(j), SKU
            End If
        End If
SkipStockRow:
    Next j
    stepName = "Index Inventory rows"
    Application.StatusBar = "Huasuer: " & stepName
    LastRowInv = wsInv.Cells(wsInv.Rows.Count, iv.Code).End(xlUp).Row
    Set InvIndex = New Collection
    For i = 2 To LastRowInv
        SKU = Trim$(CStr(wsInv.Cells(i, iv.Code).Value))
        If SKU <> "" Then
            If Not KeyExists(InvIndex, SKU) Then
                InvIndex.Add CStr(i), SKU
            ElseIf mapCol > 0 Then
                prevRow = CLng(InvIndex.Item(SKU))
                If IsMappedRow(wsInv, i, mapCol) And Not IsMappedRow(wsInv, prevRow, mapCol) Then
                    InvIndex.Remove SKU
                    InvIndex.Add CStr(i), SKU
                End If
            End If
            If iv.Loc > 0 Then
                locKey = SKU & "|" & UCase$(Trim$(CStr(wsInv.Cells(i, iv.Loc).Value)))
                If Not KeyExists(InvIndex, locKey) Then
                    InvIndex.Add CStr(i), locKey
                ElseIf mapCol > 0 Then
                    prevRow = CLng(InvIndex.Item(locKey))
                    If IsMappedRow(wsInv, i, mapCol) And Not IsMappedRow(wsInv, prevRow, mapCol) Then
                        InvIndex.Remove locKey
                        InvIndex.Add CStr(i), locKey
                    End If
                End If
            End If
        End If
    Next i
    stepName = "Build sort keys"
    Application.StatusBar = "Huasuer: " & stepName
    Set AllSKUs = New Collection
    sortCount = 0
    ReDim sortArray(1 To (LastRowStock + LastRowInv + 1))
    lastFoundSKU = ""
    For j = 2 To LastRowStock
        If s.StockType > 0 Then
            If Trim$(CStr(wsStock.Cells(j, s.StockType).Value)) = "" Then GoTo SkipSortStock
        End If
        SKU = Trim$(CStr(wsStock.Cells(j, s.ProductCode).Value))
        If SKU <> "" Then
            lastFoundSKU = SKU
        Else
            SKU = lastFoundSKU
        End If
        If SKU <> "" And Not KeyExists(AllSKUs, SKU) Then
            AllSKUs.Add True, SKU
            Category = ""
            If s.Category > 0 Then Category = Trim$(CStr(wsStock.Cells(j, s.Category).Value))
            Brand = ""
            If s.Brand > 0 Then Brand = Trim$(CStr(wsStock.Cells(j, s.Brand).Value))
            ProductName = ""
            If s.ProductName > 0 Then ProductName = Trim$(CStr(wsStock.Cells(j, s.ProductName).Value))
            mOrder = GetSortOrder(SKU, Category, Brand, SeqDict, MasterDict)
            Vol = ExtractVolume(ProductName)
            sortCount = sortCount + 1
            sortArray(sortCount) = mOrder & "|" & Format(Vol, "000000000.00") & "|" & SKU
        End If
SkipSortStock:
    Next j
    For i = 2 To LastRowInv
        SKU = Trim$(CStr(wsInv.Cells(i, iv.Code).Value))
        If SKU <> "" And Not KeyExists(AllSKUs, SKU) Then
            sStatus = Trim$(CStr(wsInv.Cells(i, InvStatusCol).Value))
            If UCase$(sStatus) = "ACTIVE" Then
                AllSKUs.Add True, SKU
                Category = ""
                If iv.Category > 0 Then Category = Trim$(CStr(wsInv.Cells(i, iv.Category).Value))
                Brand = ""
                If iv.Brand > 0 Then Brand = Trim$(CStr(wsInv.Cells(i, iv.Brand).Value))
                ProductName = Trim$(CStr(wsInv.Cells(i, 15).Value))
                mOrder = GetSortOrder(SKU, Category, Brand, SeqDict, MasterDict)
                Vol = ExtractVolume(ProductName)
                sortCount = sortCount + 1
                sortArray(sortCount) = mOrder & "|" & Format(Vol, "000000000.00") & "|" & SKU
            End If
        End If
    Next i
    stepName = "Sort"
    Application.StatusBar = "Huasuer: sorting " & sortCount & " SKUs..."
    If sortCount > 1 Then QuickSort sortArray, 1, sortCount
    stepName = "Write output rows"
    Set DictUsedSKU = New Collection
    OutputRow = 2
    For i = 1 To sortCount
        If i Mod 100 = 0 Then
            Application.StatusBar = "Huasuer: writing " & i & " / " & sortCount
            DoEvents
        End If
        SKU = Split(sortArray(i), "|")(2)
        If SKU <> "" And Not KeyExists(DictUsedSKU, SKU) Then
            If KeyExists(StockIndex, SKU) Then
                rowList = Split(CStr(StockIndex.Item(SKU)), "|")
                For k = LBound(rowList) To UBound(rowList)
                    j = CLng(rowList(k))
                    invRow = 0
                    If KeyExists(InvIndex, SKU) Then invRow = CLng(InvIndex.Item(SKU))
                    WriteStockRow wsStock, j, wsNew, OutputRow, s, wsInv, invRow
                    psStr = ApplyPackStatus(wsNew, OutputRow, SKU, DictSKUPack, DictPacksize, wsInv, invRow, cfCol)
                    invRowLoc = 0
                    locKey = SKU & "|" & UCase$(Trim$(CStr(wsStock.Cells(j, s.StockType).Value)))
                    If KeyExists(InvIndex, locKey) Then invRowLoc = CLng(InvIndex.Item(locKey))
                    If invRowLoc > 0 Then
                        WriteInvStatus wsInv, invRowLoc, wsNew, OutputRow, InvStatusCol, mapCol
                    Else
                        WriteInvStatus wsInv, invRow, wsNew, OutputRow, InvStatusCol, mapCol
                    End If
                    AdjustPO wsStock, j, wsNew, OutputRow, s, wsInv, invRowLoc, iv.Loc, psStr
                    RepackRow wsNew, OutputRow, psStr
                    If Not WriteBalance(wsNew, OutputRow, psStr) Then NoPackCount = NoPackCount + 1
                    OutputRow = OutputRow + 1
                Next k
                DictUsedSKU.Add True, SKU
            ElseIf KeyExists(InvIndex, SKU) Then
                invRow = CLng(InvIndex.Item(SKU))
                WriteInvRow wsInv, invRow, wsNew, OutputRow, iv
                psStr = ApplyPackStatus(wsNew, OutputRow, SKU, DictSKUPack, DictPacksize, wsInv, invRow, cfCol)
                WriteInvStatus wsInv, invRow, wsNew, OutputRow, InvStatusCol, mapCol
                RepackRow wsNew, OutputRow, psStr
                If Not WriteBalance(wsNew, OutputRow, psStr) Then NoPackCount = NoPackCount + 1
                If CheckZeroStockInInv(wsInv, invRow) Then
                    HighlightRed wsNew, OutputRow
                    RedCount = RedCount + 1
                End If
                OutputRow = OutputRow + 1
                DictUsedSKU.Add True, SKU
            End If
        End If
    Next i
    stepName = "Write leftover Stock rows"
    For i = 2 To LastRowStock
        SKU = Trim$(CStr(wsStock.Cells(i, s.ProductCode).Value))
        If SKU <> "" Then
            If Not KeyExists(DictUsedSKU, SKU) Then
                invRow = 0
                If KeyExists(InvIndex, SKU) Then invRow = CLng(InvIndex.Item(SKU))
                WriteStockRow wsStock, i, wsNew, OutputRow, s, wsInv, invRow
                psStr = ApplyPackStatus(wsNew, OutputRow, SKU, DictSKUPack, DictPacksize, wsInv, invRow, cfCol)
                invRowLoc = 0
                locKey = SKU & "|" & UCase$(Trim$(CStr(wsStock.Cells(i, s.StockType).Value)))
                If KeyExists(InvIndex, locKey) Then invRowLoc = CLng(InvIndex.Item(locKey))
                If invRowLoc > 0 Then
                    WriteInvStatus wsInv, invRowLoc, wsNew, OutputRow, InvStatusCol, mapCol
                Else
                    WriteInvStatus wsInv, invRow, wsNew, OutputRow, InvStatusCol, mapCol
                End If
                AdjustPO wsStock, i, wsNew, OutputRow, s, wsInv, invRowLoc, iv.Loc, psStr
                RepackRow wsNew, OutputRow, psStr
                If Not WriteBalance(wsNew, OutputRow, psStr) Then NoPackCount = NoPackCount + 1
                OutputRow = OutputRow + 1
                DictUsedSKU.Add True, SKU
            End If
        End If
    Next i
    stepName = "Write leftover Inventory rows"
    For i = 2 To LastRowInv
        SKU = Trim$(CStr(wsInv.Cells(i, iv.Code).Value))
        If SKU <> "" Then
            If Not KeyExists(DictUsedSKU, SKU) Then
                sStatus = Trim$(CStr(wsInv.Cells(i, InvStatusCol).Value))
                If UCase$(sStatus) = "ACTIVE" Then
                    WriteInvRow wsInv, i, wsNew, OutputRow, iv
                    psStr = ApplyPackStatus(wsNew, OutputRow, SKU, DictSKUPack, DictPacksize, wsInv, i, cfCol)
                    WriteInvStatus wsInv, i, wsNew, OutputRow, InvStatusCol, mapCol
                    RepackRow wsNew, OutputRow, psStr
                    If Not WriteBalance(wsNew, OutputRow, psStr) Then NoPackCount = NoPackCount + 1
                    If CheckZeroStockInInv(wsInv, i) Then
                        HighlightRed wsNew, OutputRow
                        RedCount = RedCount + 1
                    End If
                    OutputRow = OutputRow + 1
                    DictUsedSKU.Add True, SKU
                End If
            End If
        End If
    Next i
    stepName = "Format output"
    Application.StatusBar = "Huasuer: " & stepName
    LastRowNew = OutputRow - 1
    Application.ScreenUpdating = True
    FormatOutput wsNew, LastRowNew

    If hasUserLayout Then
        stepName = "Apply user column layout"
        Application.ScreenUpdating = False
        ApplyUserColumnLayout wsNew, LastRowNew, layoutArr
        Application.ScreenUpdating = True
    End If

    stepName = "Save output file"
    Application.StatusBar = "Huasuer: " & stepName
    SaveFile = macroWb.Path & sep & "Stock_Huasuer_Template_" & Format(Now, "yyyymmdd") & ".xlsx"
    wbNew.SaveAs SaveFile, xlOpenXMLWorkbook
    stepName = "Close files"
    wbNew.Close True: Set wbNew = Nothing
    wbStock.Close False: Set wbStock = Nothing
    wbSKU.Close False: Set wbSKU = Nothing
    wbInv.Close False: Set wbInv = Nothing
    wbSeq.Close False: Set wbSeq = Nothing
    Application.Calculation = oldCalc
    Application.EnableEvents = True
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Application.StatusBar = False
    MsgBox "Stock Processing complete (Success)" & vbCrLf & _
           "Rows: " & (LastRowNew - 1) & vbCrLf & _
           "Zero-stock rows (highlighted red): " & RedCount & vbCrLf & _
           "Rows with unreadable Packsize (no unit conversion): " & NoPackCount & vbCrLf & SaveFile, vbInformation
    Exit Sub
CleanExit:
    On Error Resume Next
    Application.Calculation = oldCalc
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.StatusBar = False
    If Not wbNew Is Nothing Then wbNew.Close False
    If Not wbStock Is Nothing Then wbStock.Close False
    If Not wbSKU Is Nothing Then wbSKU.Close False
    If Not wbInv Is Nothing Then wbInv.Close False
    If Not wbSeq Is Nothing Then wbSeq.Close False
    If Not errShown Then MsgBox "Macro stopped at step: " & stepName & vbCrLf & "Folder: " & macroWb.Path, vbExclamation
    Exit Sub
ErrHandler:
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    MsgBox "Error " & Err.Number & ": " & Err.Description & vbCrLf & vbCrLf & _
           "Step: " & stepName & vbCrLf & "Folder: " & macroWb.Path, vbCritical
    errShown = True
    Resume CleanExit
End Sub

Private Sub ApplyUserColumnLayout(ws As Worksheet, ByVal LastRow As Long, ByVal layoutArr As Variant)
    Dim i As Long, srcCol As Long, dstCol As Long, enabledFlag As Long, colW As Double
    Dim lbl As String, maxRow As Long
    maxRow = LastRow
    If maxRow < 2 Then maxRow = 2
    If ws.AutoFilterMode Then ws.AutoFilterMode = False

    ' Copy selected columns in user's chosen order into temporary columns 21..39 (preserving formats & colors)
    dstCol = 0
    For i = 1 To C_LAST
        srcCol = CLng(Num(layoutArr(i, 1)))
        enabledFlag = CLng(Num(layoutArr(i, 2)))
        colW = Num(layoutArr(i, 3))
        lbl = Trim$(CStr(layoutArr(i, 4)))
        If srcCol >= 1 And srcCol <= C_LAST And enabledFlag = 1 Then
            dstCol = dstCol + 1
            ws.Range(ws.Cells(1, srcCol), ws.Cells(maxRow, srcCol)).Copy _
                Destination:=ws.Cells(1, 20 + dstCol)
            If lbl <> "" Then ws.Cells(1, 20 + dstCol).Value = lbl
            If colW >= 4 And colW <= 80 Then ws.Columns(20 + dstCol).ColumnWidth = colW
        End If
    Next i
    Application.CutCopyMode = False
    If dstCol = 0 Then Exit Sub

    ' Delete original 1..20 columns so the reordered columns shift cleanly to 1..dstCol
    ws.Range(ws.Columns(1), ws.Columns(20)).Delete Shift:=xlToLeft
    On Error Resume Next
    ws.Range(ws.Cells(1, 1), ws.Cells(maxRow, dstCol)).AutoFilter
    On Error GoTo 0
End Sub

Private Sub WriteInvStatus(wsI As Worksheet, iRow As Long, wsT As Worksheet, tRow As Long, _
                           ByVal statCol As Long, ByVal mapCol As Long)
    If iRow <= 0 Then Exit Sub
    If statCol > 0 Then wsT.Cells(tRow, C_PSTAT).Value = Trim$(CStr(wsI.Cells(iRow, statCol).Value))
    If mapCol > 0 Then wsT.Cells(tRow, C_MAP).Value = Trim$(CStr(wsI.Cells(iRow, mapCol).Value))
End Sub
Private Function IsMappedRow(ws As Worksheet, r As Long, c As Long) As Boolean
    Dim v As String
    v = UCase$(Replace(Replace(Trim$(CStr(ws.Cells(r, c).Value)), "-", ""), " ", ""))
    IsMappedRow = (v = "MAPPED" Or v = "MAPP" Or v = "MAP")
End Function
Private Sub AdjustPO(wsS As Worksheet, sRow As Long, wsT As Worksheet, tRow As Long, s As SCols, _
                     wsInv As Worksheet, invRow As Long, invLocCol As Long, ByVal ps As String)
    Dim x As Double, y As Double, nT As Long
    Dim tPcs As Double, rPcs As Double, dPcs As Double, mPcs As Double, sPcs As Double
    Dim po As String, cs As Double, sh As Double, pc As Double, newPO As Double
    If invRow <= 0 Then Exit Sub
    If invLocCol > 0 And s.StockType > 0 Then
        If UCase$(Trim$(CStr(wsInv.Cells(invRow, invLocCol).Value))) <> _
           UCase$(Trim$(CStr(wsS.Cells(sRow, s.StockType).Value))) Then Exit Sub
    End If
    ParsePacksize ps, x, y, nT
    If y > x And x > 0 Then y = 0
    If x <= 0 Then x = Num(wsInv.Cells(invRow, INV_CF_COL).Value)
    If x <= 0 Then Exit Sub
    tPcs = Num(wsInv.Cells(invRow, INV_IN_CS).Value) * x _
         + Num(wsInv.Cells(invRow, INV_IN_SH).Value) * y _
         + Num(wsInv.Cells(invRow, INV_IN_PC).Value)
    If tPcs <= 0 Then Exit Sub
    rPcs = Num(wsS.Cells(sRow, DC_RCV_CS).Value) * x _
         + Num(wsS.Cells(sRow, DC_RCV_SH).Value) * y _
         + Num(wsS.Cells(sRow, DC_RCV_PC).Value)
    sPcs = Num(wsT.Cells(tRow, C_SCS).Value) * x _
         + Num(wsT.Cells(tRow, C_SSH).Value) * y _
         + Num(wsT.Cells(tRow, C_SPC).Value)
    mPcs = rPcs
    If mPcs > tPcs Then mPcs = tPcs
    If mPcs > sPcs Then mPcs = sPcs
    If mPcs < 0 Then mPcs = 0
    If mPcs > 0 Then
        sPcs = sPcs - mPcs
        cs = Int(sPcs / x): pc = sPcs - cs * x: sh = 0
        If y > 0 Then sh = Int(pc / y): pc = pc - sh * y
        wsT.Cells(tRow, C_SCS).Value = cs
        wsT.Cells(tRow, C_SSH).Value = sh
        wsT.Cells(tRow, C_SPC).Value = pc
        If Num(wsT.Cells(tRow, C_SVAL).Value) > 0 And Num(wsT.Cells(tRow, C_PRICE).Value) > 0 Then
            wsT.Cells(tRow, C_SVAL).Value = Num(wsT.Cells(tRow, C_SVAL).Value) - mPcs * Num(wsT.Cells(tRow, C_PRICE).Value)
            If Num(wsT.Cells(tRow, C_SVAL).Value) < 0 Then wsT.Cells(tRow, C_SVAL).Value = 0
        End If
    End If
    po = CStr(wsT.Cells(tRow, C_PO).Value)
    dPcs = TriplePart(po, 1) * x + TriplePart(po, 2) * y + TriplePart(po, 3)
    newPO = tPcs
    If dPcs > newPO Then newPO = dPcs
    cs = Int(newPO / x): pc = newPO - cs * x: sh = 0
    If y > 0 Then sh = Int(pc / y): pc = pc - sh * y
    wsT.Cells(tRow, C_PO).Value = Triple(cs, sh, pc)
End Sub
Private Function GetSortOrder(ByVal SKU As String, ByVal Category As String, ByVal Brand As String, _
                              SeqDict As Collection, MasterDict As Collection) As String
    Dim lKey As String, cKey As String
    If KeyExists(SeqDict, SKU) Then
        GetSortOrder = CStr(SeqDict.Item(SKU))
        Exit Function
    End If
    lKey = Trim$(UCase$(Category)) & "|" & Trim$(UCase$(Brand))
    cKey = Trim$(UCase$(Category)) & "|"
    If KeyExists(MasterDict, lKey) Then
        GetSortOrder = "B" & CStr(MasterDict.Item(lKey))
    ElseIf KeyExists(MasterDict, cKey) Then
        GetSortOrder = "B" & CStr(MasterDict.Item(cKey))
    Else
        GetSortOrder = "B9999999"
    End If
End Function
Private Function OpenWB(fullPath As String) As Workbook
    Dim fnames As Variant, ok As Boolean
    If Dir(fullPath) = "" Then
        MsgBox "File not found:" & vbCrLf & fullPath & vbCrLf & vbCrLf & _
               "Check the file name and put it in the same folder as this macro workbook.", vbCritical
        Exit Function
    End If
    #If Mac Then
        #If MAC_OFFICE_VERSION >= 15 Then
            fnames = Array(fullPath)
            ok = GrantAccessToMultipleFiles(fnames)
            If Not ok Then
                MsgBox "Excel was not granted access to this file:" & vbCrLf & fullPath, vbCritical
                Exit Function
            End If
        #End If
    #End If
    Set OpenWB = Workbooks.Open(fullPath)
End Function
Private Function OpenWBAny(ByVal folderPath As String, ByVal nameList As String) As Workbook
    Dim parts() As String, k As Long, f As String
    parts = Split(nameList, "|")
    For k = LBound(parts) To UBound(parts)
        f = ""
        On Error Resume Next
        f = Dir(folderPath & parts(k))
        On Error GoTo 0
        If f <> "" Then
            Set OpenWBAny = OpenWB(folderPath & parts(k))
            Exit Function
        End If
    Next k
    MsgBox "File not found. Expected one of:" & vbCrLf & _
           Replace(nameList, "|", vbCrLf) & vbCrLf & vbCrLf & "Folder: " & folderPath, vbCritical
End Function
Private Function GetSheetAny(wb As Workbook, ByVal nameList As String) As Worksheet
    Dim parts() As String, k As Long
    parts = Split(nameList, "|")
    On Error Resume Next
    For k = LBound(parts) To UBound(parts)
        Set GetSheetAny = wb.Sheets(parts(k))
        If Not GetSheetAny Is Nothing Then Exit Function
    Next k
    On Error GoTo 0
    Set GetSheetAny = wb.Sheets(1)
End Function
Private Sub BuildHeaders(ws As Worksheet)
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    ws.Cells.Clear
    ws.Cells.Interior.ColorIndex = xlNone
    ws.Columns(C_PO).NumberFormat = "@"
    ws.Columns(C_SO).NumberFormat = "@"
    ws.Cells(1, C_LOC).Value = "Storage Location"
    ws.Cells(1, C_BRAND).Value = "Brand"
    ws.Cells(1, C_ART).Value = "Article No"
    ws.Cells(1, C_DESC).Value = "Article Description"
    ws.Cells(1, C_PACK).Value = "Packsize"
    ws.Cells(1, C_SCS).Value = "Stock Quantity (CS)"
    ws.Cells(1, C_SSH).Value = "Stock Quantity (SH)"
    ws.Cells(1, C_SPC).Value = "Stock Quantity (PC)"
    ws.Cells(1, C_SVAL).Value = "Stock Value"
    ws.Cells(1, C_PO).Value = "PO Qty"
    ws.Cells(1, C_SO).Value = "Open SO Quantity"
    ws.Cells(1, C_BCS).Value = "Balance Quantity (CS)"
    ws.Cells(1, C_BSH).Value = "Balance Quantity (SH)"
    ws.Cells(1, C_BPC).Value = "Balance Quantity (PC)"
    ws.Cells(1, C_PRICE).Value = "MOVING AVERAGE PRICE(CS)"
    ws.Cells(1, C_STATUS).Value = "Status"
    ws.Cells(1, C_CAT).Value = "CATEGORY DESC"
    ws.Cells(1, C_PSTAT).Value = "Product Status"
    ws.Cells(1, C_MAP).Value = "Mapp / Un-mapp"
End Sub
Private Sub WriteStockRow(wsS As Worksheet, sRow As Long, wsT As Worksheet, tRow As Long, _
                          s As SCols, wsInv As Worksheet, invRow As Long)
    Dim addCS As Double, addSH As Double, addPC As Double
    Dim poCS As Double, poSH As Double, poPC As Double
    Dim soCS As Double, soSH As Double, soPC As Double
    If invRow > 0 And ADD_INV_TRANSIT Then
        addCS = Num(wsInv.Cells(invRow, INV_IN_CS).Value)
        addSH = Num(wsInv.Cells(invRow, INV_IN_SH).Value)
        addPC = Num(wsInv.Cells(invRow, INV_IN_PC).Value)
    End If
    If s.StockType > 0 Then wsT.Cells(tRow, C_LOC).Value = wsS.Cells(sRow, s.StockType).Value
    If s.Brand > 0 Then wsT.Cells(tRow, C_BRAND).Value = wsS.Cells(sRow, s.Brand).Value
    wsT.Cells(tRow, C_ART).NumberFormat = "@"
    wsT.Cells(tRow, C_ART).Value = wsS.Cells(sRow, s.ProductCode).Text
    wsT.Cells(tRow, C_DESC).Value = CleanItemName( _
            CStr(wsS.Cells(sRow, s.ProductName).Value), wsS.Cells(sRow, s.ProductCode).Text)
    wsT.Cells(tRow, C_SCS).Value = Num(wsS.Cells(sRow, s.OpenCS).Value)
    wsT.Cells(tRow, C_SSH).Value = Num(wsS.Cells(sRow, s.OpenSH).Value)
    wsT.Cells(tRow, C_SPC).Value = Num(wsS.Cells(sRow, s.OpenPC).Value)
    If s.StockValue > 0 Then wsT.Cells(tRow, C_SVAL).Value = Num(wsS.Cells(sRow, s.StockValue).Value)
    If ADD_STOCK_IN Then
        poCS = Num(wsS.Cells(sRow, s.inCS).Value) + addCS
        poSH = Num(wsS.Cells(sRow, s.inSH).Value) + addSH
        poPC = Num(wsS.Cells(sRow, s.inPC).Value) + addPC
    Else
        poCS = addCS: poSH = addSH: poPC = addPC
    End If
    soCS = Num(wsS.Cells(sRow, s.AllocCS).Value)
    soSH = Num(wsS.Cells(sRow, s.AllocSH).Value)
    soPC = Num(wsS.Cells(sRow, s.AllocPC).Value)
    wsT.Cells(tRow, C_PO).Value = Triple(poCS, poSH, poPC)
    wsT.Cells(tRow, C_SO).Value = Triple(soCS, soSH, soPC)
    If s.MovAvg > 0 Then wsT.Cells(tRow, C_PRICE).Value = Num(wsS.Cells(sRow, s.MovAvg).Value)
    If s.Category > 0 Then wsT.Cells(tRow, C_CAT).Value = wsS.Cells(sRow, s.Category).Value
End Sub
Private Sub WriteInvRow(wsI As Worksheet, iRow As Long, wsT As Worksheet, tRow As Long, iv As ICols)
    If iv.Loc > 0 Then wsT.Cells(tRow, C_LOC).Value = wsI.Cells(iRow, iv.Loc).Value
    If iv.Brand > 0 Then wsT.Cells(tRow, C_BRAND).Value = wsI.Cells(iRow, iv.Brand).Value
    wsT.Cells(tRow, C_ART).NumberFormat = "@"
    wsT.Cells(tRow, C_ART).Value = wsI.Cells(iRow, iv.Code).Text
    wsT.Cells(tRow, C_DESC).Value = CleanItemName(CStr(wsI.Cells(iRow, 15).Value), wsI.Cells(iRow, iv.Code).Text)
    wsT.Cells(tRow, C_SCS).Value = Num(wsI.Cells(iRow, 20).Value)
    wsT.Cells(tRow, C_SSH).Value = Num(wsI.Cells(iRow, 7).Value)
    wsT.Cells(tRow, C_SPC).Value = Num(wsI.Cells(iRow, 8).Value)
    wsT.Cells(tRow, C_SVAL).Value = Num(wsI.Cells(iRow, 30).Value)
    wsT.Cells(tRow, C_PO).Value = Triple(Num(wsI.Cells(iRow, 26).Value), _
                                         Num(wsI.Cells(iRow, 27).Value), _
                                         Num(wsI.Cells(iRow, 28).Value))
    wsT.Cells(tRow, C_SO).Value = Triple(Num(wsI.Cells(iRow, 23).Value), _
                                         Num(wsI.Cells(iRow, 24).Value), _
                                         Num(wsI.Cells(iRow, 25).Value))
    wsT.Cells(tRow, C_PRICE).Value = Num(wsI.Cells(iRow, 29).Value)
    If iv.Category > 0 Then wsT.Cells(tRow, C_CAT).Value = wsI.Cells(iRow, iv.Category).Value
End Sub
Private Sub RepackRow(wsT As Worksheet, tRow As Long, ps As String)
    Dim x As Double, y As Double, nT As Long
    Dim inCS As Double, inSH As Double, inPC As Double
    Dim outCS As Double, outSH As Double, outPC As Double
    ParsePacksize ps, x, y, nT
    If y > x And x > 0 Then y = 0
    If x <= 0 Then Exit Sub
    inCS = Num(wsT.Cells(tRow, C_SCS).Value)
    inSH = Num(wsT.Cells(tRow, C_SSH).Value)
    inPC = Num(wsT.Cells(tRow, C_SPC).Value)
    RepackValues x, y, inCS, inSH, inPC, outCS, outSH, outPC
    wsT.Cells(tRow, C_SCS).Value = outCS
    wsT.Cells(tRow, C_SSH).Value = outSH
    wsT.Cells(tRow, C_SPC).Value = outPC
    inCS = TriplePart(CStr(wsT.Cells(tRow, C_PO).Value), 1)
    inSH = TriplePart(CStr(wsT.Cells(tRow, C_PO).Value), 2)
    inPC = TriplePart(CStr(wsT.Cells(tRow, C_PO).Value), 3)
    RepackValues x, y, inCS, inSH, inPC, outCS, outSH, outPC
    wsT.Cells(tRow, C_PO).Value = Triple(outCS, outSH, outPC)
    inCS = TriplePart(CStr(wsT.Cells(tRow, C_SO).Value), 1)
    inSH = TriplePart(CStr(wsT.Cells(tRow, C_SO).Value), 2)
    inPC = TriplePart(CStr(wsT.Cells(tRow, C_SO).Value), 3)
    RepackValues x, y, inCS, inSH, inPC, outCS, outSH, outPC
    wsT.Cells(tRow, C_SO).Value = Triple(outCS, outSH, outPC)
End Sub
Private Sub RepackValues(ByVal x As Double, ByVal y As Double, _
                         ByVal inCS As Double, ByVal inSH As Double, ByVal inPC As Double, _
                         ByRef outCS As Double, ByRef outSH As Double, ByRef outPC As Double)
    Dim tot As Double, sg As Double, a As Double
    tot = (inCS * x) + (inSH * y) + inPC
    sg = Sgn(tot): a = Abs(tot)
    If x > 0 And y > 0 Then
        outCS = sg * Int(a / x)
        outSH = sg * Int((a - Int(a / x) * x) / y)
        outPC = sg * (a - Int(a / y) * y)
    ElseIf x > 0 And y = 0 Then
        outCS = sg * Int(a / x)
        outSH = 0
        outPC = sg * (a - Int(a / x) * x)
    Else
        outCS = inCS: outSH = inSH: outPC = inPC
    End If
End Sub
Private Function WriteBalance(wsT As Worksheet, tRow As Long, ps As String) As Boolean
    Dim x As Double, y As Double, nT As Long
    Dim netCS As Double, netSH As Double, netPC As Double
    Dim tot As Double, sg As Double, a As Double
    Dim bCS As Double, bSH As Double, bPC As Double
    ParsePacksize ps, x, y, nT
    If y > x And x > 0 Then y = 0
    netCS = TripleNet(wsT, tRow, C_SCS, 1)
    netSH = TripleNet(wsT, tRow, C_SSH, 2)
    netPC = TripleNet(wsT, tRow, C_SPC, 3)
    If x > 0 And y > 0 Then
        tot = netCS * x + netSH * y + netPC
        sg = Sgn(tot): a = Abs(tot)
        bCS = sg * Int(a / x)
        bSH = sg * Int((a - Int(a / x) * x) / y)
        bPC = sg * (a - Int(a / y) * y)
        WriteBalance = True
    ElseIf x > 0 And y = 0 And netSH = 0 Then
        tot = netCS * x + netPC
        sg = Sgn(tot): a = Abs(tot)
        bCS = sg * Int(a / x)
        bSH = 0
        bPC = sg * (a - Int(a / x) * x)
        WriteBalance = True
    Else
        bCS = netCS: bSH = netSH: bPC = netPC
        WriteBalance = False
    End If
    wsT.Cells(tRow, C_BCS).Value = bCS
    wsT.Cells(tRow, C_BSH).Value = bSH
    wsT.Cells(tRow, C_BPC).Value = bPC
End Function
Private Function TripleNet(wsT As Worksheet, tRow As Long, stockCol As Long, part As Long) As Double
    TripleNet = Num(wsT.Cells(tRow, stockCol).Value) _
              + TriplePart(CStr(wsT.Cells(tRow, C_PO).Value), part) _
              - TriplePart(CStr(wsT.Cells(tRow, C_SO).Value), part)
End Function
Private Function Triple(ByVal a As Double, ByVal b As Double, ByVal c As Double) As String
    Triple = Format$(a, "0") & "/" & Format$(b, "0") & "/" & Format$(c, "0")
End Function
Private Function TriplePart(ByVal sTriple As String, ByVal part As Long) As Double
    Dim p() As String
    If InStr(sTriple, "/") = 0 Then Exit Function
    p = Split(sTriple, "/")
    If part - 1 > UBound(p) Then Exit Function
    If IsNumeric(p(part - 1)) Then TriplePart = CDbl(p(part - 1))
End Function
Private Sub ParsePacksize(ByVal ps As String, ByRef PcPerCS As Double, _
                          ByRef PcPerSH As Double, Optional ByRef nTiers As Long)
    Dim parts() As String, nums() As Double, hasUnit() As Boolean
    Dim i As Long, n As Long, k As Long
    Dim sPart As String, numStr As String, ch As String, tailTxt As String
    PcPerCS = 0: PcPerSH = 0: nTiers = 0
    ps = Trim$(ps)
    If ps = "" Then Exit Sub
    ps = Replace(ps, ChrW(215), "X")
    ps = Replace(ps, "*", "X")
    ps = Replace(ps, "x", "X")
    parts = Split(ps, "X")
    ReDim nums(0 To UBound(parts))
    ReDim hasUnit(0 To UBound(parts))
    n = -1
    For i = 0 To UBound(parts)
        sPart = Trim$(parts(i))
        numStr = ""
        For k = 1 To Len(sPart)
            ch = Mid$(sPart, k, 1)
            If ch Like "#" Then
                numStr = numStr & ch
            ElseIf ch = "." And numStr <> "" Then
                numStr = numStr & ch
            Else
                Exit For
            End If
        Next k
        If numStr <> "" Then
            If IsNumeric(numStr) Then
                n = n + 1
                nums(n) = CDbl(numStr)
                tailTxt = Trim$(Mid$(sPart, Len(numStr) + 1))
                hasUnit(n) = (tailTxt <> "" And Not IsCountWord(tailTxt))
            End If
        End If
    Next i
    If n < 0 Then Exit Sub
    If n >= 2 Then
        n = n - 1
    ElseIf n = 1 Then
        If hasUnit(1) Then n = 0
    End If
    nTiers = n + 1
    If n = 0 Then
        PcPerCS = nums(0)
        PcPerSH = 0
    Else
        PcPerSH = nums(n)
        PcPerCS = 1
        For i = 0 To n
            PcPerCS = PcPerCS * nums(i)
        Next i
    End If
    If PcPerCS < 0 Then PcPerCS = 0
    If PcPerSH < 0 Then PcPerSH = 0
End Sub
Private Function IsUsablePack(ByVal ps As String) As Boolean
    Dim x As Double, y As Double, nT As Long
    If Trim$(ps) = "" Then Exit Function
    ParsePacksize ps, x, y, nT
    IsUsablePack = (nT >= 2 And x > 0 And y > 0 And y <= x)
End Function
Private Function PackCS(ByVal ps As String) As Double
    Dim x As Double, y As Double, nT As Long
    ParsePacksize ps, x, y, nT
    PackCS = x
End Function
Private Function PackFromText(ByVal sText As String) As String
    Dim s As String, i As Long, ch As String
    Dim cur As String, best As String, xCnt As Long, bestX As Long
    s = Replace(sText, ChrW(215), "X")
    s = Replace(s, "*", "X")
    s = UCase$(s)
    For i = 1 To Len(s) + 1
        If i <= Len(s) Then ch = Mid$(s, i, 1) Else ch = " "
        If ch Like "#" Or ch = "." Or ch = "X" Then
            cur = cur & ch
            If ch = "X" Then xCnt = xCnt + 1
        Else
            If xCnt >= 1 And xCnt > bestX Then
                bestX = xCnt
                best = cur
            End If
            cur = "": xCnt = 0
        End If
    Next i
    Do While Len(best) > 0
        If Right$(best, 1) = "X" Then best = Left$(best, Len(best) - 1) Else Exit Do
    Loop
    Do While Len(best) > 0
        If Left$(best, 1) = "X" Then best = Mid$(best, 2) Else Exit Do
    Loop
    PackFromText = best
End Function
Private Function IsCountWord(ByVal sTail As String) As Boolean
    Dim u As Variant, w As String
    w = LCase$(Trim$(sTail))
    If w = "" Then Exit Function
    For Each u In Array("pcs", "pc", "sachet", "tube", "bottle", "blister", "tab", "cap")
        If Left$(w, Len(CStr(u))) = LCase$(CStr(u)) Then
            IsCountWord = True
            Exit Function
        End If
    Next u
End Function
Private Function ApplyPackStatus(wsT As Worksheet, tRow As Long, SKU As String, _
                                 DictSKUPack As Collection, DictPacksize As Collection, _
                                 Optional wsInv As Worksheet = Nothing, Optional ByVal invRow As Long = 0, _
                                 Optional ByVal cfCol As Long = INV_CF_COL) As String
    Dim ps As String, psA As String, psB As String, psInv As String, psN As String
    Dim vOne As Double
    If KeyExists(DictSKUPack, SKU) Then psA = Trim$(CStr(DictSKUPack.Item(SKU)))
    If KeyExists(DictPacksize, SKU) Then psB = Trim$(CStr(DictPacksize.Item(SKU)))
    If psA = "" And psB = "" And Not wsInv Is Nothing And invRow > 0 And cfCol > 0 Then
        psInv = Trim$(CStr(wsInv.Cells(invRow, cfCol).Value))
        If psInv = "0" Then psInv = ""
    End If
    psN = PackFromText(CStr(wsT.Cells(tRow, C_DESC).Value))
    If IsUsablePack(psA) Then
        ps = psA
    ElseIf IsUsablePack(psB) Then
        ps = psB
    Else
        vOne = 0
        If psA <> "" Then vOne = PackCS(psA)
        If vOne <= 0 And psB <> "" Then vOne = PackCS(psB)
        If vOne <= 0 And psInv <> "" Then vOne = PackCS(psInv)
        If vOne > 0 And IsUsablePack(psN) Then
            If Abs(PackCS(psN) - vOne) < 1E-06 Then ps = psN
        End If
        If ps = "" Then
            If psA <> "" Then
                ps = psA
            ElseIf psB <> "" Then
                ps = psB
            ElseIf psInv <> "" Then
                ps = psInv
            End If
        End If
    End If
    If psA <> "" Then
        wsT.Cells(tRow, C_PACK).Value = psA
    ElseIf psB <> "" Then
        wsT.Cells(tRow, C_PACK).Value = psB
    ElseIf psInv <> "" Then
        wsT.Cells(tRow, C_PACK).Value = psInv
    Else
        wsT.Cells(tRow, C_PACK).Value = ps
    End If
    wsT.Cells(tRow, C_STATUS).Value = "Active"
    ApplyPackStatus = ps
End Function
Private Sub FormatOutput(ws As Worksheet, LastRow As Long)
    Dim c As Long, dataLastRow As Long
    dataLastRow = LastRow
    If dataLastRow < 2 Then dataLastRow = 2
    With ws.Range(ws.Cells(1, 1), ws.Cells(1, C_LAST))
        .Font.Name = "Calibri"
        .Font.Size = 11
        .Font.Bold = True
        .Interior.Color = RGB(217, 217, 217)
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlBottom
        .WrapText = True
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(0, 0, 0)
        .Borders.Weight = xlThin
    End With
    ws.Rows(1).RowHeight = 42
    If LastRow >= 2 Then
        With ws.Range(ws.Cells(2, 1), ws.Cells(LastRow, C_LAST))
            .Borders.LineStyle = xlContinuous
            .Borders.Color = RGB(191, 191, 191)
            .Borders.Weight = xlHairline
            .VerticalAlignment = xlCenter
        End With
        ws.Range(ws.Cells(2, C_SCS), ws.Cells(LastRow, C_SPC)).NumberFormat = "#,##0;-#,##0;0"
        ws.Range(ws.Cells(2, C_BCS), ws.Cells(LastRow, C_BPC)).NumberFormat = "#,##0;-#,##0;0"
        ws.Range(ws.Cells(2, C_SVAL), ws.Cells(LastRow, C_SVAL)).NumberFormat = "#,##0.00;-#,##0.00;-"
        ws.Range(ws.Cells(2, C_PRICE), ws.Cells(LastRow, C_PRICE)).NumberFormat = "#,##0.00;-#,##0.00;-"
        ws.Range(ws.Cells(2, C_PO), ws.Cells(LastRow, C_SO)).HorizontalAlignment = xlCenter
        ws.Range(ws.Cells(2, C_LOC), ws.Cells(LastRow, C_DESC)).HorizontalAlignment = xlLeft
        ws.Range(ws.Cells(2, C_PSTAT), ws.Cells(LastRow, C_MAP)).HorizontalAlignment = xlCenter
    End If
    ws.Columns.AutoFit
    For c = 1 To C_LAST
        If ws.Columns(c).ColumnWidth > 30 Then ws.Columns(c).ColumnWidth = 30
        If ws.Columns(c).ColumnWidth < 8 Then ws.Columns(c).ColumnWidth = 8
    Next c
    ws.Columns(C_DESC).ColumnWidth = 42
    On Error Resume Next
    ws.Parent.Activate
    ws.Activate
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    ws.Range(ws.Cells(1, 1), ws.Cells(dataLastRow, C_LAST)).AutoFilter
    ActiveWindow.FreezePanes = False
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = True
    ws.Range("A2").Select
    On Error GoTo 0
End Sub
Private Sub HighlightRed(wsT As Worksheet, tRow As Long)
    With wsT.Range(wsT.Cells(tRow, 1), wsT.Cells(tRow, C_LAST))
        .Interior.Color = RED_FILL
        .Font.Color = RED_FONT
        .Font.Bold = True
    End With
End Sub
Private Function CleanItemName(rawName As String, prodCode As String) As String
    Dim s As String, tail As String, seps As String
    Dim p As Long, n As Long, ch As String
    seps = " -_:.|/" & vbTab
    s = Trim$(rawName)
    If s = "" Then Exit Function
    prodCode = Trim$(prodCode)
    If prodCode <> "" Then
        If Len(s) > Len(prodCode) Then
            If StrComp(Left$(s, Len(prodCode)), prodCode, vbTextCompare) = 0 Then
                s = Mid$(s, Len(prodCode) + 1)
            End If
        End If
    End If
    Do While Len(s) > 0
        If Mid$(s, 1, 1) Like "#" Then s = Mid$(s, 2) Else Exit Do
    Loop
    Do While Len(s) > 0
        If InStr(seps, Left$(s, 1)) > 0 Then s = Mid$(s, 2) Else Exit Do
    Loop
    Do
        s = RTrim$(s)
        If Len(s) = 0 Then Exit Do
        n = 0
        For p = Len(s) To 1 Step -1
            ch = Mid$(s, p, 1)
            If InStr("0123456789., ", ch) > 0 Then n = n + 1 Else Exit For
        Next p
        If n = 0 Then Exit Do
        tail = Right$(s, n)
        If InStr(tail, ".") > 0 Then s = Left$(s, Len(s) - n) Else Exit Do
    Loop
    Do While Len(s) > 0
        If InStr(seps, Right$(s, 1)) > 0 Then s = Left$(s, Len(s) - 1) Else Exit Do
    Loop
    CleanItemName = Trim$(s)
End Function
Private Function Num(v As Variant) As Double
    If IsNumeric(v) Then Num = CDbl(v) Else Num = 0
End Function
Private Function KeyExists(col As Collection, Key As String) As Boolean
    Dim v As Variant
    On Error Resume Next
    v = col.Item(Key)
    KeyExists = (Err.Number = 0)
    Err.Clear
    On Error GoTo 0
End Function
Function FindColumn(ws As Worksheet, HeaderName As String) As Long
    Dim LastCol As Long, i As Long
    LastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    For i = 1 To LastCol
        If Trim$(UCase$(CStr(ws.Cells(1, i).Value))) = Trim$(UCase$(HeaderName)) Then
            FindColumn = i
            Exit Function
        End If
    Next i
    FindColumn = 0
End Function
Function FindColumnAny(ws As Worksheet, HeaderList As String) As Long
    Dim parts() As String, k As Long, c As Long
    parts = Split(HeaderList, "|")
    For k = LBound(parts) To UBound(parts)
        c = FindColumn(ws, parts(k))
        If c > 0 Then
            FindColumnAny = c
            Exit Function
        End If
    Next k
    FindColumnAny = 0
End Function
Private Function CheckZeroStockInInv(wsI As Worksheet, iRow As Long) As Boolean
    If iRow <= 0 Then Exit Function
    CheckZeroStockInInv = (Num(wsI.Cells(iRow, 20).Value) = 0 And _
                           Num(wsI.Cells(iRow, 21).Value) = 0 And _
                           Num(wsI.Cells(iRow, 22).Value) = 0 And _
                           Num(wsI.Cells(iRow, 26).Value) = 0 And _
                           Num(wsI.Cells(iRow, 27).Value) = 0 And _
                           Num(wsI.Cells(iRow, 28).Value) = 0)
End Function
Private Function ExtractVolume(ByVal sName As String) As Double
    Dim i As Long, endPos As Long, ch As String
    Dim numStr As String, unitStr As String
    Dim v As Double
    sName = LCase$(Replace(sName, " ", ""))
    For i = Len(sName) To 1 Step -1
        ch = Mid$(sName, i, 1)
        If ch Like "#" Or ch = "." Then
            If endPos = 0 Then endPos = i
            numStr = ch & numStr
        ElseIf endPos > 0 Then
            Exit For
        End If
    Next i
    If numStr = "" Then Exit Function
    If Not IsNumeric(numStr) Then Exit Function
    v = CDbl(numStr)
    unitStr = Mid$(sName, endPos + 1, 5)
    If Left$(unitStr, 2) = "kg" Or Left$(unitStr, 1) = "l" Then v = v * 1000
    ExtractVolume = v
End Function
Private Sub QuickSort(ByRef arr() As String, ByVal first As Long, ByVal last As Long)
    Dim pivot As String, temp As String
    Dim i As Long, j As Long
    If first >= last Then Exit Sub
    pivot = arr((first + last) \ 2)
    i = first
    j = last
    Do While i <= j
        Do While StrComp(arr(i), pivot, vbTextCompare) < 0 And i < last
            i = i + 1
        Loop
        Do While StrComp(arr(j), pivot, vbTextCompare) > 0 And j > first
            j = j - 1
        Loop
        If i <= j Then
            temp = arr(i): arr(i) = arr(j): arr(j) = temp
            i = i + 1
            j = j - 1
        End If
    Loop
    If first < j Then QuickSort arr, first, j
    If i < last Then QuickSort arr, i, last
End Sub
