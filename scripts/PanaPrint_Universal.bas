Attribute VB_Name = "PanaPrint"
Option Explicit

Private Const SH As String = "pana"
Private Const DEFAULT_R1 As Long = 11
Private Const DEFAULT_R2 As Long = 310
Private Const DEFAULT_HELPER_COL As String = "P"
Private Const DEFAULT_MSG_COL As String = "W"
Private Const DEFAULT_PRINT_AREA As String = "$A$1:$L$327"
Private Const DEFAULT_CLEAR As String = "J11:J310,K11:K310,L11:L310,D315:D323,I317:I318,I323,L314:L318"

Private Function FindCfgCol(ws As Worksheet) As Long
    Dim c As Long
    For c = 15 To 60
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
        v = Trim(CStr(ws.Cells(rowIdx, c).Value))
        If v <> "" Then
            CfgStr = v
            Exit Function
        End If
    End If
    CfgStr = fallback
End Function

Private Function CfgLng(ws As Worksheet, rowIdx As Long, fallback As Long) As Long
    Dim s As String
    s = CfgStr(ws, rowIdx, CStr(fallback))
    If IsNumeric(s) Then CfgLng = CLng(s) Else CfgLng = fallback
End Function

Private Sub PanaPageSetup(ws As Worksheet)
    Dim area As String, orient As String
    area = CfgStr(ws, 6, DEFAULT_PRINT_AREA)
    orient = LCase(CfgStr(ws, 7, "landscape"))
    On Error Resume Next
#If Not Mac Then
    Application.PrintCommunication = False
#End If
    With ws.PageSetup
        .PaperSize = xlPaperA4
        If orient = "portrait" Then
            .Orientation = xlPortrait
        Else
            .Orientation = xlLandscape
        End If
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .PrintArea = area
        .PrintTitleRows = "$9:$10"
        .CenterHorizontally = True
        .TopMargin = 28: .BottomMargin = 28
        .LeftMargin = 20: .RightMargin = 20
    End With
#If Not Mac Then
    Application.PrintCommunication = True
#End If
    On Error GoTo 0
End Sub

Private Function PanaDialog(ws As Worksheet) As Boolean
    Dim ok As Boolean
    ws.Activate
    On Error Resume Next
#If Mac Then
    ok = Application.Dialogs(xlDialogPrint).Show
#Else
    Application.CommandBars.ExecuteMso "FilePrint"
    If Err.Number <> 0 Then
        Err.Clear
        ok = Application.Dialogs(xlDialogPrint).Show
    Else
        ok = True
    End If
#End If
    Err.Clear
    On Error GoTo 0
    PanaDialog = ok
End Function

Private Sub PanaTrim(ws As Worksheet, r1 As Long, r2 As Long, helperCol As String)
    Dim n As Long
    ws.Rows(r1 & ":" & r2).Hidden = False
    n = Application.WorksheetFunction.Count(ws.Range(helperCol & r1 & ":" & helperCol & r2))
    If n < (r2 - r1 + 1) Then ws.Rows(r1 + n & ":" & r2).Hidden = True
End Sub

Private Sub PanaUntrim(ws As Worksheet, r1 As Long, r2 As Long)
    ws.Rows(r1 & ":" & r2).Hidden = False
End Sub

Sub PrintPana()
    Dim ws As Worksheet
    Dim r1 As Long, r2 As Long
    Dim helperCol As String, msgCol As String
    Set ws = ActiveWorkbook.Worksheets(SH)
    r1 = CfgLng(ws, 2, DEFAULT_R1)
    r2 = CfgLng(ws, 3, DEFAULT_R2)
    helperCol = CfgStr(ws, 4, DEFAULT_HELPER_COL)
    msgCol = CfgStr(ws, 5, DEFAULT_MSG_COL)
    If Trim(CStr(ws.Range("C5").Value)) = "" Then
#If Mac Then
        MsgBox "Please select a driver in cell C5 first.", vbExclamation
#Else
        MsgBox ws.Range(msgCol & "2").Value, vbExclamation
#End If
        Exit Sub
    End If
    PanaPageSetup ws
    PanaTrim ws, r1, r2, helperCol
    PanaDialog ws
    PanaUntrim ws, r1, r2
End Sub

Sub ClearPayments()
    Dim ws As Worksheet
    Dim msgCol As String, clearList As String
    Dim parts() As String
    Dim i As Long
    Dim ans As VbMsgBoxResult
    Set ws = ActiveWorkbook.Worksheets(SH)
    msgCol = CfgStr(ws, 5, DEFAULT_MSG_COL)
    clearList = CfgStr(ws, 8, DEFAULT_CLEAR)
#If Mac Then
    ans = MsgBox("Clear all manual payment inputs?", vbYesNo + vbQuestion)
#Else
    ans = MsgBox(ws.Range(msgCol & "5").Value, vbYesNo + vbQuestion)
#End If
    If ans = vbYes Then
        parts = Split(clearList, ",")
        On Error Resume Next
        For i = LBound(parts) To UBound(parts)
            If Trim(parts(i)) <> "" Then ws.Range(Trim(parts(i))).ClearContents
        Next i
        On Error GoTo 0
    End If
End Sub
