import ExcelJS from 'exceljs';
import { TRAN_HEADERS, OUTLET_HEADERS } from './templateConfig.js';

export function colLetter(num) {
  let s = '';
  let n = num;
  while (n > 0) {
    const r = (n - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

export function computeLayout(config) {
  const activeCols = config.columns.filter((c) => c.enabled);
  const cols = activeCols.map((c, idx) => ({
    ...c,
    colIndex: idx + 1,
    colLetter: colLetter(idx + 1),
  }));

  const byId = Object.fromEntries(cols.map((c) => [c.id, c]));
  const maxRows = Math.max(10, Math.min(2000, Number(config.maxRows) || 300));
  const sourceRows = Math.max(100, Math.min(20000, Number(config.sourceRows) || 5000));
  const outletRows = Math.max(100, Math.min(50000, Number(config.outletRows) || 10000));

  const dataStartRow = 11;
  const dataEndRow = dataStartRow + maxRows - 1;
  const totalRow = dataEndRow + 1;
  const statusRow = totalRow + 1;
  const footerStartRow = statusRow + 1;

  // Match print width tightly to the user's active table columns (min 6 cols) so there is zero wasted paper
  const tableColCount = Math.max(cols.length, 1);
  const lastPrintColNum = Math.max(tableColCount, 6);
  const lastPrintCol = colLetter(lastPrintColNum);

  // Header GIN/Salesman input cell stays inside print width (I5 when >=9 cols, else lastPrintCol)
  const ginColNum = lastPrintColNum >= 9 ? 9 : lastPrintColNum;
  const ginLabelColNum = Math.max(4, ginColNum - 2);
  const ginCol = colLetter(ginColNum);
  const ginLabelCol = colLetter(ginLabelColNum);

  const rowHelperColNum = Math.max(lastPrintColNum + 4, 16);
  const rowHelperCol = colLetter(rowHelperColNum);
  const driverListCol = colLetter(rowHelperColNum + 2);
  const dateStdCol = colLetter(rowHelperColNum + 3);
  const dateListCol = colLetter(rowHelperColNum + 4);
  const driverPerRowCol = colLetter(rowHelperColNum + 5);
  const ginListCol = colLetter(rowHelperColNum + 6);
  const msgBoxCol = colLetter(rowHelperColNum + 7);
  const macroCfgCol = colLetter(rowHelperColNum + 8);

  // Fit footer blocks cleanly inside 1..lastPrintColNum so nothing overflows past the main table
  const compactCash = lastPrintColNum < 11;
  const cashValCol = compactCash ? 'B' : 'C';
  const cashQtyCol = compactCash ? 'C' : 'D';
  const cashAmtCol = compactCash ? 'D' : 'E';
  const cashEndColNum = compactCash ? 4 : 5;

  let sumLabelStartColNum;
  let sumLabelEndColNum;
  let sumValColNum;
  let saleLabelColNum;
  let saleValColNum;
  let saleStartRow = footerStartRow;

  if (lastPrintColNum >= 11) {
    // Classic wide layout: Cash A:E, Summary G:H(label)+I(val), Sale K:L (flush right)
    saleValColNum = lastPrintColNum;
    saleLabelColNum = lastPrintColNum - 1;
    sumValColNum = config.showSaleSummary ? saleLabelColNum - 2 : lastPrintColNum;
    sumLabelEndColNum = sumValColNum - 1;
    sumLabelStartColNum = Math.max(cashEndColNum + 1, sumLabelEndColNum - 1);
  } else if (lastPrintColNum >= 8) {
    // Medium layout (8-10 cols, e.g. 9 cols A:I): Cash A:D, Summary E:F(label)+G(val), Sale H:I (flush right)
    saleValColNum = lastPrintColNum;
    saleLabelColNum = lastPrintColNum - 1;
    sumValColNum = config.showSaleSummary ? saleLabelColNum - 1 : lastPrintColNum;
    sumLabelEndColNum = sumValColNum - 1;
    sumLabelStartColNum = Math.max(cashEndColNum + 1, sumLabelEndColNum - 1);
  } else {
    // Compact layout (6-7 cols): Cash A:D, Summary E..last, Sale stacked below Summary
    sumValColNum = lastPrintColNum;
    sumLabelEndColNum = lastPrintColNum - 1;
    sumLabelStartColNum = Math.max(cashEndColNum + 1, sumLabelEndColNum);
    saleValColNum = lastPrintColNum;
    saleLabelColNum = lastPrintColNum - 1;
    saleStartRow = config.showSummaryTable ? footerStartRow + 13 : footerStartRow;
  }

  const footerBottomRow = Math.max(
    config.showCashTable ? footerStartRow + 12 : statusRow,
    config.showSummaryTable ? footerStartRow + 11 : statusRow,
    config.showSaleSummary ? saleStartRow + 6 : statusRow,
  );
  const lastFooterRow = config.showSignatures ? footerBottomRow + 2 : footerBottomRow;

  const printArea = `(OFFSET(pana!$A$1,0,0,10+COUNT(pana!$${rowHelperCol}$${dataStartRow}:$${rowHelperCol}$${dataEndRow}),${lastPrintColNum}),pana!$A$${totalRow}:$${lastPrintCol}$${lastFooterRow})`;

  const clearRanges = [];
  cols.filter((c) => c.type === 'manual').forEach((c) => {
    clearRanges.push(`${c.colLetter}${dataStartRow}:${c.colLetter}${dataEndRow}`);
  });
  if (config.showCashTable) clearRanges.push(`${cashQtyCol}${footerStartRow + 2}:${cashQtyCol}${footerStartRow + 10}`);
  if (config.showSummaryTable) {
    clearRanges.push(`${colLetter(sumValColNum)}${footerStartRow + 4}:${colLetter(sumValColNum)}${footerStartRow + 5}`);
    clearRanges.push(`${colLetter(sumValColNum)}${footerStartRow + 10}`);
  }
  if (config.showSaleSummary) {
    clearRanges.push(`${colLetter(saleValColNum)}${saleStartRow + 1}:${colLetter(saleValColNum)}${saleStartRow + 5}`);
  }

  return {
    cols,
    byId,
    maxRows,
    sourceRows,
    outletRows,
    dataStartRow,
    dataEndRow,
    totalRow,
    statusRow,
    footerStartRow,
    saleStartRow,
    lastFooterRow,
    lastPrintColNum,
    lastPrintCol,
    ginCol,
    ginLabelCol,
    rowHelperColNum,
    rowHelperCol,
    driverListCol,
    dateStdCol,
    dateListCol,
    driverPerRowCol,
    ginListCol,
    msgBoxCol,
    macroCfgCol,
    clearRanges,
    cashValCol,
    cashQtyCol,
    cashAmtCol,
    cashEndColNum,
    sumLabelStartColNum,
    sumLabelEndColNum,
    sumLabelColNum: sumLabelStartColNum,
    sumValColNum,
    sumLabelCol: colLetter(sumLabelStartColNum),
    sumLabelEndCol: colLetter(sumLabelEndColNum),
    sumValCol: colLetter(sumValColNum),
    saleLabelColNum,
    saleValColNum,
    saleLabelCol: colLetter(saleLabelColNum),
    saleValCol: colLetter(saleValColNum),
    printArea,
    printTitles: 'pana!$9:$10',
  };
}

export function buildRowFormula(col, row, layout, formulaOverrides = null) {
  const p = `$${layout.rowHelperCol}${row}`;
  const outEnd = layout.outletRows;
  const dRef = layout.byId.deliveryDate
    ? `${layout.byId.deliveryDate.colLetter}${row}`
    : `INDEX(tran!$K:$K,${p})`;

  const custom = formulaOverrides?.[col.id]?.trim();
  if (custom) {
    return custom
      .replace(/^=/, '')
      .replaceAll('{P}', p)
      .replaceAll('{ROW}', String(row))
      .replaceAll('{START_OFFSET}', String(layout.dataStartRow - 1))
      .replaceAll('{OUTLET_END}', String(outEnd))
      .replaceAll('{DELIVERY_DATE}', dRef);
  }

  const outletCodeExpr = `INDEX(tran!$B:$B,${p})`;
  const outletMatch = `IFERROR(MATCH(TRIM(${outletCodeExpr}),outlet!$F:$F,0),MATCH(VALUE(${outletCodeExpr}),outlet!$F:$F,0))`;
  const outletDays = `INDEX(outlet!$T:$T,${outletMatch})`;
  const outletLimit = `INDEX(outlet!$U:$U,${outletMatch})`;
  const hasCredit = `AND(IFERROR(VALUE(${outletDays}),0)>0,IFERROR(VALUE(${outletLimit}),0)>0)`;

  switch (col.id) {
    case 'seq':
      return `IF(${p}="","",ROW()-${layout.dataStartRow - 1})`;
    case 'outletCode':
      return `IF(${p}="","",INDEX(tran!$B:$B,${p}))`;
    case 'outletName':
      return `IF(${p}="","",INDEX(tran!$C:$C,${p})&IF(TRIM(INDEX(tran!$V:$V,${p}))="Reattempt"," (ค้างส่ง)",""))`;
    case 'route':
      return `IF(${p}="","",INDEX(tran!$H:$H,${p}))`;
    case 'invoiceNo':
      return `IF(${p}="","",INDEX(tran!$AC:$AC,${p})&"")`;
    case 'deliveryDate':
      return `IF(${p}="","",INDEX(tran!$K:$K,${p}))`;
    case 'dueDate':
      return `IF(${p}="","",IF(${hasCredit},IF(ISNUMBER(${dRef}),${dRef},DATE(RIGHT(${dRef},4)*1,MID(${dRef},4,2)*1,LEFT(${dRef},2)*1))+IFERROR(${outletDays},0),""))`;
    case 'paymentType':
      return `IF(${p}="","",IF(${hasCredit},"ชำระเงินภายใน "&${outletDays}&" วัน","เงินสด"))`;
    case 'amount':
      return `IF(${p}="","",INDEX(helper!$AF:$AF,${p}))`;
    default:
      return null;
  }
}

export function getSampleFormulas(config) {
  const L = computeLayout(config);
  const r = L.dataStartRow;
  const rowFormulas = L.cols.map((c) => ({
    cell: `${c.colLetter}${r}`,
    label: c.label,
    formula: buildRowFormula(c, r, L, config.formulaOverrides) || '(กรอกมือ)',
  }));

  const amtTotal = L.byId.amount ? `SUM($${L.byId.amount.colLetter}$${L.dataStartRow}:$${L.byId.amount.colLetter}$${L.dataEndRow})` : '-';
  return {
    layout: L,
    rowHelper: {
      cell: `${L.rowHelperCol}${r}`,
      formula: `IF($C$5="","",IFERROR(INDEX(helper!$G$2:$G$${L.sourceRows},MATCH(ROW()-${L.dataStartRow - 1},helper!$H$2:$H$${L.sourceRows},0)),""))`,
    },
    rowFormulas,
    totalAmount: amtTotal,
    printArea: L.printArea,
    printTitles: L.printTitles,
  };
}

export function buildVbaMacro(config) {
  const L = computeLayout(config);
  const orientation = config.orientation === 'portrait' ? 'xlPortrait' : 'xlLandscape';
  const printRange = `$A$1:$${L.lastPrintCol}$${L.lastFooterRow}`;

  return `Attribute VB_Name = "PanaPrint"
Option Explicit

Private Const SH As String = "pana"
Private Const DEFAULT_R1 As Long = ${L.dataStartRow}
Private Const DEFAULT_R2 As Long = ${L.dataEndRow}
Private Const DEFAULT_HELPER_COL As String = "${L.rowHelperCol}"
Private Const DEFAULT_MSG_COL As String = "${L.msgBoxCol}"
Private Const DEFAULT_PRINT_AREA As String = "${printRange}"
Private Const DEFAULT_CLEAR As String = "${L.clearRanges.join(',')}"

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
    orient = LCase(CfgStr(ws, 7, "${config.orientation === 'portrait' ? 'portrait' : 'landscape'}"))
    On Error Resume Next
#If Not Mac Then
    Application.PrintCommunication = False
#End If
    With ws.PageSetup
        .PaperSize = xlPaperA4
        If orient = "portrait" Then
            .Orientation = xlPortrait
        Else
            .Orientation = ${orientation}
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
`;
}

const FONT_BASE = { name: 'Tahoma', size: 10 };
const FONT_BOLD = { name: 'Tahoma', size: 10, bold: true };
const FONT_TITLE = { name: 'Tahoma', size: 14, bold: true };
const MONEY_FMT = '#,##0.00';

// Strictly monochrome Excel output (no background fills, black borders & text only)
const BW_BORDER = {
  top: { style: 'thin', color: { argb: 'FF000000' } },
  left: { style: 'thin', color: { argb: 'FF000000' } },
  bottom: { style: 'thin', color: { argb: 'FF000000' } },
  right: { style: 'thin', color: { argb: 'FF000000' } },
};
const BW_PALETTE = {
  headerFill: null,
  headerFontColor: 'FF000000',
  subFill: null,
  totalFill: null,
  inputFill: null,
  border: BW_BORDER,
};

function applyFill(cell, fill) {
  if (fill) cell.fill = fill;
}

function buildAlldrSheet(wb, config, srcEnd, P) {
  const maxDrivers = Math.max(5, Math.min(200, Number(config.alldrMaxDrivers) || 20));
  const dataStart = 11;
  const dataEnd = dataStart + maxDrivers - 1;
  const totalRow = dataEnd + 1;
  const sumBannerRow = totalRow + 2;
  const statusRow = totalRow + 4;
  const sigRow = totalRow + 7;

  const alldr = wb.addWorksheet('alldr', {
    views: [{ state: 'frozen', ySplit: 10 }],
    pageSetup: {
      paperSize: 9,
      orientation: 'portrait',
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
      printArea: `A1:G${sigRow}`,
      printTitlesRow: '9:10',
    },
  });

  [6, 26, 13, 13, 16, 16, 16].forEach((w, i) => {
    alldr.getColumn(i + 1).width = w;
  });

  alldr.mergeCells('A1:G1');
  alldr.getCell('A1').value = config.alldrTitle || 'สรุปยอดเก็บเงินรายวัน – ทุกคนขับ';
  alldr.getCell('A1').font = FONT_TITLE;
  alldr.getCell('A1').alignment = { horizontal: 'center', vertical: 'middle' };
  alldr.getRow(1).height = 26;

  alldr.mergeCells('A2:G2');
  alldr.getCell('A2').value = 'Daily Cash Collection Summary by Driver';
  alldr.getCell('A2').font = { name: 'Tahoma', size: 10, italic: true };
  alldr.getCell('A2').alignment = { horizontal: 'center' };

  alldr.getCell('A5').value = 'วันส่ง';
  alldr.getCell('A5').font = FONT_BOLD;
  alldr.getCell('C5').value = '';
  applyFill(alldr.getCell('C5'), P.inputFill);
  alldr.getCell('C5').border = P.border;
  alldr.getCell('C5').numFmt = '@';
  alldr.getCell('C5').dataValidation = {
    type: 'list',
    allowBlank: true,
    formulae: ['=$R$2:$R$200'],
  };

  alldr.getCell('E5').value = 'วันที่พิมพ์';
  alldr.getCell('E5').font = FONT_BOLD;
  alldr.getCell('G5').value = { formula: 'TEXT(TODAY(),"dd-mm-yyyy")' };
  alldr.getCell('G5').font = FONT_BASE;

  alldr.getCell('A6').value = 'จำนวนคนขับ';
  alldr.getCell('A6').font = FONT_BOLD;
  alldr.getCell('C6').value = { formula: `IF($C$5="","-",COUNT($E$${dataStart}:$E$${dataEnd})&" คน")` };
  alldr.getCell('E6').value = 'จำนวนบิลรวม';
  alldr.getCell('E6').font = FONT_BOLD;
  alldr.getCell('G6').value = { formula: `IF($C$5="","-",SUM($D$${dataStart}:$D$${dataEnd})&" บิล")` };

  alldr.getCell('A9').value = 'สรุปยอดต่อคนขับ';
  alldr.getCell('A9').font = FONT_BOLD;
  alldr.getCell('F9').value = 'การเงินกรอก';
  alldr.getCell('F9').font = FONT_BOLD;

  const headers = ['#', 'ชื่อคนขับ / ขนส่ง', 'จำนวนร้าน', 'จำนวนบิล', 'ยอดต้องเก็บ', 'รับเงินจริง', 'ค้าง'];
  headers.forEach((h, i) => {
    const cell = alldr.getCell(10, i + 1);
    cell.value = h;
    cell.font = { name: 'Tahoma', size: 10, bold: true, color: { argb: P.headerFontColor } };
    applyFill(cell, P.headerFill);
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.border = P.border;
  });
  alldr.getRow(10).height = 22;

  const dateExpr = 'IF(ISNUMBER($C$5),TEXT($C$5,"dd-mm-yyyy"),$C$5)';
  const driverListMax = Math.max(300, maxDrivers + 10);
  for (let r = dataStart; r <= dataEnd; r++) {
    const idx = r - dataStart + 1;
    alldr.getCell(`A${r}`).value = { formula: `IF($B${r}="","",ROW()-10)` };
    alldr.getCell(`A${r}`).alignment = { horizontal: 'center' };
    alldr.getCell(`B${r}`).value = { formula: `IFERROR(IF(INDEX($S$2:$S$${driverListMax},${idx})="","",INDEX($S$2:$S$${driverListMax},${idx})),"")` };
    alldr.getCell(`C${r}`).value = { formula: `IF($B${r}="","",SUMPRODUCT((($Q$2:$Q$${srcEnd}=$B${r})*($P$2:$P$${srcEnd}=${dateExpr})*(tran!$V$2:$V$${srcEnd}<>"Cancelled"))/COUNTIF($T$2:$T$${srcEnd},$T$2:$T$${srcEnd}&"")))` };
    alldr.getCell(`C${r}`).alignment = { horizontal: 'center' };
    alldr.getCell(`D${r}`).value = { formula: `IF($B${r}="","",COUNTIFS($Q$2:$Q$${srcEnd},$B${r},$P$2:$P$${srcEnd},${dateExpr},tran!$V$2:$V$${srcEnd},"<>Cancelled"))` };
    alldr.getCell(`D${r}`).alignment = { horizontal: 'center' };
    alldr.getCell(`E${r}`).value = { formula: `IF($B${r}="","",SUMIFS(helper!$AF$2:$AF$${srcEnd},$Q$2:$Q$${srcEnd},$B${r},$P$2:$P$${srcEnd},${dateExpr},tran!$V$2:$V$${srcEnd},"<>Cancelled"))` };
    alldr.getCell(`E${r}`).numFmt = MONEY_FMT;
    applyFill(alldr.getCell(`F${r}`), P.inputFill);
    alldr.getCell(`F${r}`).numFmt = MONEY_FMT;
    alldr.getCell(`G${r}`).value = { formula: `IF($B${r}="","",IF($F${r}="","",$F${r}-$E${r}))` };
    alldr.getCell(`G${r}`).numFmt = MONEY_FMT;

    for (let ci = 1; ci <= 7; ci++) {
      const c = alldr.getCell(r, ci);
      c.font = FONT_BASE;
      c.border = P.border;
    }
  }

  // Total row
  alldr.getCell(`A${totalRow}`).value = 'รวมทั้งหมด';
  alldr.getCell(`C${totalRow}`).value = { formula: `IF($C$5="","",SUM($C$${dataStart}:$C$${dataEnd}))` };
  alldr.getCell(`C${totalRow}`).alignment = { horizontal: 'center' };
  alldr.getCell(`D${totalRow}`).value = { formula: `IF($C$5="","",SUM($D$${dataStart}:$D$${dataEnd}))` };
  alldr.getCell(`D${totalRow}`).alignment = { horizontal: 'center' };
  alldr.getCell(`E${totalRow}`).value = { formula: `IF($C$5="","",SUM($E$${dataStart}:$E$${dataEnd}))` };
  alldr.getCell(`E${totalRow}`).numFmt = MONEY_FMT;
  alldr.getCell(`F${totalRow}`).value = { formula: `IF($C$5="","",SUM($F$${dataStart}:$F$${dataEnd}))` };
  alldr.getCell(`F${totalRow}`).numFmt = MONEY_FMT;
  alldr.getCell(`G${totalRow}`).value = { formula: `IF($C$5="","",IF(SUM($F$${dataStart}:$F$${dataEnd})=0,"",SUM($F$${dataStart}:$F$${dataEnd})-SUM($E$${dataStart}:$E$${dataEnd})))` };
  alldr.getCell(`G${totalRow}`).numFmt = MONEY_FMT;
  for (let ci = 1; ci <= 7; ci++) {
    const c = alldr.getCell(totalRow, ci);
    c.font = FONT_BOLD;
    applyFill(c, P.totalFill);
    c.border = P.border;
  }

  alldr.getCell(`A${sumBannerRow}`).value = { formula: '="เงินที่ศูนย์ต้องได้รับ  วันที่ "&IF($C$5="","( ยังไม่เลือกวัน )",$C$5)' };
  alldr.getCell(`A${sumBannerRow}`).font = FONT_BOLD;
  alldr.getCell(`E${sumBannerRow}`).value = { formula: `IF($C$5="","",$E$${totalRow})` };
  alldr.getCell(`E${sumBannerRow}`).font = FONT_BOLD;
  alldr.getCell(`E${sumBannerRow}`).numFmt = MONEY_FMT;

  alldr.mergeCells(`A${statusRow}:G${statusRow}`);
  alldr.getCell(`A${statusRow}`).value = {
    formula: `IF($C$5="","** กรุณาเลือกวันส่งที่ช่อง C5 **",IF(SUMPRODUCT(--($S$2:$S$${driverListMax}<>""))>${maxDrivers},"** คนขับเกิน ${maxDrivers} คน — แสดงไม่ครบ กรุณาแจ้งเพื่อขยายตาราง **",IF(SUM($F$${dataStart}:$F$${dataEnd})=0,"",IF(ROUND(SUM($F$${dataStart}:$F$${dataEnd}),2)<>ROUND(SUM($E$${dataStart}:$E$${dataEnd}),2),"** รับเงินจริงไม่เท่ากับยอดที่ต้องเก็บ **","ยอดเงินตรงกัน"))))`,
  };
  alldr.getCell(`A${statusRow}`).font = FONT_BOLD;

  alldr.getCell(`B${sigRow}`).value = 'ลงชื่อผู้รับเงิน / การเงิน';
  alldr.getCell(`B${sigRow}`).font = FONT_BASE;
  alldr.getCell(`E${sigRow}`).value = 'ลงชื่อผู้จัดการ / หัวหน้าศูนย์';
  alldr.getCell(`E${sigRow}`).font = FONT_BASE;

  // Helper columns P..T outside print area
  alldr.getCell('P1').value = 'วันส่งมาตรฐาน (auto)';
  alldr.getCell('Q1').value = 'ชื่อคนขับต่อแถว (auto)';
  alldr.getCell('R1').value = 'ลิสต์วันส่ง (auto)';
  alldr.getCell('S1').value = 'คนขับของวันที่เลือก (auto)';
  alldr.getCell('T1').value = 'คีย์ คนขับ|วัน|ร้าน (auto)';

  const listCap = Math.min(driverListMax, srcEnd);
  for (let r = 2; r <= listCap; r++) {
    alldr.getCell(`R${r}`).value = {
      formula: r === 2
        ? `IFERROR(INDEX(helper!$U$2:$U$${srcEnd},MATCH(1,helper!$X$2:$X$${srcEnd},0)),"-")`
        : `IFERROR(INDEX(helper!$U$2:$U$${srcEnd},MATCH(${r - 1},helper!$X$2:$X$${srcEnd},0)),"")`,
    };
    alldr.getCell(`S${r}`).value = {
      formula: r === 2
        ? `IF($C$5="","",IFERROR(INDEX(helper!$Y$2:$Y$${srcEnd},MATCH(1,helper!$AA$2:$AA$${srcEnd},0)),"-"))`
        : `IF($C$5="","",IFERROR(INDEX(helper!$Y$2:$Y$${srcEnd},MATCH(${r - 1},helper!$AA$2:$AA$${srcEnd},0)),""))`,
    };
  }
  for (let r = 2; r <= srcEnd; r++) {
    alldr.getCell(`P${r}`).value = { formula: `helper!B${r}` };
    alldr.getCell(`Q${r}`).value = { formula: `helper!A${r}` };
    alldr.getCell(`T${r}`).value = { formula: `IF(Q${r}="","",Q${r}&"|"&P${r}&"|"&tran!B${r})` };
  }
}

export function buildWorkbook(config, importedData = null) {
  const L = computeLayout(config);
  const P = BW_PALETTE;
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Pana Excel Customizer';
  wb.created = new Date();

  if (config.includeAlldr !== false) {
    buildAlldrSheet(wb, config, L.sourceRows, P);
  }

  const pana = wb.addWorksheet('pana', {
    views: [{ state: 'frozen', ySplit: 10 }],
    pageSetup: {
      paperSize: 9, // A4
      orientation: config.orientation === 'portrait' ? 'portrait' : 'landscape',
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
      printTitlesRow: '9:10',
    },
  });

  // 1. Column widths
  L.cols.forEach((c) => {
    pana.getColumn(c.colIndex).width = c.width || 12;
  });
  for (let i = L.cols.length + 1; i <= L.lastPrintColNum; i++) {
    pana.getColumn(i).width = 12;
  }
  pana.getColumn(L.rowHelperColNum).width = 8;

  // 2. Top header & filter inputs (rows 1-8)
  pana.mergeCells(`A1:${L.lastPrintCol}1`);
  pana.getCell('A1').value = config.title || 'แบบฟอร์มการส่งเงิน';
  pana.getCell('A1').font = FONT_TITLE;
  pana.getCell('A1').alignment = { horizontal: 'center', vertical: 'middle' };
  pana.getRow(1).height = 26;

  pana.mergeCells(`A2:${L.lastPrintCol}2`);
  pana.getCell('A2').value = { formula: '="วันที่ส่ง "&IF($C$6="",TEXT(TODAY(),"dd-mm-yyyy"),$C$6)' };
  pana.getCell('A2').font = FONT_BOLD;
  pana.getCell('A2').alignment = { horizontal: 'center', vertical: 'middle' };

  pana.getCell('A5').value = 'คนขับ';
  pana.getCell('A5').font = FONT_BOLD;
  pana.getCell('C5').value = '';
  applyFill(pana.getCell('C5'), P.inputFill);
  pana.getCell('C5').border = P.border;
  pana.getCell('C5').font = FONT_BOLD;

  pana.getCell('A6').value = 'วันส่ง';
  pana.getCell('A6').font = FONT_BOLD;
  pana.getCell('C6').value = '';
  applyFill(pana.getCell('C6'), P.inputFill);
  pana.getCell('C6').border = P.border;
  pana.getCell('C6').numFmt = '@';

  pana.getCell(`${L.ginLabelCol}5`).value = 'GIN No';
  pana.getCell(`${L.ginLabelCol}5`).font = FONT_BOLD;
  pana.getCell(`${L.ginCol}5`).value = '';
  applyFill(pana.getCell(`${L.ginCol}5`), P.inputFill);
  pana.getCell(`${L.ginCol}5`).border = P.border;
  pana.getCell(`${L.ginCol}5`).numFmt = '@';

  pana.getCell(`${L.ginLabelCol}6`).value = 'เซลล์ / OB';
  pana.getCell(`${L.ginLabelCol}6`).font = FONT_BOLD;
  pana.getCell(`${L.ginCol}6`).value = { formula: `IF($C$5="","",helper!$AB$${L.sourceRows})` };
  pana.getCell(`${L.ginCol}6`).font = FONT_BASE;

  pana.getCell('A8').value = { formula: `="Route "&helper!$AE$${L.maxRows + 1}` };
  pana.getCell('A8').font = FONT_BOLD;
  const empCol = colLetter(Math.min(5, Math.max(3, Math.floor(L.lastPrintColNum / 2))));
  pana.getCell(`${empCol}8`).value = { formula: '="ชื่อพนักงาน : "&IF($C$5="","-",$C$5)' };
  pana.getCell(`${empCol}8`).font = FONT_BOLD;
  const dateBannerCol = colLetter(Math.max(L.lastPrintColNum - 1, empCol === 'C' ? 5 : 6));
  pana.getCell(`${dateBannerCol}8`).value = { formula: '="วันที่ : "&IF($C$6="",TEXT(TODAY(),"dd-mm-yyyy"),$C$6)' };
  pana.getCell(`${dateBannerCol}8`).font = FONT_BOLD;

  // Data validation dropdowns
  pana.getCell('C5').dataValidation = {
    type: 'list',
    allowBlank: true,
    formulae: [`=$${L.driverListCol}$2:$${L.driverListCol}$200`],
  };
  pana.getCell('C6').dataValidation = {
    type: 'list',
    allowBlank: true,
    formulae: [`=$${L.dateListCol}$2:$${L.dateListCol}$200`],
  };
  pana.getCell(`${L.ginCol}5`).dataValidation = {
    type: 'list',
    allowBlank: true,
    errorStyle: 'information',
    formulae: [`=$${L.ginListCol}$2:$${L.ginListCol}$200`],
  };

  // 3. Table headers (rows 9-10)
  pana.getRow(9).height = 22;
  pana.getRow(10).height = 18;
  L.cols.forEach((c) => {
    const c9 = pana.getCell(9, c.colIndex);
    const c10 = pana.getCell(10, c.colIndex);
    c9.value = c.label;
    c9.font = { name: 'Tahoma', size: 10, bold: true, color: { argb: P.headerFontColor } };
    applyFill(c9, P.headerFill);
    c9.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    c9.border = P.border;

    c10.value = c.subLabel || '';
    c10.font = { name: 'Tahoma', size: 9, bold: true };
    applyFill(c10, P.subFill);
    c10.alignment = { horizontal: 'center', vertical: 'middle' };
    c10.border = P.border;
  });

  // Helper column headers (outside print area)
  pana.getCell(`${L.rowHelperCol}10`).value = 'row#';
  pana.getCell(`${L.driverListCol}1`).value = 'รายชื่อคนขับ (auto)';
  pana.getCell(`${L.dateStdCol}1`).value = 'วันส่งมาตรฐาน (auto)';
  pana.getCell(`${L.dateListCol}1`).value = 'ลิสต์วันส่ง (auto)';
  pana.getCell(`${L.driverPerRowCol}1`).value = 'ชื่อคนขับต่อแถว (auto)';
  pana.getCell(`${L.ginListCol}1`).value = 'ลิสต์ GIN (auto)';
  pana.getCell(`${L.msgBoxCol}1`).value = 'ข้อความ MsgBox (auto – ห้ามลบ)';
  pana.getCell(`${L.msgBoxCol}2`).value = 'กรุณาเลือกชื่อคนขับที่ช่อง C5 ก่อน';
  pana.getCell(`${L.msgBoxCol}3`).value = 'พรีวิวครบ';
  pana.getCell(`${L.msgBoxCol}4`).value = 'คนแล้ว';
  pana.getCell(`${L.msgBoxCol}5`).value = 'ล้างช่อง เงินสด/เช็ค/โอน ทั้งหมด?';

  pana.getCell(`${L.macroCfgCol}1`).value = 'MacroConfig (auto)';
  pana.getCell(`${L.macroCfgCol}2`).value = L.dataStartRow;
  pana.getCell(`${L.macroCfgCol}3`).value = L.dataEndRow;
  pana.getCell(`${L.macroCfgCol}4`).value = L.rowHelperCol;
  pana.getCell(`${L.macroCfgCol}5`).value = L.msgBoxCol;
  pana.getCell(`${L.macroCfgCol}6`).value = `$A$1:$${L.lastPrintCol}$${L.lastFooterRow}`;
  pana.getCell(`${L.macroCfgCol}7`).value = config.orientation === 'portrait' ? 'portrait' : 'landscape';
  pana.getCell(`${L.macroCfgCol}8`).value = L.clearRanges.join(',');

  // 4. Data rows (11 .. dataEndRow)
  for (let r = L.dataStartRow; r <= L.dataEndRow; r++) {
    const helperCell = pana.getCell(`${L.rowHelperCol}${r}`);
    helperCell.value = {
      formula: `IF($C$5="","",IFERROR(INDEX(helper!$G$2:$G$${L.sourceRows},MATCH(ROW()-${L.dataStartRow - 1},helper!$H$2:$H$${L.sourceRows},0)),""))`,
    };

    for (const c of L.cols) {
      const cell = pana.getCell(r, c.colIndex);
      const formula = buildRowFormula(c, r, L, config.formulaOverrides);
      if (formula) {
        cell.value = { formula };
      }
      cell.font = FONT_BASE;
      cell.border = P.border;
      cell.alignment = { horizontal: c.align || 'left', vertical: 'middle' };
      if (c.isMoney) cell.numFmt = MONEY_FMT;
      if (c.id === 'dueDate' || c.id === 'deliveryDate') cell.numFmt = 'dd-mm-yyyy';
    }
  }

  // Auto-list helper columns on pana (rows 2..200 for dropdowns, plus full sourceRows for dateStd/driverPerRow)
  // shortcut: dropdown lists cap at 200 unique drivers/dates/GINs; increase if a branch exceeds 200 unique entries
  const listLimit = Math.min(200, L.sourceRows);
  for (let r = 2; r <= listLimit; r++) {
    pana.getCell(`${L.driverListCol}${r}`).value = {
      formula: `IFERROR(INDEX(helper!$K$2:$K$${L.sourceRows},MATCH(${r - 1},helper!$M$2:$M$${L.sourceRows},0)),"")`,
    };
    pana.getCell(`${L.dateListCol}${r}`).value = {
      formula: `IFERROR(INDEX(helper!$N$2:$N$${L.sourceRows},MATCH(${r - 1},helper!$Q$2:$Q$${L.sourceRows},0)),"")`,
    };
    pana.getCell(`${L.ginListCol}${r}`).value = {
      formula: `IFERROR(INDEX(helper!$R$2:$R$${L.sourceRows},MATCH(${r - 1},helper!$T$2:$T$${L.sourceRows},0)),"")`,
    };
  }
  for (let r = 2; r <= L.sourceRows; r++) {
    pana.getCell(`${L.dateStdCol}${r}`).value = { formula: `helper!B${r}` };
    pana.getCell(`${L.driverPerRowCol}${r}`).value = { formula: `helper!A${r}` };
  }

  // 5. Total row (totalRow)
  const storeCol = L.byId.outletName?.colLetter || L.byId.outletCode?.colLetter || L.cols[0].colLetter;
  const billCountRef = L.byId.amount
    ? `COUNT($${L.byId.amount.colLetter}$${L.dataStartRow}:$${L.byId.amount.colLetter}$${L.dataEndRow})`
    : `COUNT($${L.rowHelperCol}$${L.dataStartRow}:$${L.rowHelperCol}$${L.dataEndRow})`;

  pana.getCell(`A${L.totalRow}`).value = {
    formula: `="รวม   ("&SUMPRODUCT(($${storeCol}$${L.dataStartRow}:$${storeCol}$${L.dataEndRow}<>"")/COUNTIF($${storeCol}$${L.dataStartRow}:$${storeCol}$${L.dataEndRow},$${storeCol}$${L.dataStartRow}:$${storeCol}$${L.dataEndRow}&""))&" ร้าน / "&${billCountRef}&" บิล)"`,
  };
  pana.getCell(`A${L.totalRow}`).font = FONT_BOLD;

  for (const c of L.cols) {
    const cell = pana.getCell(L.totalRow, c.colIndex);
    applyFill(cell, P.totalFill);
    cell.border = P.border;
    if (c.isMoney) {
      cell.value = { formula: `SUM($${c.colLetter}$${L.dataStartRow}:$${c.colLetter}$${L.dataEndRow})` };
      cell.font = FONT_BOLD;
      cell.numFmt = MONEY_FMT;
      cell.alignment = { horizontal: 'right', vertical: 'middle' };
    }
  }

  const amtTotalRef = L.byId.amount ? `$${L.byId.amount.colLetter}$${L.totalRow}` : '0';
  const cashTotalRef = L.byId.cash ? `$${L.byId.cash.colLetter}$${L.totalRow}` : '0';
  const transferTotalRef = L.byId.transfer ? `$${L.byId.transfer.colLetter}$${L.totalRow}` : '0';
  const chequeTotalRef = L.byId.cheque ? `$${L.byId.cheque.colLetter}$${L.totalRow}` : '0';

  // 6. Footer blocks (summary & cash count)
  const f0 = L.footerStartRow;
  const creditCellRef = config.showSummaryTable ? `N($${L.sumValCol}$${f0 + 3})` : '0';
  const pendingCellRef = config.showSummaryTable ? `N($${L.sumValCol}$${f0 + 4})` : '0';
  const cnCellRef = config.showSummaryTable ? `N($${L.sumValCol}$${f0 + 5})` : '0';

  // Status / validation row (statusRow)
  pana.mergeCells(`A${L.statusRow}:${L.lastPrintCol}${L.statusRow}`);
  pana.getCell(`A${L.statusRow}`).value = {
    formula: `IF($C$5="","กรุณาเลือกชื่อคนขับก่อน",IF(SUMPRODUCT(($${L.driverPerRowCol}$2:$${L.driverPerRowCol}$${L.sourceRows}=$C$5)*(tran!$V$2:$V$${L.sourceRows}<>"Cancelled")*(tran!$AA$2:$AA$${L.sourceRows}<>"")*(ISNUMBER(SEARCH(","&tran!$AA$2:$AA$${L.sourceRows}&",",","&SUBSTITUTE($${L.ginCol}$5," ","")&","))+($${L.ginCol}$5=""))*(($${L.dateStdCol}$2:$${L.dateStdCol}$${L.sourceRows}=IF(ISNUMBER($C$6),TEXT($C$6,"dd-mm-yyyy"),$C$6))+($C$6="")))>${L.maxRows},"** รายการเกิน ${L.maxRows} บรรทัด — แสดงไม่ครบ **",IF(${billCountRef}=0,"** คนขับ/วัน/GIN ที่เลือก ไม่มีรายการ **",IF(ROUND(${cashTotalRef}+${transferTotalRef}+${chequeTotalRef},2)>0,IF(ROUND(${cashTotalRef}+${transferTotalRef}+${chequeTotalRef}+${creditCellRef}+${pendingCellRef}+${cnCellRef},2)<>ROUND(${amtTotalRef},2),"** เงินสด+โอน+เช็ค+เครดิต+ค้างส่ง+CN รวมไม่เท่ากับยอดเงิน","ยอดเงินตรงกัน"),""))))`,
  };
  pana.getCell(`A${L.statusRow}`).font = FONT_BOLD;

  // Cash counting table (A..D when compact, A..E when wide)
  if (config.showCashTable) {
    const denoms = [
      ['ธนบัตรใบละ', 1000], ['ธนบัตรใบละ', 500], ['ธนบัตรใบละ', 100],
      ['ธนบัตรใบละ', 50], ['ธนบัตรใบละ', 20], ['เหรียญ', 10],
      ['เหรียญ', 5], ['เหรียญ', 2], ['เหรียญ', 1],
    ];
    const hdrRow = f0 + 1;
    pana.getCell(`A${hdrRow}`).value = 'รายการ';
    pana.getCell(`${L.cashValCol}${hdrRow}`).value = 'มูลค่า';
    pana.getCell(`${L.cashQtyCol}${hdrRow}`).value = 'จำนวน';
    pana.getCell(`${L.cashAmtCol}${hdrRow}`).value = 'ยอด (บาท)';
    for (let ci = 1; ci <= L.cashEndColNum; ci++) {
      const cell = pana.getCell(hdrRow, ci);
      cell.font = FONT_BOLD;
      applyFill(cell, P.subFill);
      cell.border = P.border;
      cell.alignment = { horizontal: 'center' };
    }
    const firstDenomRow = hdrRow + 1;
    denoms.forEach(([label, val], idx) => {
      const r = firstDenomRow + idx;
      pana.getCell(`A${r}`).value = label;
      pana.getCell(`${L.cashValCol}${r}`).value = val;
      applyFill(pana.getCell(`${L.cashQtyCol}${r}`), P.inputFill);
      pana.getCell(`${L.cashAmtCol}${r}`).value = { formula: `IF($${L.cashQtyCol}${r}="","",$${L.cashValCol}${r}*$${L.cashQtyCol}${r})` };
      pana.getCell(`${L.cashAmtCol}${r}`).numFmt = MONEY_FMT;
      for (let ci = 1; ci <= L.cashEndColNum; ci++) {
        const cell = pana.getCell(r, ci);
        cell.font = FONT_BASE;
        cell.border = P.border;
      }
    });
    const lastDenomRow = firstDenomRow + denoms.length - 1;
    const cashSumRow = lastDenomRow + 1;
    const cashDiffRow = cashSumRow + 1;
    pana.getCell(`A${cashSumRow}`).value = 'รวมเงินสดที่ส่ง (บาท)';
    pana.getCell(`A${cashSumRow}`).font = FONT_BOLD;
    pana.getCell(`${L.cashAmtCol}${cashSumRow}`).value = { formula: `SUM($${L.cashAmtCol}$${firstDenomRow}:$${L.cashAmtCol}$${lastDenomRow})` };
    pana.getCell(`${L.cashAmtCol}${cashSumRow}`).font = FONT_BOLD;
    pana.getCell(`${L.cashAmtCol}${cashSumRow}`).numFmt = MONEY_FMT;

    pana.getCell(`A${cashDiffRow}`).value = 'ส่งเงินขาด/เกิน วันนี้';
    pana.getCell(`A${cashDiffRow}`).font = FONT_BOLD;
    pana.getCell(`${L.cashAmtCol}${cashDiffRow}`).value = { formula: `IF($${L.cashAmtCol}$${cashSumRow}=0,"",${cashTotalRef}-$${L.cashAmtCol}$${cashSumRow})` };
    pana.getCell(`${L.cashAmtCol}${cashDiffRow}`).font = FONT_BOLD;
    pana.getCell(`${L.cashAmtCol}${cashDiffRow}`).numFmt = MONEY_FMT;
    for (const r of [cashSumRow, cashDiffRow]) {
      for (let ci = 1; ci <= L.cashEndColNum; ci++) {
        pana.getCell(r, ci).border = P.border;
        applyFill(pana.getCell(r, ci), P.totalFill);
      }
    }
  }

  // Remittance summary table (fits cleanly inside print width; merges label cols when >=2 wide)
  if (config.showSummaryTable) {
    const sL = L.sumLabelCol;
    const sLE = L.sumLabelEndCol;
    const sV = L.sumValCol;
    const canMergeLabel = L.sumLabelEndColNum > L.sumLabelStartColNum;

    if (canMergeLabel) pana.mergeCells(`${sL}${f0}:${sLE}${f0}`);
    pana.getCell(`${sL}${f0}`).value = 'สรุปรายการส่งเงิน';
    pana.getCell(`${sL}${f0}`).font = FONT_BOLD;
    for (let ci = L.sumLabelStartColNum; ci <= L.sumValColNum; ci++) {
      applyFill(pana.getCell(f0, ci), P.subFill);
      pana.getCell(f0, ci).border = P.border;
    }

    const creditFormula = L.byId.paymentType && L.byId.amount
      ? `SUMIF($${L.byId.paymentType.colLetter}$${L.dataStartRow}:$${L.byId.paymentType.colLetter}$${L.dataEndRow},"ชำระเงินภายใน*",$${L.byId.amount.colLetter}$${L.dataStartRow}:$${L.byId.amount.colLetter}$${L.dataEndRow})`
      : '0';

    const items = [
      [f0 + 1, 'ยอดส่งทั้งหมด', { formula: amtTotalRef }, false],
      [f0 + 2, 'เช็ค', { formula: chequeTotalRef }, false],
      [f0 + 3, 'เครดิต', { formula: creditFormula }, false],
      [f0 + 4, 'ค้างส่ง', null, true],
      [f0 + 5, 'CN ธรรมดา', null, true],
      [f0 + 6, 'ยอดตัดลูกหนี้ (สด+โอน)', { formula: `${cashTotalRef}+${transferTotalRef}` }, false],
      [f0 + 8, 'สด', { formula: cashTotalRef }, false],
      [f0 + 9, 'โอน', { formula: transferTotalRef }, false],
      [f0 + 10, 'PAY-IN', null, true],
      [f0 + 11, 'รวม', { formula: `SUM($${sV}$${f0 + 8}:$${sV}$${f0 + 10})` }, false],
    ];
    for (const [r, label, val, isManual] of items) {
      if (canMergeLabel) pana.mergeCells(`${sL}${r}:${sLE}${r}`);
      const lc = pana.getCell(`${sL}${r}`);
      const vc = pana.getCell(`${sV}${r}`);
      lc.value = label;
      lc.font = r === f0 + 11 || r === f0 + 6 ? FONT_BOLD : FONT_BASE;
      for (let ci = L.sumLabelStartColNum; ci <= L.sumLabelEndColNum; ci++) {
        pana.getCell(r, ci).border = P.border;
      }
      if (val) vc.value = val;
      vc.font = r === f0 + 11 || r === f0 + 6 ? FONT_BOLD : FONT_BASE;
      vc.numFmt = MONEY_FMT;
      vc.border = P.border;
      if (isManual) applyFill(vc, P.inputFill);
    }
  }

  // Sale summary block (flush right with main table; stacks below summary on narrow <=7 col layouts)
  if (config.showSaleSummary) {
    const kL = L.saleLabelCol;
    const kV = L.saleValCol;
    const s0 = L.saleStartRow;
    pana.getCell(`${kL}${s0}`).value = 'สรุปรายการ SALE';
    pana.getCell(`${kL}${s0}`).font = FONT_BOLD;
    applyFill(pana.getCell(`${kL}${s0}`), P.subFill);
    applyFill(pana.getCell(`${kV}${s0}`), P.subFill);
    pana.getCell(`${kL}${s0}`).border = P.border;
    pana.getCell(`${kV}${s0}`).border = P.border;
    for (let r = s0 + 1; r <= s0 + 5; r++) {
      pana.getCell(`${kL}${r}`).border = P.border;
      pana.getCell(`${kV}${r}`).border = P.border;
      applyFill(pana.getCell(`${kV}${r}`), P.inputFill);
      pana.getCell(`${kV}${r}`).numFmt = MONEY_FMT;
    }
    pana.getCell(`${kL}${s0 + 6}`).value = 'รวมรายการ';
    pana.getCell(`${kL}${s0 + 6}`).font = FONT_BOLD;
    pana.getCell(`${kL}${s0 + 6}`).border = P.border;
    pana.getCell(`${kV}${s0 + 6}`).value = { formula: `SUM($${kV}$${s0 + 1}:$${kV}$${s0 + 5})` };
    pana.getCell(`${kV}${s0 + 6}`).font = FONT_BOLD;
    pana.getCell(`${kV}${s0 + 6}`).numFmt = MONEY_FMT;
    pana.getCell(`${kV}${s0 + 6}`).border = P.border;
  }

  // Signatures
  if (config.showSignatures) {
    const sigRow = L.lastFooterRow;
    pana.getCell(`A${sigRow}`).value = 'ผู้ส่งเงิน ....................................................';
    pana.getCell(`A${sigRow}`).font = FONT_BASE;
    pana.getCell(`${L.sumLabelCol}${sigRow}`).value = 'ผู้ตรวจสอบ ....................................................';
    pana.getCell(`${L.sumLabelCol}${sigRow}`).font = FONT_BASE;
  }

  // Dynamic Print_Area defined name
  wb.definedNames.add(L.printArea, '_xlnm.Print_Area');

  // 7. Sheet: helper
  const helper = wb.addWorksheet('helper');
  const helperHeaders = [
    'Driver', 'DateStd', 'MatchDriverDate', 'MatchAll', 'IsReattempt', 'RefNo', 'RowNum', 'SortRank',
    'Salesman', 'SalesFirst', 'DriverCand', 'DriverFirst', 'DriverRank',
    'DateCand', 'DateFirst', 'DateSerial', 'DateRank',
    'GinCand', 'GinFirst', 'GinRank',
    'AllDateCand', 'AllDateFirst', 'AllDateSerial', 'AllDateRank',
    'Reserved1', 'Reserved2', 'Reserved3',
    'NameRun', 'RouteVal', 'RouteFirst', 'RouteRun', 'Amount (num)',
    'คอลัมน์ช่วยสำหรับชีต pana — ห้ามลบหรือแก้ไข',
  ];
  helper.addRow(helperHeaders);

  const srcEnd = L.sourceRows;
  const routeCol = L.byId.route?.colLetter;
  for (let r = 2; r <= srcEnd; r++) {
    const rowVals = [
      { formula: `IFERROR(TRIM(MID(tran!$E${r},FIND(CHAR(1),SUBSTITUTE(tran!$E${r},"/",CHAR(1),LEN(tran!$E${r})-LEN(SUBSTITUTE(tran!$E${r},"/",""))))+1,999)),"")` },
      { formula: `IF(tran!$K${r}="","",IF(ISNUMBER(tran!$K${r}),TEXT(DAY(tran!$K${r}),"00")&"-"&TEXT(MONTH(tran!$K${r}),"00")&"-"&YEAR(tran!$K${r}),LEFT(tran!$K${r},2)&"-"&MID(tran!$K${r},4,2)&"-"&RIGHT(tran!$K${r},4)))` },
      { formula: `IF(AND(A${r}=pana!$C$5,tran!$V${r}<>"Cancelled",tran!$AA${r}<>"",OR(pana!$C$6="",B${r}=pana!$C$6)),1,0)` },
      { formula: `IF(AND(C${r}=1,OR(pana!$${L.ginCol}$5="",ISNUMBER(SEARCH(","&tran!$AA${r}&",",","&SUBSTITUTE(pana!$${L.ginCol}$5," ","")&",")))),1,0)` },
      { formula: `IF(TRIM(tran!$V${r})="Reattempt",1,0)` },
      { formula: `tran!$AB${r}&""` },
      { formula: `ROW()` },
      { formula: `IF(D${r}=1,SUMPRODUCT(($D$2:$D$${srcEnd}=1)*(((tran!$H$2:$H$${srcEnd}&"")<(tran!$H${r}&""))+((tran!$H$2:$H$${srcEnd}&"")=(tran!$H${r}&""))*((tran!$AC$2:$AC$${srcEnd}&"")<(tran!$AC${r}&""))+((tran!$H$2:$H$${srcEnd}&"")=(tran!$H${r}&""))*((tran!$AC$2:$AC$${srcEnd}&"")=(tran!$AC${r}&""))*(ROW($D$2:$D$${srcEnd})<${r})))+1,"")` },
      { formula: `IF(D${r}=1,IFERROR(TRIM(LEFT(tran!$E${r},FIND("/",tran!$E${r})-1)),""),"")` },
      { formula: `IF(I${r}="",0,IF(SUMPRODUCT(--($I$2:I${r}=I${r}))=1,1,0))` },
      { formula: `IF(AND(A${r}<>"",tran!$V${r}<>"Cancelled",tran!$AA${r}<>""),A${r},"")` },
      { formula: `IF(K${r}="",0,IF(SUMPRODUCT(--($K$2:K${r}=K${r}))=1,1,0))` },
      { formula: `IF(L${r}=1,SUMPRODUCT(($L$2:$L$${srcEnd}=1)*($K$2:$K$${srcEnd}<K${r}))+1,"")` },
      { formula: `IF(AND(B${r}<>"",tran!$AA${r}<>""),B${r},"")` },
      { formula: `IF(N${r}="",0,IF(SUMPRODUCT(--($N$2:N${r}=N${r}))=1,1,0))` },
      { formula: `IFERROR(DATE(RIGHT(N${r},4)*1,MID(N${r},4,2)*1,LEFT(N${r},2)*1),0)` },
      { formula: `IF(O${r}=1,SUMPRODUCT(($O$2:$O$${srcEnd}=1)*(($P$2:$P$${srcEnd}<P${r})+($P$2:$P$${srcEnd}=P${r})*($N$2:$N$${srcEnd}<N${r})))+1,"")` },
      { formula: `IF(C${r}=1,tran!$AA${r}&"","")` },
      { formula: `IF(R${r}="",0,IF(SUMPRODUCT(--($R$2:R${r}=R${r}))=1,1,0))` },
      { formula: `IF(S${r}=1,SUMPRODUCT(($S$2:$S$${srcEnd}=1)*($R$2:$R$${srcEnd}<R${r}))+1,"")` },
      ...(config.includeAlldr !== false
        ? [
            { formula: `IF(B${r}<>"",B${r},"")` },
            { formula: `IF(U${r}="",0,IF(SUMPRODUCT(--($U$2:U${r}=U${r}))=1,1,0))` },
            { formula: `IFERROR(DATE(RIGHT(U${r},4)*1,MID(U${r},4,2)*1,LEFT(U${r},2)*1),0)` },
            { formula: `IF(V${r}=1,SUMPRODUCT(($V$2:$V$${srcEnd}=1)*(($W$2:$W$${srcEnd}<W${r})+($W$2:$W$${srcEnd}=W${r})*($U$2:$U$${srcEnd}<U${r})))+1,"")` },
            { formula: `IF(AND(A${r}<>"",B${r}=IF(ISNUMBER(alldr!$C$5),TEXT(alldr!$C$5,"dd-mm-yyyy"),alldr!$C$5),tran!$V${r}<>"Cancelled"),A${r},"")` },
            { formula: `IF(Y${r}="",0,IF(SUMPRODUCT(--($Y$2:Y${r}=Y${r}))=1,1,0))` },
            { formula: `IF(Z${r}=1,SUMPRODUCT(($Z$2:$Z$${srcEnd}=1)*($Y$2:$Y$${srcEnd}<Y${r}))+1,"")` },
          ]
        : [null, null, null, null, null, null, null]),
      r === 2
        ? { formula: 'IF(J2=1,I2,"")' }
        : { formula: `IF(J${r}=1,IF(AB${r - 1}="",I${r},AB${r - 1}&", "&I${r}),AB${r - 1})` },
      r <= L.maxRows + 1
        ? {
            formula: routeCol
              ? `pana!${routeCol}${L.dataStartRow + r - 2}`
              : `IF(pana!$${L.rowHelperCol}${L.dataStartRow + r - 2}="","",INDEX(tran!$H:$H,pana!$${L.rowHelperCol}${L.dataStartRow + r - 2}))`,
          }
        : null,
      r <= L.maxRows + 1
        ? { formula: `IF(AC${r}="",0,IF(SUMPRODUCT(--($AC$2:AC${r}=AC${r}))=1,1,0))` }
        : null,
      r <= L.maxRows + 1
        ? (r === 2
            ? { formula: 'IF(AD2=1,AC2,"")' }
            : { formula: `IF(AD${r}=1,IF(AE${r - 1}="",AC${r},AE${r - 1}&", "&AC${r}),AE${r - 1})` })
        : null,
      { formula: `IFERROR(IF(tran!$T${r}="",0,IF(ISNUMBER(tran!$T${r}),tran!$T${r},VALUE(SUBSTITUTE(tran!$T${r},",","")))),0)` },
    ];
    helper.addRow(rowVals);
  }

  // 8. Sheet: tran
  const tran = wb.addWorksheet('tran');
  tran.addRow(TRAN_HEADERS);
  if (importedData?.tranRows?.length) {
    importedData.tranRows.forEach((row) => tran.addRow(row));
  }

  // 9. Sheet: outlet
  const outlet = wb.addWorksheet('outlet');
  outlet.addRow(OUTLET_HEADERS);
  if (importedData?.outletRows?.length) {
    importedData.outletRows.forEach((row) => outlet.addRow(row));
  }

  return wb;
}
