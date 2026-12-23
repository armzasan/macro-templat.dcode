import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { DEFAULT_CONFIG, DEFAULT_GIN_CONFIG, DEFAULT_STOCK_CONFIG } from '../src/templateConfig.js';
import { buildWorkbook, buildVbaMacro, computeLayout } from '../src/excelBuilder.js';
import { packageAsXlsm, customizeOriginalGinXlsm, customizeStockTemplateXlsx } from '../src/xlsmBuilder.js';

// 1. Default layout matches original spec (12 cols A:L, 300 rows, total row 311, helper col P)
const defaultCfg = { ...structuredClone(DEFAULT_CONFIG), sourceRows: 200 };
const wb1 = buildWorkbook(defaultCfg);
const buf1 = await wb1.xlsx.writeBuffer();
const read1 = new ExcelJS.Workbook();
await read1.xlsx.load(buf1);

const pana1 = read1.getWorksheet('pana');
const helper1 = read1.getWorksheet('helper');
const alldr1 = read1.getWorksheet('alldr');
assert.ok(alldr1, 'alldr sheet should exist');
assert.equal(alldr1.getCell('A1').value, 'สรุปยอดเก็บเงินรายวัน – ทุกคนขับ');
assert.equal(alldr1.getCell('E31').value.formula, 'IF($C$5="","",SUM($E$11:$E$30))');
assert.equal(helper1.getCell('Y2').value.formula, 'IF(AND(A2<>"",B2=IF(ISNUMBER(alldr!$C$5),TEXT(alldr!$C$5,"dd-mm-yyyy"),alldr!$C$5),tran!$V2<>"Cancelled"),A2,"")');
assert.equal(pana1.getCell('A1').value, 'แบบฟอร์มการส่งเงิน');
assert.equal(pana1.getCell('P11').value.formula, 'IF($C$5="","",IFERROR(INDEX(helper!$G$2:$G$200,MATCH(ROW()-10,helper!$H$2:$H$200,0)),""))');
assert.equal(pana1.getCell('I311').value.formula, 'SUM($I$11:$I$310)');
assert.equal(pana1.getCell('I314').value.formula, '$I$311');
assert.equal(pana1.getCell('E325').value.formula, 'IF($E$324=0,"",$J$311-$E$324)');
assert.equal(helper1.getCell('AC2').value.formula, 'pana!D11');

// 2. Customized layout: swap route to col A, hide deliveryDate, add custom col, change maxRows to 50
const customCfg = structuredClone(DEFAULT_CONFIG);
customCfg.maxRows = 50;
customCfg.sourceRows = 200;
customCfg.alldrMaxDrivers = 35;
const routeIdx = customCfg.columns.findIndex((c) => c.id === 'route');
const [routeCol] = customCfg.columns.splice(routeIdx, 1);
customCfg.columns.unshift(routeCol);
customCfg.columns.find((c) => c.id === 'deliveryDate').enabled = false;
customCfg.columns.push({ id: 'custom_note', label: 'หมายเหตุ', subLabel: '', width: 15, align: 'left', enabled: true, type: 'manual' });

const L2 = computeLayout(customCfg);
assert.equal(L2.byId.route.colLetter, 'A');
assert.equal(L2.totalRow, 61);

const wb2 = buildWorkbook(customCfg);
const buf2 = await wb2.xlsx.writeBuffer();
const read2 = new ExcelJS.Workbook();
await read2.xlsx.load(buf2);

const pana2 = read2.getWorksheet('pana');
const helper2 = read2.getWorksheet('helper');
// Helper AC2 now points to pana!A11 because route moved to col A
assert.equal(helper2.getCell('AC2').value.formula, 'pana!A11');
// DueDate falls back to INDEX(tran!$K:$K,...) when deliveryDate column is hidden
const dueLetter = L2.byId.dueDate.colLetter;
assert.ok(pana2.getCell(`${dueLetter}11`).value.formula.includes('INDEX(tran!$K:$K,$P11)'));
// Total row moved to row 61 and sums the shifted amount column
const amtLetter = L2.byId.amount.colLetter;
assert.equal(pana2.getCell(`${amtLetter}61`).value.formula, `SUM($${amtLetter}$11:$${amtLetter}$60)`);
// Summary references shifted amount total cell
assert.equal(pana2.getCell(`${L2.sumValCol}${L2.footerStartRow + 1}`).value.formula, `$${amtLetter}$61`);
// alldr shifted total row for 35 drivers -> row 46
const alldr2 = read2.getWorksheet('alldr');
assert.equal(alldr2.getCell('E46').value.formula, 'IF($C$5="","",SUM($E$11:$E$45))');

// VBA macro dynamically adapts R2, helper col, msg col, print area, and clear ranges (zero ActiveX for Mac+Win)
assert.equal(pana1.getCell('W2').value, 'กรุณาเลือกชื่อคนขับที่ช่อง C5 ก่อน');
assert.equal(pana1.getCell('W5').value, 'ล้างช่อง เงินสด/เช็ค/โอน ทั้งหมด?');
assert.equal(pana2.getCell(`${L2.macroCfgCol}1`).value, 'MacroConfig (auto)');
assert.equal(pana2.getCell(`${L2.macroCfgCol}3`).value, 60);
const vbaCustom = buildVbaMacro(customCfg);
assert.ok(vbaCustom.includes('Private Const DEFAULT_R2 As Long = 60'));
assert.ok(vbaCustom.includes(`DEFAULT_PRINT_AREA As String = "$A$1:$${L2.lastPrintCol}$${L2.lastFooterRow}"`));
assert.ok(!vbaCustom.includes('CreateObject'), 'Must not use Windows-only ActiveX CreateObject');
assert.ok(!vbaCustom.includes('ThisWorkbook'), 'Use ActiveWorkbook to avoid injected ThisWorkbook1 Error 429');
assert.ok(vbaCustom.includes(`${L2.byId.custom_note.colLetter}11:${L2.byId.custom_note.colLetter}60`));
assert.ok(!helper1.getCell('AF2').value.formula.includes('NUMBERVALUE'), 'Avoid _xlfn.NUMBERVALUE');
assert.ok(L2.printArea.includes(`COUNT(pana!$${L2.rowHelperCol}$11:$${L2.rowHelperCol}$60)`), 'Print_Area counts helper col');

// 3. 9-column layout (hide seq, route, dueDate) -> PrintArea must fit A:I (zero wasted J:L columns)
const cfg9 = structuredClone(DEFAULT_CONFIG);
cfg9.sourceRows = 100;
['seq', 'route', 'dueDate'].forEach((id) => {
  cfg9.columns.find((c) => c.id === id).enabled = false;
});
const L9 = computeLayout(cfg9);
assert.equal(L9.lastPrintCol, 'I');
assert.equal(L9.cashAmtCol, 'D');
assert.equal(L9.sumLabelCol, 'E');
assert.equal(L9.sumValCol, 'G');
assert.equal(L9.saleLabelCol, 'H');
assert.equal(L9.saleValCol, 'I');
const wb9 = buildWorkbook(cfg9);
await wb9.xlsx.writeBuffer();

// 4. Strictly monochrome: zero background fills anywhere in pana or alldr
for (const ws of [pana1, alldr1]) {
  ws.eachRow((row) => {
    row.eachCell((cell) => {
      assert.ok(!cell.fill || cell.fill.pattern === 'none', `Cell ${ws.name}!${cell.address} must have no fill`);
    });
  });
}

// 5. Pure browser-side .xlsm packaging embeds vbaProject.bin + VML Form Control buttons
const vbaBin = await fs.readFile('./public/vbaProject.bin');
const xlsmBytes = await packageAsXlsm(buf1, vbaBin, { panaSheetIndex: 2, buttonColNum: 14 });
const xlsmZip = await JSZip.loadAsync(xlsmBytes);
assert.ok(xlsmZip.file('xl/vbaProject.bin'), 'xl/vbaProject.bin embedded');
const vml = await xlsmZip.file('xl/drawings/vmlDrawing1.vml').async('string');
assert.ok(vml.includes('<x:FmlaMacro>PrintPana</x:FmlaMacro>'));
assert.ok(vml.includes('<x:FmlaMacro>ClearPayments</x:FmlaMacro>'));
const ct = await xlsmZip.file('[Content_Types].xml').async('string');
assert.ok(ct.includes('macroEnabled.main+xml'));

// 6. Admin formulaOverrides substitute {P} and write custom formula into workbook
const cfgAdmin = {
  ...structuredClone(DEFAULT_CONFIG),
  sourceRows: 100,
  maxRows: 15,
  formulaOverrides: { amount: 'IF({P}="","",ROUND(INDEX(helper!$AF:$AF,{P}),0))' },
};
const wbAdmin = buildWorkbook(cfgAdmin);
assert.equal(wbAdmin.getWorksheet('pana').getCell('I11').value.formula, 'IF($P11="","",ROUND(INDEX(helper!$AF:$AF,$P11),0))');

// 7. Customizing original GIN xlsm hides cols, renames headers, expands Product master >150 rows, and preserves styles + vbaProject.bin
const ginOrig = await fs.readFile('./public/gin_template.xlsm');
const ginCustom = structuredClone(DEFAULT_GIN_CONFIG);
ginCustom.columns[1].enabled = false; // hide col B
ginCustom.columns[2].label = 'ชื่อสินค้าใหม่'; // rename col C
const manyPm = Array.from({ length: 180 }, (_, i) => ['HOME CARE', `CAT_${i}`, `BRAND_${i}`]);
const sampleSeq = [
  ['Material', 'Category', 'SubcCategory', 'Brand', 'PackSize', 'Variant'],
  [99998888, 'CAT_TEST', 'SUB_TEST', 'BRAND_TEST', 'PACK_TEST', 'VAR_TEST'],
];
const sampleSi = [
  ['Category', 'Brand', 'Product Code'],
  ['FABRIC CLEANING', 'OMO', '62743715-01'],
];
const customGinBytes = await customizeOriginalGinXlsm(
  ginOrig,
  ginCustom,
  manyPm,
  null,
  sampleSeq,
  { R: '="CUSTOM_CAT_FORMULA"' },
  sampleSi,
);
const customGinZip = await JSZip.loadAsync(customGinBytes);
assert.ok(customGinZip.file('xl/vbaProject.bin'), 'vbaProject.bin preserved');
assert.ok(customGinZip.file('xl/styles.xml'), 'original styles.xml preserved');
const s2Xml = await customGinZip.file('xl/worksheets/sheet2.xml').async('string');
assert.ok(s2Xml.includes('ชื่อสินค้าใหม่'), 'col C header renamed');
assert.ok(s2Xml.includes('$A$2:$A$181'), 'Product master lookup range expanded to row 181');
assert.ok(s2Xml.includes('&quot;CUSTOM_CAT_FORMULA&quot;'), 'Admin GIN formula override applied to R5:R604');
assert.ok(s2Xml.includes('r="AB14"') && !s2Xml.includes('AB14" t="inlineStr"><is><t>A,B,'), 'hidden col B excluded from AB14 print order');
const pmXml = await customGinZip.file('xl/worksheets/sheet4.xml').async('string');
assert.ok(pmXml.includes('BRAND_179'), '180th Product master row written');
const seqXml = await customGinZip.file('xl/worksheets/sheet3.xml').async('string');
assert.ok(seqXml.includes('<v>99998888</v>') && seqXml.includes('BRAND_TEST'), 'Product Sequence HPC patched into sheet3.xml');
const s7Xml = await customGinZip.file('xl/worksheets/sheet7.xml').async('string');
assert.ok(s7Xml.includes('outlet!$F:$F') && !s7Xml.includes('outlet!$F$2:$F$4000'), 'sheet7 pana upgraded to full outlet column');
const s5Xml = await customGinZip.file('xl/worksheets/sheet5.xml').async('string');
assert.ok(s5Xml.includes('62743715-01'), 'user Stock Inquiry ll patched into sheet5.xml');

// 8. Reordering GIN columns keeps macro sheet B:O fixed for DCODE paste and writes print order into AB14/AB15
const ginReorder = structuredClone(DEFAULT_GIN_CONFIG);
const skuIdx = ginReorder.columns.findIndex((c) => c.id === 'sku');
const [skuCol] = ginReorder.columns.splice(skuIdx, 1);
ginReorder.columns.unshift(skuCol); // move sku to first print column
const reorderedGinBytes = await customizeOriginalGinXlsm(ginOrig, ginReorder, []);
const reorderedZip = await JSZip.loadAsync(reorderedGinBytes);
const s2Reordered = await reorderedZip.file('xl/worksheets/sheet2.xml').async('string');
assert.ok(s2Reordered.includes('<c r="E4"') && s2Reordered.includes('รหัสสินค้า'), 'macro sheet keeps SKU in fixed paste col E');
assert.ok(s2Reordered.includes('r="AB1"') && s2Reordered.includes('MacroConfig (auto)'), 'MacroConfig written to AB1');
assert.ok(s2Reordered.includes('<c r="AB14" t="inlineStr"><is><t>E,A,'), 'AB14 records print column order starting with E');
assert.ok(s2Reordered.includes('r="AB15"'), 'AB15 records print column widths');

// 9. Module 03: Customizing Stock Template in LE.xlsx writes 19-col StockLayout (auto) into Z1:AC20
const stockOrig = await fs.readFile('./public/stock/template_in_le.xlsx');
const stockCfg = structuredClone(DEFAULT_STOCK_CONFIG);
stockCfg.columns[9].enabled = false; // hide PO Qty
stockCfg.columns[3].label = 'ชื่อสินค้า LE'; // rename Article Description
const stockBytes = await customizeStockTemplateXlsx(stockOrig, stockCfg);
const stockZip = await JSZip.loadAsync(stockBytes);
const stXml = await stockZip.file('xl/worksheets/sheet1.xml').async('string');
assert.ok(stXml.includes('r="Z1"') && stXml.includes('StockLayout (auto)'), 'StockLayout marker written');
assert.ok(stXml.includes('<c r="AA11"><v>0</v></c>'), 'hidden flag written for PO Qty');
assert.ok(stXml.includes('ชื่อสินค้า LE'), 'custom header label written');

console.log('ALL FORMULA & LAYOUT ASSERTIONS PASSED');
