export const TRAN_HEADERS = [
  'เลขที่เอกสาร', 'รหัสร้านค้า', 'ชื่อร้านค้ายาว', 'PJP เซลล์แมน/PJP สายส่ง',
  'PJP เซลล์/PJP คนส่งของ', 'รหัส Section', 'ชื่อส่วน', 'หมายเลข PJP',
  'เวลาสั่งซื้อ', 'วันที่เอกสาร', 'วันที่จัดส่ง', 'วันที่จัดส่งจริง',
  'จำนวนรวม (GSV)', 'ส่วนเพิ่มราคา', 'จำนวนส่วนลด', 'DYP.......NIV',
  'มูลค่าภาษี', 'จํานวนเงินที่ได้รับ', 'DYP.......CreditNoteAdjustmentAmount',
  'ยอดสุทธิ', 'DYP.......NetPayable', 'สถานะเอกสาร', 'DYP.......AllocatedStatus',
  'สถานะการดำเนินการ', 'ช่องทางความต้องการ', 'เลขอ้างอิง DDT', 'หมายเลขใบจัดสินค้า',
  'เลขที่อ้างอิงใบแจ้งหนี้', 'เลขที่ใบแจ้งหนี้', 'DYP.......invoicedate',
  'DYP.......soldto', 'DYP.......einvoiceURL', 'DYP.......DeliverySource',
];

export const OUTLET_HEADERS = [
  'Region', 'City', 'Distributor Code & Name', 'Site Code', 'Site Name',
  'Outlet Code', 'Outlet Name', 'Outlet Short Name', 'Outlet Subtype Code',
  'Outlet Subtype Name', 'Outlet Type Code', 'Outlet Type Name', 'Outlet Status',
  'Salesman Name', 'PJP', 'Section Code', 'Section Name',
  'Coordinate longitude', 'Coordinate latitude', 'Credit Days', 'Credit Limit',
  'Business Phone Number', 'eRTM Flag/B2B Flag', 'B2B Mobile Number', 'Address',
];

export const DEFAULT_COLUMNS = [
  { id: 'seq', label: 'ลำดับ', subLabel: '', width: 7, align: 'center', enabled: true, type: 'formula', sample: '1' },
  { id: 'outletCode', label: 'รหัสลูกค้า', subLabel: '', width: 13, align: 'center', enabled: true, type: 'formula', sample: 'OUT00123' },
  { id: 'outletName', label: 'ชื่อร้านค้า', subLabel: '', width: 28, align: 'left', enabled: true, type: 'formula', sample: 'ร้านสมบูรณ์การค้า' },
  { id: 'route', label: 'สายวิ่ง', subLabel: '', width: 11, align: 'center', enabled: true, type: 'formula', sample: 'PJP-01' },
  { id: 'invoiceNo', label: 'เลขที่บิล(RK)', subLabel: '', width: 16, align: 'center', enabled: true, type: 'formula', sample: 'RK26120001' },
  { id: 'deliveryDate', label: 'วันที่จัดส่ง', subLabel: '', width: 12, align: 'center', enabled: true, type: 'formula', sample: '07-12-2026' },
  { id: 'dueDate', label: 'วันที่ต้องเก็บเงิน', subLabel: '', width: 13, align: 'center', enabled: true, type: 'formula', sample: '14-12-2026' },
  { id: 'paymentType', label: 'ประเภทชำระเงิน', subLabel: '', width: 18, align: 'center', enabled: true, type: 'formula', sample: 'ชำระเงินภายใน 7 วัน' },
  { id: 'amount', label: 'จำนวนเงิน', subLabel: 'บาท', width: 13, align: 'right', enabled: true, type: 'formula', isMoney: true, sample: '1,250.00' },
  { id: 'cash', label: 'เงินสด', subLabel: '', width: 12, align: 'right', enabled: true, type: 'manual', isMoney: true, sample: '' },
  { id: 'transfer', label: 'โอน', subLabel: '', width: 12, align: 'right', enabled: true, type: 'manual', isMoney: true, sample: '' },
  { id: 'cheque', label: 'เช็ค', subLabel: '', width: 12, align: 'right', enabled: true, type: 'manual', isMoney: true, sample: '' },
];

export const DEFAULT_CONFIG = {
  title: 'แบบฟอร์มการส่งเงิน',
  maxRows: 300,
  sourceRows: 5000,
  outletRows: 10000,
  orientation: 'landscape',
  showCashTable: true,
  showSummaryTable: true,
  showSaleSummary: true,
  showSignatures: true,
  includeAlldr: true,
  alldrTitle: 'สรุปยอดเก็บเงินรายวัน – ทุกคนขับ',
  alldrMaxDrivers: 20,
  columns: DEFAULT_COLUMNS.map((c) => ({ ...c })),
};

export const DEFAULT_GIN_COLUMNS = [
  { id: 'seq', label: 'ลำดับ', width: 5, align: 'center', enabled: true, printable: true, type: 'input', sample: '1' },
  { id: 'itemType', label: 'ลักษณะสินค้า', width: 11.5, align: 'center', enabled: true, printable: true, type: 'input', sample: 'Sales' },
  { id: 'desc', label: 'คำอธิบายสินค้า', width: 35, align: 'left', enabled: true, printable: true, type: 'input', sample: 'OMO PLUS WHITE 20B 6X6X200G' },
  { id: 'warehouse', label: 'คลัง', width: 8, align: 'center', enabled: true, printable: true, type: 'input', sample: 'Sound' },
  { id: 'sku', label: 'รหัสสินค้า', width: 9.5, align: 'center', enabled: true, printable: true, type: 'input', sample: '62764290' },
  { id: 'batch', label: 'Batch', width: 9.5, align: 'center', enabled: true, printable: true, type: 'input', sample: '46023' },
  { id: 'stock', label: 'สินค้าคงคลัง', width: 11, align: 'center', enabled: true, printable: true, type: 'input', sample: '8-0-2' },
  { id: 'ordCase', label: 'ลัง.', width: 7, align: 'right', enabled: true, printable: true, type: 'input', sample: '0' },
  { id: 'ordPack', label: 'แพ็ค.', width: 7, align: 'right', enabled: true, printable: true, type: 'input', sample: '2' },
  { id: 'ordPiece', label: 'ชิ้น.', width: 7, align: 'right', enabled: true, printable: true, type: 'input', sample: '0' },
  { id: 'pickCase', label: 'ลัง', width: 7, align: 'right', enabled: true, printable: true, type: 'input', sample: '0' },
  { id: 'pickPack', label: 'แพ็ค', width: 7, align: 'right', enabled: true, printable: true, type: 'input', sample: '2' },
  { id: 'pickPiece', label: 'ชิ้น', width: 7, align: 'right', enabled: true, printable: true, type: 'input', sample: '0' },
  { id: 'gsv', label: 'ยอดรวมก่อนส่วนลด (GSV)', width: 22, align: 'right', enabled: true, printable: false, type: 'input', sample: '338.67' },
  { id: 'weight', label: 'น้ำหนัก (กก.)', width: 11.5, align: 'right', enabled: true, printable: false, type: 'input', sample: '2.63' },
  { id: 'reason', label: 'เหตุผลที่จัดไม่ได้', width: 28, align: 'left', enabled: true, printable: false, type: 'input', sample: '' },
  { id: 'bu', label: 'กลุ่มผลิตภัณฑ์', width: 18, align: 'left', enabled: true, printable: false, type: 'formula', sample: 'HOME CARE' },
  { id: 'category', label: 'หมวดหมู่', width: 25, align: 'left', enabled: true, printable: false, type: 'formula', sample: 'FABRIC CLEANING' },
  { id: 'brand', label: 'แบรนด์', width: 12.5, align: 'left', enabled: true, printable: false, type: 'formula', sample: 'OMO' },
];

export const DEFAULT_GIN_CONFIG = {
  orientation: 'landscape',
  columns: DEFAULT_GIN_COLUMNS.map((c) => ({ ...c })),
};

export const DEFAULT_STOCK_COLUMNS = [
  { id: 'loc', origCol: 1, label: 'Storage Location', width: 14, enabled: true, sample: '01-Sound' },
  { id: 'brand', origCol: 2, label: 'Brand', width: 14, enabled: true, sample: 'OMO' },
  { id: 'art', origCol: 3, label: 'Article No', width: 12, enabled: true, sample: '64766471' },
  { id: 'desc', origCol: 4, label: 'Article Description', width: 42, enabled: true, sample: 'OMO PLUS WHITE 20B 6X6X200G' },
  { id: 'pack', origCol: 5, label: 'Packsize', width: 10, enabled: true, sample: '6X6' },
  { id: 'scs', origCol: 6, label: 'Stock Quantity (CS)', width: 12, enabled: true, sample: '12' },
  { id: 'ssh', origCol: 7, label: 'Stock Quantity (SH)', width: 12, enabled: true, sample: '0' },
  { id: 'spc', origCol: 8, label: 'Stock Quantity (PC)', width: 12, enabled: true, sample: '0' },
  { id: 'sval', origCol: 9, label: 'Stock Value', width: 14, enabled: true, sample: '4,428.00' },
  { id: 'po', origCol: 10, label: 'PO Qty', width: 12, enabled: true, sample: '0/0/0' },
  { id: 'so', origCol: 11, label: 'Open SO Quantity', width: 14, enabled: true, sample: '0/0/0' },
  { id: 'bcs', origCol: 12, label: 'Balance Quantity (CS)', width: 12, enabled: true, sample: '12' },
  { id: 'bsh', origCol: 13, label: 'Balance Quantity (SH)', width: 12, enabled: true, sample: '0' },
  { id: 'bpc', origCol: 14, label: 'Balance Quantity (PC)', width: 12, enabled: true, sample: '0' },
  { id: 'price', origCol: 15, label: 'MOVING AVERAGE PRICE(CS)', width: 16, enabled: true, sample: '369.00' },
  { id: 'status', origCol: 16, label: 'Status', width: 10, enabled: true, sample: 'Active' },
  { id: 'cat', origCol: 17, label: 'CATEGORY DESC', width: 22, enabled: true, sample: 'FABRIC CLEANING' },
  { id: 'pstat', origCol: 18, label: 'Product Status', width: 14, enabled: true, sample: 'Active' },
  { id: 'map', origCol: 19, label: 'Mapp / Un-mapp', width: 14, enabled: true, sample: 'Mapped' },
];

export const DEFAULT_STOCK_CONFIG = {
  includeSampleDaily: true,
  columns: DEFAULT_STOCK_COLUMNS.map((c) => ({ ...c })),
};
