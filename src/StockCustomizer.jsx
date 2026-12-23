import React, { useMemo, useState } from 'react';
import JSZip from 'jszip';
import { DEFAULT_STOCK_COLUMNS, DEFAULT_STOCK_CONFIG } from './templateConfig.js';
import { colLetter } from './excelBuilder.js';
import { customizeStockTemplateXlsx } from './xlsmBuilder.js';

const STOCK_THAI_LABELS = {
  loc: 'คลังสินค้า',
  brand: 'แบรนด์',
  art: 'รหัสสินค้า',
  desc: 'ชื่อสินค้า',
  pack: 'ขนาดบรรจุ',
  scs: 'สต็อก (ลัง)',
  ssh: 'สต็อก (แพ็ค)',
  spc: 'สต็อก (ชิ้น)',
  sval: 'มูลค่าสต็อก',
  po: 'สินค้ารอรับ (PO)',
  so: 'ยอดจอง (SO)',
  bcs: 'คงเหลือ (ลัง)',
  bsh: 'คงเหลือ (แพ็ค)',
  bpc: 'คงเหลือ (ชิ้น)',
  price: 'ราคาเฉลี่ย (ต่อลัง)',
  status: 'สถานะ',
  cat: 'หมวดหมู่สินค้า',
  pstat: 'สถานะสินค้า',
  map: 'สถานะจับคู่ (Map)',
};
const STOCK_EN_LABELS = Object.fromEntries(DEFAULT_STOCK_COLUMNS.map((c) => [c.id, c.label]));

const STOCK_FILES = [
  { url: 'stock/macro_stock_template.xlsb', name: 'Macro Stock Template.xlsb', required: true },
  { url: 'stock/template_in_le.xlsx', name: 'Template in LE.xlsx', required: true, custom: true },
  { url: 'stock/list_of_sku_huasuer.xlsx', name: 'List of SKU Huasuer.xlsx', required: true },
  { url: 'stock/product_sequence_hpc.xlsx', name: 'Product Sequence HPC.xlsx', required: true },
  { url: 'stock/inventory_summary_listing.xlsx', name: 'Inventory Summary Listing.xlsx', required: false },
  { url: 'stock/stock_in_dcode.xlsx', name: 'Stock in Dcode.xlsx', required: false },
];

export default function StockCustomizer({ onBack, adminSettings, allowDownload = true, downloadNote = '' }) {
  const [config, setConfig] = useState(() => structuredClone(DEFAULT_STOCK_CONFIG));
  const [exporting, setExporting] = useState(false);
  const [userInvFile, setUserInvFile] = useState(null);
  const [userStockFile, setUserStockFile] = useState(null);
  const customSeq = adminSettings?.stockProductSequence || null;

  const visibleCols = useMemo(
    () => config.columns.map((c, i) => ({ ...c, colLetter: colLetter(i + 1) })).filter((c) => c.enabled),
    [config.columns],
  );

  const updateColumn = (idx, patch) => {
    setConfig((prev) => {
      const next = prev.columns.map((c, i) => (i === idx ? { ...c, ...patch } : c));
      if (!next.some((c) => c.enabled)) return prev;
      return { ...prev, columns: next };
    });
  };

  const moveColumn = (idx, dir) => {
    setConfig((prev) => {
      const target = idx + dir;
      if (target < 0 || target >= prev.columns.length) return prev;
      const next = [...prev.columns];
      [next[idx], next[target]] = [next[target], next[idx]];
      return { ...prev, columns: next };
    });
  };

  const handleDownloadZip = async () => {
    setExporting(true);
    try {
      const zip = new JSZip();
      const folder = zip.folder('Macro Covert stock 8.2');
      const filesToPack = STOCK_FILES.filter(
        (f) =>
          f.required ||
          config.includeSampleDaily ||
          (f.name === 'Inventory Summary Listing.xlsx' && userInvFile) ||
          (f.name === 'Stock in Dcode.xlsx' && userStockFile),
      );

      for (const f of filesToPack) {
        if (f.name === 'Inventory Summary Listing.xlsx' && userInvFile) {
          folder.file(f.name, new Uint8Array(await userInvFile.arrayBuffer()));
          continue;
        }
        if (f.name === 'Stock in Dcode.xlsx' && userStockFile) {
          folder.file(f.name, new Uint8Array(await userStockFile.arrayBuffer()));
          continue;
        }
        if (f.name === 'Product Sequence HPC.xlsx' && customSeq?.base64) {
          folder.file(f.name, customSeq.base64, { base64: true });
          continue;
        }
        const res = await fetch(`${import.meta.env.BASE_URL}${f.url}`, { cache: 'no-store' });
        if (!res.ok) throw new Error(`ไม่พบไฟล์ ${f.name}`);
        const buf = await res.arrayBuffer();
        const bytes = f.custom ? await customizeStockTemplateXlsx(buf, config) : new Uint8Array(buf);
        folder.file(f.name, bytes);
      }

      const zipBlob = await zip.generateAsync({ type: 'blob', compression: 'DEFLATE' });
      const url = URL.createObjectURL(zipBlob);
      const a = document.createElement('a');
      a.href = url;
      a.download = 'Macro Covert stock 8.2.zip';
      a.click();
      URL.revokeObjectURL(url);
    } catch (err) {
      alert(`สร้างไฟล์ไม่สำเร็จ: ${err.message}`);
    } finally {
      setExporting(false);
    }
  };

  return (
    <div className="app-shell">
      <header className="topbar">
        <div className="topbar-left">
          {onBack && (
            <button type="button" className="btn btn-ghost" onClick={onBack}>
              ← หน้าหลัก
            </button>
          )}
          <h1>03 Macro Stock</h1>
          <span className="badge">
            {customSeq
              ? `Product Sequence HPC: อัปเดตจากหลังบ้าน (${customSeq.name})`
              : 'ชุดไฟล์ครบตามโฟลเดอร์ + ปรับคอลัมน์ผลลัพธ์ 19 คอลัมน์'}
          </span>
        </div>
        <div className="topbar-actions">
          <button
            type="button"
            className="btn btn-ghost"
            onClick={() => setConfig(structuredClone(DEFAULT_STOCK_CONFIG))}
          >
            รีเซ็ตค่าเริ่มต้น
          </button>
          <button
            type="button"
            className="btn btn-primary"
            onClick={handleDownloadZip}
            disabled={exporting || !allowDownload}
          >
            {!allowDownload
              ? 'ปิดดาวน์โหลดชั่วคราว'
              : exporting
                ? 'กำลังรวมไฟล์ .zip...'
                : 'ดาวน์โหลดชุด Macro Stock (.zip)'}
          </button>
        </div>
      </header>

      {!allowDownload && (
        <div className="import-bar" style={{ background: '#fef2f2', color: '#991b1b', borderColor: '#fecaca' }}>
          <span>{downloadNote || 'ผู้ดูแลระบบปิดการดาวน์โหลดชั่วคราว (ยังสามารถปรับแต่งและดูตัวอย่างได้)'}</span>
        </div>
      )}

      <div className="workspace">
        <aside className="sidebar">
          <section className="card">
            <h2>1. ไฟล์ในชุดดาวน์โหลด</h2>
            <label className="check-row">
              <input
                type="checkbox"
                checked={config.includeSampleDaily}
                onChange={(e) => setConfig((p) => ({ ...p, includeSampleDaily: e.target.checked }))}
              />
              <span>แนบไฟล์ตัวอย่างรายวัน (ถ้าไม่ได้อัปโหลดเอง)</span>
            </label>
            <label className="field" style={{ marginTop: 10 }}>
              <span>แนบ Inventory Summary Listing.xlsx (ไม่บังคับ)</span>
              <input
                type="file"
                accept=".xlsx,.xls"
                onChange={(e) => setUserInvFile(e.target.files?.[0] || null)}
              />
              {userInvFile && (
                <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: 12, color: '#15803d', marginTop: 4 }}>
                  <span>แนบแล้ว: {userInvFile.name}</span>
                  <button type="button" className="link-btn" style={{ color: '#dc2626' }} onClick={() => setUserInvFile(null)}>
                    ลบ
                  </button>
                </div>
              )}
            </label>
            <label className="field" style={{ marginTop: 8 }}>
              <span>แนบ Stock in Dcode.xlsx (ไม่บังคับ)</span>
              <input
                type="file"
                accept=".xlsx,.xls"
                onChange={(e) => setUserStockFile(e.target.files?.[0] || null)}
              />
              {userStockFile && (
                <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: 12, color: '#15803d', marginTop: 4 }}>
                  <span>แนบแล้ว: {userStockFile.name}</span>
                  <button type="button" className="link-btn" style={{ color: '#dc2626' }} onClick={() => setUserStockFile(null)}>
                    ลบ
                  </button>
                </div>
              )}
            </label>
          </section>

          <section className="card">
            <div className="card-head">
              <h2>2. ตั้งค่าคอลัมน์ผลลัพธ์ ({visibleCols.length}/19)</h2>
              <span className="hint">ซ่อน/แสดง สลับ ▲ ▼ แก้ชื่อ ปรับกว้าง</span>
            </div>
            <div className="segmented" style={{ marginBottom: 10 }}>
              <button
                type="button"
                className={config.columns.every((c) => c.label === STOCK_EN_LABELS[c.id]) ? 'active' : ''}
                onClick={() =>
                  setConfig((p) => ({
                    ...p,
                    columns: p.columns.map((c) => ({ ...c, label: STOCK_EN_LABELS[c.id] || c.label })),
                  }))
                }
              >
                ชื่อภาษาอังกฤษ (ต้นฉบับ)
              </button>
              <button
                type="button"
                className={config.columns.every((c) => c.label === STOCK_THAI_LABELS[c.id]) ? 'active' : ''}
                onClick={() =>
                  setConfig((p) => ({
                    ...p,
                    columns: p.columns.map((c) => ({ ...c, label: STOCK_THAI_LABELS[c.id] || c.label })),
                  }))
                }
              >
                ชื่อภาษาไทยทั้งหมด
              </button>
            </div>
            <div className="col-list">
              {config.columns.map((col, idx) => (
                <div key={col.id} className={`col-item ${col.enabled ? '' : 'disabled'}`}>
                  <div className="col-item-top">
                    <input
                      type="checkbox"
                      checked={col.enabled}
                      onChange={(e) => updateColumn(idx, { enabled: e.target.checked })}
                    />
                    <span className="col-letter">{colLetter(idx + 1)}</span>
                    <input
                      type="text"
                      className="col-name-input"
                      value={col.label}
                      onChange={(e) => updateColumn(idx, { label: e.target.value })}
                    />
                    <div className="col-controls">
                      <button type="button" onClick={() => moveColumn(idx, -1)} disabled={idx === 0} title="เลื่อนขึ้น">
                        ▲
                      </button>
                      <button
                        type="button"
                        onClick={() => moveColumn(idx, 1)}
                        disabled={idx === config.columns.length - 1}
                        title="เลื่อนลง"
                      >
                        ▼
                      </button>
                    </div>
                  </div>
                  <div className="col-item-meta">
                    <span className="tag tag-manual">คอลัมน์ {colLetter(idx + 1)}</span>
                    <label className="width-ctrl">
                      กว้าง
                      <input
                        type="number"
                        min={5}
                        max={70}
                        value={col.width}
                        onChange={(e) => updateColumn(idx, { width: Number(e.target.value) || 12 })}
                      />
                    </label>
                  </div>
                </div>
              ))}
            </div>
          </section>
        </aside>

        <main className="preview-pane">
          <div className="tabs">
            <button type="button" className="active">
              ตัวอย่างคอลัมน์ Template in LE.xlsx
            </button>
            <div className="tab-info">
              รวม {config.includeSampleDaily ? 6 : 4} ไฟล์ในโฟลเดอร์ Macro Covert stock 8.2.zip
            </div>
          </div>

          <div className="sheet-wrapper">
            <div className="sheet-paper">
              <div className="sheet-title" style={{ textAlign: 'left', marginBottom: 10 }}>
                Template in LE.xlsx (ไฟล์ผลลัพธ์จาก Macro Stock Template.xlsb)
              </div>
              <div className="table-scroll">
                <table className="excel-table">
                  <thead>
                    <tr className="excel-col-letters">
                      <th className="row-num-col" />
                      {visibleCols.map((c) => (
                        <th key={c.id} style={{ minWidth: `${Math.max(c.width * 6, 60)}px` }}>
                          {c.colLetter}
                        </th>
                      ))}
                    </tr>
                    <tr className="excel-header-row">
                      <th className="row-num-col">1</th>
                      {visibleCols.map((c) => (
                        <th key={c.id}>{c.label}</th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    <tr>
                      <td className="row-num-col">2</td>
                      {visibleCols.map((c) => (
                        <td key={c.id}>{c.sample}</td>
                      ))}
                    </tr>
                  </tbody>
                </table>
              </div>

              <div className="formula-card" style={{ marginTop: 16 }}>
                <h3>รายการไฟล์ที่จะได้ใน Macro Covert stock 8.2.zip (แตกไฟล์แล้วรัน Macro Stock Template.xlsb ได้เลย)</h3>
                <ul style={{ margin: 0, paddingLeft: 20, fontSize: 13, color: '#334155', lineHeight: 1.8 }}>
                  {STOCK_FILES.filter((f) => f.required || config.includeSampleDaily).map((f) => (
                    <li key={f.name}>
                      <code>{f.name}</code>
                      {f.custom ? ' — ปรับคอลัมน์ตามที่คุณตั้งค่าด้านซ้าย' : ''}
                    </li>
                  ))}
                </ul>
              </div>
            </div>
          </div>
        </main>
      </div>
    </div>
  );
}
