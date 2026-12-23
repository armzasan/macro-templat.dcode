import React, { useEffect, useMemo, useState } from 'react';
import * as XLSX from 'xlsx';
import { DEFAULT_GIN_CONFIG } from './templateConfig.js';
import { colLetter } from './excelBuilder.js';
import { customizeOriginalGinXlsm } from './xlsmBuilder.js';

export default function GinCustomizer({ onBack, adminSettings, allowDownload = true, downloadNote = '' }) {
  const [config, setConfig] = useState(() => structuredClone(DEFAULT_GIN_CONFIG));
  const [exporting, setExporting] = useState(false);
  const [remotePm, setRemotePm] = useState([]);
  const [stockInqFile, setStockInqFile] = useState(null);

  useEffect(() => {
    fetch(`${import.meta.env.BASE_URL}gin_product_master.json`, { cache: 'no-store' })
      .then((r) => (r.ok ? r.json() : null))
      .then((rows) => {
        if (Array.isArray(rows) && rows.length > 0) setRemotePm(rows);
      })
      .catch(() => {});
  }, []);

  const activeProductMaster = adminSettings?.ginProductMaster?.length ? adminSettings.ginProductMaster : remotePm;
  const customPmCount = activeProductMaster.length;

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

  const handleExport = async () => {
    setExporting(true);
    try {
      const res = await fetch(`${import.meta.env.BASE_URL}gin_template.xlsm`, { cache: 'no-store' });
      if (!res.ok) throw new Error('ไม่พบไฟล์ต้นฉบับ gin_template.xlsm');
      const buf = await res.arrayBuffer();
      const vbaRes = await fetch(`${import.meta.env.BASE_URL}vbaProject_gin.bin`, { cache: 'no-store' }).catch(() => null);
      const vbaBuf = vbaRes?.ok ? await vbaRes.arrayBuffer() : null;
      let seqRows = null;
      try {
        let seqBuf = null;
        if (adminSettings?.stockProductSequence?.base64) {
          const bin = atob(adminSettings.stockProductSequence.base64);
          const bytes = new Uint8Array(bin.length);
          for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
          seqBuf = bytes;
        } else {
          const seqRes = await fetch(`${import.meta.env.BASE_URL}stock/product_sequence_hpc.xlsx`, {
            cache: 'no-store',
          });
          if (seqRes.ok) seqBuf = new Uint8Array(await seqRes.arrayBuffer());
        }
        if (seqBuf) {
          const wbSeq = XLSX.read(seqBuf, { type: 'array' });
          const wsSeq = wbSeq.Sheets[wbSeq.SheetNames[0]];
          seqRows = XLSX.utils
            .sheet_to_json(wsSeq, { header: 1, raw: true, defval: '' })
            .filter((r) => r.some((v) => v !== '' && v !== null && v !== undefined));
        }
      } catch {
        seqRows = null;
      }
      let stockInquiryRows = null;
      if (stockInqFile) {
        const wbSi = XLSX.read(new Uint8Array(await stockInqFile.arrayBuffer()), { type: 'array' });
        const wsSi = wbSi.Sheets['Stock Inquiry ll'] || wbSi.Sheets[wbSi.SheetNames[0]];
        stockInquiryRows = XLSX.utils
          .sheet_to_json(wsSi, { header: 1, raw: true, defval: '' })
          .filter((r) => r.some((v) => v !== '' && v !== null && v !== undefined));
      }
      const outBytes = await customizeOriginalGinXlsm(
        buf,
        config,
        activeProductMaster,
        vbaBuf,
        seqRows,
        adminSettings?.ginFormulas || null,
        stockInquiryRows,
      );
      const blob = new Blob([outBytes], {
        type: 'application/vnd.ms-excel.sheet.macroEnabled.12',
      });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = 'Template_GIN (V.2) 2106.xlsm';
      a.click();
      URL.revokeObjectURL(url);
    } catch (err) {
      alert(`ส่งออกไฟล์ไม่สำเร็จ: ${err.message}`);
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
          <h1>02 ใบเรียง GIN (Picklist)</h1>
          <span className="badge">
            {customPmCount > 0
              ? `ต้นฉบับ 100% + Product master ${customPmCount} รายการ`
              : 'ต้นฉบับ 100% (สี / ฟอนต์ / ปุ่ม / Macro ครบ)'}
          </span>
        </div>
        <div className="topbar-actions">
          <button
            type="button"
            className="btn btn-ghost"
            onClick={() => setConfig(structuredClone(DEFAULT_GIN_CONFIG))}
          >
            รีเซ็ตค่าเริ่มต้น
          </button>
          <button
            type="button"
            className="btn btn-primary"
            onClick={handleExport}
            disabled={exporting || !allowDownload}
          >
            {!allowDownload
              ? 'ปิดดาวน์โหลดชั่วคราว'
              : exporting
                ? 'กำลังสร้างไฟล์ .xlsm...'
                : 'ส่งออกเป็น .xlsm (เหมือนต้นฉบับ)'}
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
            <h2>1. ตั้งค่าหน้ากระดาษ & แนบไฟล์</h2>
            <label className="field">
              <span>แนวกระดาษตอนพิมพ์ (A4)</span>
              <div className="segmented">
                <button
                  type="button"
                  className={config.orientation === 'landscape' ? 'active' : ''}
                  onClick={() => setConfig((p) => ({ ...p, orientation: 'landscape' }))}
                >
                  แนวนอน (Landscape)
                </button>
                <button
                  type="button"
                  className={config.orientation === 'portrait' ? 'active' : ''}
                  onClick={() => setConfig((p) => ({ ...p, orientation: 'portrait' }))}
                >
                  แนวตั้ง (Portrait)
                </button>
              </div>
            </label>
            <label className="field" style={{ marginTop: 10 }}>
              <span>แนบไฟล์ Stock Inquiry ll (ไม่บังคับ)</span>
              <input
                type="file"
                accept=".xlsx,.xlsb,.xlsm,.xls,.csv"
                onChange={(e) => setStockInqFile(e.target.files?.[0] || null)}
              />
              {stockInqFile && (
                <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: 12, color: '#15803d', marginTop: 4 }}>
                  <span>แนบแล้ว: {stockInqFile.name}</span>
                  <button type="button" className="link-btn" style={{ color: '#dc2626' }} onClick={() => setStockInqFile(null)}>
                    ลบ
                  </button>
                </div>
              )}
            </label>
          </section>

          <section className="card">
            <div className="card-head">
              <h2>2. จัดการคอลัมน์ตอนพิมพ์ ({visibleCols.length}/19)</h2>
              <span className="hint">วางข้อมูล DCODE ที่ B5 ได้ตรงช่องเสมอ — สลับ/ซ่อนจะมีผลตอนกด ปริ้น A4</span>
            </div>
            <div className="col-list">
              {config.columns.map((col, idx) => (
                <div key={col.id} className={`col-item ${col.enabled ? '' : 'disabled'}`}>
                  <div className="col-item-top">
                    <input
                      type="checkbox"
                      checked={col.enabled}
                      onChange={(e) => updateColumn(idx, { enabled: e.target.checked })}
                      title="แสดง/ซ่อนคอลัมน์ในไฟล์ Excel"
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
                    <span className={`tag ${col.type === 'formula' ? 'tag-formula' : 'tag-manual'}`}>
                      {col.type === 'formula' ? 'สูตรดึงอัตโนมัติ' : col.printable ? 'พิมพ์ลง A4' : 'ข้อมูลเสริม'}
                    </span>
                    <label className="width-ctrl">
                      กว้าง
                      <input
                        type="number"
                        min={4}
                        max={60}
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
              ตัวอย่างชีท macro (คงสี ฟอนต์ ปุ่ม และ Macro ต้นฉบับ 100%)
            </button>
            <div className="tab-info">แสดง {visibleCols.length} คอลัมน์ จาก 19 คอลัมน์</div>
          </div>

          <div className="sheet-wrapper">
            <div className="sheet-paper">
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 10 }}>
                <div className="sheet-title" style={{ textAlign: 'left' }}>
                  ใบเรียง GIN (Template_GIN V.2 2106)
                </div>
                <div style={{ fontSize: 12, color: '#334155', textAlign: 'right' }}>
                  <div>ปุ่ม Macro เดิม (เรียง GIN / พิมพ์) + สี + ฟอนต์ อยู่ครบ 100%</div>
                </div>
              </div>

              <div className="table-scroll">
                <table className="excel-table">
                  <thead>
                    <tr className="excel-col-letters">
                      <th className="row-num-col" />
                      {visibleCols.map((c) => (
                        <th key={c.id} style={{ minWidth: `${Math.max(c.width * 6.5, 48)}px` }}>
                          {c.colLetter}
                        </th>
                      ))}
                    </tr>
                    <tr className="excel-header-row">
                      <th className="row-num-col">4</th>
                      {visibleCols.map((c) => (
                        <th key={c.id}>{c.label}</th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    <tr>
                      <td className="row-num-col">5</td>
                      {visibleCols.map((c) => (
                        <td key={c.id} className={`align-${c.align}`}>
                          {c.sample}
                        </td>
                      ))}
                    </tr>
                    <tr className="ellipsis-row">
                      <td className="row-num-col">⋮</td>
                      <td colSpan={visibleCols.length}>
                        ... คอลัมน์ที่เอาติ๊กถูกออกจะถูกซ่อน (hidden) ใน Excel โดยไม่ทำให้สูตรหรือปุ่ม Macro ต้นฉบับพัง ...
                      </td>
                    </tr>
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        </main>
      </div>
    </div>
  );
}
