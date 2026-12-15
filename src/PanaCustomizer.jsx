import React, { useMemo, useState } from 'react';
import * as XLSX from 'xlsx';
import { DEFAULT_CONFIG } from './templateConfig.js';
import { buildWorkbook, buildVbaMacro, computeLayout, getSampleFormulas } from './excelBuilder.js';
import { packageAsXlsm } from './xlsmBuilder.js';

export default function PanaCustomizer({ onBack, adminSettings }) {
  const [config, setConfig] = useState(() => ({
    ...structuredClone(DEFAULT_CONFIG),
    ...(adminSettings?.defaults || {}),
    formulaOverrides: adminSettings?.formulaOverrides || {},
  }));
  const [importedData, setImportedData] = useState(null);
  const [importStatus, setImportStatus] = useState('');
  const [exporting, setExporting] = useState(false);
  const [activeTab, setActiveTab] = useState('preview');
  const [newColName, setNewColName] = useState('');
  const [copiedVba, setCopiedVba] = useState(false);

  const layout = useMemo(() => computeLayout(config), [config]);
  const sampleFormulas = useMemo(() => getSampleFormulas(config), [config]);
  const vbaCode = useMemo(() => buildVbaMacro(config), [config]);

  const handleCopyVba = async () => {
    const pasteable = vbaCode.replace(/^Attribute VB_Name.*\r?\n/, '');
    await navigator.clipboard.writeText(pasteable);
    setCopiedVba(true);
    setTimeout(() => setCopiedVba(false), 2000);
  };

  const handleDownloadBas = () => {
    const blob = new Blob([vbaCode], { type: 'text/plain;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `PanaPrint_${config.maxRows}rows.bas`;
    a.click();
    URL.revokeObjectURL(url);
  };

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

  const addCustomColumn = () => {
    const label = newColName.trim();
    if (!label) return;
    setConfig((prev) => ({
      ...prev,
      columns: [
        ...prev.columns,
        {
          id: `custom_${Date.now()}`,
          label,
          subLabel: '',
          width: 14,
          align: 'left',
          enabled: true,
          type: 'manual',
          isMoney: false,
          custom: true,
          sample: '',
        },
      ],
    }));
    setNewColName('');
  };

  const removeCustomColumn = (idx) => {
    setConfig((prev) => ({
      ...prev,
      columns: prev.columns.filter((_, i) => i !== idx),
    }));
  };

  const handleImportFile = async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setImportStatus('กำลังอ่านไฟล์...');
    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: 'array' });
      const readRows = (name) => {
        const ws = wb.Sheets[name];
        if (!ws) return [];
        const rows = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '' });
        return rows.slice(1).filter((r) => r.some((v) => v !== '' && v !== null && v !== undefined));
      };
      const tranRows = readRows('tran');
      const outletRows = readRows('outlet');
      setImportedData({ fileName: file.name, tranRows, outletRows });
      setImportStatus(`นำเข้าแล้ว: ${file.name} (tran ${tranRows.length} แถว, outlet ${outletRows.length} แถว)`);
    } catch (err) {
      setImportStatus(`อ่านไฟล์ไม่สำเร็จ: ${err.message}`);
    }
    e.target.value = '';
  };

  const downloadBlob = (blob, filename) => {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    a.click();
    URL.revokeObjectURL(url);
  };

  const handleExport = async (format = 'xlsm') => {
    setExporting(true);
    try {
      const wb = buildWorkbook(config, importedData);
      const buffer = await wb.xlsx.writeBuffer();
      const safeTitle = (config.title || 'pana_template').replace(/[^\u0E00-\u0E7Fa-zA-Z0-9_-]+/g, '_');

      if (format === 'xlsm') {
        const vbaRes = await fetch(`${import.meta.env.BASE_URL}vbaProject.bin`);
        if (!vbaRes.ok) throw new Error('ไม่พบไฟล์ vbaProject.bin');
        const vbaBuf = await vbaRes.arrayBuffer();
        const panaSheetIndex = config.includeAlldr !== false ? 2 : 1;
        const buttonColNum = Math.max(layout.lastPrintColNum + 2, 14);
        const xlsmBytes = await packageAsXlsm(buffer, vbaBuf, { panaSheetIndex, buttonColNum });
        const xlsmBlob = new Blob([xlsmBytes], {
          type: 'application/vnd.ms-excel.sheet.macroEnabled.12',
        });
        downloadBlob(xlsmBlob, `${safeTitle}_${config.maxRows}rows.xlsm`);
      } else {
        const blob = new Blob([buffer], {
          type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        });
        downloadBlob(blob, `${safeTitle}_${config.maxRows}rows.xlsx`);
      }
    } catch (err) {
      alert(`ส่งออกไฟล์ไม่สำเร็จ: ${err.message}`);
    } finally {
      setExporting(false);
    }
  };

  const resetDefault = () => {
    setConfig({
      ...structuredClone(DEFAULT_CONFIG),
      ...(adminSettings?.defaults || {}),
      formulaOverrides: adminSettings?.formulaOverrides || {},
    });
  };

  const activeColCount = layout.cols.length;

  return (
    <div className="app-shell">
      <header className="topbar">
        <div className="topbar-left">
          {onBack && (
            <button type="button" className="btn btn-ghost" onClick={onBack}>
              ← หน้าหลัก
            </button>
          )}
          <h1>ออกแบบฟอร์มส่งเงิน Excel (ใบปะหน้า)</h1>
          <span className="badge">สูตร Excel ปรับตาม Layout อัตโนมัติ</span>
        </div>
        <div className="topbar-actions">
          <label className="btn btn-secondary">
            นำเข้าข้อมูลเดิม (.xlsb / .xlsx)
            <input type="file" accept=".xlsb,.xlsx,.xls" onChange={handleImportFile} hidden />
          </label>
          <button type="button" className="btn btn-ghost" onClick={resetDefault}>
            รีเซ็ตค่าเริ่มต้น
          </button>
          <button type="button" className="btn btn-secondary" onClick={() => handleExport('xlsx')} disabled={exporting}>
            ส่งออก .xlsx
          </button>
          <button type="button" className="btn btn-primary" onClick={() => handleExport('xlsm')} disabled={exporting}>
            {exporting ? 'กำลังสร้างไฟล์ .xlsm...' : 'ส่งออกเป็น .xlsm (พร้อมปุ่ม)'}
          </button>
        </div>
      </header>

      {importStatus && (
        <div className="import-bar">
          <span>{importStatus}</span>
          {importedData && (
            <button
              type="button"
              className="link-btn"
              onClick={() => {
                setImportedData(null);
                setImportStatus('');
              }}
            >
              ล้างข้อมูลนำเข้า (ส่งออกเป็นเทมเพลตเปล่า)
            </button>
          )}
        </div>
      )}

      <div className="workspace">
        <aside className="sidebar">
          <section className="card">
            <h2>1. หัวฟอร์มและความจุ</h2>
            <label className="field">
              <span>ชื่อฟอร์ม (ช่อง A1)</span>
              <input
                type="text"
                value={config.title}
                onChange={(e) => setConfig((p) => ({ ...p, title: e.target.value }))}
              />
            </label>

            <div className="field-row">
              <label className="field">
                <span>จำนวนบิลสูงสุด (แถว)</span>
                <input
                  type="number"
                  min={10}
                  max={2000}
                  step={10}
                  value={config.maxRows}
                  onChange={(e) => setConfig((p) => ({ ...p, maxRows: Number(e.target.value) || 300 }))}
                />
              </label>
              <label className="field">
                <span>แถวข้อมูล tran (helper)</span>
                <select
                  value={config.sourceRows}
                  onChange={(e) => setConfig((p) => ({ ...p, sourceRows: Number(e.target.value) }))}
                >
                  <option value={1000}>1,000 แถว (ไฟล์เบา)</option>
                  <option value={3000}>3,000 แถว</option>
                  <option value={5000}>5,000 แถว (มาตรฐาน)</option>
                </select>
              </label>
            </div>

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
          </section>

          <section className="card">
            <div className="card-head">
              <h2>2. จัดการคอลัมน์ ({activeColCount} คอลัมน์)</h2>
              <span className="hint">กด ▲ ▼ เพื่อสลับลำดับ</span>
            </div>

            <div className="col-list">
              {config.columns.map((col, idx) => {
                const activeMeta = layout.cols.find((c) => c.id === col.id);
                return (
                  <div key={col.id} className={`col-item ${col.enabled ? '' : 'disabled'}`}>
                    <div className="col-item-top">
                      <input
                        type="checkbox"
                        checked={col.enabled}
                        onChange={(e) => updateColumn(idx, { enabled: e.target.checked })}
                        title="แสดง/ซ่อนคอลัมน์"
                      />
                      <span className="col-letter">{activeMeta ? activeMeta.colLetter : '—'}</span>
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
                        {col.custom && (
                          <button
                            type="button"
                            className="danger"
                            onClick={() => removeCustomColumn(idx)}
                            title="ลบคอลัมน์"
                          >
                            ✕
                          </button>
                        )}
                      </div>
                    </div>
                    <div className="col-item-meta">
                      <span className={`tag ${col.type === 'formula' ? 'tag-formula' : 'tag-manual'}`}>
                        {col.type === 'formula' ? 'สูตรอัตโนมัติ' : 'กรอกมือ'}
                      </span>
                      <label className="width-ctrl">
                        กว้าง
                        <input
                          type="number"
                          min={5}
                          max={50}
                          value={col.width}
                          onChange={(e) => updateColumn(idx, { width: Number(e.target.value) || 12 })}
                        />
                      </label>
                    </div>
                  </div>
                );
              })}
            </div>

            <div className="add-col-box">
              <input
                type="text"
                placeholder="เพิ่มคอลัมน์กรอกมือ เช่น หมายเหตุ"
                value={newColName}
                onChange={(e) => setNewColName(e.target.value)}
                onKeyDown={(e) => e.key === 'Enter' && addCustomColumn()}
              />
              <button type="button" className="btn btn-secondary" onClick={addCustomColumn}>
                + เพิ่ม
              </button>
            </div>
          </section>

          <section className="card">
            <h2>3. ส่วนท้ายฟอร์ม</h2>
            <label className="check-row">
              <input
                type="checkbox"
                checked={config.showCashTable}
                onChange={(e) => setConfig((p) => ({ ...p, showCashTable: e.target.checked }))}
              />
              <span>ตารางนับธนบัตร / เหรียญ (ขาด-เกินอัตโนมัติ)</span>
            </label>
            <label className="check-row">
              <input
                type="checkbox"
                checked={config.showSummaryTable}
                onChange={(e) => setConfig((p) => ({ ...p, showSummaryTable: e.target.checked }))}
              />
              <span>ตารางสรุปรายการส่งเงิน (เช็ค / เครดิต / สด / โอน)</span>
            </label>
            <label className="check-row">
              <input
                type="checkbox"
                checked={config.showSaleSummary}
                onChange={(e) => setConfig((p) => ({ ...p, showSaleSummary: e.target.checked }))}
              />
              <span>ตารางสรุปรายการ SALE</span>
            </label>
            <label className="check-row">
              <input
                type="checkbox"
                checked={config.showSignatures}
                onChange={(e) => setConfig((p) => ({ ...p, showSignatures: e.target.checked }))}
              />
              <span>ช่องลงชื่อ ผู้ส่งเงิน / ผู้ตรวจสอบ</span>
            </label>
          </section>

          <section className="card">
            <h2>4. ชีทสรุปรวมคนขับ (alldr)</h2>
            <label className="check-row">
              <input
                type="checkbox"
                checked={config.includeAlldr}
                onChange={(e) => setConfig((p) => ({ ...p, includeAlldr: e.target.checked }))}
              />
              <span>รวมชีท alldr ในไฟล์ที่ส่งออก</span>
            </label>
            {config.includeAlldr && (
              <>
                <label className="field" style={{ marginTop: 8 }}>
                  <span>หัวฟอร์ม alldr (A1)</span>
                  <input
                    type="text"
                    value={config.alldrTitle}
                    onChange={(e) => setConfig((p) => ({ ...p, alldrTitle: e.target.value }))}
                  />
                </label>
                <label className="field">
                  <span>รองรับคนขับสูงสุด (คน/วัน)</span>
                  <input
                    type="number"
                    min={5}
                    max={200}
                    step={5}
                    value={config.alldrMaxDrivers}
                    onChange={(e) =>
                      setConfig((p) => ({ ...p, alldrMaxDrivers: Number(e.target.value) || 20 }))
                    }
                  />
                </label>
              </>
            )}
          </section>
        </aside>

        <main className="preview-pane">
          <div className="tabs">
            <button
              type="button"
              className={activeTab === 'preview' ? 'active' : ''}
              onClick={() => setActiveTab('preview')}
            >
              ตัวอย่างฟอร์ม (pana)
            </button>
            {config.includeAlldr && (
              <button
                type="button"
                className={activeTab === 'alldr' ? 'active' : ''}
                onClick={() => setActiveTab('alldr')}
              >
                ตัวอย่างสรุปรวม (alldr)
              </button>
            )}
            <button
              type="button"
              className={activeTab === 'formulas' ? 'active' : ''}
              onClick={() => setActiveTab('formulas')}
            >
              ตรวจสอบสูตรที่ปรับตาม Layout
            </button>
            <button
              type="button"
              className={activeTab === 'vba' ? 'active' : ''}
              onClick={() => setActiveTab('vba')}
            >
              โค้ด Macro ปริ้น A4 (.bas)
            </button>
            <div className="tab-info">
              แถวรายการ: 11–{layout.dataEndRow} | แถวรวม: {layout.totalRow} | ตัวช่วย: คอลัมน์ {layout.rowHelperCol}
            </div>
          </div>

          {activeTab === 'alldr' && config.includeAlldr ? (
            <div className="sheet-wrapper">
              <div className="sheet-paper">
                <div className="sheet-title">{config.alldrTitle}</div>
                <div className="sheet-subtitle">Daily Cash Collection Summary by Driver</div>

                <div className="filter-grid">
                  <div className="filter-item">
                    <span className="cell-ref">C5</span>
                    <span className="filter-label">วันส่ง:</span>
                    <span className="input-pill">เลือกวันจาก Dropdown ▾</span>
                  </div>
                  <div className="filter-item">
                    <span className="cell-ref">G5</span>
                    <span className="filter-label">วันที่พิมพ์:</span>
                    <span className="auto-pill">=TEXT(TODAY(),"dd-mm-yyyy")</span>
                  </div>
                  <div className="filter-item">
                    <span className="cell-ref">C6</span>
                    <span className="filter-label">จำนวนคนขับ:</span>
                    <span className="auto-pill">นับอัตโนมัติ (คน)</span>
                  </div>
                  <div className="filter-item">
                    <span className="cell-ref">G6</span>
                    <span className="filter-label">จำนวนบิลรวม:</span>
                    <span className="auto-pill">รวมอัตโนมัติ (บิล)</span>
                  </div>
                </div>

                <div className="table-scroll">
                  <table className="excel-table">
                    <thead>
                      <tr className="excel-col-letters">
                        <th className="row-num-col" />
                        {['A', 'B', 'C', 'D', 'E', 'F', 'G'].map((col) => (
                          <th key={col}>{col}</th>
                        ))}
                      </tr>
                      <tr className="excel-header-row">
                        <th className="row-num-col">10</th>
                        <th>#</th>
                        <th>ชื่อคนขับ / ขนส่ง</th>
                        <th>จำนวนร้าน</th>
                        <th>จำนวนบิล</th>
                        <th>ยอดต้องเก็บ</th>
                        <th>รับเงินจริง</th>
                        <th>ค้าง</th>
                      </tr>
                    </thead>
                    <tbody>
                      <tr>
                        <td className="row-num-col">11</td>
                        <td className="align-center">1</td>
                        <td>เพิ่มพูล</td>
                        <td className="align-center">12</td>
                        <td className="align-center">18</td>
                        <td className="align-right">24,500.00</td>
                        <td className="cell-manual align-right" />
                        <td className="align-right">=F11-E11</td>
                      </tr>
                      <tr className="ellipsis-row">
                        <td className="row-num-col">⋮</td>
                        <td colSpan={7}>
                          ... รองรับคนขับสูงสุด {config.alldrMaxDrivers} คน (แถว 11–{10 + config.alldrMaxDrivers}) ...
                        </td>
                      </tr>
                      <tr className="total-row">
                        <td className="row-num-col">{11 + config.alldrMaxDrivers}</td>
                        <td colSpan={2}>รวมทั้งหมด</td>
                        <td className="align-center">=SUM(...)</td>
                        <td className="align-center">=SUM(...)</td>
                        <td className="align-right">=SUM(...)</td>
                        <td className="align-right">=SUM(...)</td>
                        <td className="align-right">=SUM(F)-SUM(E)</td>
                      </tr>
                      <tr className="status-row">
                        <td className="row-num-col">{15 + config.alldrMaxDrivers}</td>
                        <td colSpan={7}>
                          ตรวจความจุ (&gt;{config.alldrMaxDrivers} คน) & ตรวจยอดรับเงินจริงเทียบยอดต้องเก็บอัตโนมัติ
                        </td>
                      </tr>
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          ) : activeTab === 'vba' ? (
            <div className="formula-panel">
              <div className="formula-card">
                <div className="card-head">
                  <h3>โค้ด VBA Macro ปริ้น A4 + ล้างยอด (ปรับพิกัดตาม Layout อัตโนมัติ)</h3>
                  <div style={{ display: 'flex', gap: 8 }}>
                    <button type="button" className="btn btn-secondary" onClick={handleCopyVba}>
                      {copiedVba ? 'คัดลอกแล้ว ✓' : 'คัดลอกโค้ด'}
                    </button>
                    <button type="button" className="btn btn-primary" onClick={handleDownloadBas}>
                      ดาวน์โหลด .bas
                    </button>
                  </div>
                </div>
                <p style={{ fontSize: 13, color: '#475569', margin: '0 0 10px' }}>
                  วิธีใส่ใน Excel: 1) เปิดไฟล์ <code>.xlsx</code> ที่ส่งออก → Save As เป็น <strong>.xlsb</strong> หรือ <strong>.xlsm</strong>
                  {' '}2) กด <code>Option+F11</code> (Mac) หรือ <code>Alt+F11</code> (Win) → File → Import File เลือกไฟล์ <code>.bas</code>
                  {' '}3) สร้างปุ่มแล้ว Assign Macro <code>PrintPana</code> / <code>ClearPayments</code>
                </p>
                <pre
                  style={{
                    background: '#0f172a',
                    color: '#e2e8f0',
                    padding: 14,
                    borderRadius: 8,
                    overflowX: 'auto',
                    fontSize: 12,
                    lineHeight: 1.5,
                    margin: 0,
                  }}
                >
                  {vbaCode}
                </pre>
              </div>
            </div>
          ) : activeTab === 'preview' ? (
            <div className="sheet-wrapper">
              <div className="sheet-paper">
                <div className="sheet-title">{config.title || 'แบบฟอร์มการส่งเงิน'}</div>
                <div className="sheet-subtitle">วันที่ส่ง 07-12-2026 (อัตโนมัติจากช่อง C6)</div>

                <div className="filter-grid">
                  <div className="filter-item">
                    <span className="cell-ref">C5</span>
                    <span className="filter-label">คนขับ:</span>
                    <span className="input-pill">เลือกจาก Dropdown ▾</span>
                  </div>
                  <div className="filter-item">
                    <span className="cell-ref">I5</span>
                    <span className="filter-label">GIN No:</span>
                    <span className="input-pill">เช่น 55,56 (ว่าง=ทุก GIN)</span>
                  </div>
                  <div className="filter-item">
                    <span className="cell-ref">C6</span>
                    <span className="filter-label">วันส่ง:</span>
                    <span className="input-pill">dd-mm-yyyy (ว่าง=ทุกวัน)</span>
                  </div>
                  <div className="filter-item">
                    <span className="cell-ref">I6</span>
                    <span className="filter-label">เซลล์ / OB:</span>
                    <span className="auto-pill">ดึงอัตโนมัติจาก helper</span>
                  </div>
                </div>

                <div className="table-scroll">
                  <table className="excel-table">
                    <thead>
                      <tr className="excel-col-letters">
                        <th className="row-num-col" />
                        {layout.cols.map((c) => (
                          <th key={c.id} style={{ minWidth: `${Math.max(c.width * 7, 56)}px` }}>
                            {c.colLetter}
                          </th>
                        ))}
                      </tr>
                      <tr className="excel-header-row">
                        <th className="row-num-col">9</th>
                        {layout.cols.map((c) => (
                          <th key={c.id} style={{ background: '#fff', color: '#000' }}>
                            {c.label}
                          </th>
                        ))}
                      </tr>
                      <tr className="excel-sub-row">
                        <th className="row-num-col">10</th>
                        {layout.cols.map((c) => (
                          <th key={c.id} style={{ background: '#fff', color: '#000' }}>
                            {c.subLabel || ''}
                          </th>
                        ))}
                      </tr>
                    </thead>
                    <tbody>
                      <tr>
                        <td className="row-num-col">11</td>
                        {layout.cols.map((c) => (
                          <td
                            key={c.id}
                            className={`${c.type === 'manual' ? 'cell-manual' : ''} align-${c.align}`}
                          >
                            {c.type === 'manual' ? '' : c.sample}
                          </td>
                        ))}
                      </tr>
                      <tr className="ellipsis-row">
                        <td className="row-num-col">⋮</td>
                        <td colSpan={layout.cols.length}>
                          ... แถวข้อมูลอัตโนมัติอีก {layout.maxRows - 1} แถว (ถึงแถว {layout.dataEndRow}) — ตอนพิมพ์ Excel จะตัดแถวว่างออกอัตโนมัติ ...
                        </td>
                      </tr>
                      <tr className="total-row">
                        <td className="row-num-col">{layout.totalRow}</td>
                        {layout.cols.map((c, idx) => (
                          <td key={c.id} className={`align-${c.align}`}>
                            {idx === 0 ? 'รวม (N ร้าน / N บิล)' : c.isMoney ? '=SUM(...)' : ''}
                          </td>
                        ))}
                      </tr>
                      <tr className="status-row">
                        <td className="row-num-col">{layout.statusRow}</td>
                        <td colSpan={layout.cols.length}>
                          ข้อความตรวจความจุ (&gt;{layout.maxRows} แถว) & ตรวจยอดเงินอัตโนมัติ
                        </td>
                      </tr>
                    </tbody>
                  </table>
                </div>

                <div className="footer-preview">
                  {config.showCashTable && (
                    <div className="footer-box">
                      <div className="footer-box-title">
                        ตารางนับเงินสด (A{layout.footerStartRow + 1}:{layout.cashAmtCol}{layout.footerStartRow + 12})
                      </div>
                      <div className="mini-rows">
                        <div>ธนบัตร 1000 / 500 / 100 / 50 / 20</div>
                        <div>เหรียญ 10 / 5 / 2 / 1</div>
                        <div className="mini-total">รวมเงินสดที่ส่ง & ขาด/เกิน เทียบยอดเงินสด</div>
                      </div>
                    </div>
                  )}
                  {config.showSummaryTable && (
                    <div className="footer-box">
                      <div className="footer-box-title">
                        สรุปรายการส่งเงิน ({layout.sumLabelCol}{layout.footerStartRow}:{layout.sumValCol}{layout.footerStartRow + 11})
                      </div>
                      <div className="mini-rows">
                        <div>ยอดส่งทั้งหมด / เช็ค / เครดิต (สูตรอัตโนมัติ)</div>
                        <div>ค้างส่ง / CN / PAY-IN (ช่องสีเหลืองกรอกมือ)</div>
                        <div className="mini-total">ยอดตัดลูกหนี้ (สด+โอน) & ยอดรวม</div>
                      </div>
                    </div>
                  )}
                  {config.showSaleSummary && (
                    <div className="footer-box">
                      <div className="footer-box-title">
                        สรุปรายการ SALE ({layout.saleLabelCol}{layout.saleStartRow}:{layout.saleValCol}{layout.saleStartRow + 6})
                      </div>
                      <div className="mini-rows">
                        <div>5 รายการกรอกมือ</div>
                        <div className="mini-total">รวมรายการ =SUM(...)</div>
                      </div>
                    </div>
                  )}
                </div>

                {config.showSignatures && (
                  <div className="sig-preview">
                    <span>ผู้ส่งเงิน ..........................................</span>
                    <span>ผู้ตรวจสอบ ..........................................</span>
                  </div>
                )}
              </div>
            </div>
          ) : (
            <div className="formula-panel">
              <div className="formula-card">
                <h3>พื้นที่พิมพ์และหัวตารางซ้ำ (อัปเดตอัตโนมัติ)</h3>
                <div className="code-line">
                  <strong>Print_Area:</strong> <code>{sampleFormulas.printArea}</code>
                </div>
                <div className="code-line">
                  <strong>Print_Titles:</strong> <code>{sampleFormulas.printTitles}</code>
                </div>
                <div className="code-line">
                  <strong>ตัวช่วยดึงแถว ({sampleFormulas.rowHelper.cell}):</strong>{' '}
                  <code>={sampleFormulas.rowHelper.formula}</code>
                </div>
                <div className="code-line">
                  <strong>คอลัมน์ Dropdown (นอกพื้นที่พิมพ์):</strong>{' '}
                  <code>
                    คนขับ={layout.driverListCol}, วันส่ง={layout.dateListCol}, GIN={layout.ginListCol}
                  </code>
                </div>
              </div>

              <div className="formula-card">
                <h3>สูตรแถวรายการแรก (แถว {layout.dataStartRow})</h3>
                <table className="formula-table">
                  <thead>
                    <tr>
                      <th>เซลล์</th>
                      <th>หัวคอลัมน์</th>
                      <th>สูตร Excel ที่จะเขียนลงไฟล์</th>
                    </tr>
                  </thead>
                  <tbody>
                    {sampleFormulas.rowFormulas.map((item) => (
                      <tr key={item.cell}>
                        <td><code>{item.cell}</code></td>
                        <td>{item.label}</td>
                        <td><code>{item.formula.startsWith('(') ? item.formula : `=${item.formula}`}</code></td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}
        </main>
      </div>
    </div>
  );
}
