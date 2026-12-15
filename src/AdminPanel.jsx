import React, { useState } from 'react';
import * as XLSX from 'xlsx';
import { DEFAULT_COLUMNS, DEFAULT_CONFIG } from './templateConfig.js';
import { buildRowFormula, computeLayout } from './excelBuilder.js';

export const ADMIN_STORAGE_KEY = 'dcode_admin_settings_v1';
const ADMIN_PASS_HASH = '2aedc710d16be76761c4864f3edf5d9084102d12f5df6ccd77d3aebb4972d96e';

export async function verifyAdminPassword(input) {
  if (!globalThis.crypto?.subtle) {
    throw new Error('กรุณาเปิดผ่าน https:// หรือ localhost เพื่อเข้าสู่ระบบหลังบ้าน');
  }
  const data = new TextEncoder().encode(input);
  const digest = await globalThis.crypto.subtle.digest('SHA-256', data);
  const hex = Array.from(new Uint8Array(digest))
    .map((b) => b.toString(16).padStart(2, '0'))
    .join('');
  return hex === ADMIN_PASS_HASH;
}

export function loadAdminSettings() {
  try {
    const raw = localStorage.getItem(ADMIN_STORAGE_KEY);
    if (!raw) return { defaults: {}, formulaOverrides: {}, ginProductMaster: [], stockProductSequence: null };
    const parsed = JSON.parse(raw);
    return {
      defaults: parsed.defaults || {},
      formulaOverrides: parsed.formulaOverrides || {},
      ginProductMaster: Array.isArray(parsed.ginProductMaster) ? parsed.ginProductMaster : [],
      stockProductSequence: parsed.stockProductSequence || null,
    };
  } catch {
    return { defaults: {}, formulaOverrides: {}, ginProductMaster: [], stockProductSequence: null };
  }
}

export function saveAdminSettings(settings) {
  localStorage.setItem(ADMIN_STORAGE_KEY, JSON.stringify(settings));
}

const ADMIN_MODULES = [
  { id: 'pana', label: '01 ใบปะหน้า (pana)', ready: true },
  { id: 'gin', label: '02 ใบเรียง GIN', ready: true },
  { id: 'stock', label: '03 Macro Stock', ready: true },
  { id: 'billing', label: '04 ใบวางบิล', ready: false },
];

export default function AdminPanel({ settings, onSave, onBack }) {
  const [draft, setDraft] = useState(() => structuredClone(settings));
  const [selectedMod, setSelectedMod] = useState('pana');
  const [savedMsg, setSavedMsg] = useState('');

  const defaultLayout = computeLayout(DEFAULT_CONFIG);
  const formulaCols = DEFAULT_COLUMNS.filter((c) => c.type === 'formula');

  const updateDefault = (key, val) => {
    setDraft((p) => ({ ...p, defaults: { ...p.defaults, [key]: val } }));
  };

  const updateFormula = (colId, val) => {
    setDraft((p) => {
      const next = { ...p.formulaOverrides };
      if (!val.trim()) delete next[colId];
      else next[colId] = val;
      return { ...p, formulaOverrides: next };
    });
  };

  const handleSave = () => {
    saveAdminSettings(draft);
    onSave(draft);
    setSavedMsg('บันทึกการตั้งค่าและสูตรแล้ว ✓');
    setTimeout(() => setSavedMsg(''), 2500);
  };

  const handleResetAll = () => {
    const fresh = { defaults: {}, formulaOverrides: {}, ginProductMaster: [], stockProductSequence: null };
    setDraft(fresh);
    saveAdminSettings(fresh);
    onSave(fresh);
    setSavedMsg('รีเซ็ตกลับเป็นค่าและสูตรเริ่มต้นแล้ว');
  };

  const handleUploadStockSeq = async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const buf = new Uint8Array(await file.arrayBuffer());
      let bin = '';
      for (let i = 0; i < buf.length; i++) bin += String.fromCharCode(buf[i]);
      const base64 = btoa(bin);
      const next = {
        ...draft,
        stockProductSequence: {
          name: file.name,
          size: buf.length,
          base64,
        },
      };
      saveAdminSettings(next);
      setDraft(next);
      onSave(next);
      setSavedMsg(`อัปโหลด Product Sequence HPC สำเร็จ (${file.name}, ${Math.round(buf.length / 1024)} KB) ✓`);
    } catch (err) {
      setSavedMsg(`บันทึกไฟล์ไม่สำเร็จ (อาจใหญ่เกินความจุเบราว์เซอร์): ${err.message}`);
    }
    e.target.value = '';
  };

  const handleUploadProductMaster = async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: 'array' });
      const ws = wb.Sheets['Product master'] || wb.Sheets[wb.SheetNames[0]];
      const rows = XLSX.utils
        .sheet_to_json(ws, { header: 1, raw: true, defval: '' })
        .slice(1)
        .filter((r) => r.some((v) => v !== '' && v !== null && v !== undefined))
        .map((r) => r.slice(0, 3));
      const next = { ...draft, ginProductMaster: rows };
      setDraft(next);
      saveAdminSettings(next);
      onSave(next);
      setSavedMsg(`อัปโหลดและบันทึก Product master แล้ว (${rows.length} รายการ) ✓`);
    } catch (err) {
      setSavedMsg(`อ่านไฟล์ Product master ไม่สำเร็จ: ${err.message}`);
    }
    e.target.value = '';
  };

  const handleExportJson = () => {
    const blob = new Blob([JSON.stringify(draft, null, 2)], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'dcode_admin_config.json';
    a.click();
    URL.revokeObjectURL(url);
  };

  const handleImportJson = async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const parsed = JSON.parse(await file.text());
      const next = {
        defaults: parsed.defaults || {},
        formulaOverrides: parsed.formulaOverrides || {},
        ginProductMaster: Array.isArray(parsed.ginProductMaster) ? parsed.ginProductMaster : [],
        stockProductSequence: parsed.stockProductSequence || null,
      };
      setDraft(next);
      saveAdminSettings(next);
      onSave(next);
      setSavedMsg('นำเข้าไฟล์ตั้งค่า JSON สำเร็จ ✓');
    } catch {
      setSavedMsg('ไฟล์ JSON ไม่ถูกต้อง');
    }
    e.target.value = '';
  };

  return (
    <div className="landing-shell">
      <header className="topbar">
        <div className="topbar-left">
          <button type="button" className="btn btn-ghost" onClick={onBack}>
            ← หน้าหลัก
          </button>
          <h1>หลังบ้าน (Admin) — แก้ไขสูตร & ค่าเริ่มต้น</h1>
        </div>
        <div className="topbar-actions">
          <button type="button" className="btn btn-secondary" onClick={handleExportJson}>
            ส่งออก JSON
          </button>
          <label className="btn btn-secondary">
            นำเข้า JSON
            <input type="file" accept=".json" onChange={handleImportJson} hidden />
          </label>
          <button type="button" className="btn btn-ghost" onClick={handleResetAll}>
            รีเซ็ตสูตรเดิม
          </button>
          <button type="button" className="btn btn-primary" onClick={handleSave}>
            บันทึกการตั้งค่า
          </button>
        </div>
      </header>

      {savedMsg && <div className="import-bar">{savedMsg}</div>}

      <main className="landing-main" style={{ maxWidth: 1040 }}>
        <div className="tabs" style={{ marginBottom: 16 }}>
          {ADMIN_MODULES.map((m) => (
            <button
              key={m.id}
              type="button"
              className={selectedMod === m.id ? 'active' : ''}
              onClick={() => setSelectedMod(m.id)}
            >
              {m.label}
            </button>
          ))}
        </div>

        {selectedMod === 'gin' ? (
          <section className="card">
            <h2>ฐานข้อมูล Product master (ใบเรียง GIN)</h2>
            <p style={{ fontSize: 13, color: '#475569', marginTop: 0 }}>
              อัปโหลดไฟล์ที่มีชีท <code>Product master</code> (คอลัมน์ A: BU, B: Category Description, C: Brand Description)
              ระบบจะฝังลงไฟล์ <code>Template_GIN (V.2) 2106.xlsm</code> และขยายช่วงสูตรให้โดยอัตโนมัติ
            </p>
            <div
              style={{
                display: 'flex',
                alignItems: 'center',
                justifyContent: 'space-between',
                gap: 10,
                padding: '12px 14px',
                background: '#fff',
                border: '1px solid #cbd5e1',
                borderRadius: 8,
                flexWrap: 'wrap',
              }}
            >
              <span style={{ fontSize: 13 }}>
                <strong>สถานะปัจจุบัน:</strong>{' '}
                {draft.ginProductMaster?.length
                  ? `ฝังไว้แล้ว ${draft.ginProductMaster.length} รายการ`
                  : 'ใช้ค่าจากไฟล์ต้นฉบับ (149 รายการ)'}
              </span>
              <div style={{ display: 'flex', gap: 8 }}>
                <label className="btn btn-primary">
                  อัปโหลด Product master (.xlsm/.xlsx)
                  <input type="file" accept=".xlsm,.xlsx,.xlsb,.xls,.csv" onChange={handleUploadProductMaster} hidden />
                </label>
                {draft.ginProductMaster?.length > 0 && (
                  <button
                    type="button"
                    className="btn btn-secondary"
                    onClick={() => {
                      const next = { ...draft, ginProductMaster: [] };
                      setDraft(next);
                      saveAdminSettings(next);
                      onSave(next);
                    }}
                  >
                    กลับไปใช้ต้นฉบับ
                  </button>
                )}
              </div>
            </div>
          </section>
        ) : selectedMod === 'stock' ? (
          <section className="card">
            <h2>ไฟล์ Product Sequence HPC (Macro Stock)</h2>
            <p style={{ fontSize: 13, color: '#475569', marginTop: 0 }}>
              อัปโหลดไฟล์ <code>Product Sequence HPC.xlsx</code> ตัวใหม่ ระบบจะนำไปแทนที่ในชุด{' '}
              <code>Macro Covert stock 8.2.zip</code> ที่ผู้ใช้ดาวน์โหลดโดยอัตโนมัติ
            </p>
            <div
              style={{
                display: 'flex',
                alignItems: 'center',
                justifyContent: 'space-between',
                gap: 10,
                padding: '12px 14px',
                background: '#fff',
                border: '1px solid #cbd5e1',
                borderRadius: 8,
                flexWrap: 'wrap',
              }}
            >
              <span style={{ fontSize: 13 }}>
                <strong>สถานะปัจจุบัน:</strong>{' '}
                {draft.stockProductSequence
                  ? `ใช้ไฟล์ที่อัปโหลด (${draft.stockProductSequence.name}, ${Math.round(draft.stockProductSequence.size / 1024)} KB)`
                  : 'ใช้ไฟล์ต้นฉบับในโปรเจกต์ (Product Sequence HPC.xlsx)'}
              </span>
              <div style={{ display: 'flex', gap: 8 }}>
                <label className="btn btn-primary">
                  อัปโหลด Product Sequence HPC (.xlsx)
                  <input type="file" accept=".xlsx,.xlsb,.xlsm,.xls" onChange={handleUploadStockSeq} hidden />
                </label>
                {draft.stockProductSequence && (
                  <button
                    type="button"
                    className="btn btn-secondary"
                    onClick={() => {
                      const next = { ...draft, stockProductSequence: null };
                      setDraft(next);
                      saveAdminSettings(next);
                      onSave(next);
                    }}
                  >
                    กลับไปใช้ต้นฉบับ
                  </button>
                )}
              </div>
            </div>
          </section>
        ) : selectedMod !== 'pana' ? (
          <section className="card" style={{ padding: 28, textAlign: 'center', color: '#64748b' }}>
            <h2 style={{ marginBottom: 6 }}>
              {ADMIN_MODULES.find((m) => m.id === selectedMod)?.label}
            </h2>
            <p style={{ margin: 0, fontSize: 13 }}>
              โมดูลนี้ยังไม่มีตั้งค่าหลังบ้านเพิ่มเติม
            </p>
          </section>
        ) : (
          <>
            <section className="card" style={{ marginBottom: 16 }}>
              <h2>1. ค่าเริ่มต้นของฟอร์ม</h2>
              <div className="field-row" style={{ gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))' }}>
                <label className="field">
                  <span>ชื่อฟอร์มเริ่มต้น (pana!A1)</span>
                  <input
                    type="text"
                    value={draft.defaults.title ?? DEFAULT_CONFIG.title}
                    onChange={(e) => updateDefault('title', e.target.value)}
                  />
                </label>
                <label className="field">
                  <span>จำนวนบิลสูงสุดเริ่มต้น</span>
                  <input
                    type="number"
                    min={10}
                    max={2000}
                    value={draft.defaults.maxRows ?? DEFAULT_CONFIG.maxRows}
                    onChange={(e) => updateDefault('maxRows', Number(e.target.value) || 300)}
                  />
                </label>
                <label className="field">
                  <span>แถวข้อมูล tran (helper)</span>
                  <input
                    type="number"
                    min={100}
                    max={20000}
                    value={draft.defaults.sourceRows ?? DEFAULT_CONFIG.sourceRows}
                    onChange={(e) => updateDefault('sourceRows', Number(e.target.value) || 5000)}
                  />
                </label>
                <label className="field">
                  <span>คนขับสูงสุด (alldr)</span>
                  <input
                    type="number"
                    min={5}
                    max={200}
                    value={draft.defaults.alldrMaxDrivers ?? DEFAULT_CONFIG.alldrMaxDrivers}
                    onChange={(e) => updateDefault('alldrMaxDrivers', Number(e.target.value) || 20)}
                  />
                </label>
              </div>
            </section>

            <section className="card">
              <div className="card-head">
                <h2>2. แก้ไขสูตร Excel ของแต่ละคอลัมน์ (ชีท pana)</h2>
                <span className="hint">
                  ตัวแปรที่ใช้ได้: <code>{'{P}'}</code>=เซลล์ตัวช่วยแถว, <code>{'{ROW}'}</code>=เลขแถว,{' '}
                  <code>{'{OUTLET_END}'}</code>=แถวสุดท้าย outlet, <code>{'{DELIVERY_DATE}'}</code>=เซลล์วันส่ง
                </span>
              </div>

              <div className="col-list" style={{ gap: 10 }}>
                {formulaCols.map((col) => {
                  const defaultF = buildRowFormula(col, 11, defaultLayout);
                  const val = draft.formulaOverrides[col.id] ?? '';
                  return (
                    <div key={col.id} className="col-item" style={{ padding: 10 }}>
                      <div className="col-item-top" style={{ marginBottom: 6 }}>
                        <strong>{col.label}</strong>
                        <span className="tag tag-formula">{col.id}</span>
                        <div style={{ marginLeft: 'auto', display: 'flex', gap: 6 }}>
                          <button
                            type="button"
                            className="link-btn"
                            onClick={() => updateFormula(col.id, defaultF.replaceAll('$P11', '{P}'))}
                          >
                            ดึงสูตรเดิมมาแก้
                          </button>
                          {val && (
                            <button
                              type="button"
                              className="link-btn"
                              style={{ color: '#dc2626' }}
                              onClick={() => updateFormula(col.id, '')}
                            >
                              ใช้ค่าเริ่มต้น
                            </button>
                          )}
                        </div>
                      </div>
                      <textarea
                        rows={2}
                        style={{
                          width: '100%',
                          fontFamily: 'monospace',
                          fontSize: 12,
                          padding: 8,
                          border: '1px solid #cbd5e1',
                          borderRadius: 6,
                        }}
                        placeholder={`ค่าเริ่มต้น: =${defaultF}`}
                        value={val}
                        onChange={(e) => updateFormula(col.id, e.target.value)}
                      />
                    </div>
                  );
                })}
              </div>
            </section>
          </>
        )}
      </main>
    </div>
  );
}
