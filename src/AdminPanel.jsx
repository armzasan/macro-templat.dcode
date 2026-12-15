import React, { useState } from 'react';
import * as XLSX from 'xlsx';
import { DEFAULT_COLUMNS, DEFAULT_CONFIG } from './templateConfig.js';
import { buildRowFormula, computeLayout } from './excelBuilder.js';

export const ADMIN_STORAGE_KEY = 'dcode_admin_settings_v1';
const GH_TOKEN_KEY = 'dcode_gh_publish_token';
const GH_REPO = 'armzasan/macro-templat.dcode';
const GH_STATUS_PATH = 'public/module-status.json';
const ADMIN_PASS_HASH = '2aedc710d16be76761c4864f3edf5d9084102d12f5df6ccd77d3aebb4972d96e';

export const CONTROLLED_MODULES = [
  { id: 'pana', no: '01', label: 'ใบปะหน้า (pana)', hasEditor: true },
  { id: 'gin', no: '02', label: 'ใบเรียง GIN', hasEditor: true },
  { id: 'stock', no: '03', label: 'Macro Stock', hasEditor: true },
  { id: 'billing', no: '04', label: 'ใบวางบิล', hasEditor: false },
  { id: 'dt_discount', no: '05', label: 'Macro DT Discount V2.3.1', hasEditor: false },
];

export function resolveModuleAccess(id, remoteStatus = {}, localStatus = {}) {
  const r = remoteStatus?.[id] || {};
  const l = localStatus?.[id] || {};
  return {
    allowEdit: l.allowEdit ?? r.allowEdit ?? true,
    allowDownload: l.allowDownload ?? r.allowDownload ?? true,
    note: l.note ?? r.note ?? '',
  };
}

export function resolveAnnouncement(remoteStatus = {}, localStatus = {}) {
  const r = remoteStatus?._announcement || {};
  const l = localStatus?._announcement || {};
  return {
    enabled: l.enabled ?? r.enabled ?? false,
    title: l.title ?? r.title ?? '',
    message: l.message ?? r.message ?? '',
    updatedAt: l.updatedAt ?? r.updatedAt ?? '',
  };
}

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
    if (!raw) {
      return { defaults: {}, formulaOverrides: {}, ginProductMaster: [], stockProductSequence: null, moduleStatus: {} };
    }
    const parsed = JSON.parse(raw);
    return {
      defaults: parsed.defaults || {},
      formulaOverrides: parsed.formulaOverrides || {},
      ginProductMaster: Array.isArray(parsed.ginProductMaster) ? parsed.ginProductMaster : [],
      stockProductSequence: parsed.stockProductSequence || null,
      moduleStatus: parsed.moduleStatus && typeof parsed.moduleStatus === 'object' ? parsed.moduleStatus : {},
    };
  } catch {
    return { defaults: {}, formulaOverrides: {}, ginProductMaster: [], stockProductSequence: null, moduleStatus: {} };
  }
}

export function saveAdminSettings(settings) {
  localStorage.setItem(ADMIN_STORAGE_KEY, JSON.stringify(settings));
}

const ADMIN_MODULES = [
  { id: 'access', label: 'ควบคุมเปิด/ปิดโมดูล', ready: true },
  { id: 'pana', label: '01 ใบปะหน้า (pana)', ready: true },
  { id: 'gin', label: '02 ใบเรียง GIN', ready: true },
  { id: 'stock', label: '03 Macro Stock', ready: true },
  { id: 'billing', label: '04 ใบวางบิล', ready: false },
  { id: 'dt_discount', label: '05 Macro DT Discount', ready: false },
];

export default function AdminPanel({ settings, remoteStatus = {}, onSave, onPublishedRemote, onBack }) {
  const [draft, setDraft] = useState(() => structuredClone(settings));
  const [selectedMod, setSelectedMod] = useState('access');
  const [savedMsg, setSavedMsg] = useState('');
  const [ghToken, setGhToken] = useState(() => localStorage.getItem(GH_TOKEN_KEY) || '');
  const [publishing, setPublishing] = useState(false);

  const defaultLayout = computeLayout(DEFAULT_CONFIG);
  const formulaCols = DEFAULT_COLUMNS.filter((c) => c.type === 'formula');

  const getDraftAccess = (id) => resolveModuleAccess(id, remoteStatus, draft.moduleStatus);
  const draftAnnouncement = resolveAnnouncement(remoteStatus, draft.moduleStatus);

  const updateAnnouncement = (patch) => {
    setDraft((p) => {
      const cur = resolveAnnouncement(remoteStatus, p.moduleStatus);
      return {
        ...p,
        moduleStatus: {
          ...(p.moduleStatus || {}),
          _announcement: { ...cur, ...patch },
        },
      };
    });
  };

  const updateModuleAccess = (id, patch) => {
    setDraft((p) => {
      const cur = resolveModuleAccess(id, remoteStatus, p.moduleStatus);
      return {
        ...p,
        moduleStatus: {
          ...(p.moduleStatus || {}),
          [id]: { ...cur, ...patch },
        },
      };
    });
  };

  const buildFullStatusPayload = () => {
    const out = {};
    for (const m of CONTROLLED_MODULES) {
      const acc = getDraftAccess(m.id);
      out[m.id] = m.hasEditor
        ? { allowEdit: acc.allowEdit, allowDownload: acc.allowDownload, note: acc.note }
        : { allowDownload: acc.allowDownload, note: acc.note };
    }
    const nowStr = new Date().toLocaleString('th-TH', {
      day: '2-digit',
      month: '2-digit',
      year: 'numeric',
      hour: '2-digit',
      minute: '2-digit',
    });
    out._announcement = {
      enabled: Boolean(draftAnnouncement.enabled),
      title: draftAnnouncement.title.trim(),
      message: draftAnnouncement.message.trim(),
      updatedAt: nowStr,
    };
    return out;
  };

  const handleDownloadStatusJson = () => {
    const payload = buildFullStatusPayload();
    const blob = new Blob([JSON.stringify(payload, null, 2) + '\n'], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'module-status.json';
    a.click();
    URL.revokeObjectURL(url);
  };

  // shortcut: static GitHub Pages has no backend DB, so publishing commits public/module-status.json via GitHub API.
  const handlePublishToGitHub = async () => {
    const token = ghToken.trim();
    if (!token) {
      setSavedMsg('กรุณากรอก GitHub Personal Access Token (สิทธิ์ Contents: Read & Write) ก่อนเผยแพร่');
      return;
    }
    localStorage.setItem(GH_TOKEN_KEY, token);
    setPublishing(true);
    setSavedMsg('กำลังเผยแพร่สถานะเปิด/ปิดขึ้น GitHub...');
    try {
      const payload = buildFullStatusPayload();
      const apiUrl = `https://api.github.com/repos/${GH_REPO}/contents/${GH_STATUS_PATH}`;
      const headers = {
        Authorization: `Bearer ${token}`,
        Accept: 'application/vnd.github+json',
      };
      const curRes = await fetch(apiUrl, { headers });
      let sha;
      if (curRes.ok) {
        const curJson = await curRes.json();
        sha = curJson.sha;
      } else if (curRes.status !== 404) {
        throw new Error(`GitHub API ${curRes.status} (ตรวจสอบ Token หรือสิทธิ์ Contents)`);
      }
      const jsonText = JSON.stringify(payload, null, 2) + '\n';
      const bytes = new TextEncoder().encode(jsonText);
      let bin = '';
      for (let i = 0; i < bytes.length; i++) bin += String.fromCharCode(bytes[i]);
      const putRes = await fetch(apiUrl, {
        method: 'PUT',
        headers: { ...headers, 'Content-Type': 'application/json' },
        body: JSON.stringify({
          message: 'Update module access status from Admin Dashboard',
          content: btoa(bin),
          branch: 'main',
          ...(sha ? { sha } : {}),
        }),
      });
      if (!putRes.ok) {
        const errBody = await putRes.text();
        throw new Error(`อัปเดตไม่สำเร็จ (${putRes.status}): ${errBody.slice(0, 140)}`);
      }
      const next = { ...draft, moduleStatus: payload };
      saveAdminSettings(next);
      setDraft(next);
      onSave(next);
      if (onPublishedRemote) onPublishedRemote(payload);
      setSavedMsg('เผยแพร่ขึ้น GitHub สำเร็จ ✓ หน้าเว็บจะอัปเดตให้ผู้ใช้ทุกคนภายใน ~1 นาที');
    } catch (err) {
      setSavedMsg(`เผยแพร่ไม่สำเร็จ: ${err.message}`);
    } finally {
      setPublishing(false);
    }
  };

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
    const fresh = { defaults: {}, formulaOverrides: {}, ginProductMaster: [], stockProductSequence: null, moduleStatus: {} };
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
        moduleStatus: parsed.moduleStatus && typeof parsed.moduleStatus === 'object' ? parsed.moduleStatus : {},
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

  const activeModMeta = ADMIN_MODULES.find((m) => m.id === selectedMod) || ADMIN_MODULES[0];
  const openCount = CONTROLLED_MODULES.filter((m) => {
    const a = getDraftAccess(m.id);
    return m.hasEditor ? a.allowEdit && a.allowDownload : a.allowDownload;
  }).length;
  const closedCount = CONTROLLED_MODULES.filter((m) => {
    const a = getDraftAccess(m.id);
    return m.hasEditor ? !a.allowEdit && !a.allowDownload : !a.allowDownload;
  }).length;
  const dlOpenCount = CONTROLLED_MODULES.filter((m) => getDraftAccess(m.id).allowDownload).length;
  const customFormulaCount = Object.keys(draft.formulaOverrides || {}).length;

  return (
    <div className="adm-shell">
      <aside className="adm-side">
        <div className="adm-brand">
          <img src={`${import.meta.env.BASE_URL}favicon.png`} alt="DCODE" />
          <div>
            <strong>DCODE Admin</strong>
            <span>จัดการระบบเทมเพลต</span>
          </div>
        </div>

        <div className="adm-nav-sec">เมนูหลัก</div>
        {ADMIN_MODULES.map((m) => {
          const ctrl = CONTROLLED_MODULES.find((c) => c.id === m.id);
          const acc = ctrl ? getDraftAccess(m.id) : null;
          const isClosed = ctrl && (ctrl.hasEditor ? !acc.allowEdit && !acc.allowDownload : !acc.allowDownload);
          return (
            <button
              key={m.id}
              type="button"
              className={`adm-nav-btn ${selectedMod === m.id ? 'active' : ''}`}
              onClick={() => setSelectedMod(m.id)}
            >
              <span>{m.label}</span>
              {ctrl && (
                <span
                  className="adm-nav-dot"
                  title={isClosed ? 'ปิดปรับปรุง' : 'เปิดใช้งาน'}
                  style={{ background: isClosed ? '#ef4444' : '#22c55e' }}
                />
              )}
            </button>
          );
        })}

        <div className="adm-nav-sec">เครื่องมือไฟล์</div>
        <button type="button" className="adm-nav-btn" onClick={handleExportJson}>
          ส่งออกตั้งค่า (JSON)
        </button>
        <label className="adm-nav-btn" style={{ margin: 0 }}>
          นำเข้าตั้งค่า (JSON)
          <input type="file" accept=".json" onChange={handleImportJson} hidden />
        </label>
        <button type="button" className="adm-nav-btn" onClick={handleResetAll}>
          รีเซ็ตค่าเริ่มต้น
        </button>

        <div style={{ marginTop: 'auto', paddingTop: 12, borderTop: '1px solid #eef2f7' }}>
          <button type="button" className="adm-nav-btn" onClick={onBack}>
            ← กลับหน้าหลัก
          </button>
        </div>
      </aside>

      <main className="adm-main">
        <div className="adm-topbar">
          <div className="adm-crumb">
            Admin / <strong>{activeModMeta.label}</strong>
          </div>
          <div className="topbar-actions">
            <button type="button" className="btn btn-primary" onClick={handleSave}>
              บันทึกการตั้งค่า
            </button>
          </div>
        </div>

        {savedMsg && (
          <div className="import-bar" style={{ borderRadius: 10, marginBottom: 16 }}>
            {savedMsg}
          </div>
        )}

        <div className="adm-head">
          <h1>{selectedMod === 'access' ? 'Admin Dashboard' : activeModMeta.label}</h1>
          <p>
            {selectedMod === 'access'
              ? 'ภาพรวมสถานะโมดูลทั้งหมด ควบคุมการเข้าแก้ไข / ดาวน์โหลด และเผยแพร่ขึ้นเว็บ'
              : 'ปรับแต่งสูตร ฐานข้อมูล และค่าเริ่มต้นของโมดูล'}
          </p>
        </div>

        {selectedMod === 'access' && (
          <div className="adm-kpi-grid">
            <div className="adm-kpi">
              <div className="adm-kpi-top">
                <div>
                  <div className="adm-kpi-label">โมดูลทั้งหมด</div>
                  <div className="adm-kpi-val">{CONTROLLED_MODULES.length}</div>
                </div>
                <div className="adm-kpi-icon">05</div>
              </div>
              <div className="adm-kpi-foot">
                <span className="ok">เปิดปกติ {openCount}</span>
                {closedCount > 0 && (
                  <>
                    {' · '}
                    <span className="warn">ปิดปรับปรุง {closedCount}</span>
                  </>
                )}
              </div>
            </div>

            <div className="adm-kpi">
              <div className="adm-kpi-top">
                <div>
                  <div className="adm-kpi-label">เปิดให้ดาวน์โหลด</div>
                  <div className="adm-kpi-val">
                    {dlOpenCount}/{CONTROLLED_MODULES.length}
                  </div>
                </div>
                <div className="adm-kpi-icon">↓</div>
              </div>
              <div className="adm-kpi-foot">
                {dlOpenCount === CONTROLLED_MODULES.length ? (
                  <span className="ok">ดาวน์โหลดได้ครบทุกโมดูล</span>
                ) : (
                  <span className="warn">ปิดดาวน์โหลด {CONTROLLED_MODULES.length - dlOpenCount} โมดูล</span>
                )}
              </div>
            </div>

            <div className="adm-kpi">
              <div className="adm-kpi-top">
                <div>
                  <div className="adm-kpi-label">สูตรที่ปรับแต่ง (pana)</div>
                  <div className="adm-kpi-val">{customFormulaCount}</div>
                </div>
                <div className="adm-kpi-icon">fx</div>
              </div>
              <div className="adm-kpi-foot">
                {customFormulaCount > 0 ? 'มีสูตรที่แก้ไขจากต้นฉบับ' : 'ใช้สูตรมาตรฐานทั้งหมด'}
              </div>
            </div>

            <div className="adm-kpi">
              <div className="adm-kpi-top">
                <div>
                  <div className="adm-kpi-label">ฐานข้อมูลหลังบ้าน</div>
                  <div className="adm-kpi-val">{draft.ginProductMaster?.length || 149}</div>
                </div>
                <div className="adm-kpi-icon">DB</div>
              </div>
              <div className="adm-kpi-foot">
                GIN Master · Stock Seq:{' '}
                <span className="ok">{draft.stockProductSequence ? 'อัปเดตแล้ว' : 'ต้นฉบับ'}</span>
              </div>
            </div>
          </div>
        )}

        {selectedMod === 'access' ? (
          <div className="adm-split">
            <section className="adm-card">
              <h2>ควบคุมเปิด / ปิดแต่ละโมดูล</h2>
              <p className="adm-card-sub">
                สั่งปิดชั่วคราวระหว่างที่คุณกำลังแก้ไขไฟล์ หรือเปิดเฉพาะแก้ไขโดยปิดปุ่มดาวน์โหลด
              </p>

              <div className="col-list" style={{ gap: 10 }}>
                {CONTROLLED_MODULES.map((m) => {
                  const acc = getDraftAccess(m.id);
                  const isFullyClosed = m.hasEditor ? !acc.allowEdit && !acc.allowDownload : !acc.allowDownload;
                  return (
                    <div
                      key={m.id}
                      className="col-item"
                      style={{
                        padding: 12,
                        background: isFullyClosed ? '#fef2f2' : '#fff',
                        borderColor: isFullyClosed ? '#fecaca' : '#e2e8f0',
                      }}
                    >
                      <div
                        style={{
                          display: 'flex',
                          alignItems: 'center',
                          justifyContent: 'space-between',
                          gap: 10,
                          flexWrap: 'wrap',
                        }}
                      >
                        <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
                          <span className="module-no">{m.no}</span>
                          <strong>{m.label}</strong>
                          <span
                            className={`module-status ${isFullyClosed ? 'status-soon' : 'status-ready'}`}
                            style={{ fontSize: 12 }}
                          >
                            {isFullyClosed
                              ? 'ปิดปรับปรุง'
                              : m.hasEditor && !acc.allowDownload
                                ? 'แก้ไขได้ (ปิดดาวน์โหลด)'
                                : m.hasEditor && !acc.allowEdit
                                  ? 'ปิดเข้าแก้ไข'
                                  : 'เปิดใช้งานปกติ'}
                          </span>
                        </div>

                        <div style={{ display: 'flex', alignItems: 'center', gap: 12, flexWrap: 'wrap' }}>
                          {m.hasEditor && (
                            <label style={{ display: 'flex', alignItems: 'center', gap: 6, fontSize: 13, cursor: 'pointer' }}>
                              <input
                                type="checkbox"
                                checked={acc.allowEdit}
                                onChange={(e) => updateModuleAccess(m.id, { allowEdit: e.target.checked })}
                              />
                              <span>เปิดแก้ไข</span>
                            </label>
                          )}
                          <label style={{ display: 'flex', alignItems: 'center', gap: 6, fontSize: 13, cursor: 'pointer' }}>
                            <input
                              type="checkbox"
                              checked={acc.allowDownload}
                              onChange={(e) => updateModuleAccess(m.id, { allowDownload: e.target.checked })}
                            />
                            <span>เปิดดาวน์โหลด</span>
                          </label>
                          <button
                            type="button"
                            className={isFullyClosed ? 'btn btn-primary' : 'btn btn-secondary'}
                            style={{ minHeight: 32, padding: '4px 10px', fontSize: 12 }}
                            onClick={() =>
                              updateModuleAccess(
                                m.id,
                                isFullyClosed
                                  ? { allowEdit: true, allowDownload: true }
                                  : { allowEdit: false, allowDownload: false },
                              )
                            }
                          >
                            {isFullyClosed ? 'เปิดทั้งหมด' : 'ปิดทั้งหมด'}
                          </button>
                        </div>
                      </div>

                      <div style={{ marginTop: 8 }}>
                        <input
                          type="text"
                          style={{
                            width: '100%',
                            padding: '6px 10px',
                            fontSize: 13,
                            border: '1px solid #cbd5e1',
                            borderRadius: 6,
                          }}
                          placeholder="ข้อความแจ้งผู้ใช้เมื่อปิด (เว้นว่าง = กำลังปรับปรุงชั่วคราว)"
                          value={acc.note}
                          onChange={(e) => updateModuleAccess(m.id, { note: e.target.value })}
                        />
                      </div>
                    </div>
                  );
                })}
              </div>
            </section>

            <div style={{ display: 'flex', flexDirection: 'column', gap: 16 }}>
              <section className="adm-card">
                <h2>ประกาศข่าวสารหน้าแรก</h2>
                <p className="adm-card-sub">
                  แจ้งให้ผู้ใช้ทราบว่ากำลังแก้ไขอะไรอยู่ (โมดูลที่ปิดปรับปรุงจะแสดงรายการให้อัตโนมัติด้วย)
                </p>
                <div style={{ display: 'flex', flexDirection: 'column', gap: 10 }}>
                  <label style={{ display: 'flex', alignItems: 'center', gap: 8, fontSize: 14, cursor: 'pointer' }}>
                    <input
                      type="checkbox"
                      checked={draftAnnouncement.enabled}
                      onChange={(e) => updateAnnouncement({ enabled: e.target.checked })}
                    />
                    <strong>แสดงข้อความประกาศบนหน้าแรก</strong>
                  </label>
                  <input
                    type="text"
                    style={{
                      width: '100%',
                      padding: '8px 10px',
                      fontSize: 13,
                      border: '1px solid #cbd5e1',
                      borderRadius: 8,
                    }}
                    placeholder="หัวข้อประกาศ เช่น แจ้งอัปเดตเทมเพลตวันนี้"
                    value={draftAnnouncement.title}
                    onChange={(e) => updateAnnouncement({ title: e.target.value })}
                  />
                  <textarea
                    rows={3}
                    style={{
                      width: '100%',
                      padding: '8px 10px',
                      fontSize: 13,
                      border: '1px solid #cbd5e1',
                      borderRadius: 8,
                      resize: 'vertical',
                    }}
                    placeholder="รายละเอียด เช่น กำลังแก้ไขสูตรใบปะหน้า 01 คาดว่าจะเปิดให้ดาวน์โหลดได้เวลา 17:30 น."
                    value={draftAnnouncement.message}
                    onChange={(e) => updateAnnouncement({ message: e.target.value })}
                  />
                </div>
              </section>

              <section className="adm-card">
                <h2>เผยแพร่ให้ผู้ใช้ทุกคน</h2>
                <p className="adm-card-sub">
                  กด <strong>บันทึกการตั้งค่า</strong> จะมีผลทันทีบนเครื่องนี้ — หากต้องการให้ผู้ใช้ทุกคนเห็นประกาศและการเปิด/ปิดนี้
                  ให้กดเผยแพร่ขึ้น GitHub
                </p>
                <div style={{ display: 'flex', flexDirection: 'column', gap: 10 }}>
                  <input
                    type="password"
                    style={{
                      width: '100%',
                      padding: '9px 10px',
                      fontSize: 13,
                      border: '1px solid #cbd5e1',
                      borderRadius: 8,
                    }}
                    placeholder="GitHub Token (Contents: Read & Write)"
                    value={ghToken}
                    onChange={(e) => setGhToken(e.target.value)}
                  />
                  <button
                    type="button"
                    className="btn btn-primary"
                    style={{ justifyContent: 'center' }}
                    disabled={publishing}
                    onClick={handlePublishToGitHub}
                  >
                    {publishing ? 'กำลังเผยแพร่...' : 'เผยแพร่ขึ้นเว็บทันที (GitHub)'}
                  </button>
                  <button
                    type="button"
                    className="btn btn-secondary"
                    style={{ justifyContent: 'center' }}
                    onClick={handleDownloadStatusJson}
                  >
                    ดาวน์โหลด module-status.json
                  </button>
                </div>
              </section>
            </div>
          </div>
        ) : selectedMod === 'gin' ? (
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
