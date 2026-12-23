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

export function resolveMaintenance(remoteStatus = {}, localStatus = {}) {
  const r = remoteStatus?._maintenance || {};
  const l = localStatus?._maintenance || {};
  return {
    enabled: l.enabled ?? r.enabled ?? false,
    title: l.title ?? r.title ?? '',
    message: l.message ?? r.message ?? '',
    eta: l.eta ?? r.eta ?? '',
    updatedAt: l.updatedAt ?? r.updatedAt ?? '',
  };
}

export function resolveExtraModules(remoteStatus = {}, localStatus = {}) {
  const list = Array.isArray(localStatus?._extraModules)
    ? localStatus._extraModules
    : Array.isArray(remoteStatus?._extraModules)
      ? remoteStatus._extraModules
      : [];
  return list.filter((m) => m && m.id && m.title && m.downloadFile);
}

function uint8ToBase64(bytes) {
  let bin = '';
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    bin += String.fromCharCode(...bytes.subarray(i, i + chunk));
  }
  return btoa(bin);
}

async function githubPutFile(token, repoPath, base64Content, message) {
  const apiUrl = `https://api.github.com/repos/${GH_REPO}/contents/${repoPath}`;
  const headers = {
    Authorization: `Bearer ${token}`,
    Accept: 'application/vnd.github+json',
  };
  const curRes = await fetch(apiUrl, { headers });
  let sha;
  if (curRes.ok) {
    sha = (await curRes.json()).sha;
  } else if (curRes.status !== 404) {
    throw new Error(`GitHub API ${curRes.status} (ตรวจสอบ Token หรือสิทธิ์ Contents)`);
  }
  const putRes = await fetch(apiUrl, {
    method: 'PUT',
    headers: { ...headers, 'Content-Type': 'application/json' },
    body: JSON.stringify({
      message,
      content: base64Content,
      branch: 'main',
      ...(sha ? { sha } : {}),
    }),
  });
  if (!putRes.ok) {
    const errBody = await putRes.text();
    throw new Error(`อัปเดตไม่สำเร็จ (${putRes.status}): ${errBody.slice(0, 140)}`);
  }
}

async function githubDeleteFile(token, repoPath, message) {
  const apiUrl = `https://api.github.com/repos/${GH_REPO}/contents/${repoPath}`;
  const headers = {
    Authorization: `Bearer ${token}`,
    Accept: 'application/vnd.github+json',
  };
  const curRes = await fetch(apiUrl, { headers });
  if (!curRes.ok) return;
  const { sha } = await curRes.json();
  if (!sha) return;
  await fetch(apiUrl, {
    method: 'DELETE',
    headers: { ...headers, 'Content-Type': 'application/json' },
    body: JSON.stringify({ message, sha, branch: 'main' }),
  });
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
      return {
        defaults: {},
        formulaOverrides: {},
        ginFormulas: {},
        ginProductMaster: [],
        stockProductSequence: null,
        moduleStatus: {},
      };
    }
    const parsed = JSON.parse(raw);
    return {
      defaults: parsed.defaults || {},
      formulaOverrides: parsed.formulaOverrides || {},
      ginFormulas: parsed.ginFormulas && typeof parsed.ginFormulas === 'object' ? parsed.ginFormulas : {},
      ginProductMaster: Array.isArray(parsed.ginProductMaster) ? parsed.ginProductMaster : [],
      stockProductSequence: parsed.stockProductSequence || null,
      moduleStatus: parsed.moduleStatus && typeof parsed.moduleStatus === 'object' ? parsed.moduleStatus : {},
    };
  } catch {
    return {
      defaults: {},
      formulaOverrides: {},
      ginFormulas: {},
      ginProductMaster: [],
      stockProductSequence: null,
      moduleStatus: {},
    };
  }
}

export function saveAdminSettings(settings) {
  localStorage.setItem(ADMIN_STORAGE_KEY, JSON.stringify(settings));
}

const ADMIN_MODULES = [
  { id: 'access', label: 'ควบคุมเปิด/ปิดโมดูล', ready: true },
  { id: 'extra', label: '+ เพิ่ม / ลบโมดูลไฟล์', ready: true },
  { id: 'pana', label: '01 ใบปะหน้า (pana)', ready: true },
  { id: 'gin', label: '02 ใบเรียง GIN', ready: true },
  { id: 'stock', label: '03 Macro Stock', ready: true },
  { id: 'billing', label: '04 ใบวางบิล', ready: false },
  { id: 'dt_discount', label: '05 Macro DT Discount', ready: false },
];

export default function AdminPanel({ settings, remoteStatus = {}, onSave, onPublishedRemote, onPreviewSite, onBack }) {
  const [draft, setDraft] = useState(() => structuredClone(settings));
  const [selectedMod, setSelectedMod] = useState('access');
  const [savedMsg, setSavedMsg] = useState('');
  const [ghToken, setGhToken] = useState(() => localStorage.getItem(GH_TOKEN_KEY) || '');
  const [publishing, setPublishing] = useState(false);
  const [newModTitle, setNewModTitle] = useState('');
  const [newModDesc, setNewModDesc] = useState('');
  const [newModFile, setNewModFile] = useState(null);
  const [newModDlName, setNewModDlName] = useState('');

  const defaultLayout = computeLayout(DEFAULT_CONFIG);
  const formulaCols = DEFAULT_COLUMNS.filter((c) => c.type === 'formula');

  const getDraftAccess = (id) => resolveModuleAccess(id, remoteStatus, draft.moduleStatus);
  const draftAnnouncement = resolveAnnouncement(remoteStatus, draft.moduleStatus);
  const draftMaintenance = resolveMaintenance(remoteStatus, draft.moduleStatus);
  const draftExtraModules = resolveExtraModules(remoteStatus, draft.moduleStatus);
  const allControlledModules = [
    ...CONTROLLED_MODULES,
    ...draftExtraModules.map((m, idx) => ({
      id: m.id,
      no: String(CONTROLLED_MODULES.length + idx + 1).padStart(2, '0'),
      label: m.title,
      hasEditor: false,
      isExtra: true,
    })),
  ];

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

  const updateMaintenance = (patch) => {
    setDraft((p) => {
      const cur = resolveMaintenance(remoteStatus, p.moduleStatus);
      return {
        ...p,
        moduleStatus: {
          ...(p.moduleStatus || {}),
          _maintenance: { ...cur, ...patch },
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

  const buildFullStatusPayload = (extraOverride = null) => {
    const extras = extraOverride ?? draftExtraModules;
    const out = {};
    for (const m of CONTROLLED_MODULES) {
      const acc = getDraftAccess(m.id);
      out[m.id] = m.hasEditor
        ? { allowEdit: acc.allowEdit, allowDownload: acc.allowDownload, note: acc.note }
        : { allowDownload: acc.allowDownload, note: acc.note };
    }
    for (const m of extras) {
      const acc = getDraftAccess(m.id);
      out[m.id] = { allowDownload: acc.allowDownload, note: acc.note };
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
    out._maintenance = {
      enabled: Boolean(draftMaintenance.enabled),
      title: draftMaintenance.title.trim(),
      message: draftMaintenance.message.trim(),
      eta: draftMaintenance.eta.trim(),
      updatedAt: nowStr,
    };
    out._extraModules = extras;
    out._panaAdmin = {
      defaults: draft.defaults || {},
      formulaOverrides: draft.formulaOverrides || {},
    };
    out._ginFormulas = draft.ginFormulas || {};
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
      const jsonBytes = new TextEncoder().encode(JSON.stringify(payload, null, 2) + '\n');
      await githubPutFile(token, GH_STATUS_PATH, uint8ToBase64(jsonBytes), 'Update module access status from Admin Dashboard');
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

  const handleAddExtraModule = async (e) => {
    e.preventDefault();
    const token = ghToken.trim();
    const title = newModTitle.trim();
    if (!token) {
      setSavedMsg('กรุณากรอก GitHub Token (สิทธิ์ Contents: Read & Write) ก่อนเพิ่มโมดูล');
      return;
    }
    if (!title || !newModFile) {
      setSavedMsg('กรุณากรอกชื่อโมดูลและเลือกไฟล์ที่ต้องการอัปโหลด');
      return;
    }
    if (newModFile.size > 25 * 1024 * 1024) {
      setSavedMsg('ไฟล์ใหญ่เกิน 25 MB (ขีดจำกัด GitHub API)');
      return;
    }
    localStorage.setItem(GH_TOKEN_KEY, token);
    setPublishing(true);
    setSavedMsg(`กำลังอัปโหลดไฟล์ ${newModFile.name} ขึ้น GitHub...`);
    try {
      const id = `ext_${Date.now()}`;
      const extMatch = newModFile.name.match(/\.[^.]+$/);
      const ext = extMatch ? extMatch[0].toLowerCase() : '.xlsx';
      const safeFile = `${id}${ext}`;
      const dlName = (newModDlName.trim() || newModFile.name).trim();
      const desc = newModDesc.trim() || `ดาวน์โหลดไฟล์ ${dlName} พร้อมใช้งานใน Excel ทันที`;
      const bytes = new Uint8Array(await newModFile.arrayBuffer());
      await githubPutFile(token, `public/uploads/${safeFile}`, uint8ToBase64(bytes), `Upload module file ${dlName}`);
      const nextExtras = [
        ...draftExtraModules,
        { id, title, desc, downloadFile: `uploads/${safeFile}`, downloadName: dlName },
      ];
      const payload = buildFullStatusPayload(nextExtras);
      const jsonBytes = new TextEncoder().encode(JSON.stringify(payload, null, 2) + '\n');
      await githubPutFile(token, GH_STATUS_PATH, uint8ToBase64(jsonBytes), `Add module: ${title}`);
      const next = { ...draft, moduleStatus: payload };
      saveAdminSettings(next);
      setDraft(next);
      onSave(next);
      if (onPublishedRemote) onPublishedRemote(payload);
      setNewModTitle('');
      setNewModDesc('');
      setNewModFile(null);
      setNewModDlName('');
      setSavedMsg(`เพิ่มโมดูล "${title}" สำเร็จ ✓ หน้าเว็บจะอัปเดตภายใน ~1 นาที`);
    } catch (err) {
      setSavedMsg(`เพิ่มโมดูลไม่สำเร็จ: ${err.message}`);
    } finally {
      setPublishing(false);
    }
  };

  const handleDeleteExtraModule = async (mod) => {
    const token = ghToken.trim();
    if (!token) {
      setSavedMsg('กรุณากรอก GitHub Token ก่อนลบโมดูล');
      return;
    }
    if (!window.confirm(`ยืนยันลบโมดูล "${mod.title}" และไฟล์ออกจากเว็บ?`)) return;
    localStorage.setItem(GH_TOKEN_KEY, token);
    setPublishing(true);
    setSavedMsg(`กำลังลบโมดูล "${mod.title}"...`);
    try {
      const nextExtras = draftExtraModules.filter((m) => m.id !== mod.id);
      const payload = buildFullStatusPayload(nextExtras);
      delete payload[mod.id];
      const jsonBytes = new TextEncoder().encode(JSON.stringify(payload, null, 2) + '\n');
      await githubPutFile(token, GH_STATUS_PATH, uint8ToBase64(jsonBytes), `Remove module: ${mod.title}`);
      if (mod.downloadFile?.startsWith('uploads/')) {
        await githubDeleteFile(token, `public/${mod.downloadFile}`, `Delete file ${mod.downloadName}`).catch(() => {});
      }
      const next = { ...draft, moduleStatus: payload };
      saveAdminSettings(next);
      setDraft(next);
      onSave(next);
      if (onPublishedRemote) onPublishedRemote(payload);
      setSavedMsg(`ลบโมดูล "${mod.title}" เรียบร้อย ✓`);
    } catch (err) {
      setSavedMsg(`ลบโมดูลไม่สำเร็จ: ${err.message}`);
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

  const updateGinFormula = (colKey, val) => {
    setDraft((p) => {
      const next = { ...(p.ginFormulas || {}) };
      if (!val.trim()) delete next[colKey];
      else next[colKey] = val;
      return { ...p, ginFormulas: next };
    });
  };

  const handleUploadRepoFile = async (e, repoPath, label) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const token = ghToken.trim();
    if (!token) {
      setSavedMsg('กรุณากรอก GitHub Token (สิทธิ์ Contents: Read & Write) ในหน้าควบคุมเปิด/ปิดก่อนอัปโหลดไฟล์');
      e.target.value = '';
      return;
    }
    if (file.size > 25 * 1024 * 1024) {
      setSavedMsg('ไฟล์ใหญ่เกิน 25 MB (ขีดจำกัด GitHub API)');
      e.target.value = '';
      return;
    }
    localStorage.setItem(GH_TOKEN_KEY, token);
    setPublishing(true);
    setSavedMsg(`กำลังอัปโหลด ${label} (${file.name}) ขึ้น GitHub...`);
    try {
      const bytes = new Uint8Array(await file.arrayBuffer());
      await githubPutFile(token, repoPath, uint8ToBase64(bytes), `Update ${label} (${file.name}) from Admin Dashboard`);
      setSavedMsg(`อัปเดต ${label} ขึ้นเว็บจริงสำเร็จ (${Math.round(bytes.length / 1024)} KB) ✓ ผู้ใช้ทุกคนจะได้ไฟล์ใหม่ใน ~1 นาที`);
    } catch (err) {
      setSavedMsg(`อัปโหลด ${label} ไม่สำเร็จ: ${err.message}`);
    } finally {
      setPublishing(false);
    }
    e.target.value = '';
  };

  const handleSave = () => {
    saveAdminSettings(draft);
    onSave(draft);
    setSavedMsg('บันทึกการตั้งค่าและสูตรแล้ว ✓');
    setTimeout(() => setSavedMsg(''), 2500);
  };

  const handleResetAll = () => {
    const fresh = {
      defaults: {},
      formulaOverrides: {},
      ginFormulas: {},
      ginProductMaster: [],
      stockProductSequence: null,
      moduleStatus: {},
    };
    setDraft(fresh);
    saveAdminSettings(fresh);
    onSave(fresh);
    setSavedMsg('รีเซ็ตกลับเป็นค่าและสูตรเริ่มต้นแล้ว (กดเผยแพร่ขึ้นเว็บหากต้องการล้างค่าบนเว็บด้วย)');
  };

  const handleUploadStockSeq = async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const buf = new Uint8Array(await file.arrayBuffer());
      const base64 = uint8ToBase64(buf);
      const token = ghToken.trim();
      if (buf.length <= 3 * 1024 * 1024) {
        const next = {
          ...draft,
          stockProductSequence: { name: file.name, size: buf.length, base64 },
        };
        try {
          saveAdminSettings(next);
          setDraft(next);
          onSave(next);
        } catch {
          // ignore localStorage quota if publishing directly to GitHub
        }
      }
      if (token) {
        setPublishing(true);
        setSavedMsg(`กำลังอัปโหลด ${file.name} ขึ้น GitHub...`);
        await githubPutFile(
          token,
          'public/stock/product_sequence_hpc.xlsx',
          base64,
          `Update Product Sequence HPC.xlsx (${file.name}) from Admin Dashboard`,
        );
        setSavedMsg(
          `อัปเดต Product Sequence HPC.xlsx ขึ้นเว็บจริงสำเร็จ (${Math.round(buf.length / 1024)} KB) ✓ ผู้ใช้ทุกคนจะได้ไฟล์ใหม่ใน ~1 นาที`,
        );
      } else {
        setSavedMsg(
          `บันทึกเฉพาะเครื่องนี้แล้ว (${file.name}) — กรุณาใส่ GitHub Token ในหน้าแรกของ Admin แล้วอัปโหลดซ้ำเพื่อเผยแพร่ให้ทุกคน`,
        );
      }
    } catch (err) {
      setSavedMsg(`อัปโหลดไฟล์ไม่สำเร็จ: ${err.message}`);
    } finally {
      setPublishing(false);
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
      const token = ghToken.trim();
      if (token) {
        setPublishing(true);
        setSavedMsg(`กำลังเผยแพร่ Product master (${rows.length} รายการ) ขึ้น GitHub...`);
        const jsonBytes = new TextEncoder().encode(JSON.stringify(rows));
        await githubPutFile(
          token,
          'public/gin_product_master.json',
          uint8ToBase64(jsonBytes),
          `Update GIN Product master (${rows.length} rows) from Admin Dashboard`,
        );
        setSavedMsg(
          `อัปเดต Product master ขึ้นเว็บจริงสำเร็จ (${rows.length} รายการ) ✓ ผู้ใช้ทุกคนจะได้ข้อมูลใหม่ใน ~1 นาที`,
        );
      } else {
        setSavedMsg(
          `บันทึกเฉพาะเครื่องนี้แล้ว (${rows.length} รายการ) — ใส่ GitHub Token เพื่อเผยแพร่ให้ผู้ใช้ทุกคน`,
        );
      }
    } catch (err) {
      setSavedMsg(`อ่านหรืออัปโหลด Product master ไม่สำเร็จ: ${err.message}`);
    } finally {
      setPublishing(false);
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
  const openCount = allControlledModules.filter((m) => {
    const a = getDraftAccess(m.id);
    return m.hasEditor ? a.allowEdit && a.allowDownload : a.allowDownload;
  }).length;
  const closedCount = allControlledModules.filter((m) => {
    const a = getDraftAccess(m.id);
    return m.hasEditor ? !a.allowEdit && !a.allowDownload : !a.allowDownload;
  }).length;
  const dlOpenCount = allControlledModules.filter((m) => getDraftAccess(m.id).allowDownload).length;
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

        <div style={{ marginTop: 'auto', paddingTop: 12, borderTop: '1px solid #eef2f7', display: 'flex', flexDirection: 'column', gap: 4 }}>
          {onPreviewSite && (
            <button
              type="button"
              className="adm-nav-btn"
              style={{ background: '#eff6ff', color: '#1d4ed8', fontWeight: 600 }}
              onClick={onPreviewSite}
            >
              ทดลองเข้าหน้าเว็บ (Admin) →
            </button>
          )}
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
            <button type="button" className="btn btn-secondary" onClick={handleSave}>
              บันทึกเฉพาะเครื่องนี้
            </button>
            <button
              type="button"
              className="btn btn-primary"
              disabled={publishing}
              onClick={handlePublishToGitHub}
            >
              {publishing ? 'กำลังเผยแพร่...' : 'เผยแพร่ขึ้นเว็บให้ทุกคน (GitHub)'}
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
                  <div className="adm-kpi-val">{allControlledModules.length}</div>
                </div>
                <div className="adm-kpi-icon">{String(allControlledModules.length).padStart(2, '0')}</div>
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
                    {dlOpenCount}/{allControlledModules.length}
                  </div>
                </div>
                <div className="adm-kpi-icon">↓</div>
              </div>
              <div className="adm-kpi-foot">
                {dlOpenCount === allControlledModules.length ? (
                  <span className="ok">ดาวน์โหลดได้ครบทุกโมดูล</span>
                ) : (
                  <span className="warn">ปิดดาวน์โหลด {allControlledModules.length - dlOpenCount} โมดูล</span>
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
                {allControlledModules.map((m) => {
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
              <section
                className="adm-card"
                style={
                  draftMaintenance.enabled
                    ? { background: '#fef2f2', borderColor: '#fca5a5' }
                    : undefined
                }
              >
                <h2>ปิดปรับปรุงทั้งเว็บ (Maintenance Mode)</h2>
                <p className="adm-card-sub">
                  ปิดหน้า Landing Page และทุกโมดูลชั่วคราวเหมือนปิดปรับปรุงเซิร์ฟเวอร์ (Admin ยังเข้าผ่าน{' '}
                  <code>#admin</code> หรือคลิกโลโก้ 5 ครั้งได้ปกติ)
                </p>
                <div style={{ display: 'flex', flexDirection: 'column', gap: 10 }}>
                  <label
                    style={{
                      display: 'flex',
                      alignItems: 'center',
                      gap: 8,
                      fontSize: 14,
                      cursor: 'pointer',
                      color: draftMaintenance.enabled ? '#b91c1c' : '#0f172a',
                    }}
                  >
                    <input
                      type="checkbox"
                      checked={draftMaintenance.enabled}
                      onChange={(e) => updateMaintenance({ enabled: e.target.checked })}
                    />
                    <strong>
                      {draftMaintenance.enabled ? 'กำลังเปิดโหมดปิดปรับปรุงทั้งเว็บ' : 'ปิดทั้งเว็บชั่วคราว (ปิดปรับปรุงใหญ่)'}
                    </strong>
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
                    placeholder="หัวข้อ เช่น ปิดปรับปรุงระบบเพื่ออัปเดตเวอร์ชันใหม่"
                    value={draftMaintenance.title}
                    onChange={(e) => updateMaintenance({ title: e.target.value })}
                  />
                  <input
                    type="text"
                    style={{
                      width: '100%',
                      padding: '8px 10px',
                      fontSize: 13,
                      border: '1px solid #cbd5e1',
                      borderRadius: 8,
                    }}
                    placeholder="เวลาที่คาดว่าจะเปิด เช่น วันนี้เวลา 16:30 น. (ไม่บังคับ)"
                    value={draftMaintenance.eta}
                    onChange={(e) => updateMaintenance({ eta: e.target.value })}
                  />
                  <textarea
                    rows={2}
                    style={{
                      width: '100%',
                      padding: '8px 10px',
                      fontSize: 13,
                      border: '1px solid #cbd5e1',
                      borderRadius: 8,
                      resize: 'vertical',
                    }}
                    placeholder="รายละเอียดแจ้งผู้ใช้ (เว้นว่างจะใช้ข้อความมาตรฐาน)"
                    value={draftMaintenance.message}
                    onChange={(e) => updateMaintenance({ message: e.target.value })}
                  />
                </div>
              </section>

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
        ) : selectedMod === 'extra' ? (
          <div className="adm-split">
            <form className="adm-card" onSubmit={handleAddExtraModule}>
              <h2>เพิ่มโมดูลดาวน์โหลดไฟล์ Excel ใหม่</h2>
              <p className="adm-card-sub">
                อัปโหลดไฟล์ Excel / Macro (.xlsb, .xlsx, .xlsm, .zip ไม่เกิน 25 MB) ระบบจะสร้างการ์ดใหม่บนหน้าแรกให้อัตโนมัติ
              </p>
              <div style={{ display: 'flex', flexDirection: 'column', gap: 12 }}>
                <label className="field">
                  <span>ชื่อโมดูล *</span>
                  <input
                    type="text"
                    required
                    placeholder="เช่น ใบสรุปยอดขายรายเดือน"
                    value={newModTitle}
                    onChange={(e) => setNewModTitle(e.target.value)}
                  />
                </label>
                <label className="field">
                  <span>คำอธิบายสั้นๆ (ไม่บังคับ)</span>
                  <input
                    type="text"
                    placeholder="เช่น ดาวน์โหลดไฟล์เทมเพลตพร้อมสูตรคำนวณ"
                    value={newModDesc}
                    onChange={(e) => setNewModDesc(e.target.value)}
                  />
                </label>
                <label className="field">
                  <span>เลือกไฟล์ที่ต้องการให้ผู้ใช้ดาวน์โหลด *</span>
                  <input
                    type="file"
                    accept=".xlsb,.xlsx,.xlsm,.xls,.zip"
                    onChange={(e) => {
                      const f = e.target.files?.[0] || null;
                      setNewModFile(f);
                      if (f && !newModDlName) setNewModDlName(f.name);
                    }}
                  />
                </label>
                <label className="field">
                  <span>ชื่อไฟล์ตอนผู้ใช้ดาวน์โหลด</span>
                  <input
                    type="text"
                    placeholder="เช่น Template_Report.xlsb"
                    value={newModDlName}
                    onChange={(e) => setNewModDlName(e.target.value)}
                  />
                </label>
                <label className="field">
                  <span>GitHub Token (ใช้ตัวเดียวกับปุ่มเผยแพร่)</span>
                  <input
                    type="password"
                    placeholder="github_pat_..."
                    value={ghToken}
                    onChange={(e) => setGhToken(e.target.value)}
                  />
                </label>
                <button type="submit" className="btn btn-primary" disabled={publishing}>
                  {publishing ? 'กำลังอัปโหลดและเผยแพร่...' : 'อัปโหลดไฟล์และเพิ่มโมดูลขึ้นเว็บ (GitHub)'}
                </button>
              </div>
            </form>

            <section className="adm-card">
              <h2>โมดูลไฟล์ที่เพิ่มไว้ ({draftExtraModules.length})</h2>
              <p className="adm-card-sub">
                โมดูลที่เพิ่มจะแสดงต่อจาก 05 บนหน้าแรก และควบคุมเปิด/ปิดได้ในแท็บหลัก
              </p>
              {draftExtraModules.length === 0 ? (
                <div style={{ fontSize: 13, color: '#64748b', padding: '12px 0' }}>
                  ยังไม่มีโมดูลเพิ่มเติม — เพิ่มได้จากฟอร์มฝั่งซ้าย
                </div>
              ) : (
                <div className="col-list" style={{ gap: 10 }}>
                  {draftExtraModules.map((m, idx) => (
                    <div key={m.id} className="col-item" style={{ padding: 12 }}>
                      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 8 }}>
                        <div>
                          <span className="module-no" style={{ marginRight: 8 }}>
                            {String(CONTROLLED_MODULES.length + idx + 1).padStart(2, '0')}
                          </span>
                          <strong>{m.title}</strong>
                          <div style={{ fontSize: 12, color: '#64748b', marginTop: 4 }}>{m.downloadName}</div>
                        </div>
                        <button
                          type="button"
                          className="btn btn-secondary"
                          style={{ minHeight: 32, padding: '4px 10px', fontSize: 12, color: '#dc2626' }}
                          disabled={publishing}
                          onClick={() => handleDeleteExtraModule(m)}
                        >
                          ลบ
                        </button>
                      </div>
                    </div>
                  ))}
                </div>
              )}
            </section>
          </div>
        ) : selectedMod === 'gin' ? (
          <>
            <section className="card" style={{ marginBottom: 16 }}>
              <h2>1. ฐานข้อมูล Product master (ใบเรียง GIN)</h2>
              <p style={{ fontSize: 13, color: '#475569', marginTop: 0 }}>
                อัปโหลดไฟล์ที่มีชีท <code>Product master</code> (คอลัมน์ A: BU, B: Category Description, C: Brand Description)
                ระบบจะฝังลงไฟล์ <code>Template_GIN (V.2) 2106.xlsm</code> และเผยแพร่ขึ้น GitHub ให้อัตโนมัติ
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
                <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap' }}>
                  <label className="btn btn-primary">
                    อัปโหลด Product master (.xlsm/.xlsx)
                    <input type="file" accept=".xlsm,.xlsx,.xlsb,.xls,.csv" onChange={handleUploadProductMaster} hidden />
                  </label>
                  <label className="btn btn-secondary">
                    อัปโหลดทับต้นฉบับ Template_GIN.xlsm
                    <input
                      type="file"
                      accept=".xlsm"
                      onChange={(e) => handleUploadRepoFile(e, 'public/gin_template.xlsm', 'Template_GIN (V.2) 2106.xlsm')}
                      hidden
                    />
                  </label>
                  {draft.ginProductMaster?.length > 0 && (
                    <button
                      type="button"
                      className="btn btn-secondary"
                      disabled={publishing}
                      onClick={async () => {
                        const next = { ...draft, ginProductMaster: [] };
                        setDraft(next);
                        saveAdminSettings(next);
                        onSave(next);
                        const token = ghToken.trim();
                        if (token) {
                          setPublishing(true);
                          try {
                            await githubDeleteFile(
                              token,
                              'public/gin_product_master.json',
                              'Revert GIN Product master to original template',
                            );
                            setSavedMsg('กลับไปใช้ Product master ต้นฉบับบนเว็บเรียบร้อย ✓ (มีผลใน ~1 นาที)');
                          } catch (err) {
                            setSavedMsg(`ล้างเฉพาะเครื่องนี้แล้ว (ลบไฟล์บน GitHub ไม่สำเร็จ: ${err.message})`);
                          } finally {
                            setPublishing(false);
                          }
                        } else {
                          setSavedMsg('กลับไปใช้ต้นฉบับเฉพาะเครื่องนี้แล้ว (ใส่ GitHub Token เพื่อล้างบนเว็บด้วย)');
                        }
                      }}
                    >
                      กลับไปใช้ต้นฉบับ
                    </button>
                  )}
                </div>
              </div>
            </section>

            <section className="card">
              <div className="card-head">
                <h2>2. แก้ไขสูตร Excel ชีท macro (แถว 5:604)</h2>
                <span className="hint">เว้นว่าง = ใช้สูตรต้นฉบับ · แก้เสร็จแล้วกดปุ่ม "เผยแพร่ขึ้นเว็บให้ทุกคน (GitHub)" ด้านบน</span>
              </div>
              <div className="col-list" style={{ gap: 10 }}>
                {[
                  { key: 'Q', label: 'คอลัมน์ Q (Q5:Q604) — กลุ่มผลิตภัณฑ์ (BU)' },
                  { key: 'R', label: 'คอลัมน์ R (R5:R604) — หมวดหมู่ (Category)' },
                  { key: 'S', label: 'คอลัมน์ S (S5:S604) — แบรนด์ (Brand)' },
                ].map((item) => {
                  const val = draft.ginFormulas?.[item.key] ?? remoteStatus?._ginFormulas?.[item.key] ?? '';
                  return (
                    <div key={item.key} className="col-item" style={{ padding: 10 }}>
                      <div className="col-item-top" style={{ marginBottom: 6 }}>
                        <strong>{item.label}</strong>
                        {val && (
                          <button
                            type="button"
                            className="link-btn"
                            style={{ marginLeft: 'auto', color: '#dc2626' }}
                            onClick={() => updateGinFormula(item.key, '')}
                          >
                            ใช้สูตรต้นฉบับ
                          </button>
                        )}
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
                        placeholder="เว้นว่าง = ใช้สูตร LET/XLOOKUP ต้นฉบับของไฟล์"
                        value={val}
                        onChange={(e) => updateGinFormula(item.key, e.target.value)}
                      />
                    </div>
                  );
                })}
              </div>
            </section>
          </>
        ) : selectedMod === 'stock' ? (
          <>
            <section className="card" style={{ marginBottom: 16 }}>
              <h2>1. ไฟล์ Product Sequence HPC (ใช้ร่วมกันทั้ง 02 ใบเรียง GIN และ 03 Macro Stock)</h2>
              <p style={{ fontSize: 13, color: '#475569', marginTop: 0 }}>
                อัปโหลดไฟล์ <code>Product Sequence HPC.xlsx</code> ตัวใหม่เพียงครั้งเดียว ระบบจะอัปเดตทั้งในชุด{' '}
                <code>Macro Covert stock 8.2.zip</code> และชีท <code>Product Sequence HPC</code> ของ{' '}
                <code>02 ใบเรียง GIN</code> ให้อัตโนมัติ (เผยแพร่ขึ้น GitHub ทันทีเมื่อมี Token)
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

            <section className="card">
              <h2>2. อัปเดตไฟล์สูตร / Macro ของชุด 03 Macro Stock (อัปโหลดทับขึ้น GitHub)</h2>
              <p style={{ fontSize: 13, color: '#475569', marginTop: 0 }}>
                สูตรของ Macro Stock อยู่ในโค้ด VBA ของไฟล์ <code>Macro Stock Template.xlsb</code> — หลังแก้ไขใน Excel สามารถอัปโหลดไฟล์ใหม่ทับขึ้นเว็บได้ทันที
              </p>
              <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap' }}>
                <label className="btn btn-secondary">
                  อัปเดต Macro Stock Template (.xlsb)
                  <input
                    type="file"
                    accept=".xlsb"
                    onChange={(e) => handleUploadRepoFile(e, 'public/stock/macro_stock_template.xlsb', 'Macro Stock Template.xlsb')}
                    hidden
                  />
                </label>
                <label className="btn btn-secondary">
                  อัปเดต List of SKU Huasuer (.xlsx)
                  <input
                    type="file"
                    accept=".xlsx"
                    onChange={(e) => handleUploadRepoFile(e, 'public/stock/list_of_sku_huasuer.xlsx', 'List of SKU Huasuer.xlsx')}
                    hidden
                  />
                </label>
                <label className="btn btn-secondary">
                  อัปเดต Template in LE (.xlsx)
                  <input
                    type="file"
                    accept=".xlsx"
                    onChange={(e) => handleUploadRepoFile(e, 'public/stock/template_in_le.xlsx', 'Template in LE.xlsx')}
                    hidden
                  />
                </label>
              </div>
            </section>
          </>
        ) : selectedMod === 'billing' || selectedMod === 'dt_discount' ? (
          <section className="card">
            <h2>
              {selectedMod === 'billing'
                ? 'อัปเดตไฟล์สูตร / เทมเพลต — 04 ใบวางบิล (.xlsb)'
                : 'อัปเดตไฟล์สูตร / Macro — 05 Macro DT Discount V2.3.1 (.xlsb)'}
            </h2>
            <p style={{ fontSize: 13, color: '#475569', marginTop: 0 }}>
              ไฟล์นามสกุล <code>.xlsb</code> เป็นไบนารีที่มีสูตรและ Macro ฝังอยู่ (เบราว์เซอร์ไม่สามารถแก้สูตรข้างในตรงๆ โดยไม่ทำให้ Macro เสียได้) —
              ให้แก้สูตรใน Excel บนเครื่องของคุณแล้วกดอัปโหลดไฟล์เวอร์ชันใหม่ด้านล่างเพื่อเผยแพร่ขึ้นเว็บทันทีครับ
            </p>
            <label className="btn btn-primary">
              {selectedMod === 'billing'
                ? 'อัปโหลด เทมเพตวางบิล.xlsb เวอร์ชันใหม่'
                : 'อัปโหลด Macro_DT_Discount_V2.3.1.xlsb เวอร์ชันใหม่'}
              <input
                type="file"
                accept=".xlsb"
                onChange={(e) =>
                  handleUploadRepoFile(
                    e,
                    selectedMod === 'billing' ? 'public/billing_template.xlsb' : 'public/dt_discount_template.xlsb',
                    selectedMod === 'billing' ? 'เทมเพตวางบิล.xlsb' : 'Macro_DT_Discount_V2.3.1.xlsb',
                  )
                }
                hidden
              />
            </label>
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
