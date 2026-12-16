import React, { useEffect, useRef, useState } from 'react';
import PanaCustomizer from './PanaCustomizer.jsx';
import GinCustomizer from './GinCustomizer.jsx';
import StockCustomizer from './StockCustomizer.jsx';
import GuidePage from './GuidePage.jsx';
import { DT_SITES } from './dtSites.js';
import AdminPanel, {
  loadAdminSettings,
  resolveAnnouncement,
  resolveExtraModules,
  resolveMaintenance,
  resolveModuleAccess,
  verifyAdminPassword,
} from './AdminPanel.jsx';

const MODULES = [
  {
    id: 'pana',
    no: '01',
    title: 'ออกแบบฟอร์มส่งเงิน Excel (ใบปะหน้า)',
    desc: 'ปรับคอลัมน์ จำนวนแถว และส่วนท้ายฟอร์ม แล้วส่งออกเป็น .xlsm พร้อมสูตรคำนวณ ชีท alldr และปุ่มพิมพ์ A4 อัตโนมัติ',
    ready: true,
  },
  {
    id: 'gin',
    no: '02',
    title: 'ใบเรียง GIN',
    desc: 'ออกแบบและสร้างเทมเพลต Excel สำหรับจัดเรียงใบจัดสินค้า (GIN) ตามกลุ่มผลิตภัณฑ์ หมวดหมู่ แบรนด์ และชื่อสินค้า',
    ready: true,
  },
  {
    id: 'stock',
    no: '03',
    title: 'Macro Stock',
    desc: 'ตั้งค่าคอลัมน์ Template in LE และดาวน์โหลดชุดไฟล์ Macro Covert stock 8.2 (.zip) ครบทั้งโฟลเดอร์พร้อมรัน Macro',
    ready: true,
  },
  {
    id: 'billing',
    no: '04',
    title: 'ใบวางบิล',
    desc: 'ดาวน์โหลดไฟล์เทมเพลตใบวางบิล (เทมเพตวางบิล.xlsb) พร้อมใช้งานใน Excel ทันที',
    ready: true,
    downloadFile: 'billing_template.xlsb',
    downloadName: 'เทมเพตวางบิล.xlsb',
  },
  {
    id: 'dt_discount',
    no: '05',
    title: 'Macro DT Discount V2.3.1',
    desc: 'ดาวน์โหลดไฟล์ Macro_DT_Discount_V2.3.1.xlsb พร้อมใช้งานใน Excel ทันที',
    ready: true,
    downloadFile: 'dt_discount_template.xlsb',
    downloadName: 'Macro_DT_Discount_V2.3.1.xlsb',
  },
];

function getRouteFromHash() {
  const h = window.location.hash;
  if (h === '#pana') return { page: 'pana', sub: null };
  if (h === '#gin') return { page: 'gin', sub: null };
  if (h === '#stock') return { page: 'stock', sub: null };
  if (h === '#guide') return { page: 'guide', sub: null };
  if (h.startsWith('#guide/')) return { page: 'guide', sub: h.slice('#guide/'.length) };
  return { page: 'home', sub: null };
}

const WEB3FORMS_KEY = '05fef7c6-d3ae-47e7-b519-62a0709bd857';
const ADMIN_PREVIEW_KEY = 'dcode_admin_preview_v1';

export default function App() {
  const [route, setRoute] = useState(() => getRouteFromHash());
  const active = route.page;
  const [adminSettings, setAdminSettings] = useState(() => loadAdminSettings());
  const [remoteStatus, setRemoteStatus] = useState({});
  const [showPinModal, setShowPinModal] = useState(false);
  const [adminPreview, setAdminPreview] = useState(() => sessionStorage.getItem(ADMIN_PREVIEW_KEY) === '1');
  const [showFeedback, setShowFeedback] = useState(false);
  const [fbSite, setFbSite] = useState('');
  const [fbSiteFilter, setFbSiteFilter] = useState('');
  const [fbName, setFbName] = useState('');
  const [fbModule, setFbModule] = useState('ขอเพิ่มโมดูลใหม่ / ทั่วไป');
  const [fbType, setFbType] = useState('ขอเพิ่มโมดูลใหม่');
  const [fbMsg, setFbMsg] = useState('');
  const [fbImageUrl, setFbImageUrl] = useState('');
  const [fbSending, setFbSending] = useState(false);
  const [fbStatus, setFbStatus] = useState({ type: '', text: '' });

  const filteredSites = fbSiteFilter.trim()
    ? DT_SITES.filter((s) =>
        `${s.site} ${s.sap} ${s.name}`.toLowerCase().includes(fbSiteFilter.trim().toLowerCase()),
      )
    : DT_SITES;

  const handleSendFeedback = async (e) => {
    e.preventDefault();
    if (!fbSite || !fbMsg.trim()) return;
    setFbSending(true);
    setFbStatus({ type: '', text: '' });
    try {
      const res = await fetch('https://api.web3forms.com/submit', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json', Accept: 'application/json' },
        body: JSON.stringify({
          access_key: WEB3FORMS_KEY,
          subject: `[DCODE Feedback] ${fbSite} | ${fbType} — ${fbModule}`,
          from_name: fbName.trim() || fbSite,
          site: fbSite,
          name: fbName.trim() || 'ไม่ระบุชื่อ',
          module: fbModule,
          category: fbType,
          message: fbMsg.trim(),
          ...(fbImageUrl.trim() ? { image_or_file_link: fbImageUrl.trim() } : {}),
          botcheck: '',
        }),
      });
      const data = await res.json();
      if (!res.ok || !data.success) throw new Error(data.message || 'ส่งข้อมูลไม่สำเร็จ');
      setFbStatus({ type: 'ok', text: 'ส่งข้อเสนอแนะเรียบร้อยแล้ว ขอบคุณครับ ✓' });
      setFbMsg('');
      setFbImageUrl('');
      setTimeout(() => {
        setShowFeedback(false);
        setFbStatus({ type: '', text: '' });
      }, 1800);
    } catch (err) {
      setFbStatus({ type: 'err', text: `ส่งไม่สำเร็จ: ${err.message}` });
    } finally {
      setFbSending(false);
    }
  };

  useEffect(() => {
    fetch(`${import.meta.env.BASE_URL}module-status.json`, { cache: 'no-store' })
      .then((r) => (r.ok ? r.json() : null))
      .then((data) => {
        if (data && typeof data === 'object') setRemoteStatus(data);
      })
      .catch(() => {});
  }, []);

  const getAccess = (id) => {
    const base = resolveModuleAccess(id, remoteStatus, adminSettings.moduleStatus);
    if (adminPreview) return { ...base, allowEdit: true, allowDownload: true };
    return base;
  };
  const [pinInput, setPinInput] = useState('');
  const [pinError, setPinError] = useState('');
  const titleClicks = useRef({ count: 0, timer: null });

  const openPinPrompt = () => {
    setPinInput('');
    setPinError('');
    setShowPinModal(true);
  };

  useEffect(() => {
    const syncFromHash = () => {
      const h = window.location.hash;
      if (h === '#admin') {
        if (active !== 'admin') openPinPrompt();
      } else {
        setShowPinModal(false);
        setRoute(getRouteFromHash());
      }
    };
    syncFromHash();
    window.addEventListener('hashchange', syncFromHash);
    return () => window.removeEventListener('hashchange', syncFromHash);
  }, [active]);

  const navigate = (target) => {
    window.location.hash = target === 'home' ? '' : `#${target}`;
  };

  const handleTitleClick = () => {
    clearTimeout(titleClicks.current.timer);
    titleClicks.current.count += 1;
    if (titleClicks.current.count >= 5) {
      titleClicks.current.count = 0;
      openPinPrompt();
      return;
    }
    titleClicks.current.timer = setTimeout(() => {
      titleClicks.current.count = 0;
    }, 1500);
  };

  // shortcut: client-side SHA-256 gate hides admin UI on static GitHub Pages; add server auth if secrets are stored later.
  const handleUnlockAdmin = async (e) => {
    e.preventDefault();
    try {
      if (await verifyAdminPassword(pinInput)) {
        setShowPinModal(false);
        setPinInput('');
        setPinError('');
        if (window.location.hash !== '#admin') window.location.hash = '#admin';
        setRoute({ page: 'admin', sub: null });
      } else {
        setPinError('รหัสผ่านไม่ถูกต้อง');
      }
    } catch (err) {
      setPinError(err.message || 'ไม่สามารถตรวจสอบรหัสผ่านได้');
    }
  };

  const leaveAdmin = () => {
    navigate('home');
  };

  const renderLocked = (title, note) => (
    <div className="landing-shell">
      <header className="topbar">
        <div className="topbar-left">
          <button type="button" className="btn btn-ghost" onClick={() => navigate('home')}>
            ← หน้าหลัก
          </button>
          <h1>{title}</h1>
        </div>
      </header>
      <main className="landing-main" style={{ maxWidth: 620 }}>
        <section className="card" style={{ padding: 32, textAlign: 'center', background: '#fff' }}>
          <h2 style={{ marginBottom: 8 }}>ปิดปรับปรุงชั่วคราว</h2>
          <p style={{ color: '#475569', marginBottom: 20 }}>
            {note || 'ผู้ดูแลระบบกำลังปรับปรุงไฟล์และสูตรของโมดูลนี้ กรุณากลับมาใช้งานใหม่อีกครั้ง'}
          </p>
          <button type="button" className="btn btn-primary" onClick={() => navigate('home')}>
            กลับหน้าหลัก
          </button>
        </section>
      </main>
    </div>
  );

  const maintenance = resolveMaintenance(remoteStatus, adminSettings.moduleStatus);

  const enterAdminPreview = () => {
    sessionStorage.setItem(ADMIN_PREVIEW_KEY, '1');
    setAdminPreview(true);
    navigate('home');
  };

  const exitAdminPreview = () => {
    sessionStorage.removeItem(ADMIN_PREVIEW_KEY);
    setAdminPreview(false);
  };

  const adminPreviewBanner = adminPreview ? (
    <div
      style={{
        background: '#1e293b',
        color: '#f8fafc',
        padding: '8px 20px',
        fontSize: 13,
        display: 'flex',
        alignItems: 'center',
        justifyContent: 'space-between',
        gap: 10,
        flexWrap: 'wrap',
      }}
    >
      <span>
        <strong>โหมดทดสอบผู้ดูแลระบบ (Admin Preview)</strong>
        {maintenance.enabled ? ' — ขณะนี้ Maintenance Mode เปิดอยู่ (ผู้ใช้ทั่วไปยังเข้าไม่ได้)' : ' — ข้ามการล็อกโมดูลชั่วคราว'}
      </span>
      <div style={{ display: 'flex', gap: 8 }}>
        <button
          type="button"
          className="btn btn-secondary"
          style={{ minHeight: 30, padding: '2px 10px', fontSize: 12 }}
          onClick={() => {
            window.location.hash = '#admin';
            setRoute({ page: 'admin', sub: null });
          }}
        >
          กลับหน้า Admin
        </button>
        <button
          type="button"
          className="btn btn-ghost"
          style={{ minHeight: 30, padding: '2px 10px', fontSize: 12, color: '#fca5a5', borderColor: '#475569' }}
          onClick={exitAdminPreview}
        >
          ออกโหมดทดสอบ (ดูแบบผู้ใช้ทั่วไป)
        </button>
      </div>
    </div>
  ) : null;

  if (active === 'admin') {
    return (
      <AdminPanel
        settings={adminSettings}
        remoteStatus={remoteStatus}
        onSave={setAdminSettings}
        onPublishedRemote={setRemoteStatus}
        onPreviewSite={enterAdminPreview}
        onBack={leaveAdmin}
      />
    );
  }

  if (maintenance.enabled && !adminPreview) {
    return (
      <div className="maint-shell">
        <div className="maint-card">
          <img
            src={`${import.meta.env.BASE_URL}favicon.png`}
            alt="DCODE"
            className="maint-logo"
            onClick={handleTitleClick}
          />
          <span className="maint-badge">
            <span className="maint-dot" aria-hidden="true" />
            MAINTENANCE MODE
          </span>
          <h1 onClick={handleTitleClick} style={{ userSelect: 'none' }}>
            {maintenance.title || 'ปิดปรับปรุงระบบชั่วคราว'}
          </h1>
          <p className="maint-msg">
            {maintenance.message ||
              'ผู้ดูแลระบบกำลังอัปเดตเวอร์ชันใหม่และปรับปรุงไฟล์เทมเพลต เพื่อความถูกต้องของข้อมูล กรุณากลับมาใช้งานใหม่อีกครั้ง'}
          </p>
          {maintenance.eta && (
            <div className="maint-eta">
              คาดว่าจะเปิดใช้งานอีกครั้ง: <strong>{maintenance.eta}</strong>
            </div>
          )}
          <div className="maint-actions">
            <button type="button" className="btn btn-primary" onClick={() => window.location.reload()}>
              รีเฟรชตรวจสอบสถานะ
            </button>
          </div>
          {maintenance.updatedAt && (
            <div className="maint-foot">อัปเดตล่าสุด {maintenance.updatedAt} · Template Macro for DCODE</div>
          )}
        </div>

        {showPinModal && (
          <div
            className="modal-backdrop"
            onClick={() => {
              setShowPinModal(false);
              if (window.location.hash === '#admin') {
                window.history.replaceState(null, '', window.location.pathname + window.location.search);
              }
            }}
          >
            <form className="modal-box" onClick={(e) => e.stopPropagation()} onSubmit={handleUnlockAdmin}>
              <h3>เข้าสู่ระบบหลังบ้าน</h3>
              <p>กรอกรหัสผ่านผู้ดูแลระบบ</p>
              <input
                type="password"
                autoFocus
                placeholder="กรอกรหัสผ่าน"
                value={pinInput}
                onChange={(e) => setPinInput(e.target.value)}
              />
              {pinError && <div className="pin-error">{pinError}</div>}
              <div className="modal-actions">
                <button
                  type="button"
                  className="btn btn-secondary"
                  onClick={() => {
                    setShowPinModal(false);
                    if (window.location.hash === '#admin') {
                      window.history.replaceState(null, '', window.location.pathname + window.location.search);
                    }
                  }}
                >
                  ยกเลิก
                </button>
                <button type="submit" className="btn btn-primary">
                  เข้าสู่หลังบ้าน
                </button>
              </div>
            </form>
          </div>
        )}
      </div>
    );
  }

  const mergedAdminSettings = {
    ...adminSettings,
    defaults: { ...(remoteStatus?._panaAdmin?.defaults || {}), ...(adminSettings.defaults || {}) },
    formulaOverrides: {
      ...(remoteStatus?._panaAdmin?.formulaOverrides || {}),
      ...(adminSettings.formulaOverrides || {}),
    },
    ginFormulas: { ...(remoteStatus?._ginFormulas || {}), ...(adminSettings.ginFormulas || {}) },
  };

  if (active === 'pana') {
    const acc = getAccess('pana');
    if (!acc.allowEdit) return renderLocked('01 ออกแบบฟอร์มส่งเงิน Excel (ใบปะหน้า)', acc.note);
    return (
      <PanaCustomizer
        adminSettings={mergedAdminSettings}
        allowDownload={acc.allowDownload}
        downloadNote={acc.note}
        onBack={() => navigate('home')}
      />
    );
  }

  if (active === 'gin') {
    const acc = getAccess('gin');
    if (!acc.allowEdit) return renderLocked('02 ใบเรียง GIN', acc.note);
    return (
      <GinCustomizer
        adminSettings={mergedAdminSettings}
        allowDownload={acc.allowDownload}
        downloadNote={acc.note}
        onBack={() => navigate('home')}
      />
    );
  }

  if (active === 'stock') {
    const acc = getAccess('stock');
    if (!acc.allowEdit) return renderLocked('03 Macro Stock', acc.note);
    return (
      <StockCustomizer
        adminSettings={adminSettings}
        allowDownload={acc.allowDownload}
        downloadNote={acc.note}
        onBack={() => navigate('home')}
      />
    );
  }

  if (active === 'guide') {
    return (
      <GuidePage
        sectionId={route.sub}
        onSelectSection={(id) => navigate(id ? `guide/${id}` : 'guide')}
        onBack={() => navigate('home')}
      />
    );
  }

  const announcement = resolveAnnouncement(remoteStatus, adminSettings.moduleStatus);
  const extraModules = resolveExtraModules(remoteStatus, adminSettings.moduleStatus);
  const allModules = [
    ...MODULES,
    ...extraModules.map((m, idx) => ({
      ...m,
      no: String(MODULES.length + idx + 1).padStart(2, '0'),
      ready: true,
    })),
  ];
  const restrictedItems = allModules.map((m) => {
    const acc = getAccess(m.id);
    const isDirect = Boolean(m.downloadFile);
    if (isDirect && !acc.allowDownload) {
      return { id: m.id, no: m.no, title: m.title, state: 'ปิดดาวน์โหลดชั่วคราว', note: acc.note };
    }
    if (!isDirect && (!acc.allowEdit || !acc.allowDownload)) {
      const state = !acc.allowEdit && !acc.allowDownload
        ? 'ปิดปรับปรุงทั้งหมด'
        : !acc.allowEdit
          ? 'ปิดเข้าแก้ไขชั่วคราว'
          : 'เปิดแก้ไขได้ (ปิดดาวน์โหลดชั่วคราว)';
      return { id: m.id, no: m.no, title: m.title, state, note: acc.note };
    }
    return null;
  }).filter(Boolean);
  const showCustomNotice = announcement.enabled && (announcement.title || announcement.message);
  const showNoticeBoard = showCustomNotice || restrictedItems.length > 0;

  return (
    <div className="landing-shell">
      {adminPreviewBanner}
      <header className="topbar">
        <div className="topbar-left">
          <img
            src={`${import.meta.env.BASE_URL}favicon.png`}
            alt="DCODE"
            className="brand-logo"
            onClick={handleTitleClick}
          />
          <div>
            <h1 onClick={handleTitleClick} style={{ userSelect: 'none' }}>
              Template Macro for DCODE
            </h1>
            <div className="brand-sub">ระบบออกแบบและดาวน์โหลดเทมเพลต Excel</div>
          </div>
          <span className="badge">{allModules.length} โมดูลหลัก</span>
          <span
            className="badge"
            style={{ background: '#fef3c7', color: '#92400e', borderColor: '#fcd34d' }}
          >
            รองรับการใช้งานพร้อมกันสูงสุด 15 ศูนย์
          </span>
        </div>
        <div className="topbar-actions">
          <button
            type="button"
            className="btn btn-secondary"
            onClick={() => {
              setFbStatus({ type: '', text: '' });
              setShowFeedback(true);
            }}
          >
            ส่งข้อเสนอแนะ / แจ้งปัญหา
          </button>
          <button type="button" className="btn btn-secondary" onClick={() => navigate('guide')}>
            คู่มือการใช้งาน
          </button>
        </div>
      </header>

      <main className="landing-main">
        <div className="landing-hero">
          <h2>เลือกเครื่องมือออกแบบไฟล์ Excel</h2>
          <p>ปรับแต่ง Layout บนหน้าเว็บ แล้วส่งออกเป็นไฟล์ Excel (.xlsm / .xlsx) ที่สูตรและปุ่มพิมพ์ปรับตามอัตโนมัติ</p>
        </div>

        {showNoticeBoard ? (
          <section className="notice-board" aria-label="ข่าวประกาศจากผู้ดูแลระบบ">
            <div className="notice-head">
              <div className="notice-title-wrap">
                <span className="notice-pill">ประกาศจากผู้ดูแลระบบ</span>
                <h3>{showCustomNotice && announcement.title ? announcement.title : 'แจ้งสถานะการปรับปรุงระบบ'}</h3>
              </div>
              {announcement.updatedAt && (
                <span className="notice-time">อัปเดตล่าสุด {announcement.updatedAt}</span>
              )}
            </div>
            {showCustomNotice && announcement.message && (
              <p className="notice-msg">{announcement.message}</p>
            )}
            {restrictedItems.length > 0 && (
              <ul className="notice-list">
                {restrictedItems.map((item) => (
                  <li key={item.id}>
                    <strong>
                      {item.no} {item.title}
                    </strong>{' '}
                    — <span className="notice-state">{item.state}</span>
                    {item.note ? <span className="notice-reason"> ({item.note})</span> : null}
                  </li>
                ))}
              </ul>
            )}
          </section>
        ) : (
          <section className="notice-board notice-ok" aria-label="สถานะระบบ">
            <div className="notice-head" style={{ marginBottom: 2 }}>
              <div className="notice-title-wrap">
                <span className="notice-pill notice-pill-ok">
                  <span className="notice-pulse" aria-hidden="true" />
                  สถานะระบบปกติ
                </span>
                <h3>ทุกไฟล์พร้อมใช้งานตามปกติ</h3>
              </div>
              {announcement.updatedAt && (
                <span className="notice-time notice-time-ok">อัปเดตล่าสุด {announcement.updatedAt}</span>
              )}
            </div>
            <p className="notice-msg notice-msg-ok" style={{ marginBottom: 0 }}>
              สามารถเข้าปรับแต่งและดาวน์โหลดเทมเพลตได้ครบทั้ง {allModules.length} โมดูล
            </p>
          </section>
        )}

        <div className="module-grid">
          {allModules.map((m) => {
            const acc = getAccess(m.id);
            const isDirectDownload = Boolean(m.downloadFile);
            const canOpen = m.ready && (isDirectDownload ? acc.allowDownload : acc.allowEdit);
            const editOnly = !isDirectDownload && acc.allowEdit && !acc.allowDownload;
            const fileExt = ((m.downloadName || m.downloadFile || '').match(/\.[^.]+$/) || ['.xlsb'])[0];
            const handleClick = () => {
              if (!canOpen) return;
              if (m.downloadFile) {
                const a = document.createElement('a');
                a.href = `${import.meta.env.BASE_URL}${m.downloadFile}`;
                a.download = m.downloadName || m.downloadFile;
                a.click();
                return;
              }
              navigate(m.id);
            };
            const statusText = !canOpen
              ? 'ปิดปรับปรุง'
              : editOnly
                ? 'แก้ไขได้ (ปิดดาวน์โหลด)'
                : isDirectDownload
                  ? 'ดาวน์โหลดทันที'
                  : 'พร้อมใช้งาน';
            const ctaText = !canOpen
              ? acc.note || 'กำลังปรับปรุงชั่วคราว'
              : editOnly
                ? 'เปิดดู / แก้ไข (ปิดดาวน์โหลด) →'
                : isDirectDownload
                  ? `ดาวน์โหลดไฟล์ (${fileExt}) ↓`
                  : 'เปิดใช้งาน →';
            return (
              <button
                key={m.id}
                type="button"
                className={`module-card ${canOpen ? 'ready' : 'soon'}`}
                disabled={!canOpen}
                onClick={handleClick}
              >
                <div className="module-top">
                  <span className="module-no">{m.no}</span>
                  <span className={`module-status ${canOpen ? 'status-ready' : 'status-soon'}`}>
                    {statusText}
                  </span>
                </div>
                <h3>{m.title}</h3>
                <p>{m.desc}</p>
                <span className="module-cta">{ctaText}</span>
              </button>
            );
          })}
        </div>
      </main>

      {showFeedback && (
        <div className="modal-backdrop" onClick={() => !fbSending && setShowFeedback(false)}>
          <form
            className="modal-box"
            style={{ maxWidth: 520, width: '94vw', maxHeight: '90vh', overflowY: 'auto' }}
            onClick={(e) => e.stopPropagation()}
            onSubmit={handleSendFeedback}
          >
            <h3>ส่งข้อเสนอแนะ / แจ้งปัญหา</h3>
            <p>เลือกศูนย์จัดจำหน่ายของท่าน พร้อมระบุเรื่องที่ต้องการเพิ่มหรือปรับปรุง</p>

            <input
              type="text"
              placeholder="ค้นหารหัสศูนย์หรือชื่อศูนย์ (เช่น 2106 หรือ วงษ์เจริญ)..."
              value={fbSiteFilter}
              onChange={(e) => setFbSiteFilter(e.target.value)}
            />

            <select
              required
              value={fbSite}
              onChange={(e) => setFbSite(e.target.value)}
              style={{
                padding: '10px 12px',
                border: '1px solid var(--border-input)',
                borderRadius: 8,
                fontSize: 15,
                background: '#fff',
              }}
            >
              <option value="">-- เลือกศูนย์จัดจำหน่าย (จำเป็น) --</option>
              <option value="HQ / สำนักงานใหญ่">HQ / สำนักงานใหญ่</option>
              {filteredSites.map((s) => {
                const label = `${s.site} — ${s.name}`;
                return (
                  <option key={s.site} value={`${label} (SAP ${s.sap})`}>
                    {label}
                  </option>
                );
              })}
            </select>

            <input
              type="text"
              placeholder="ชื่อผู้แจ้ง / เบอร์ติดต่อ (ไม่บังคับ)"
              value={fbName}
              onChange={(e) => setFbName(e.target.value)}
            />

            <select
              value={fbType}
              onChange={(e) => setFbType(e.target.value)}
              style={{
                padding: '10px 12px',
                border: '1px solid var(--border-input)',
                borderRadius: 8,
                fontSize: 15,
                background: '#fff',
              }}
            >
              <option value="ขอเพิ่มโมดูลใหม่">ขอเพิ่มโมดูล / เทมเพลตใหม่</option>
              <option value="ขอปรับปรุง / แก้ไขส่วนเดิม">ขอปรับปรุง / แก้ไขโมดูลเดิม</option>
              <option value="แจ้งปัญหา / บัค">แจ้งปัญหา / บัคการใช้งาน</option>
              <option value="สอบถามการใช้งาน">สอบถามการใช้งาน</option>
            </select>

            <select
              value={fbModule}
              onChange={(e) => setFbModule(e.target.value)}
              style={{
                padding: '10px 12px',
                border: '1px solid var(--border-input)',
                borderRadius: 8,
                fontSize: 15,
                background: '#fff',
              }}
            >
              <option value="ขอเพิ่มโมดูลใหม่ / ทั่วไป">ขอเพิ่มโมดูลใหม่ / ทั่วไป</option>
              {allModules.map((m) => (
                <option key={m.id} value={`${m.no} ${m.title}`}>
                  {m.no} {m.title}
                </option>
              ))}
            </select>

            <textarea
              rows={4}
              required
              placeholder="พิมพ์รายละเอียดที่ต้องการให้เพิ่ม ปรับปรุง หรือปัญหาที่พบ..."
              value={fbMsg}
              onChange={(e) => setFbMsg(e.target.value)}
              style={{
                padding: '10px 12px',
                border: '1px solid var(--border-input)',
                borderRadius: 8,
                fontSize: 15,
                fontFamily: 'inherit',
                resize: 'vertical',
              }}
            />

            <input
              type="url"
              placeholder="ลิงก์รูปภาพ / ไฟล์ตัวอย่าง เช่น Google Drive (ไม่บังคับ)"
              value={fbImageUrl}
              onChange={(e) => setFbImageUrl(e.target.value)}
            />

            {fbStatus.text && (
              <div
                style={{
                  fontSize: 14,
                  fontWeight: 600,
                  color: fbStatus.type === 'ok' ? '#15803d' : '#dc2626',
                }}
              >
                {fbStatus.text}
              </div>
            )}

            <div className="modal-actions">
              <button
                type="button"
                className="btn btn-secondary"
                disabled={fbSending}
                onClick={() => setShowFeedback(false)}
              >
                ปิด
              </button>
              <button
                type="submit"
                className="btn btn-primary"
                disabled={fbSending || !fbSite || !fbMsg.trim()}
              >
                {fbSending ? 'กำลังส่ง...' : 'ส่งข้อเสนอแนะ'}
              </button>
            </div>
          </form>
        </div>
      )}

      {showPinModal && (
        <div
          className="modal-backdrop"
          onClick={() => {
            setShowPinModal(false);
            if (window.location.hash === '#admin') {
              window.history.replaceState(null, '', window.location.pathname + window.location.search);
            }
          }}
        >
          <form className="modal-box" onClick={(e) => e.stopPropagation()} onSubmit={handleUnlockAdmin}>
            <h3>เข้าสู่ระบบหลังบ้าน</h3>
            <p>กรอกรหัสผ่านผู้ดูแลระบบ</p>
            <input
              type="password"
              autoFocus
              placeholder="กรอกรหัสผ่าน"
              value={pinInput}
              onChange={(e) => setPinInput(e.target.value)}
            />
            {pinError && <div className="pin-error">{pinError}</div>}
            <div className="modal-actions">
              <button
                type="button"
                className="btn btn-secondary"
                onClick={() => {
                  setShowPinModal(false);
                  if (window.location.hash === '#admin') {
                    window.history.replaceState(null, '', window.location.pathname + window.location.search);
                  }
                }}
              >
                ยกเลิก
              </button>
              <button type="submit" className="btn btn-primary">
                เข้าสู่หลังบ้าน
              </button>
            </div>
          </form>
        </div>
      )}
    </div>
  );
}
