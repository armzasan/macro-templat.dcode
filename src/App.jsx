import React, { useEffect, useRef, useState } from 'react';
import PanaCustomizer from './PanaCustomizer.jsx';
import GinCustomizer from './GinCustomizer.jsx';
import StockCustomizer from './StockCustomizer.jsx';
import GuidePage from './GuidePage.jsx';
import AdminPanel, { loadAdminSettings, verifyAdminPassword } from './AdminPanel.jsx';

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

export default function App() {
  const [route, setRoute] = useState(() => getRouteFromHash());
  const active = route.page;
  const [adminSettings, setAdminSettings] = useState(() => loadAdminSettings());
  const [showPinModal, setShowPinModal] = useState(false);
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

  if (active === 'pana') {
    return <PanaCustomizer adminSettings={adminSettings} onBack={() => navigate('home')} />;
  }

  if (active === 'gin') {
    return <GinCustomizer adminSettings={adminSettings} onBack={() => navigate('home')} />;
  }

  if (active === 'stock') {
    return <StockCustomizer adminSettings={adminSettings} onBack={() => navigate('home')} />;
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

  if (active === 'admin') {
    return (
      <AdminPanel
        settings={adminSettings}
        onSave={setAdminSettings}
        onBack={leaveAdmin}
      />
    );
  }

  return (
    <div className="landing-shell">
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
          <span className="badge">{MODULES.length} โมดูลหลัก</span>
        </div>
        <div className="topbar-actions">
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

        <div className="module-grid">
          {MODULES.map((m) => {
            const handleClick = () => {
              if (!m.ready) return;
              if (m.downloadFile) {
                const a = document.createElement('a');
                a.href = `${import.meta.env.BASE_URL}${m.downloadFile}`;
                a.download = m.downloadName || m.downloadFile;
                a.click();
                return;
              }
              navigate(m.id);
            };
            return (
              <button
                key={m.id}
                type="button"
                className={`module-card ${m.ready ? 'ready' : 'soon'}`}
                disabled={!m.ready}
                onClick={handleClick}
              >
                <div className="module-top">
                  <span className="module-no">{m.no}</span>
                  <span className={`module-status ${m.ready ? 'status-ready' : 'status-soon'}`}>
                    {m.ready ? (m.downloadFile ? 'ดาวน์โหลดทันที' : 'พร้อมใช้งาน') : 'เร็วๆ นี้'}
                  </span>
                </div>
                <h3>{m.title}</h3>
                <p>{m.desc}</p>
                <span className="module-cta">
                  {m.ready ? (m.downloadFile ? 'ดาวน์โหลดไฟล์ (.xlsb) ↓' : 'เปิดใช้งาน →') : 'ยังไม่เปิดใช้งาน'}
                </span>
              </button>
            );
          })}
        </div>
      </main>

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
