import React from 'react';

export const GUIDE_SECTIONS = [
  {
    id: 'pana',
    no: '01',
    title: 'ออกแบบฟอร์มส่งเงิน Excel (ใบปะหน้า)',
    summary: 'วิธีปรับคอลัมน์ จำนวนแถว นำเข้าข้อมูล ส่งออก .xlsm และกดปุ่มพิมพ์ A4',
    steps: [
      'เลือกคอลัมน์ จำนวนแถว และส่วนท้ายฟอร์มตามต้องการ',
      'นำเข้าข้อมูลเดิมจากไฟล์ .xlsb / .xlsx (ถ้ามี) แล้วกดส่งออกเป็น .xlsm',
      'เปิดไฟล์ใน Excel → กด Enable Macros → เลือกคนขับ/วันส่ง/GIN แล้วกดปุ่มพิมพ์ฟอร์ม (A4)',
    ],
  },
  {
    id: 'gin',
    no: '02',
    title: 'ใบเรียง GIN',
    summary: 'วิธีปรับคอลัมน์ วางข้อมูล Stock Inquiry II / Good Issue Note กดเรียง GIN และพิมพ์ A4 จากชีท GIN_Print',
    steps: [
      'ปรับแต่งคอลัมน์บนหน้าเว็บตามต้องการ (เลือกซ่อน/แสดง, สลับลำดับ, เปลี่ยนชื่อหัวตาราง, ปรับความกว้าง และเลือกแนวกระดาษ) แล้วกดส่งออกเป็น .xlsm',
      'เปิดไฟล์ใน Excel → กด Enable Macros → วางข้อมูล Stock Inquiry II ในชีท Stock Inquiry ll (เริ่ม A2)',
      'คัดลอกข้อมูลจาก Good Issue Note มาวางในชีท macro ที่ช่อง B5 (ลำดับคอลัมน์ B:O จะตรงกับ DCODE เสมอ)',
      'กดปุ่ม "เรียง GIN" → ระบบจะเรียงสินค้าอัตโนมัติและสลับไปแสดงชีท GIN_Print ที่จัดคอลัมน์ตามที่ตั้งค่าไว้พร้อมแถวรวม ลัง/แพ็ค/ชิ้น บนจอทันที',
      'กดปุ่ม "ปริ้น A4" ด้านบนของชีท GIN_Print เพื่อสั่งพิมพ์ตามรูปแบบที่เห็นบนจอ (หากมีบิลใหม่ สามารถวางทับที่ macro!B5 แล้วกดเรียง GIN ซ้ำได้ทันที)',
    ],
  },
  {
    id: 'stock',
    no: '03',
    title: 'Macro Stock',
    summary: 'คู่มือการใช้งานเทมเพลต Macro Stock',
    steps: ['(รอรายละเอียดสไลด์คู่มือการใช้งาน)'],
  },
  {
    id: 'billing',
    no: '04',
    title: 'ใบวางบิล',
    summary: 'วิธีดาวน์โหลดและใช้งานไฟล์ เทมเพตวางบิล.xlsb',
    steps: [
      'กดที่การ์ด 04 ใบวางบิล บนหน้าหลักเพื่อดาวน์โหลดไฟล์ เทมเพตวางบิล.xlsb',
      '(รอรายละเอียดสไลด์คู่มือการใช้งานเพิ่มเติม)',
    ],
  },
  {
    id: 'dt_discount',
    no: '05',
    title: 'Macro DT Discount V2.3.1',
    summary: 'วิธีดาวน์โหลดและใช้งานไฟล์ Macro_DT_Discount_V2.3.1.xlsb',
    steps: [
      'กดที่การ์ด 05 Macro DT Discount V2.3.1 บนหน้าหลักเพื่อดาวน์โหลดไฟล์ Macro_DT_Discount_V2.3.1.xlsb',
      '(รอรายละเอียดสไลด์คู่มือการใช้งานเพิ่มเติม)',
    ],
  },
];

export default function GuidePage({ sectionId, onSelectSection, onBack }) {
  const activeSection = sectionId ? GUIDE_SECTIONS.find((s) => s.id === sectionId) : null;

  if (activeSection) {
    return (
      <div className="landing-shell">
        <header className="topbar">
          <div className="topbar-left">
            <button type="button" className="btn btn-ghost" onClick={() => onSelectSection(null)}>
              ← คู่มือทั้งหมด
            </button>
            <h1>
              {activeSection.no}. {activeSection.title}
            </h1>
          </div>
          <div className="topbar-actions">
            <button type="button" className="btn btn-ghost" onClick={onBack}>
              หน้าหลัก
            </button>
          </div>
        </header>

        <main className="landing-main">
          <section className="card" style={{ background: '#fff', padding: 24 }}>
            <h2 style={{ fontSize: 20, marginBottom: 6 }}>
              {activeSection.no}. {activeSection.title}
            </h2>
            <p style={{ margin: '0 0 18px', color: '#475569', fontSize: 14 }}>{activeSection.summary}</p>
            <ol style={{ margin: 0, paddingLeft: 22, fontSize: 15, color: '#0f172a', lineHeight: 1.8 }}>
              {activeSection.steps.map((step, i) => (
                <li key={i} style={{ marginBottom: 6 }}>
                  {step}
                </li>
              ))}
            </ol>
          </section>
        </main>
      </div>
    );
  }

  return (
    <div className="landing-shell">
      <header className="topbar">
        <div className="topbar-left">
          <button type="button" className="btn btn-ghost" onClick={onBack}>
            ← หน้าหลัก
          </button>
          <h1>คู่มือการใช้งาน — Template Macro for DCODE</h1>
        </div>
      </header>

      <main className="landing-main">
        <div className="landing-hero">
          <h2>เลือกหมวดหมู่คู่มือการใช้งาน</h2>
          <p>คลิกเลือกหัวข้อที่ต้องการเพื่ออ่านขั้นตอนการใช้งานและภาพประกอบ</p>
        </div>

        <div className="module-grid">
          {GUIDE_SECTIONS.map((s) => (
            <button
              key={s.id}
              type="button"
              className="module-card ready"
              onClick={() => onSelectSection(s.id)}
            >
              <div className="module-top">
                <span className="module-no">{s.no}</span>
                <span className="module-status status-ready">คู่มือ</span>
              </div>
              <h3>{s.title}</h3>
              <p>{s.summary}</p>
              <span className="module-cta">เปิดอ่านคู่มือ →</span>
            </button>
          ))}
        </div>
      </main>
    </div>
  );
}
