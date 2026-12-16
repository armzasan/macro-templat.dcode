import React from 'react';
import { createRoot } from 'react-dom/client';
import App from './App.jsx';
import './styles.css';

// shortcut: client-side console warning + view-source deterrent only; true source privacy requires a Private Repo + backend auth.
const isAdminPage = () => window.location.hash === '#admin';

function printConsoleWarning() {
  if (isAdminPage()) return;
  console.log(
    '%cหยุด! (STOP)',
    'color:#dc2626;font-size:36px;font-weight:800;text-shadow:1px 1px 0 #fee2e2;',
  );
  console.log(
    '%cพื้นที่นี้สำหรับผู้ดูแลระบบ Template Macro for DCODE เท่านั้น\nห้ามคัดลอก ดัดแปลง หรือวางโค้ดใดๆ ในหน้าต่างนี้',
    'color:#1e293b;font-size:15px;font-weight:600;line-height:1.6;',
  );
}

printConsoleWarning();
window.addEventListener('hashchange', printConsoleWarning);

document.addEventListener('contextmenu', (e) => {
  if (isAdminPage()) return;
  const tag = e.target?.tagName;
  if (tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT') return;
  e.preventDefault();
});

document.addEventListener('keydown', (e) => {
  if (isAdminPage()) return;
  const key = e.key?.toLowerCase();
  if ((e.ctrlKey || e.metaKey) && key === 'u') e.preventDefault();
});

createRoot(document.getElementById('root')).render(<App />);
