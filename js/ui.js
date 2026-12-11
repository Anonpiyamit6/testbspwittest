// ============================================================
//  ตัวช่วยด้านหน้าจอ: กล่องแจ้งเตือน, ยืนยัน, กำลังโหลด, หน้าต่างฟอร์ม
// ============================================================

const $ = (id) => document.getElementById(id);

/** กันข้อความจากผู้ใช้ไม่ให้ถูกตีความเป็น HTML (กัน XSS) — ใช้ทุกครั้งที่ใส่ข้อมูลลงใน innerHTML */
function esc(value) {
  return String(value ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

function setHidden(elOrId, hidden) {
  const el = typeof elOrId === 'string' ? $(elOrId) : elOrId;
  if (el) el.classList.toggle('hidden-force', hidden);
}

function formatScore(n) {
  const x = Number(n) || 0;
  return Number.isInteger(x) ? String(x) : x.toFixed(2);
}

// ---------- แจ้งเตือน ----------
function showAlert(title, message) {
  $('alert-title').textContent = title;
  $('alert-message').textContent = message || '';
  setHidden('alert-modal', false);
}
function closeAlert() { setHidden('alert-modal', true); }

// ---------- ยืนยัน ----------
let confirmCallback = null;
function showConfirm(title, message, callback) {
  $('confirm-title').textContent = title;
  $('confirm-message').textContent = message;
  confirmCallback = callback;
  setHidden('confirm-modal', false);
}
function closeConfirm() {
  setHidden('confirm-modal', true);
  confirmCallback = null;
}
function confirmAction() {
  const cb = confirmCallback;
  closeConfirm();
  if (cb) cb();
}

// ---------- กำลังโหลด ----------
let loadingCount = 0;
function showLoading(message) {
  loadingCount++;
  $('loading-message').textContent = message || 'กำลังโหลด...';
  setHidden('loading-modal', false);
}
function hideLoading() {
  loadingCount = Math.max(0, loadingCount - 1);
  if (loadingCount === 0) setHidden('loading-modal', true);
}
/** แสดงหน้ากำลังโหลดระหว่างรองาน แล้วปิดให้เองเสมอ แม้งานจะล้มเหลว */
async function withLoading(message, task) {
  showLoading(message);
  try {
    return await task();
  } finally {
    hideLoading();
  }
}

// ---------- หน้าต่างฟอร์ม ----------
function openModal() {
  setHidden('student-modal', false);
  document.body.classList.add('modal-active');
}
function closeModal() {
  setHidden('student-modal', true);
  document.body.classList.remove('modal-active');
}

document.addEventListener('keydown', (e) => {
  if (e.key !== 'Escape') return;
  if (!$('alert-modal').classList.contains('hidden-force')) return closeAlert();
  if (!$('confirm-modal').classList.contains('hidden-force')) return closeConfirm();
  if (!$('student-modal').classList.contains('hidden-force')) closeModal();
});

// ---------- โหลดตัวอ่าน Excel เฉพาะตอนแอดมินใช้ (ผู้เข้าสอบไม่ต้องโหลดไฟล์ ~1MB นี้) ----------
let xlsxPromise = null;
function loadXlsx() {
  if (window.XLSX) return Promise.resolve();
  if (!xlsxPromise) {
    xlsxPromise = new Promise((resolve, reject) => {
      const s = document.createElement('script');
      s.src = 'https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js';
      s.onload = resolve;
      s.onerror = () => { xlsxPromise = null; reject(new Error('โหลดตัวอ่าน Excel ไม่สำเร็จ')); };
      document.head.appendChild(s);
    });
  }
  return xlsxPromise;
}

// ---------- ไอคอนที่ใช้ซ้ำ ----------
const ICONS = {
  user: 'M16 7a4 4 0 11-8 0 4 4 0 018 0zM12 14a7 7 0 00-7 7h14a7 7 0 00-7-7z',
  lock: 'M12 15v2m-6 4h12a2 2 0 002-2v-6a2 2 0 00-2-2H6a2 2 0 00-2 2v6a2 2 0 002 2zm10-10V7a4 4 0 00-8 0v4h8z',
  box: 'M19 11H5m14 0a2 2 0 012 2v6a2 2 0 01-2 2H5a2 2 0 01-2-2v-6a2 2 0 012-2m14 0V9a2 2 0 00-2-2M5 11V9a2 2 0 012-2m0 0V5a2 2 0 012-2h6a2 2 0 012 2v2M7 7h10',
  menu: 'M4 6h16M4 12h16M4 18h16',
  search: 'M21 21l-6-6m2-5a7 7 0 11-14 0 7 7 0 0114 0z',
  trash: 'M19 7l-.867 12.142A2 2 0 0116.138 21H7.862a2 2 0 01-1.995-1.858L5 7m5 4v6m4-6v6m1-10V4a1 1 0 00-1-1h-4a1 1 0 00-1 1v3M4 7h16',
  pencil: 'M15.232 5.232l3.536 3.536m-2.036-5.036a2.5 2.5 0 113.536 3.536L6.5 21.036H3v-3.572L16.732 3.732z',
  clipboard: 'M9 5H7a2 2 0 00-2 2v12a2 2 0 002 2h10a2 2 0 002-2V7a2 2 0 00-2-2h-2M9 5a2 2 0 002 2h2a2 2 0 002-2M9 5a2 2 0 012-2h2a2 2 0 012 2m-6 9l2 2 4-4',
  chart: 'M9 19v-6a2 2 0 00-2-2H5a2 2 0 00-2 2v6a2 2 0 002 2h2a2 2 0 002-2zm0 0V9a2 2 0 012-2h2a2 2 0 012 2v10m-6 0a2 2 0 002 2h2a2 2 0 002-2m0 0V5a2 2 0 012-2h2a2 2 0 012 2v14a2 2 0 01-2 2h-2a2 2 0 01-2-2z',
  refresh: 'M4 4v5h.582m15.356 2A8.001 8.001 0 004.582 9m0 0H9m11 11v-5h-.581m0 0a8.003 8.003 0 01-15.357-2m15.357 2H15',
  sparkles: 'M5 3v4M3 5h4M6 17v4m-2-2h4m5-16l2.286 6.857L21 12l-5.714 2.143L13 21l-2.286-6.857L5 12l5.714-2.143L13 3z',
  plus: 'M12 4v16m8-8H4',
  logout: 'M17 16l4-4m0 0l-4-4m4 4H7m6 4v1a3 3 0 01-3 3H6a3 3 0 01-3-3V7a3 3 0 013-3h4a3 3 0 013 3v1',
};

function icon(name, cls = 'w-5 h-5') {
  return `<svg class="${cls}" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="${ICONS[name] || name}"/></svg>`;
}
